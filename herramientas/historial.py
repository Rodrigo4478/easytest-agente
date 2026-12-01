"""Historial de evaluaciones y checkpoint de ejecuciones en SQLite (EasyTest).

Uso:
  .venv\\Scripts\\python.exe herramientas\\historial.py importar <payload.json>
  .venv\\Scripts\\python.exe herramientas\\historial.py verificar <payload_nuevo.json>
  .venv\\Scripts\\python.exe herramientas\\historial.py listar [cliente]
  .venv\\Scripts\\python.exe herramientas\\historial.py checkpoint <run_id> [estado] [proxima_accion]
  .venv\\Scripts\\python.exe herramientas\\historial.py aprobar <payload.json>   (solo por instrucción explícita del docente)

'verificar' NO decide: entrega candidatos de repetición (regla determinística) para que
Claude los juzgue y el docente confirme. Base: datos/easytest.sqlite
Separación por cliente: 'verificar' compara SOLO con el historial del mismo cliente (meta.cliente)
y del mismo curso; nunca lee ni muestra evaluaciones de otro cliente.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sqlite3
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from esquema import EvaluationPayload, Pregunta, cargar  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
DB = Path(os.environ.get("EASYTEST_DB") or ROOT / "datos" / "easytest.sqlite")  # EASYTEST_DB: base aislada para pruebas

ESTADOS = ["CREADO", "CONTEXTO_CARGADO", "GENERADO", "VERIFICADO", "LISTO_PARA_REVISION",
           "APROBADO", "EXPORTADO", "ENVIADO", "BLOQUEADO", "CANCELADO"]


def conectar() -> sqlite3.Connection:
    DB.parent.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(DB)
    c.executescript("""
    CREATE TABLE IF NOT EXISTS evaluaciones(
        id TEXT PRIMARY KEY, curso TEXT, semestre TEXT, origen TEXT, importado TEXT, payload TEXT);
    CREATE TABLE IF NOT EXISTS preguntas(
        eval_id TEXT, version TEXT, numero INTEGER, tema TEXT,
        firma_literal TEXT, firma_expr TEXT, firma_tareas TEXT, texto TEXT,
        PRIMARY KEY(eval_id, version, numero));
    CREATE TABLE IF NOT EXISTS runs(
        id TEXT PRIMARY KEY, estado TEXT, proxima_accion TEXT, actualizado TEXT, eventos TEXT);
    """)
    # Migración: bases anteriores a la separación por cliente quedan como 'propio'.
    if "cliente" not in [r[1] for r in c.execute("PRAGMA table_info(evaluaciones)")]:
        with c:
            c.execute("ALTER TABLE evaluaciones ADD COLUMN cliente TEXT NOT NULL DEFAULT 'propio'")
    return c


# ---------- firmas determinísticas ----------
def _sin_tildes(s: str) -> str:
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")


def _math(s: str) -> list[str]:
    return re.findall(r"\$([^$]+)\$", s)


def firma_expr(q: Pregunta) -> str:
    """Forma de la función sin coeficientes: \\frac{4x^2-18}{9-x^2} ~ \\frac{x^2-5}{25-x^2}."""
    m = " ".join(_math(q.enunciado))
    m = re.sub(r"\\(left|right|,|;|!|quad)", "", m)
    m = re.sub(r"\b[a-z]\s*\(\s*x\s*\)\s*=", "", m)
    m = re.sub(r"\d+(\.\d+)?", "", m)
    return re.sub(r"\s+", "", m)


def firma_tareas(q: Pregunta) -> str:
    """Lo que se pide en cada sub-ítem, sin fórmulas ni números."""
    partes = []
    for si in q.subitems:
        t = re.sub(r"\$[^$]+\$", " ", si.enunciado)
        t = _sin_tildes(t.lower())
        t = re.sub(r"justifique su respuesta.*", "", t)
        t = re.sub(r"[^a-z ]", " ", t)
        partes.append(" ".join(t.split()))
    return " | ".join(partes)


def firma_literal(q: Pregunta) -> str:
    t = q.enunciado + " ".join(si.enunciado for si in q.subitems)
    return re.sub(r"\s+", "", _sin_tildes(t.lower()))


# ---------- comandos ----------
def importar(path: str) -> dict:
    p = cargar(path)
    c = conectar()
    previo = c.execute("SELECT cliente FROM evaluaciones WHERE id=?", (p.id,)).fetchone()
    if previo and previo[0] != p.meta.cliente:
        sys.exit(f"BLOCK: el id '{p.id}' ya pertenece a otro cliente; usa un id con el código del cliente "
                 f"(p. ej. '{p.meta.cliente}-{p.id}'). No se sobrescribió nada.")
    with c:
        c.execute("DELETE FROM preguntas WHERE eval_id=?", (p.id,))
        c.execute("INSERT OR REPLACE INTO evaluaciones (id, curso, semestre, origen, importado, payload, cliente) "
                  "VALUES (?,?,?,?,?,?,?)",
                  (p.id, p.meta.curso, p.meta.semestre, p.origen, datetime.now().isoformat(timespec="seconds"),
                   p.model_copy(update={"meta": p.meta.model_copy(update={"profesores": "", "ayudantes": ""})}).model_dump_json(),
                   p.meta.cliente))
        for v in p.versiones:
            for q in v.preguntas:
                c.execute("INSERT OR REPLACE INTO preguntas VALUES (?,?,?,?,?,?,?,?)",
                          (p.id, v.etiqueta, q.numero, q.tema, firma_literal(q), firma_expr(q), firma_tareas(q),
                           q.enunciado + " || " + " || ".join(si.enunciado for si in q.subitems)))
    n = sum(len(v.preguntas) for v in p.versiones)
    return {"importado": p.id, "cliente": p.meta.cliente, "semestre": p.meta.semestre, "preguntas": n}


def verificar(path: str) -> dict:
    p = cargar(path)
    c = conectar()
    hist = c.execute("SELECT q.eval_id, q.version, q.numero, q.firma_literal, q.firma_expr, q.firma_tareas, q.texto "
                     "FROM preguntas q JOIN evaluaciones e ON e.id = q.eval_id "
                     "WHERE q.eval_id != ? AND e.curso = ? AND e.cliente = ?",
                     (p.id, p.meta.curso, p.meta.cliente)).fetchall()
    if not hist:
        sys.exit(f"BLOCK: no hay evaluaciones históricas del curso '{p.meta.curso}' para el cliente "
                 f"'{p.meta.cliente}'. Se requiere al menos 1 evaluación pasada de ese cliente antes de generar.")
    candidatos = []
    for v in p.versiones:
        for q in v.preguntas:
            fl, fe, ft = firma_literal(q), firma_expr(q), firma_tareas(q)
            for eid, ver, num, hl, he, ht, texto in hist:
                motivos = []
                if fl == hl:
                    motivos.append("literal")
                if fe and fe == he:
                    motivos.append("misma_expresion_sin_coeficientes")
                if ft and ft == ht:
                    motivos.append("mismas_tareas")
                if motivos:
                    candidatos.append({"nueva": f"{v.etiqueta} P{q.numero}", "historica": f"{eid} {ver} P{num}",
                                       "motivos": motivos, "texto_historico": texto})
    return {"payload": p.id, "cliente": p.meta.cliente, "preguntas_historicas": len(hist), "candidatos": candidatos,
            "nota": "Sin candidatos NO implica originalidad: Claude debe juzgar reformulaciones equivalentes."}


def listar(cliente: str | None = None) -> list:
    c = conectar()
    sql = "SELECT cliente, id, curso, semestre, origen, importado FROM evaluaciones"
    filas = c.execute(sql + (" WHERE cliente = ?" if cliente else "") + " ORDER BY cliente, semestre",
                      (cliente,) if cliente else ())
    return [dict(zip(("cliente", "id", "curso", "semestre", "origen", "importado"), r)) for r in filas]


def hash_payload(path: str | Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def aprobar(path: str) -> dict:
    """Registra la aprobación del docente vinculada al contenido exacto del payload (sha256)."""
    p = cargar(path)
    r = checkpoint(p.id, "APROBADO", "exportar .docx finales", _interno=True)
    c = conectar()
    eventos = json.loads(c.execute("SELECT eventos FROM runs WHERE id=?", (p.id,)).fetchone()[0])
    eventos[-1]["sha256"] = hash_payload(path)
    with c:
        c.execute("UPDATE runs SET eventos=? WHERE id=?", (json.dumps(eventos, ensure_ascii=False), p.id))
    return {**r, "sha256": eventos[-1]["sha256"]}


def aprobacion_vigente(path: str | Path) -> tuple[bool, str]:
    p = cargar(path)
    cp = checkpoint(p.id)
    if cp.get("estado") != "APROBADO":
        return False, f"estado {cp.get('estado')!r}; se requiere APROBADO del docente"
    if cp["eventos"][-1].get("sha256") != hash_payload(path):
        return False, "el payload cambió después de la aprobación; el docente debe revisar y aprobar de nuevo"
    return True, "ok"


def checkpoint(run_id: str, estado: str | None = None, proxima: str | None = None, _interno: bool = False) -> dict:
    c = conectar()
    row = c.execute("SELECT estado, proxima_accion, actualizado, eventos FROM runs WHERE id=?", (run_id,)).fetchone()
    if estado is None:
        return {"run": run_id, "estado": row[0], "proxima_accion": row[1], "actualizado": row[2],
                "eventos": json.loads(row[3])} if row else {"run": run_id, "estado": None}
    if estado not in ESTADOS:
        sys.exit(f"Estado inválido. Usa uno de: {', '.join(ESTADOS)}")
    if estado == "APROBADO" and not _interno:
        sys.exit("Usa 'aprobar <payload.json>': la aprobación debe quedar vinculada al contenido exacto.")
    if estado == "CREADO" and row:
        sys.exit(f"BLOCK: el run '{run_id}' ya existe (estado {row[0]}). Usa el siguiente número libre "
                 f"(r<n+1>) para un trabajo nuevo, o retoma este con 'checkpoint {run_id}'. No se registró nada.")
    ahora = datetime.now().isoformat(timespec="seconds")
    eventos = json.loads(row[3]) if row else []
    eventos.append({"t": ahora, "estado": estado, "proxima_accion": proxima or ""})
    with c:
        c.execute("INSERT OR REPLACE INTO runs VALUES (?,?,?,?,?)",
                  (run_id, estado, proxima or "", ahora, json.dumps(eventos, ensure_ascii=False)))
    return {"run": run_id, "estado": estado, "proxima_accion": proxima or "", "actualizado": ahora}


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    cmd, args = sys.argv[1], sys.argv[2:]
    if cmd == "importar" and args:
        r = importar(args[0])
    elif cmd == "verificar" and args:
        r = verificar(args[0])
    elif cmd == "listar":
        r = listar(args[0] if args else None)
    elif cmd == "aprobar" and args:
        r = aprobar(args[0])
    elif cmd == "checkpoint" and args:
        r = checkpoint(*args[:3])
    else:
        sys.exit(__doc__)
    print(json.dumps(r, ensure_ascii=False, indent=2))
