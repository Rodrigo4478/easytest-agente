"""Prepara los adjuntos de correo de una evaluación EXPORTADA (EasyTest).

Uso: .venv\\Scripts\\python.exe herramientas\\adjuntos.py <payload.json> [--solo-prueba|--solo-pauta]

No envía nada: comprueba que se pueda enviar y lista los archivos con su sha256 para que Claude
los adjunte con el conector de Gmail (referencia 'sha256:<hash>:<ruta>'). Sale con BLOCK si:
  - no hay aprobación vigente del docente para este payload (sha256), o
  - el run no está en EXPORTADO / ENVIADO, o
  - falta algún .docx final o alguno conserva la marca de BORRADOR.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from esquema import cargar  # noqa: E402
from historial import checkpoint, hash_payload  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def _aprobado_y_exportado(path: str, run_id: str) -> tuple[bool, str]:
    cp = checkpoint(run_id)
    if cp.get("estado") not in ("EXPORTADO", "ENVIADO"):
        return False, f"estado {cp.get('estado')!r}; solo se envía una evaluación EXPORTADA"
    aprob = [e for e in cp["eventos"] if e["estado"] == "APROBADO"]
    if not aprob or aprob[-1].get("sha256") != hash_payload(path):
        return False, "el payload no coincide con la última aprobación del docente"
    return True, "ok"


def adjuntos(path: str, tipos: tuple[str, ...] = ("Prueba", "Pauta")) -> dict:
    p = cargar(path)
    ok, motivo = _aprobado_y_exportado(path, p.id)
    if not ok:
        sys.exit(f"BLOCK: run {p.id}: {motivo}")
    carpeta = Path(os.environ.get("EASYTEST_SALIDAS") or ROOT / "salidas") / p.id
    archivos = []
    for v in p.versiones:
        for t in tipos:
            f = carpeta / f"{t}_{v.etiqueta}.docx"
            if not f.exists():
                sys.exit(f"BLOCK: falta {f.name}; vuelve a exportar con la aprobación vigente")
            texto = re.sub(r"<[^>]+>", "", zipfile.ZipFile(f).read("word/document.xml").decode("utf-8"))
            if "BORRADOR" in texto:
                sys.exit(f"BLOCK: {f.name} es un borrador; exporta la versión final antes de enviar")
            archivos.append({"filename": f.name, "mimeType": MIME,
                             "sha256": hashlib.sha256(f.read_bytes()).hexdigest(),
                             "ruta": f.resolve().as_posix(), "kb": round(f.stat().st_size / 1024)})
    asunto = f"{p.meta.titulo} {p.meta.curso} {p.meta.semestre} — Prueba y Pauta"
    return {"run": p.id, "asunto_sugerido": asunto, "archivos": archivos,
            "kb_total": sum(a["kb"] for a in archivos),
            "nota": "Confirmar destinatarios y adjuntos con el docente; enviar solo tras su 'envía' explícito."}


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if len(args) != 1:
        sys.exit(__doc__)
    tipos = ("Prueba",) if "--solo-prueba" in sys.argv else ("Pauta",) if "--solo-pauta" in sys.argv else ("Prueba", "Pauta")
    print(json.dumps(adjuntos(args[0], tipos), ensure_ascii=False, indent=2))
