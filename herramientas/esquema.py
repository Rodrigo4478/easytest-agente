"""EvaluationPayload: fuente única de verdad para Prueba + Pauta (EasyTest).

Uso CLI:  .venv\\Scripts\\python.exe herramientas\\esquema.py validar <payload.json>
Sale con código 0 si el payload es válido; 1 si hay errores (los lista).
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, Field, ValidationError, model_validator


class SubItem(BaseModel):
    letra: str = Field(description="a, b, c...")
    puntaje: int = Field(gt=0)
    enunciado: str = Field(description="Texto para el estudiante; fórmulas LaTeX entre $...$")
    desarrollo: list[str] = Field(default_factory=list, description="Pasos de la pauta; LaTeX entre $...$. Un paso '@tabla {\"titulo\": ..., \"filas\": [[...]]}' se exporta como tabla de Word (p. ej. tabla de signos)")
    puntajes_parciales: list[int] = Field(default_factory=list, description="Puntaje de cada paso del desarrollo (opcional)")
    respuesta_final: str = Field(description="Solo pauta; LaTeX entre $...$")
    requiere_revision: bool = False
    nota_revision: str = ""


class Pregunta(BaseModel):
    numero: int
    puntaje: int
    tema: str = Field(description="p. ej. 'funciones: preimagen y evaluación', 'dominio e intersecciones'")
    titulo: str = Field(default="", description="Encabezado visible (p. ej. 'Comentes', 'Ejercicio 1'); vacío = 'Pregunta <n>'")
    enunciado: str = Field(description="Enunciado común de la pregunta; LaTeX entre $...$")
    instruccion: str = Field(default="Determine:", description="Línea antes de los sub-ítems en la Prueba; vacío = sin línea")
    elegir: int | None = Field(default=None, gt=0, description="El estudiante elige solo N sub-ítems (p. ej. 5 de 8 comentes); "
                                                               "todos deben tener el mismo puntaje y puntaje = N × ese puntaje")
    por_pagina: int | None = Field(default=None, gt=0, description="Prueba: N sub-ítems por página, cada uno con su "
                                                                    "recuadro de respuesta (p. ej. 2 comentes por página)")
    subitems: list[SubItem]

    @model_validator(mode="after")
    def _suma(self):
        if self.elegir:
            pts = {si.puntaje for si in self.subitems}
            if len(pts) != 1 or self.elegir > len(self.subitems):
                raise ValueError(f"Pregunta {self.numero}: con 'elegir' todos los sub-ítems deben valer lo mismo y elegir <= n° de sub-ítems")
            s = self.elegir * pts.pop()
        else:
            s = sum(si.puntaje for si in self.subitems)
        if s != self.puntaje:
            raise ValueError(f"Pregunta {self.numero}: sub-ítems suman {s}, declarado {self.puntaje}")
        for si in self.subitems:
            if si.puntajes_parciales and sum(si.puntajes_parciales) != si.puntaje:
                raise ValueError(f"Pregunta {self.numero}{si.letra}): parciales suman {sum(si.puntajes_parciales)}, declarado {si.puntaje}")
        return self


class Version(BaseModel):
    etiqueta: str = Field(description="p. ej. 'A', 'B' o 'Sección 1'")
    secciones: list[str] = Field(default_factory=list)
    preguntas: list[Pregunta]


class Meta(BaseModel):
    cliente: str = Field(default="propio", pattern=r"^[a-z0-9][a-z0-9-]{1,39}$",
                         description="Código del cliente (p. ej. 'udd-fen-01'): separa el historial; "
                                     "sin nombres de personas. 'propio' = evaluaciones del responsable")
    institucion: str = "Universidad del Desarrollo"
    facultad: str = "Facultad de Economía y Negocios"
    carrera: str = "Ingeniería Comercial"
    sede: str = "Santiago"
    curso: str
    titulo: str = Field(description="p. ej. 'CERTAMEN 1'")
    semestre: str = Field(description="p. ej. '2026-2'")
    fecha: str = ""
    duracion_min: int
    puntaje_total: int
    profesores: str = Field(default="", description="Lo ingresa el docente; no se guarda en el historial")
    ayudantes: str = Field(default="", description="Opcional; no se guarda en el historial")
    reglas: list[str] = Field(default_factory=lambda: [
        "NO HAY NINGÚN TIPO DE CONSULTAS DURANTE EL CERTAMEN", "NO DESPRENDA LAS HOJAS", "¡BUEN TRABAJO!"])


class EvaluationPayload(BaseModel):
    id: str = Field(description="examRunId, p. ej. 'calculo-c1-2026-2-r1'")
    origen: Literal["historico", "generado"]
    meta: Meta
    versiones: list[Version]

    @model_validator(mode="after")
    def _total(self):
        for v in self.versiones:
            s = sum(p.puntaje for p in v.preguntas)
            if s != self.meta.puntaje_total:
                raise ValueError(f"Versión {v.etiqueta}: preguntas suman {s}, puntaje total {self.meta.puntaje_total}")
        return self


def _norm(s: str) -> str:
    return re.sub(r"\s+", "", s)


def fugas(p: EvaluationPayload) -> list[str]:
    """Respuesta final que aparece literal en el texto del estudiante."""
    out = []
    for v in p.versiones:
        for q in v.preguntas:
            texto_crudo = q.enunciado + " ".join(si.enunciado for si in q.subitems)
            texto_est = _norm(texto_crudo).replace("$", "")
            formulas = [_norm(f) for f in re.findall(r"\$([^$]+)\$", texto_crudo)]
            for si in q.subitems:
                r = _norm(si.respuesta_final.replace("$", ""))
                if not r:
                    continue
                if len(r) < 3:
                    # Respuesta corta (p. ej. 78): fuga si una fórmula del enunciado ES la respuesta o termina en '=respuesta'.
                    if any(f == r or f.endswith("=" + r) for f in formulas):
                        out.append(f"{v.etiqueta} P{q.numero}{si.letra}): la respuesta '{si.respuesta_final}' aparece en el enunciado")
                    continue
                # Una ocurrencia seguida de '?' es la pregunta misma (sí/no), no una fuga.
                for m in re.finditer(re.escape(r), texto_est):
                    if texto_est[m.end():m.end() + 1] != "?":
                        out.append(f"{v.etiqueta} P{q.numero}{si.letra}): la respuesta '{si.respuesta_final}' aparece en el enunciado")
                        break
    return out


def cargar(path: str | Path) -> EvaluationPayload:
    return EvaluationPayload.model_validate_json(Path(path).read_text(encoding="utf-8"))


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[1] != "validar":
        sys.exit(__doc__)
    try:
        p = cargar(sys.argv[2])
    except ValidationError as e:
        print("INVÁLIDO")
        for err in e.errors():
            print(" -", ".".join(map(str, err["loc"])), ":", err["msg"])
        sys.exit(1)
    f = fugas(p)
    revision = [f"{v.etiqueta} P{q.numero}{s.letra}): {s.nota_revision or 'marcado'}"
                for v in p.versiones for q in v.preguntas for s in q.subitems if s.requiere_revision]
    print(json.dumps({"valido": not f, "versiones": len(p.versiones), "fugas": f, "requiere_revision": revision},
                     ensure_ascii=False, indent=2))
    sys.exit(1 if f else 0)
