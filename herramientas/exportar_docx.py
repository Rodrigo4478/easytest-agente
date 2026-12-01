"""Exporta un EvaluationPayload a Prueba (estudiante) y Pauta (docente) .docx con ecuaciones Word (OMML).

Uso:
  .venv\\Scripts\\python.exe herramientas\\exportar_docx.py <payload.json> [--borrador]

Control: sin --borrador solo exporta si el checkpoint del run (payload.id) está en APROBADO.
Con --borrador exporta con la marca "BORRADOR — NO DISTRIBUIR" para la revisión del docente.
Salida: salidas/<id>/Prueba_<version>.docx y Pauta_<version>.docx
Separación estricta: la Prueba nunca lee desarrollo ni respuesta_final; además se escanea el
.docx generado y se borra si contiene alguna respuesta final.
"""
from __future__ import annotations

import json
import os
import re
import sys
import zipfile
from pathlib import Path

import mathml2omml
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import parse_xml
from docx.shared import Cm, Pt, RGBColor
from latex2mathml.converter import convert as latex_a_mathml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from esquema import EvaluationPayload, Version, cargar  # noqa: E402
from historial import aprobacion_vigente  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
NS_M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
NS_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


# Extremo de intervalo: texto sin corchetes/llaves/comas, admitiendo grupos {..} de un nivel (p. ej. \frac{3}{4}).
_EXTREMO = r"[^\[\]{},]*(?:\{[^{}]*\}[^\[\]{},]*)*"
_INTERVALO = re.compile(r"(?<!\\left)(?<!\\right)([\[\]])(" + _EXTREMO + r"),(" + _EXTREMO + r")([\[\]])")


_UNICODE = [(r"\infty", "∞"), (r"\cup", " ∪ "), (r"\cap", " ∩ "), (r"\notin", " ∉ "), (r"\in", " ∈ "),
            (r"\geq", " ≥ "), (r"\leq", " ≤ "), (r"\neq", " ≠ "), (r"\vee", " ∨ "), (r"\wedge", " ∧ "),
            (r"\{", "{"), (r"\}", "}"), (r"\,", " "), (r"\;", " "), (r"\ ", " "), ("-", "−"), ("=", " = ")]


def latex_a_texto(latex: str) -> str:
    """LaTeX simple -> texto Unicode (p. ej. Dom\\ f(x)=x\\in\\ ]-\\infty,-\\frac{3}{4}] -> Dom f(x) = x ∈ ]−∞, −3/4])."""
    s = re.sub(r"\\mathbb\{R\}", "ℝ", latex)
    s = re.sub(r"\\(?:mathrm|text)\{([^{}]*)\}", r"\1", s)
    s = re.sub(r"\\frac\{([^{}]*)\}\{([^{}]*)\}", lambda m: f"{m.group(1)}/{m.group(2)}", s)
    for a, b in _UNICODE:
        s = s.replace(a, b)
    s = s.replace(",", ", ").replace("{", "{").replace("}", "}")
    return re.sub(r"\s+", " ", s).strip()


def va_como_texto(latex: str) -> bool:
    """Intervalos (corchetes 'abiertos hacia afuera', ]a,b[) y operadores sueltos (+, -) NO van como ecuación:
    LibreOffice/visores no-Word no pueden convertirlos y muestran '¿'. Se escriben como texto Unicode."""
    return bool(_INTERVALO.search(latex)) or latex.strip() in {"+", "-"}


TAM_MATH = 12  # pt de las ecuaciones; las fórmulas altas van en modo presentación (tamaño completo)


def omml(latex: str):
    # Límites laterales: un superíndice que es solo un signo (1^+, 1^-) lo leen LibreOffice/WPS como una suma sin
    # segundo término y muestran '¿' (rompiendo el resto de la fórmula). Se usa el carácter superíndice ⁺ / ⁻.
    latex = re.sub(r"\^(?:\{([+-])\}|([+-])(?=[}\s=)(,]|$))",
                   lambda m: "⁺" if (m.group(1) or m.group(2)) == "+" else "⁻", latex)
    xml = mathml2omml.convert(latex_a_mathml(latex))
    # Signo lateral recto (no cursiva) y tamaño de letra de la ecuación (w:sz en medios puntos).
    xml = re.sub(r'<m:rPr><m:sty m:val="i"/></m:rPr>(<m:t>[⁺⁻]</m:t>)', r'<m:rPr><m:sty m:val="p"/></m:rPr>\1', xml)
    sz = f'<w:rPr {NS_W}><w:sz w:val="{TAM_MATH * 2}"/><w:szCs w:val="{TAM_MATH * 2}"/></w:rPr>'
    xml = re.sub(r"(<m:r>(?:<m:rPr>(?:(?!</m:rPr>).)*</m:rPr>)?)(<m:t)", lambda m: m.group(1) + sz + m.group(2), xml)
    # Raíz cuadrada: OMML exige <m:deg>; sin él Word deja un hueco y otros visores no la dibujan.
    xml = xml.replace("<m:rad><m:e>", '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>')
    # Espacios LaTeX (\, \;) generan runs vacíos: se reemplazan por un espacio fino.
    xml = xml.replace("<m:r><m:t/></m:r>", '<m:r><m:t xml:space="preserve"> </m:t></m:r>')
    return _funciones_nativas(parse_xml(xml.replace("<m:oMath>", f"<m:oMath {NS_M}>", 1)))


_M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
_ABRE, _CIERRA = "([{", ")]}"


def _texto_m(el) -> str:
    return "".join(t.text or "" for t in el.iter(_M + "t"))


def _funciones_nativas(math):
    """lim_{x→a} y log_b como los escribe Word (<m:func>, con <m:limLow> para lim). Un subíndice suelto sobre
    'lim'/'log' hace que LibreOffice/WPS/visores no-Word muestren '¿' (lo leen como operador sin argumento)."""
    for ssub in [s for s in math.iter(_M + "sSub") if _texto_m(s.find(_M + "e")).strip() in ("lim", "log")]:
        base, sub = ssub.find(_M + "e"), ssub.find(_M + "sub")
        nombre = _texto_m(base).strip()
        padre = ssub.getparent()
        # Argumento: el siguiente elemento (fracción, raíz, potencia, delimitador) o un grupo entre paréntesis.
        arg, sig, nivel = [], ssub.getnext(), 0
        while sig is not None:
            txt = _texto_m(sig) if sig.tag == _M + "r" else ""
            arg.append(sig)
            nivel += sum(txt.count(c) for c in _ABRE) - sum(txt.count(c) for c in _CIERRA)
            if nivel <= 0:
                break
            sig = sig.getnext()
        func = parse_xml(f"<m:func {NS_M}><m:funcPr/><m:fName/><m:e/></m:func>")
        fname, e = func.find(_M + "fName"), func.find(_M + "e")
        if nombre == "lim":
            ll = parse_xml(f"<m:limLow {NS_M}><m:e/><m:lim/></m:limLow>")
            for hijo in list(base):
                ll.find(_M + "e").append(hijo)
            for hijo in list(sub):
                ll.find(_M + "lim").append(hijo)
            fname.append(ll)
        else:
            fname.append(parse_xml(f"<m:sSub {NS_M}><m:e/><m:sub/></m:sSub>"))
            for hijo in list(base):
                fname[0].find(_M + "e").append(hijo)
            for hijo in list(sub):
                fname[0].find(_M + "sub").append(hijo)
        padre.replace(ssub, func)
        for a in arg:
            e.append(a)
    return math


def tabla_con_math(doc, spec: dict, sangria: int = 18):
    """Paso de pauta '@tabla {json}': {"filas": [[celda, ...], ...]} -> tabla de Word con bordes;
    la primera fila y la primera columna van en negrita. Celdas con fórmulas $...$."""
    filas = spec["filas"]
    t = doc.add_table(rows=len(filas), cols=max(len(f) for f in filas))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, fila in enumerate(filas):
        for j, celda in enumerate(fila):
            par = t.cell(i, j).paragraphs[0]
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.paragraph_format.keep_with_next = i < len(filas) - 1  # la tabla no se parte entre páginas
            texto_con_math(par, celda, bold=(i == 0 or j == 0))
    return t


def texto_con_math(par, texto: str, bold: bool = False, size: int | None = None):
    """Escribe texto con fórmulas $...$ como ecuaciones nativas de Word."""
    for i, trozo in enumerate(re.split(r"\$([^$]+)\$", texto)):
        if not trozo:
            continue
        if i % 2 and va_como_texto(trozo):
            r = par.add_run(latex_a_texto(trozo))
            r.font.name, r.bold = "Cambria Math", bold
            r.font.size = Pt(size or TAM_MATH)
        elif i % 2:
            par._p.append(omml(trozo))
        else:
            r = par.add_run(trozo)
            r.bold = bold
            if size:
                r.font.size = Pt(size)
    return par


def pie(doc, meta):
    for s in doc.sections:
        p = s.footer.paragraphs[0]
        p.text = f"{meta.facultad.replace('Facultad de ', 'Facultad ')}, {meta.carrera}, {meta.sede}\n{meta.semestre}"
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def encabezado_inst(doc, meta):
    for linea, b, sz in ((meta.institucion, True, 13), (meta.facultad, False, 9), (meta.carrera, False, 9)):
        p = doc.add_paragraph()
        r = p.add_run(linea)
        r.bold, r.font.size = b, Pt(sz)
        p.paragraph_format.space_after = Pt(0)


def portada(doc, p: EvaluationPayload, v: Version, borrador: bool, es_pauta: bool):
    m = p.meta
    encabezado_inst(doc, m)
    if borrador:
        r = doc.add_paragraph().add_run("BORRADOR — NO DISTRIBUIR")
        r.bold, r.font.size = True, Pt(14)
    q = doc.add_paragraph()
    q.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    q.add_run("Nombre Alumno: ____________________________").bold = True
    doc.add_paragraph().add_run(f"Profesores: {m.profesores}").bold = True
    if m.ayudantes:
        doc.add_paragraph().add_run(f"Ayudante: {m.ayudantes}").bold = True
    secc = ", ".join(v.secciones) if v.secciones else ""
    if len(v.secciones) == 1:  # una versión por sección: la sección identifica la versión
        linea = f"Sección: {secc}"
    else:
        linea = f"Secciones: {secc}" + (f"   (Versión {v.etiqueta})" if len(p.versiones) > 1 else "")
    doc.add_paragraph().add_run(linea).bold = True
    t = doc.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = f"Duración: {m.duracion_min} minutos", f"Puntaje Total: {m.puntaje_total} Pts."
    t.cell(1, 1).text = f"Fecha: {m.fecha}"
    for row in t.rows:
        for cell in row.cells:
            for r in cell.paragraphs[0].runs:
                r.bold = True
    doc.add_paragraph()
    doc.add_paragraph().add_run("Puntaje Obtenido: __________").bold = True
    nota = doc.add_table(rows=1, cols=2)
    nota.alignment = WD_TABLE_ALIGNMENT.CENTER
    nota.cell(0, 0).text = "Nota Obtenida:"
    nota.cell(0, 1)._tc.get_or_add_tcPr().append(parse_xml(
        '<w:tcBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        + "".join(f'<w:{s} w:val="single" w:sz="12"/>' for s in ("top", "left", "bottom", "right")) + "</w:tcBorders>"))
    for _ in range(3):
        doc.add_paragraph()
    for linea in (m.titulo, m.curso.upper()) + (("PAUTA DE CORRECCIÓN",) if es_pauta else ()):
        tp = doc.add_paragraph()
        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = tp.add_run(linea)
        r.bold, r.font.size = True, Pt(28 if linea != "PAUTA DE CORRECCIÓN" else 18)
    for _ in range(2):
        doc.add_paragraph()
    for regla in m.reglas:
        rp = doc.add_paragraph()
        rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rp.add_run(regla).bold = True


_FRAC = re.compile(r"\\frac\{((?:[^{}]|\{[^{}]*\})*)\}\{((?:[^{}]|\{[^{}]*\})*)\}")


def es_alta(latex: str) -> bool:
    """Fórmula que Word achica si va dentro de una línea de texto: límites, sumas, integrales y fracciones
    con letras o fracciones anidadas. Las fracciones numéricas simples (1/2) se quedan en la línea."""
    if re.search(r"\\(lim|sum|int|prod)(?![a-z])", latex) and re.search(r"\\(frac|sqrt)", latex):
        return True
    return any(re.search(r"[A-Za-z\\]", a + b) for a, b in _FRAC.findall(latex))


def par_display(par, latex: str):
    """Ecuación en modo presentación (oMathPara, alineada a la izquierda): fracciones y límites a tamaño completo."""
    mp = parse_xml(f'<m:oMathPara {NS_M}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr></m:oMathPara>')
    mp.append(omml(latex))
    par._p.append(mp)


def bloque_con_math(nuevo_par, texto: str, indent: float = 0, prefijo: str = "", sufijo: str = "",
                    bold: bool = False, prefijo_bold: bool = False) -> list:
    """Como texto_con_math, pero cada fórmula alta va en su propio párrafo en modo presentación.
    nuevo_par() entrega un párrafo nuevo (del documento o de una celda)."""
    trozos = re.split(r"\$([^$]+)\$", texto)
    solo_math = not any(t.strip() for t in trozos[0::2])  # sin texto: toda fórmula va en presentación
    hay_texto = not solo_math or bool(prefijo)
    pars, actual, tras_display = [], None, False

    def par_texto():
        nonlocal actual
        if actual is None:
            actual = nuevo_par()
            actual.paragraph_format.left_indent = Pt(indent)
            pars.append(actual)
        return actual

    if prefijo:
        par_texto().add_run(prefijo).bold = prefijo_bold or bold
    for i, t in enumerate(trozos):
        if not t:
            continue
        # Sin texto propio: toda fórmula en presentación; con prefijo («Respuesta:»), solo si es alta o lleva fracción.
        display = es_alta(t) or (solo_math and (not prefijo or r"\frac" in t))
        if i % 2 and not va_como_texto(t) and display:
            d = nuevo_par()
            d.paragraph_format.left_indent = Pt(indent + (18 if hay_texto else 0))
            par_display(d, t)
            pars.append(d)
            actual, tras_display = None, True
            continue
        if not i % 2 and tras_display:
            t = re.sub(r"^\s*[.,;:]?\s*", "", t)
            if not t:
                continue
        tras_display = False
        texto_con_math(par_texto(), f"${t}$" if i % 2 else t, bold=bold)
    if sufijo:
        par_texto().add_run(sufijo)
    for par in pars:
        par.paragraph_format.space_after = Pt(3)
    return pars


def _par_celda(cell):
    usado = [False]

    def f():
        if not usado[0]:
            usado[0] = True
            return cell.paragraphs[0]
        return cell.add_paragraph()
    return f


_ANCHOS = (Cm(14.4), Cm(2.1))
_GRIS = "BFBFBF"


def tabla_pasos(doc):
    """Tabla de dos columnas para la pauta: paso | puntaje, con líneas horizontales suaves."""
    t = doc.add_table(rows=0, cols=2)
    t.autofit = False
    t._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {NS_W}>' + "".join(f'<w:{b} w:val="single" w:sz="4" w:color="{_GRIS}"/>'
                                           for b in ("top", "bottom", "insideH")) + "</w:tblBorders>"))
    return t


def fila_paso(t, puntos: str = "", sombreado: bool = False):
    row = t.add_row()
    row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {NS_W}/>'))  # un paso nunca se parte entre páginas
    for c, w in zip(row.cells, _ANCHOS):
        c.width = w
        if sombreado:
            c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {NS_W} w:val="clear" w:color="auto" w:fill="EAF1F8"/>'))
    pp = row.cells[1].paragraphs[0]
    pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if puntos:
        pp.add_run(puntos).bold = True
    return row.cells[0]


def nombre_pregunta(q) -> str:
    return q.titulo or f"Pregunta {q.numero}"


def resumen_respuestas(doc, v: Version):
    """Primera página de la pauta: todas las respuestas finales en una tabla, para corregir rápido."""
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    r = doc.add_paragraph().add_run("RESUMEN DE RESPUESTAS")
    r.bold, r.font.size = True, Pt(13)
    filas = [(q, si) for q in v.preguntas for si in q.subitems]
    t = doc.add_table(rows=1 + len(filas), cols=4)
    t.style = "Table Grid"
    for j, h in enumerate(("Pregunta", "Ítem", "Puntaje", "Respuesta final")):
        t.cell(0, j).paragraphs[0].add_run(h).bold = True
    for i, (q, si) in enumerate(filas, 1):
        t.cell(i, 0).text, t.cell(i, 1).text, t.cell(i, 2).text = q.titulo or str(q.numero), f"{si.letra})", f"{si.puntaje} pts"
        bloque_con_math(_par_celda(t.cell(i, 3)), si.respuesta_final, sufijo=" ⚠" if si.requiere_revision else "")
    for row in t.rows:
        for c, w in zip(row.cells, (Cm(2.2), Cm(1.4), Cm(2.0), Cm(10.9))):
            c.width = w


def preguntas(doc, p: EvaluationPayload, v: Version, es_pauta: bool, base: Path = ROOT):
    if es_pauta:
        resumen_respuestas(doc, v)
        return pauta_preguntas(doc, v, base)
    for q in v.preguntas:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        encabezado_inst(doc, p.meta)
        h = doc.add_table(rows=1, cols=2)
        h.cell(0, 0).paragraphs[0].add_run(f"{nombre_pregunta(q)} ({q.puntaje} PUNTOS)").bold = True
        h.cell(0, 1).paragraphs[0].add_run(f"Puntaje Obtenido {nombre_pregunta(q)}: ______").bold = True
        bloque_con_math(doc.add_paragraph, q.enunciado)
        if q.instruccion:
            doc.add_paragraph(q.instruccion)
        if q.por_pagina:
            prueba_paginada(doc, p, q)
            continue
        for si in q.subitems:
            bloque_con_math(doc.add_paragraph, si.enunciado, indent=18, prefijo=f"{si.letra}) ",
                            sufijo=f"   ({si.puntaje} pts)")[0].paragraph_format.space_before = Pt(6)
        for linea in (f"DESARROLLO {nombre_pregunta(q).upper()}", "(USE ANVERSO Y REVERSO DE LA HOJA)"):
            d = doc.add_paragraph()
            d.alignment = WD_ALIGN_PARAGRAPH.CENTER
            d.add_run(linea).bold = True


ALTO_UTIL_CM = 23.5  # alto útil de la página (carta, márgenes de 2,54 cm), menos un pequeño margen de seguridad


def recuadro_respuesta(doc, alto_cm: float):
    """Recuadro con borde y alto fijo para que el estudiante responda debajo del enunciado."""
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tr = t.rows[0]._tr.get_or_add_trPr()
    tr.append(parse_xml(f'<w:trHeight {NS_W} w:val="{int(alto_cm * 567)}" w:hRule="exact"/>'))
    tr.append(parse_xml(f'<w:cantSplit {NS_W}/>'))
    r = t.cell(0, 0).paragraphs[0].add_run("Respuesta:")
    r.italic, r.font.size = True, Pt(9)
    t.cell(0, 0).width = Cm(16.5)
    return t


def prueba_paginada(doc, p: EvaluationPayload, q):
    """Sub-ítems de a q.por_pagina por página, cada uno seguido de su recuadro de respuesta. La primera página
    comparte espacio con el encabezado y el enunciado, por eso sus recuadros son más bajos."""
    grupos = [q.subitems[i:i + q.por_pagina] for i in range(0, len(q.subitems), q.por_pagina)]
    for g, grupo in enumerate(grupos):
        if g:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        # Espacio disponible: página completa menos encabezado+enunciado (1ª) y ~2,6 cm por enunciado de sub-ítem.
        libre = ALTO_UTIL_CM - (6.5 if g == 0 else 0.8) - 2.6 * len(grupo)
        alto = max(4.0, min(10.0, libre / q.por_pagina))
        for si in grupo:
            cab = bloque_con_math(doc.add_paragraph, si.enunciado, prefijo=f"{si.letra}) ", prefijo_bold=True,
                                  sufijo=f"   ({si.puntaje} pts)")
            cab[0].paragraph_format.space_before = Pt(10)
            for par in cab:
                par.paragraph_format.keep_with_next = True
            recuadro_respuesta(doc, alto)


def imagen_paso(celda_par, spec: dict, base: Path):
    """Paso de pauta '@imagen {"ruta": "graficos/x.png", "ancho_cm": 14}': gráfico (PNG) dentro de la fila del paso.
    La ruta es relativa a la carpeta del payload."""
    ruta = (base / spec["ruta"]).resolve()
    if not ruta.is_file():
        sys.exit(f"FAIL: no existe la imagen {ruta}")
    par = celda_par()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.add_run().add_picture(str(ruta), width=Cm(float(spec.get("ancho_cm", 14))))
    if spec.get("pie"):
        bloque_con_math(celda_par, spec["pie"])[0].alignment = WD_ALIGN_PARAGRAPH.CENTER


def pauta_preguntas(doc, v: Version, base: Path = ROOT):
    """Pauta continua (sin páginas casi vacías): cada sub-ítem junto a su solución, pasos en tabla con el
    puntaje alineado a la derecha y la respuesta destacada al final."""
    for q in v.preguntas:
        # Cada pregunta empieza en página nueva, con una franja de título.
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        h = doc.add_paragraph()
        h.paragraph_format.keep_with_next = True
        h.paragraph_format.space_after = Pt(8)
        h._p.get_or_add_pPr().append(parse_xml(f'<w:shd {NS_W} w:val="clear" w:color="auto" w:fill="1F3864"/>'))
        extra = f"; elegir {q.elegir} de {len(q.subitems)}" if q.elegir else ""
        r = h.add_run(f" {nombre_pregunta(q).upper()}  ({q.puntaje} puntos{extra})")
        r.bold, r.font.size = True, Pt(13)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        for par in bloque_con_math(doc.add_paragraph, q.enunciado):
            par.paragraph_format.keep_with_next = True
            for run in par.runs:
                run.italic = True
        for n, si in enumerate(q.subitems):
            cab = bloque_con_math(doc.add_paragraph, si.enunciado, prefijo=f"{si.letra}) ", prefijo_bold=True,
                                  sufijo=f"   ({si.puntaje} pts)")
            cab[0].paragraph_format.space_before = Pt(18 if n else 8)
            if n:  # línea separadora sobre cada sub-ítem
                cab[0]._p.get_or_add_pPr().append(parse_xml(
                    f'<w:pBdr {NS_W}><w:top w:val="single" w:sz="8" w:space="8" w:color="1F3864"/></w:pBdr>'))
            for par in cab:
                par.paragraph_format.keep_with_next = True
            t = None
            for k, paso in enumerate(si.desarrollo):
                pts = f"{si.puntajes_parciales[k]} P" if k < len(si.puntajes_parciales) else ""
                if paso.startswith("@imagen "):
                    t = t or tabla_pasos(doc)
                    imagen_paso(_par_celda(fila_paso(t, pts)), json.loads(paso[len("@imagen "):]), base)
                    continue
                if paso.startswith("@tabla "):
                    spec = json.loads(paso[len("@tabla "):])
                    if spec.get("titulo"):
                        t = t or tabla_pasos(doc)
                        bloque_con_math(_par_celda(fila_paso(t, pts)), spec["titulo"])
                        pts = ""
                    tabla_con_math(doc, spec)
                    if pts:
                        pp = doc.add_paragraph()
                        pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                        pp.add_run(pts).bold = True
                    t = None
                    continue
                t = t or tabla_pasos(doc)
                bloque_con_math(_par_celda(fila_paso(t, pts)), paso)
            t = t or tabla_pasos(doc)
            bloque_con_math(_par_celda(fila_paso(t, f"{si.puntaje} pts", sombreado=True)), si.respuesta_final,
                            prefijo="Respuesta: ", prefijo_bold=True)
            # El sub-ítem no se parte entre páginas: todas las filas, salvo la última, quedan con la siguiente.
            for row in t.rows[:-1]:
                for c in row.cells:
                    for par in c.paragraphs:
                        par.paragraph_format.keep_with_next = True
            if si.requiere_revision:
                rv = doc.add_paragraph().add_run(f"⚠ REQUIERE REVISIÓN DOCENTE: {si.nota_revision}")
                rv.bold = True


def construir(p: EvaluationPayload, v: Version, es_pauta: bool, borrador: bool, destino: Path, base: Path = ROOT):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Arial", Pt(11)
    portada(doc, p, v, borrador, es_pauta)
    preguntas(doc, p, v, es_pauta, base)
    pie(doc, p.meta)
    doc.save(destino)


def texto_docx(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return re.sub(r"\s+", "", re.sub(r"<[^>]+>", "", xml))


def omml_stats(path: Path) -> dict:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return {"oMath": xml.count("<m:oMath"), "frac": xml.count("<m:f>"), "rad": xml.count("<m:rad>")}


def ecuaciones_fragiles(path: Path) -> list[str]:
    """Ecuaciones que LibreOffice/visores no-Word muestran como '¿': delimitadores ]..[ invertidos o
    corchetes sueltos, y ecuaciones que son solo un operador."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    malas = []
    for m in re.finditer(r"<m:oMath\b.*?</m:oMath>", xml, re.S):
        eq = m.group(0)
        txt = "".join(re.findall(r"<m:t[^>]*>([^<]*)</m:t>", eq))
        if re.search(r'm:(?:begChr|endChr) m:val="[\[\]]"', eq) or re.search(r"[\[\]]", txt) \
                or txt.strip() in {"+", "−", "-", "∪", "∈", "∉", "⇒", "⟺"}:
            malas.append(txt)
        # lim/log con subíndice suelto (sin <m:func>): otros visores lo muestran como '¿'.
        # Superíndice que es solo un signo (límite lateral mal escrito): otros visores muestran '¿'.
        elif any(_t.strip() in {"+", "−", "-"} for _t in
                 ("".join(re.findall(r"<m:t[^>]*>([^<]*)</m:t>", s)) for s in re.findall(r"<m:sup>(.*?)</m:sup>", eq))):
            malas.append(txt)
        elif re.search(r"(?<!<m:fName>)<m:sSub><m:e><m:r>(?:<m:rPr>(?:(?!</m:rPr>).)*</m:rPr>)?<m:t>(?:lim|log)</m:t></m:r></m:e>", eq):
            malas.append(txt)
    return malas


def exportar(path: str, borrador: bool) -> dict:
    p = cargar(path)
    if not borrador:
        ok, motivo = aprobacion_vigente(path)
        if not ok:
            sys.exit(f"BLOCK: run {p.id}: {motivo} (o usar --borrador para revisión).")
    out = Path(os.environ.get("EASYTEST_SALIDAS") or ROOT / "salidas") / p.id  # EASYTEST_SALIDAS: aislada para pruebas
    out.mkdir(parents=True, exist_ok=True)
    res = {"run": p.id, "borrador": borrador, "archivos": []}
    for v in p.versiones:
        prueba, pauta = out / f"Prueba_{v.etiqueta}.docx", out / f"Pauta_{v.etiqueta}.docx"
        base = Path(path).resolve().parent
        construir(p, v, False, borrador, prueba, base)
        construir(p, v, True, borrador, pauta, base)
        # Guardrail: ninguna respuesta final ni paso de desarrollo puede aparecer en la Prueba.
        txt = texto_docx(prueba)
        fugas = []
        for q in v.preguntas:
            for si in q.subitems:
                for frag in [si.respuesta_final] + si.desarrollo:
                    plano = re.sub(r"\s+", "", re.sub(r"\$[^$]*\$", "", frag))
                    if len(plano) >= 12 and plano in txt:
                        fugas.append(f"P{q.numero}{si.letra}): {frag[:60]}")
        if fugas:
            prueba.unlink()
            sys.exit(f"FAIL: fuga de pauta en Prueba_{v.etiqueta}; archivo eliminado: {fugas}")
        for doc_ in (prueba, pauta):
            if fragiles := ecuaciones_fragiles(doc_):
                sys.exit(f"FAIL: {doc_.name} tiene ecuaciones que otros visores muestran como '¿': {fragiles[:5]}")
        res["archivos"] += [{"archivo": str(prueba), **omml_stats(prueba)},
                            {"archivo": str(pauta), **omml_stats(pauta)}]
    return res


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    print(json.dumps(exportar(sys.argv[1], "--borrador" in sys.argv), ensure_ascii=False, indent=2))
