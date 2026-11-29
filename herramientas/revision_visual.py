"""Revisión visual de los .docx tal como los dibuja Microsoft Word (EasyTest).

Uso: .venv\\Scripts\\python.exe herramientas\\revision_visual.py <carpeta_o_docx> [dpi=80]

Convierte cada .docx a PDF con el Word instalado (automatización COM, sin abrir ventanas)
y luego cada página a PNG con pymupdf, en <carpeta>\\_revision\\. Claude lee esos PNG con Read
y revisa: símbolos extraños («¿», cuadros vacíos), fracciones/raíces mal dibujadas, tablas
cortadas, preguntas que no caben en su página y portada completa.
No modifica los .docx. Sale con FAIL si Word no está disponible o una conversión falla.
"""
from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pymupdf

PS = r"""
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  foreach ($par in $args) {
    $src, $dst = $par -split '\|', 2
    $d = $w.Documents.Open($src, $false, $true)
    $d.SaveAs([ref]$dst, [ref]17)
    $d.Close([ref]0)
  }
} finally { $w.Quit() }
"""


def a_pdf(docxs: list[Path], salida: Path) -> list[Path]:
    pares = [f"{d.resolve()}|{(salida / (d.stem + '.pdf')).resolve()}" for d in docxs]
    script = salida / "_a_pdf.ps1"
    script.write_text(PS, encoding="utf-8-sig")
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                        "-File", str(script), *pares], capture_output=True, text=True)
    script.unlink(missing_ok=True)
    pdfs = [salida / (d.stem + ".pdf") for d in docxs]
    if r.returncode != 0 or not all(p.exists() for p in pdfs):
        sys.exit(f"FAIL: Word no pudo convertir a PDF: {(r.stderr or r.stdout).strip()[:300]}")
    return pdfs


def revisar(objetivo: str, dpi: int = 80) -> dict:
    o = Path(objetivo)
    docxs = sorted(o.glob("*.docx")) if o.is_dir() else [o]
    docxs = [d for d in docxs if not d.name.startswith("~$")]
    if not docxs:
        sys.exit(f"FAIL: no hay .docx en {o}")
    salida = (o if o.is_dir() else o.parent) / "_revision"
    salida.mkdir(exist_ok=True)
    res = []
    for pdf in a_pdf(docxs, salida):
        doc = pymupdf.open(pdf)
        pngs = []
        for i, pag in enumerate(doc, 1):
            png = salida / f"{pdf.stem}_p{i}.png"
            pag.get_pixmap(dpi=dpi).save(png)
            pngs.append(str(png))
        res.append({"archivo": pdf.stem + ".docx", "paginas": len(doc), "imagenes": pngs})
    return {"carpeta": str(salida), "documentos": res,
            "revisar": "símbolos «¿» o cuadros vacíos, fracciones/raíces, tablas cortadas, "
                       "preguntas partidas entre páginas, portada completa, marca BORRADOR"}


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    print(json.dumps(revisar(sys.argv[1], int(sys.argv[2]) if len(sys.argv) > 2 else 80),
                     ensure_ascii=False, indent=2))
