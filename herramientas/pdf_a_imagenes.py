"""Convierte cada página de un PDF en PNG para que Claude Code la lea como imagen.

Uso: .venv\\Scripts\\python.exe herramientas\\pdf_a_imagenes.py <archivo.pdf> <carpeta_salida> [dpi=110]
Imprime la lista de PNG generados.
"""
import sys
from pathlib import Path

import pymupdf

if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    pdf, out = Path(sys.argv[1]), Path(sys.argv[2])
    dpi = int(sys.argv[3]) if len(sys.argv) > 3 else 110
    out.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(pdf)
    for i, page in enumerate(doc, start=1):
        f = out / f"{pdf.stem}_p{i}.png"
        page.get_pixmap(dpi=dpi).save(f)
        print(f)
