# -*- coding: utf-8 -*-
"""verificar.py - validación de un PDF/DOCX generado: restos de maquetación, términos vedados y render a PNG.

Uso:
    python -I -B agentic_docs/verificar.py REPORTE.pdf [--docx REPORTE.docx] [--png-dir DIR] [--paginas 1,2,5]
                                           [--dpi 70] [--vedados "IA,Claude,TODO"]

Sale con código 1 si encuentra restos (??, {#, [@, :::, #pagebreak, <!--) o términos vedados.
Render: pypdfium2 si está instalado; si no, pdftoppm (Poppler) del PATH.
Para revisión visual: abrir los PNG (hoja de contacto a baja resolución y ampliar las dudosas).
"""
import argparse
import re
import shutil
import subprocess
import sys
from pathlib import Path

RESTOS = re.compile(r"\?\?|\{#|\[@|:::|#pagebreak|<!--|@@EQ|\\text\{|\$\$")


def texto_pdf(ruta):
    from pypdf import PdfReader
    return [(p.extract_text() or "") for p in PdfReader(str(ruta)).pages]


def texto_docx(ruta):
    from docx import Document
    d = Document(str(ruta))
    t = [p.text for p in d.paragraphs]
    for tb in d.tables:
        for f in tb.rows:
            t.extend(c.text for c in f.cells)
    return ["\n".join(t)]


def render(pdf, destino, paginas, dpi):
    destino.mkdir(parents=True, exist_ok=True)
    try:
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(pdf))
        for n in (paginas or range(1, len(doc) + 1)):
            doc[n - 1].render(scale=dpi / 72).to_pil().save(destino / ("p%03d.png" % n))
        return len(doc)
    except ImportError:
        exe = shutil.which("pdftoppm")
        if not exe:
            raise SystemExit("Instala pypdfium2 (pip install pypdfium2) o Poppler (pdftoppm) para renderizar.")
        for n in (paginas or [1]):
            subprocess.run([exe, "-png", "-r", str(dpi), "-f", str(n), "-l", str(n), str(pdf), str(destino / ("p%03d" % n))], check=True)
        return len(paginas or [1])


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf")
    ap.add_argument("--docx")
    ap.add_argument("--png-dir")
    ap.add_argument("--paginas", help="lista separada por comas (por defecto todas con pypdfium2)")
    ap.add_argument("--dpi", type=int, default=70)
    ap.add_argument("--vedados", default="", help="términos prohibidos separados por comas")
    a = ap.parse_args()
    pdf = Path(a.pdf)
    pags = texto_pdf(pdf)
    print("PDF: %d páginas" % len(pags))
    fuentes = [("PDF p.%d" % (i + 1), t) for i, t in enumerate(pags)]
    if a.docx:
        fuentes += [("DOCX", t) for t in texto_docx(a.docx)]
    pat = [RESTOS]
    if a.vedados.strip():
        pat.append(re.compile("|".join(re.escape(x.strip()) for x in a.vedados.split(",") if x.strip()), re.I))
    malos = 0
    for nombre, t in fuentes:
        for p in pat:
            for m in p.finditer(t):
                malos += 1
                print("HALLAZGO %s: %r" % (nombre, t[max(0, m.start() - 25):m.end() + 25].replace("\n", " ")))
    if a.png_dir:
        sel = [int(x) for x in a.paginas.split(",")] if a.paginas else None
        n = render(pdf, Path(a.png_dir), sel, a.dpi)
        print("PNG en %s (%d páginas del PDF)" % (a.png_dir, n))
    print("Resultado:", "LIMPIO" if not malos else "%d hallazgos" % malos)
    sys.exit(1 if malos else 0)


if __name__ == "__main__":
    main()
