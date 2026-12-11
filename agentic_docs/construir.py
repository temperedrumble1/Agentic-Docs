# -*- coding: utf-8 -*-
"""construir.py - Markdown (estilo pandoc) -> DOCX y PDF con el estilo academico de Agentic-Docs.

Uso:
    python -I -B agentic_docs/construir.py REPORTE.md [--solo-docx | --solo-pdf] [--encabezado "texto"]
                                            [--autor "Equipo"] [--simbolos] [--conservar] [--salida-dir DIR]

Salidas: junto al .md (o en --salida-dir), con su mismo nombre (REPORTE.docx, REPORTE.pdf).
DOCX: python-docx (Times New Roman 12, titulos numerados, tablas de tres lineas, leyendas con campos SEQ,
      ecuaciones OMML numeradas, portada sobria, indice de contenido/tablas/figuras, encabezado y pie con pagina).
PDF:  pandoc + pandoc-crossref + Typst (plantilla ilm).  Binarios en Agentic-Docs\\bin.

Convenciones del .md: portada = lineas previas al primer "## " (titulo "# ...", universidad, facultad,
lineas centradas (asignatura, proyecto, "Equipo ..."), lista "- integrante", cierre: docente/fecha);
secciones "## ", "### ", "####"; "{-}" al final del encabezado = sin numerar (anexos);
figuras ![pie](figuras/x.png){#fig:id} (.horizontal = pagina apaisada); tablas de pipes con "Table: pie {#tbl:id}" despues;
ecuaciones "$$...$$ {#eq:id}" en una sola linea; referencias [@fig:id] [@tbl:id] [@eq:id].
"""
import argparse
import subprocess
import sys
from pathlib import Path

sys.dont_write_bytecode = True
AQUI = Path(__file__).resolve().parent
sys.path[:0] = [str(AQUI)]


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("md", help="archivo Markdown de entrada")
    ap.add_argument("--encabezado", default="Informe técnico", help="texto del encabezado de página del .docx")
    ap.add_argument("--autor", default="Equipo", help="metadato 'autor' del .docx")
    ap.add_argument("--salida-dir", help="carpeta de salida (por defecto, la del .md)")
    ap.add_argument("--solo-docx", action="store_true")
    ap.add_argument("--solo-pdf", action="store_true")
    ap.add_argument("--simbolos", action="store_true",
                    help="delimita como matemática los símbolos con subíndice sueltos (Q_1 -> $Q_{1}$)")
    ap.add_argument("--conservar", action="store_true", help="conservar intermedios .md/.typ del PDF")
    a = ap.parse_args(argv)
    md = Path(a.md).resolve()
    if not md.is_file():
        raise SystemExit("No existe %s" % md)
    texto = md.read_text(encoding="utf-8-sig")
    titulo = next((s.lstrip("# ").strip() for s in texto.splitlines() if s.strip()), md.stem)
    base = md.parent
    out = Path(a.salida_dir).resolve() if a.salida_dir else base
    out.mkdir(parents=True, exist_ok=True)
    fuente_md = md
    if a.simbolos:
        from mates import delimitar_simbolos
        fuente_md = base / ("_simb_" + md.name)
        fuente_md.write_text(delimitar_simbolos(texto), encoding="utf-8")
        texto = fuente_md.read_text(encoding="utf-8")
    try:
        if not a.solo_pdf:
            import reporte_docx_estilo
            dx = reporte_docx_estilo.generar(texto, base, out / (md.stem + ".docx"), a.encabezado, titulo, a.autor, titulo)
            print("docx: %s | tablas %d | figuras %d | ecuaciones %d | secciones %d" % ((dx[0],) + dx[1:]))
        if not a.solo_docx:
            cmd = [sys.executable, "-I", "-B", str(AQUI / "pdf_typst.py"), "--md", str(fuente_md), "--reporte", str(base),
                   "--salida", str(out / (md.stem + ".pdf"))]
            if a.conservar:
                cmd.append("--conservar")
            r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
            print((r.stdout or "").strip(), (r.stderr or "").strip()[-1500:])
            if r.returncode:
                raise SystemExit("falló el PDF")
    finally:
        if a.simbolos and not a.conservar:
            fuente_md.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
