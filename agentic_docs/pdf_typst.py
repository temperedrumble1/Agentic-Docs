# -*- coding: utf-8 -*-
"""pdf_typst.py - REPORTE_PN.md -> PDF con pandoc + pandoc-crossref + Typst (envoltura ilm institucional).

Uso (Python embebido del proyecto, -I -B):
    python -I -B herramienta/tools/pdf_typst.py [--proyecto proyecto_2] [--salida RUTA.pdf] [--conservar]

Cadena: preproceso del .md (portada, tablas anchas, planos, alineacion de columnas) -> pandoc (-t typst) con
pandoc-crossref (numeracion de figuras, tablas y ecuaciones) y plano.lua -> cuerpo .typ -> envoltura ilm (portada,
indice, titulos 1 / 1.1 / 1.1.1, tablas de tres lineas, leyendas de tabla arriba y de figura abajo, pie con pagina)
-> typst compile. Herramientas locales en herramienta/ext/ (pandoc_dl, typst_dl, crossref_dl, ilm_dl).

Convenciones del .md: portada = lineas previas al primer "## "; secciones "## " (nivel 1 del documento); encabezados
con {-} van sin numerar (anexos); figuras ![..](ruta){#fig:id}; tablas con "Table: texto {#tbl:id}" tras la tabla;
ecuaciones "$$..$$ {#eq:id}"; hojas de plano entre <!--PLANO--> y <!--/PLANO--> (pagina Tabloid apaisada o vertical
segun el PNG); figuras con .horizontal ocupan una pagina Carta apaisada; tablas de >= 11 columnas, tambien.
"""
import argparse
import re
import subprocess
import sys
from pathlib import Path

sys.dont_write_bytecode = True
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path[:0] = [str(Path(__file__).resolve().parent)]
from rutas import PANDOC, TYPST, CROSSREF, PAQUETES, LUA, FUENTES   # noqa: E402
REPO = Path(__file__).resolve().parents[1]   # carpeta reporte/

NUM = re.compile(r"^[-+−]?[\d\s.,]*\d(e[-+]?\d+)?\s*(%|psi|psig|ft|gpm)?$", re.I)


def q(s):
    """Cadena Typst literal."""
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"') + '"'


def partir_portada(md):
    lineas = md.splitlines()
    ini = next(i for i, s in enumerate(lineas) if s.startswith("## "))
    portada = [s.strip() for s in lineas[:ini] if s.strip()]
    return portada, "\n".join(lineas[ini:])


def alinear_columnas(bloque):
    """Alinea a la derecha las columnas numericas de una tabla de pipes (modifica la fila separadora)."""
    filas = [[c.strip() for c in s.strip().strip("|").split("|")] for s in bloque]
    cuerpo = filas[2:]
    if not cuerpo:
        return bloque
    sep = []
    for j in range(len(filas[0])):
        vals = [f[j] for f in cuerpo if j < len(f) and f[j] != ""]
        num = bool(vals) and all(NUM.match(v.replace("**", "")) for v in vals)
        sep.append("---:" if num else "---")
    bloque = list(bloque)
    bloque[1] = "|" + "|".join(sep) + "|"
    return bloque


def tam_png(ruta):
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    with Image.open(ruta) as im:
        return im.size


SUP = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺", "0123456789-+")
MATES = re.compile(r"(?<![\\$])\$\$(?:\\.|[^$])*?\$\$|(?<![\\$])\$(?!\$)(?:\\.|[^$\n])+?\$(?!\$)", re.S)


def fuera_de_mates(txt, transformar):
    """Aplica cortes de texto sin modificar ninguna expresión $...$ o $$...$$."""
    partes, inicio = [], 0
    for m in MATES.finditer(txt):
        partes.extend((transformar(txt[inicio:m.start()]), m.group(0)))
        inicio = m.end()
    partes.append(transformar(txt[inicio:]))
    return "".join(partes)


def sup_en_mates(txt):
    """Compatibilidad Unicode: potencias en Math, nunca dentro de texto TeX.

    La fuente nueva usa TeX estructurado. Se conserva esta normalización limitada
    para fuentes anteriores, tanto en línea como en bloques, sin cambiar delimitadores.
    """
    def mates(m):
        s = m.group(0)
        partes, inicio = [], 0
        # Los argumentos de texto pueden contener llaves anidadas y escapadas.
        for t in re.finditer(r"\\(?:text|textrm|textsf|texttt|textnormal|mathrm|operatorname)\s*\{", s):
            if t.start() < inicio:
                continue
            partes.append(potencias(s[inicio:t.start()]))
            nivel, fin = 1, t.end()
            while fin < len(s) and nivel:
                if s[fin] == "\\":
                    fin += 2
                    continue
                if s[fin] == "{":
                    nivel += 1
                elif s[fin] == "}":
                    nivel -= 1
                fin += 1
            partes.append(s[t.start():fin])
            inicio = fin
        partes.append(potencias(s[inicio:]))
        return "".join(partes)

    def potencias(s):
        return re.sub("[⁰¹²³⁴-⁹⁻⁺]+", lambda p: "^{%s}" % p.group(0).translate(SUP), s)

    return MATES.sub(mates, txt)


def preprocesar(cuerpo, base):
    cuerpo = sup_en_mates(cuerpo)
    lineas = cuerpo.splitlines()
    sal = []
    i = 0
    en_plano = False
    while i < len(lineas):
        s = lineas[i]
        t = s.strip()
        if t == "<!--PLANO-->":
            en_plano = True
            i += 1
            continue
        if t == "<!--/PLANO-->":
            en_plano = False
            i += 1
            continue
        m = re.match(r"^!\[(.*?)\]\((.*?)\)\s*\{(.*)\}\s*$", t)
        if m:
            alt, ruta, attrs = m.groups()
            if en_plano:
                p = (base / ruta)
                if p.suffix.lower() == ".svg":
                    p = p.with_suffix(".png")
                w, h = tam_png(p)
                land = w >= h
                # hoja a su tamano real (PNG a 400 dpi): la pagina mide la hoja + margen, escala 1:1
                pwi, phi = w / 400.0 + 0.8, h / 400.0 + 1.05 + 0.6     # + pie de figura
                sal += ['::: {.plano land="%d" pw="%.2f" ph="%.2f"}' % (land, pwi, phi), "",
                        "![%s](%s){%s width=%.2fin}" % (alt, ruta, attrs, w / 400.0), "", ":::", ""]
            elif ".horizontal" in attrs:
                sal += ["::: apaisada", "", "![%s](%s){%s height=5.8in}" % (alt, ruta, attrs.replace(".horizontal", "")), "", ":::", ""]
            else:
                sal.append("![%s](%s){%s width=75%%}" % (alt, ruta, attrs) if "width=" not in attrs else s)
            i += 1
            continue
        if t.startswith("|"):
            blq = []
            while i < len(lineas) and lineas[i].strip().startswith("|"):
                blq.append(lineas[i])
                i += 1
            ncol = len(blq[0].strip().strip("|").split("|"))
            blq = [fuera_de_mates(l, lambda texto: texto.replace("_", "_\u200b"))
                   for l in alinear_columnas(blq)]
            cap = []
            j = i
            while j < len(lineas) and not lineas[j].strip():
                j += 1
            if j < len(lineas) and lineas[j].startswith("Table:"):
                cap = ["", lineas[j]]
                i = j + 1
            nfil = len(blq) - 2
            # altura estimada en lineas: cada celda ocupa ceil(caracteres / ancho de su columna) lineas; una tabla solo es no
            # partible si cabe holgadamente en una pagina (de lo contrario Typst la desborda y superpone las filas)
            cap_col = max(8, 100 // ncol)
            lineas_est = sum(max(max(1, -(-len(c.strip()) // cap_col)) for c in f.strip().strip("|").split("|")) for f in blq[:1] + blq[2:])
            if any("{#tbl:veredictos}" in c for c in cap):
                sal += ["::: nobreak", ""] + blq + cap + ["", ":::", ""]
            elif ncol >= 11:
                sal += ["::: apaisada", ""] + blq + cap + ["", ":::", ""]
            elif nfil <= 22 and lineas_est <= 30:
                # tabla corta: tabla y leyenda en un bloque no partible
                sal += ["::: nobreak", ""] + blq + cap + ["", ":::", ""]
            else:
                # tabla larga: si quedan menos de 4.5 cm, pasa a la pagina siguiente (cabecera + 3 filas minimo)
                sal += ["```{=typst}", "#necesito(4.5cm)", "```", ""] + blq + cap + [""]
            continue
        sal.append(s)
        i += 1
    return "\n".join(sal)


def envoltura(portada, fuente, inc, prof=3):
    titulo = portada[0].lstrip("# ").strip()
    img = next((x for x in portada[1:] if re.match(r"^!\[.*?\]\(.*?\)\s*$", x)), None)
    portada = [x for x in portada if x is not img]
    resto = portada[1:]
    items = [s[2:].strip() for s in resto if s.startswith("- ")]
    parrafos = [s for s in resto if not s.startswith("- ")]
    univ = parrafos[0] if parrafos else ""
    facultad = parrafos[1] if len(parrafos) > 1 else ""
    # parrafos siguientes: asignatura, proyecto, equipo (antes de los integrantes) y docente, fecha (despues)
    idx_lista = next((k for k, s in enumerate(resto) if s.startswith("- ")), len(resto))
    antes = [s for s in resto[:idx_lista] if not s.startswith("- ")][2:]
    despues = [s for s in resto[idx_lista:] if not s.startswith("- ")]
    cover = []
    cover.append("#align(center)[#text(size: 15pt, weight: \"bold\")[#%s]\\ #v(4pt) #text(size: 13pt)[#%s]]" % (q(univ), q(facultad)))
    cover.append("#v(1fr)")
    cover.append("#align(center)[#text(size: 19pt, weight: \"bold\")[#%s]]" % q(titulo))
    cover.append("#v(18pt)")
    cover.append("#align(center)[" + " \\ ".join("#text(size: 13pt)[#%s]" % q(s) for s in antes) + "]")
    if img:
        cover.append("#v(14pt)")
        cover.append("#align(center)[#image(%s, height: 8.2cm)]" % q(re.match(r"^!\[.*?\]\((.*?)\)", img).group(1)))
    cover.append("#v(1fr)")
    cover.append("#align(center)[" + " \\ ".join("#text(size: 12pt)[#%s]" % q(s) for s in items) + "]")
    cover.append("#v(20pt)")
    cover.append("#align(center)[" + " \\ ".join("#text(size: 12pt)[#%s]" % q(s) for s in despues) + "]")
    cover.append("#v(0.6fr)")
    plantilla = """#import "@preview/ilm:3.0.0": ilm, list-of-figures, list-of-tables
#show: ilm.with(title: [#%(titulo)s], authors: (%(autor)s), paper-size: "us-letter", date: none, footer: "page-number-center", external-link-circle: false, chapter-pagebreak: false)
#set text(font: %(fuente)s, size: 11pt, lang: "es", region: "MX", fill: black)
#set page(paper: "us-letter", margin: 2.54cm, footer-descent: 1cm, numbering: "1")
#set par(justify: false, leading: 0.62em, spacing: 0.95em, first-line-indent: 0pt)
#show heading: set text(font: %(fuente)s, weight: "bold", fill: black)
#show heading.where(level: 1): set text(size: 15pt)
#show heading.where(level: 2): set text(size: 12.5pt)
#show heading.where(level: 3): set text(size: 11.5pt)
#show heading: set block(above: 1.4em, below: 0.9em)
#show heading: set block(sticky: true)
#show math.equation: set text(font: "STIX Two Math")
#show math.equation.where(block: true): set block(breakable: false)
#set math.equation(numbering: none)
#set figure(numbering: none, supplement: none)
#show figure.caption: it => align(center, text(size: 10pt, it.body))
#show figure: set block(breakable: false, spacing: 1.4em)
#show figure.where(kind: table): set block(breakable: true)
#show figure.where(kind: table): set figure.caption(position: top)
#show figure.caption: set block(above: 0.5em, below: 0.7em, sticky: true)
#set table(stroke: (x, y) => (top: if y == 0 { 0.9pt + black } else if y == 1 { 0.5pt + black } else { 0pt }), inset: (x: 3.5pt, y: 3pt))
#show table.cell.where(y: 0): it => table.cell(inset: (x: 3.5pt, y: 8pt), strong(it.body))
#show table: it => {
  set text(size: if it.columns.len() > 11 { 7pt } else if it.columns.len() > 7 { 8pt } else { 9.5pt })
  block(stroke: (bottom: 0.9pt + black), it)
}
#show table: set par(justify: false)
#show link: set text(fill: black)
// Entradas del indice propias: el rotulo por defecto de Typst (it.inner) antepone un word joiner U+2060 al numero
// de pagina; en la fuente en negrita ese joiner queda en el ToUnicode del glifo y el texto extraido lo arrastra.
#show outline.entry: it => {
  let es-cap = it.element.func() == heading and it.level == 1
  let pre = it.prefix()
  let cola = if es-cap { h(1fr) } else { [ ] + box(width: 1fr, it.fill) + [ ] }
  let cuerpo = if it.element.func() == heading { (if pre == none { [] } else { [#pre#h(0.75em)] }) + it.body() + cola + box(width: 1.9em, align(right, it.page())) } else { it.body() + cola + box(width: 1.9em, align(right, it.page())) }
  let e = link(it.element.location(), it.indented(if it.element.func() == heading { none } else { pre }, cuerpo))
  if es-cap { block(above: 1.7em, strong(e)) } else { e }
}
#show outline: set heading(outlined: false)
#show outline: set par(leading: 0.20em, spacing: 0.25em)
#show outline: set text(size: 9.5pt)

#page(footer: none, margin: (top: 2.2cm, bottom: 2.2cm, x: 2.54cm))[
%(cover)s
]

#outline(title: [Índice], target: heading.where(outlined: true), depth: %(prof)d, indent: 1.2em)
%(listas)s
#pagebreak()
#set page(numbering: "1")
#include "%(inc)s"
"""
    equipo = next((s for s in antes if s.lower().startswith("equipo")), "Equipo")
    autores = q(equipo) + ", "      # metadatos del PDF: el equipo, no los integrantes
    NL = chr(10)
    return plantilla % dict(titulo=q(titulo), autor=autores or '"Equipo", ', fuente=q(fuente), cover=NL.join(cover),
                            prof=prof, listas="#list-of-tables(title: [Índice de tablas])" + NL + "#list-of-figures(title: [Índice de figuras])", inc=inc)


NECESITO = """// Sin contexto de posicion: un pagebreak condicionado por here().position() impedia que el maquetado convergiera
// (pies de pagina e indice desfasados). El rotulo de tabla queda pegado a la tabla con sticky.
#let necesito(h) = []
"""


def compilar(args):
    rep = Path(args.reporte).resolve()
    md = Path(args.md).resolve().read_text(encoding="utf-8-sig")
    base = Path(args.md).resolve().parent
    portada, cuerpo = partir_portada(md)
    pre = base / "_pdf_cuerpo.md"
    pre.write_text(preprocesar(cuerpo, base), encoding="utf-8")
    typ_cuerpo = base / "_pdf_cuerpo.typ"
    typ_main = base / "_pdf_reporte.typ"
    cmd = [str(PANDOC), str(pre), "-f", "markdown+smart", "-t", "typst", "--shift-heading-level-by=-1",
           "--filter", str(CROSSREF), "--lua-filter", str(LUA), "--syntax-highlighting=none",
           "-M", "lang=es-MX", "-M", "figureTitle=Figura", "-M", "tableTitle=Tabla", "-M", "figPrefix=figura",
           "-M", "tblPrefix=tabla", "-M", "eqnPrefix=ecuación", "-M", "titleDelim=. ",
           "-M", "listings=false", "--resource-path", str(base), "-o", str(typ_cuerpo)]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", cwd=str(base))
    if r.returncode:
        raise SystemExit("pandoc fallo:\n" + r.stderr)
    if r.stderr.strip():
        print("pandoc:", r.stderr.strip()[:800])
    t = typ_cuerpo.read_text(encoding="utf-8")
    pat = re.compile("​" + r"\$ ([^$]*?) ?#h\(2em\)\\\((\d+)\\\) \$<(eq:[^>]+)>", re.S)

    def _eq(m):
        return ("#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ %s $ <%s>], [\\(%s\\)])"
                % (m.group(1), m.group(3), m.group(2)))
    t = pat.sub(_eq, t)
    t = NECESITO + t
    typ_cuerpo.write_text(t, encoding="utf-8")
    prof = 2 if re.search(r"(?m)^####\s", cuerpo) else 3
    typ_main.write_text(envoltura(portada, args.fuente, typ_cuerpo.name, prof), encoding="utf-8")
    salida = Path(args.salida)
    c = [str(TYPST), "compile", "--root", str(base), "--package-path", str(PAQUETES),
         "--font-path", str(FUENTES), str(typ_main), str(salida)]
    r = subprocess.run(c, capture_output=True, text=True, encoding="utf-8")
    print(r.stderr.strip()[:3000])
    if r.returncode:
        raise SystemExit("typst fallo")
    if not args.conservar:
        for p in (pre, typ_cuerpo, typ_main):
            p.unlink(missing_ok=True)
    print("PDF:", salida, "%.1f MB" % (salida.stat().st_size / 1e6))


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--md", required=True)
    ap.add_argument("--reporte", default=".")
    ap.add_argument("--salida", required=True)
    ap.add_argument("--fuente", default="Times New Roman")
    ap.add_argument("--conservar", action="store_true", help="no borrar los .md/.typ intermedios")
    compilar(ap.parse_args())
