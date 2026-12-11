# -*- coding: utf-8 -*-
"""reporte_docx_estilo.py - REPORTE_PN.md (convenciones de pdf_typst.py) -> .docx con el estilo academico de estilo_docx.py.

Parte generica (sin figuras propias de ningun proyecto):
Times New Roman 12, titulos negros con numeracion multinivel real (anexos sin numerar), tablas de tres lineas con cabecera
repetida, leyendas negras sin negrita (tabla arriba, figura abajo), ecuaciones OMML numeradas, portada sobria y pie con numero.
Reutiliza reporte_docx.md_a_docx (hojas de plano Tabloid, secciones apaisadas).

Uso desde codigo:  generar(md_texto, base_dir, salida, encabezado, titulo, autor, asunto)
"""
import re
import sys
from pathlib import Path

sys.dont_write_bytecode = True
sys.path[:0] = [str(Path(__file__).resolve().parent)]

import reporte_docx as rd   # noqa: E402  (md_a_docx con secciones Tabloid)
from docx import Document   # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

CFG = {"encabezado": "Informe técnico", "asunto": ""}

import estilo_docx as est   # noqa: E402

from rutas import PANDOC   # noqa: E402
PORTADA = {}
INDICE_CACHE = [""]
LISTAS_CACHE = {"Tabla": [], "Figura": []}
SIN_NUM = "\u2063"          # marca invisible: encabezado sin numerar (anexos)


def partir_portada(md):
    lineas = md.splitlines()
    ini = next(i for i, s in enumerate(lineas) if s.startswith("## "))
    return [s.strip() for s in lineas[:ini] if s.strip()], "\n".join(lineas[ini:])


def _preparar(doc, meta):
    est.configurar(doc, CFG["encabezado"])
    est.fuente(doc.styles["List Bullet"], 12)
    doc.styles["List Bullet"].paragraph_format.space_after = est.Pt(2)
    p = PORTADA
    est.cubierta(doc, p["univ"], p["facultad"], p["titulo"], p["centrados"], p["integrantes"], p["cierre"], p.get("imagen"))
    est.indice(doc, INDICE_CACHE[0], "Índice", LISTAS_CACHE)
    # el salto antes del primer Titulo 1 es propiedad del titulo (generar()), no un parrafo suelto
    doc.core_properties.subject = CFG["asunto"]


_math_p1 = rd._math_runs


def _math_runs(par, texto, size=None, bold=None):
    return _math_p1(par, texto, size, bold)


def _tabla(doc, filas, cuerpo_tam=None):
    filas = [[re.sub(r"https?://\S+", lambda m: m.group(0).replace("/", "/\u200b"), c) for c in f] for f in filas]
    filas = [[c.replace("\u200b", "") for c in f] for f in filas]
    t = est.tabla_md(doc, filas, cuerpo_tam)
    sp = doc.add_paragraph("", "Nota técnica")
    sp.paragraph_format.space_after = rd.Pt(4)
    return t


def _leyenda(doc, etiqueta, num, titulo, arriba):
    p = est.leyenda(doc, etiqueta, re.sub(r"\*\*", "", titulo), "%s_%s" % (etiqueta, num), str(num))
    p.paragraph_format.keep_with_next = bool(arriba)
    return p


_Document_orig = rd.Document


def _Document(*a, **k):
    d = _Document_orig(*a, **k)
    add = d.add_heading

    def add_heading(text="", level=1):
        sin = text.startswith(SIN_NUM)
        h = add(text.lstrip(SIN_NUM), level=level)
        if sin:
            est.titulo_sin_numero(h)
        return h
    d.add_heading = add_heading
    return d


rd._preparar, rd._tabla, rd._leyenda, rd._math_runs, rd.Document = _preparar, _tabla, _leyenda, _math_runs, _Document


def preparar_markdown(texto, base_dir):
    portada, cuerpo = partir_portada(texto)
    cuerpo = re.sub(r"```\{=typst\}.*?```\n?", "", cuerpo, flags=re.S)  # bloques solo para el PDF
    lineas = cuerpo.splitlines()
    # pasada 1: numeracion de figuras, tablas y ecuaciones (orden del documento = orden de pandoc-crossref)
    LISTAS_CACHE["Tabla"].clear()
    LISTAS_CACHE["Figura"].clear()
    num = {"fig": {}, "tbl": {}, "eq": {}}
    cont = {"fig": 0, "tbl": 0, "eq": 0}
    for s in lineas:
        t = s.strip()
        for tipo, pat in (("fig", r"^!\[.*?\]\(.*?\)\s*\{#fig:(\w+)"), ("tbl", r"^Table:.*\{#tbl:(\w+)\}"),
                          ("eq", r"^\$\$.*\$\$\s*\{#eq:(\w+)\}")):
            m = re.match(pat, t)
            if m:
                cont[tipo] += 1
                num[tipo][m.group(1)] = cont[tipo]
    nombre = {"fig": "figura", "tbl": "tabla", "eq": "ecuación"}

    def refs(s):
        s = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", lambda m: m.group(1) + " (" + m.group(2) + ")", s)
        s = re.sub(r"<(https?://[^>]+)>", lambda m: m.group(1), s)
        return re.sub(r"\[@(fig|tbl|eq):(\w+)\]", lambda m: "%s %d" % (nombre[m.group(1)], num[m.group(1)][m.group(2)]), s)

    img = next((s for s in portada if re.match(r"^!\[.*?\]\(.*?\)\s*$", s)), None)
    portada = [s for s in portada if s is not img]
    imagen = (base_dir / re.match(r"^!\[.*?\]\((.*?)\)", img).group(1)).resolve() if img else None
    p = portada
    ini_lista = next((k for k, s in enumerate(p) if s.startswith("- ")), len(p))
    resto = [s for s in p[1:] if not s.startswith("- ")]
    PORTADA.update(imagen=imagen, univ=resto[0], facultad=resto[1], titulo=p[0].lstrip("# ").strip(),
                   centrados=[s for s in p[1:ini_lista] if not s.startswith("- ")][2:],
                   integrantes=[s[2:] for s in p if s.startswith("- ")],
                   cierre=[s for s in p[ini_lista:] if not s.startswith("- ")])
    salida = []
    i = 0
    nt = nf = ne = 0
    cab = [0, 0, 0]
    toc = []
    while i < len(lineas):
        s = lineas[i]
        t = s.strip()
        m = re.match(r"^(#{2,4})\s+(.*?)(\s*\{-\})?\s*$", s)
        if m:
            nivel = len(m.group(1)) - 1
            titulo = m.group(2)
            if m.group(3):
                toc.append(("  " * (nivel - 1)) + est.texto_plano(titulo))
                salida.append("%s %s%s" % (m.group(1), SIN_NUM, titulo))
            else:
                cab[nivel - 1] += 1
                for k in range(nivel, 3):
                    cab[k] = 0
                toc.append(("  " * (nivel - 1)) + ".".join(str(x) for x in cab[:nivel]) + " " + est.texto_plano(titulo))
                salida.append(s)
            i += 1
            continue
        m = re.match(r"^!\[(.*?)\]\((.*?)\)\s*\{(.*)\}\s*$", t)
        if m:
            alt, ruta_rel, attrs = m.groups()
            ruta = (base_dir / ruta_rel).resolve()
            if ruta.suffix.lower() == ".svg":
                ruta = ruta.with_suffix(".png")
            if not ruta.is_file():
                raise FileNotFoundError(ruta)
            nf += 1
            horiz = ".horizontal" in attrs
            if horiz:
                salida.append("<!--LANDSCAPE-->")
            salida.extend(["![%s](%s)" % (alt, ruta), "**Figura %d.** %s" % (nf, refs(alt))])
            LISTAS_CACHE["Figura"].append("Figura %d. %s" % (nf, est.texto_plano(refs(alt))))
            if horiz:
                salida.append("<!--/LANDSCAPE-->")
            i += 1
            continue
        if t.startswith("|"):
            bloque = []
            while i < len(lineas) and lineas[i].strip().startswith("|"):
                bloque.append(refs(lineas[i]))
                i += 1
            j = i
            while j < len(lineas) and not lineas[j].strip():
                j += 1
            cap = ""
            if j < len(lineas) and lineas[j].startswith("Table:"):
                cap = re.sub(r"^Table:\s*|\s*\{#tbl:\w+\}\s*$", "", lineas[j])
                i = j + 1
            ancho = len(bloque[0].strip().strip("|").split("|")) >= 11
            if ancho:
                salida.append("<!--LANDSCAPE-->")
            if cap.strip():
                nt += 1
                salida.append("**Tabla %d.** %s" % (nt, refs(cap)))
                LISTAS_CACHE["Tabla"].append("Tabla %d. %s" % (nt, est.texto_plano(refs(cap))))
            salida.extend(bloque)
            if ancho:
                salida.append("<!--/LANDSCAPE-->")
            continue
        m = re.match(r"^\$\$(.*)\$\$\s*\{#eq:(\w+)\}\s*$", t)
        if m:
            ne += 1
            salida.append("@@EQ|%d|%s@@" % (ne, m.group(1).strip()))
            i += 1
            continue
        salida.append(refs(s))
        i += 1
    INDICE_CACHE[0] = "\n".join(toc)
    return "\n".join(salida), nt, nf


def convertir_ecuaciones(doc):
    n = 0
    for p in list(doc.paragraphs):
        m = re.match(r"^@@EQ\|(\d+)\|(.*)@@$", p.text, re.S)
        if not m:
            continue
        num, latex = int(m.group(1)), m.group(2)
        nuevo = est.ecuacion_omml(doc, est.omml_desde_latex(latex, PANDOC), "Ecuacion_%d" % num, str(num))
        p._p.addprevious(nuevo._p)
        p._p.getparent().remove(p._p)
        n += 1
    return n


def generar(md_texto, base_dir, salida, encabezado, titulo, autor, asunto=""):
    """Convierte el texto del reporte a .docx; devuelve (ruta, tablas, figuras, ecuaciones, secciones)."""
    CFG.update(encabezado=encabezado, asunto=asunto)
    texto, nt, nf = preparar_markdown(md_texto, Path(base_dir))
    meta = {"revision": "", "run_id": "", "estado": ""}
    out = rd.md_a_docx(texto, Path(base_dir), Path(salida), meta)
    d = Document(str(out))
    for par in d.paragraphs:
        if par.style.name == "Heading 1":
            par.paragraph_format.page_break_before = True
            break
    ne = convertir_ecuaciones(d)
    # Bloques .nobreak del Markdown: conservar el ítem completo también en Word.
    grupo = None
    quitar = []
    for par in d.paragraphs:
        if par.text.strip() == "::: {.nobreak}":
            grupo = []
            quitar.append(par)
        elif par.text.strip() == ":::" and grupo is not None:
            for j, item in enumerate(grupo):
                item.paragraph_format.keep_together = True
                item.paragraph_format.keep_with_next = j < len(grupo) - 1
            quitar.append(par)
            grupo = None
        elif grupo is not None:
            grupo.append(par)
    for par in quitar:
        par._p.getparent().remove(par._p)
    est.secciones_con_pie(d)
    d.core_properties.title = titulo
    d.core_properties.author = autor
    d.save(str(out))
    return out, nt, nf, ne, len(d.sections)
