# -*- coding: utf-8 -*-
"""reporte_docx.py - convierte el Markdown del reporte (subconjunto que genera reporte.py) a .docx con python-docx.

Soporta: portada (<!--PORTADA-->...<!--/PORTADA-->), indice (<!--INDICE--> ... <!--/INDICE--> -> campos TOC de Word),
encabezados #/##/###/####, parrafos con **negrita**, *cursiva*, `codigo` y $formulas$ (subindices _x / _{xy}, exponentes ^x / ^{xy}),
listas con "- ", tablas con pipes, imagenes ![alt](ruta), leyendas "**Tabla N.** ..." y "**Figura N.** ..." (campos SEQ),
ecuaciones en bloque ($$ ... $$), citas "> " y saltos <!--pagebreak-->.
Los campos (indice, listas de tablas/figuras, numeros de pagina) se actualizan despues con Word (reporte_pdf.ps1).
"""
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

AZUL = RGBColor(0x1F, 0x38, 0x64)
GRIS = RGBColor(0x59, 0x59, 0x59)
FUENTE = "Calibri"
FUENTE_MATE = "Cambria"

INLINE = re.compile(r"(\*\*[^*]+?\*\*|\$[^$]+\$|`[^`]+`|(?<![\*\w])\*[^*\s][^*]*?\*(?![\*\w]))")
SUBSUP = re.compile(r"([_^])(\{[^}]*\}|[A-Za-z0-9Ͱ-Ͽ])")
from rutas import PANDOC
MATES = re.compile(r"(?<!\\)\$\$([^\n]+?)\$\$|(?<![\\$])\$(?!\$)([^$\n]+?)\$(?!\$)")


def preparar_matematicas(texto):
    """Preconvierte en un lote inline, celdas y bloques numerados ."""
    from estilo_docx import omml_desde_latex
    limpio = texto.replace("\u200b", "")
    formulas = [m.group(1) or m.group(2) for m in MATES.finditer(limpio)]
    formulas.extend(re.findall(r"(?m)^@@EQ\|\d+\|(.*)@@$", limpio))
    omml_desde_latex(formulas, PANDOC)


# ------------------------------------------------------------------ utilidades XML
def _fld(par, instr, cached="", bold=None, size=None):
    """Campo de Word (begin / instrText / separate / texto en cache / end) dentro de un parrafo."""
    def run_with(child):
        r = par.add_run()
        if bold is not None:
            r.bold = bold
        if size:
            r.font.size = Pt(size)
        r._r.append(child)
        return r
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin"); run_with(b)
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = " %s " % instr; run_with(it)
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate"); run_with(s)
    r = par.add_run(cached)
    if bold is not None:
        r.bold = bold
    if size:
        r.font.size = Pt(size)
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end"); run_with(e)


def _shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _cell_margins(table, top=30, bottom=30, left=60, right=60):
    tblPr = table._tbl.tblPr
    m = OxmlElement("w:tblCellMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = OxmlElement("w:" + k); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); m.append(e)
    tblPr.append(m)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:tblHeader"); e.set(qn("w:val"), "true"); trPr.append(e)


def _cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:cantSplit"); e.set(qn("w:val"), "true"); trPr.append(e)


def _set_font(style, name, size=None, bold=None, color=None, italic=None):
    style.font.name = name
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    if size:
        style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if color is not None:
        style.font.color.rgb = color


# ------------------------------------------------------------------ texto en linea
def _math_runs(par, texto, size=None, bold=None):
    from estilo_docx import omml_desde_latex
    nodo = omml_desde_latex(texto, PANDOC)
    if size:
        def tamano(rpr):
            for tag in ("w:sz", "w:szCs"):
                for viejo in list(rpr.findall(qn(tag))):
                    rpr.remove(viejo)
                nuevo = OxmlElement(tag)
                nuevo.set(qn("w:val"), str(int(size * 2)))
                rpr.append(nuevo)
        # Word usa las propiedades de los runs; LibreOffice toma además el
        # tamaño base de la marca de párrafo para las fórmulas importadas.
        ppr = par._p.get_or_add_pPr()
        prpr = ppr.find(qn("w:rPr"))
        if prpr is None:
            prpr = OxmlElement("w:rPr")
            ppr.append(prpr)
        tamano(prpr)
        for mr in nodo.iter(qn("m:r")):
            wrpr = mr.find(qn("w:rPr"))
            if wrpr is None:
                wrpr = OxmlElement("w:rPr")
                # Orden requerido: m:rPr, w:rPr, m:t.
                mr.insert(1 if mr.find(qn("m:rPr")) is not None else 0, wrpr)
            tamano(wrpr)
        for ctrl in nodo.iter(qn("m:ctrlPr")):
            wrpr = ctrl.find(qn("w:rPr"))
            if wrpr is None:
                wrpr = OxmlElement("w:rPr")
                ctrl.append(wrpr)
            tamano(wrpr)
    par._p.append(nodo)


# Entrada estable: los adaptadores antiguos no deben quitar \text{}.
insertar_matematica = _math_runs


def _run(par, texto, mate=False, bold=None, italic=None, code=False, size=None):
    r = par.add_run(texto)
    if bold is not None:
        r.bold = bold
    if italic is not None:
        r.italic = italic
    if size:
        r.font.size = Pt(size)
    if mate:
        r.font.name = FUENTE_MATE
        rpr = r._r.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), FUENTE_MATE)
    if code:
        r.font.name = "Consolas"
        rpr = r._r.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(a), "Consolas")
        r.font.size = Pt((size or 11) - 1)
    return r


def inline(par, texto, size=None, bold=None):
    """Escribe texto con marcas en linea dentro del parrafo."""
    pos = 0
    for m in INLINE.finditer(texto):
        if m.start() > pos:
            _run(par, texto[pos:m.start()], size=size, bold=bold)
        tok = m.group(0)
        if tok.startswith("**"):
            inline(par, tok[2:-2], size=size, bold=True)
        elif tok.startswith("$"):
            insertar_matematica(par, tok[1:-1], size=size, bold=bold)
        elif tok.startswith("`"):
            _run(par, tok[1:-1], code=True, size=size, bold=bold)
        else:
            _run(par, tok[1:-1], italic=True, size=size, bold=bold)
        pos = m.end()
    if pos < len(texto):
        _run(par, texto[pos:], size=size, bold=bold)


# ------------------------------------------------------------------ construccion
def _preparar(doc, meta):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)   # carta
    sec.left_margin = sec.right_margin = Cm(2.5)
    sec.top_margin = sec.bottom_margin = Cm(2.5)
    st = doc.styles
    _set_font(st["Normal"], FUENTE, 11)
    st["Normal"].paragraph_format.space_after = Pt(6)
    st["Normal"].paragraph_format.line_spacing = 1.08
    rpr = st["Normal"].element.get_or_add_rPr()
    lang = OxmlElement("w:lang"); lang.set(qn("w:val"), "es-MX"); lang.set(qn("w:eastAsia"), "es-MX"); rpr.append(lang)
    for nombre, tam, antes, despues in (("Heading 1", 16, 14, 6), ("Heading 2", 13, 10, 4), ("Heading 3", 11.5, 8, 3)):
        _set_font(st[nombre], FUENTE, tam, True, AZUL)
        st[nombre].paragraph_format.space_before = Pt(antes)
        st[nombre].paragraph_format.space_after = Pt(despues)
        st[nombre].paragraph_format.keep_with_next = True
    _set_font(st["Caption"], FUENTE, 9.5, True, AZUL, italic=False)
    st["Caption"].paragraph_format.space_after = Pt(4)
    st["Caption"].paragraph_format.space_before = Pt(6)
    _set_font(st["List Bullet"], FUENTE, 11)
    # encabezado y pie
    h = sec.header.paragraphs[0]
    h.text = ""
    r = h.add_run("Informe técnico")
    r.font.size = Pt(8.5); r.font.color.rgb = GRIS
    f = sec.footer.paragraphs[0]
    f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = f.add_run("Revisión %s · run %s · estado: %s · Página " % (meta["revision"], meta["run_id"], meta["estado"]))
    r.font.size = Pt(8.5); r.font.color.rgb = GRIS
    _fld(f, "PAGE", "1", size=8.5)
    r = f.add_run(" de "); r.font.size = Pt(8.5); r.font.color.rgb = GRIS
    _fld(f, "NUMPAGES", "1", size=8.5)


def _parrafo(doc, texto, estilo=None, align=None, size=None, bold=None, espacio=None, keep_next=False):
    p = doc.add_paragraph(style=estilo)
    inline(p, texto, size=size, bold=bold)
    if align is not None:
        p.alignment = align
    if espacio is not None:
        p.paragraph_format.space_after = Pt(espacio)
    if keep_next:
        p.paragraph_format.keep_with_next = True
    return p


def _tabla(doc, filas, cuerpo_tam=None):
    ncols = max(len(f) for f in filas)
    filas = [f + [""] * (ncols - len(f)) for f in filas]
    tam = cuerpo_tam or (9.5 if ncols <= 4 else 8.5 if ncols <= 6 else 7.5 if ncols <= 9 else 7)
    t = doc.add_table(rows=len(filas), cols=ncols)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _cell_margins(t)
    for i, fila in enumerate(filas):
        row = t.rows[i]
        _cant_split(row)
        for j, txt in enumerate(fila):
            c = row.cells[j]
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            inline(p, txt.strip(), size=tam, bold=True if i == 0 else None)
            if i <= 1 and len(filas) > 2:
                p.paragraph_format.keep_with_next = True
            if i == 0:
                _shade(c, "D9E2F3")
        if i == 0:
            _repeat_header(row)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def _leyenda(doc, etiqueta, num, titulo, arriba):
    p = doc.add_paragraph(style="Caption")
    r = p.add_run(etiqueta + " ")
    _fld(p, "SEQ %s \\* ARABIC" % etiqueta, str(num))
    p.add_run(". ")
    inline(p, titulo, size=9.5)
    p.paragraph_format.keep_with_next = bool(arriba)
    return p


def md_a_docx(md_text, base_dir, out_path, meta):
    preparar_matematicas(md_text)
    doc = Document()
    _preparar(doc, meta)
    base_dir = Path(base_dir)
    lines = md_text.split("\n")
    i = 0
    n = len(lines)
    en_portada = False
    saltar_indice = False
    primera_seccion = True
    ancho_img = 16.4
    en_plano = False
    fusionar_landscape = False
    s0 = doc.sections[0]
    m_orig = (s0.left_margin, s0.right_margin, s0.top_margin, s0.bottom_margin, s0.header_distance, s0.footer_distance)
    while i < n:
        ln = lines[i]
        s = ln.strip()
        # ---- portada
        if s == "<!--PORTADA-->":
            en_portada = True; i += 1; continue
        if s == "<!--/PORTADA-->":
            en_portada = False
            doc.add_page_break(); i += 1; continue
        if en_portada:
            if not s:
                i += 1; continue
            if s.startswith("# "):
                p = _parrafo(doc, s[2:], align=WD_ALIGN_PARAGRAPH.CENTER, size=22, bold=True, espacio=10)
                p.paragraph_format.space_before = Pt(60)
                for r in p.runs:
                    r.font.color.rgb = AZUL
            elif s.startswith("- "):
                _parrafo(doc, s[2:], align=WD_ALIGN_PARAGRAPH.CENTER, size=12, espacio=2)
            elif s.startswith("**"):
                _parrafo(doc, s, align=WD_ALIGN_PARAGRAPH.CENTER, size=13, espacio=6)
            else:
                _parrafo(doc, s, align=WD_ALIGN_PARAGRAPH.CENTER, size=11, espacio=4)
            i += 1; continue
        # ---- indice
        if s == "<!--INDICE-->":
            p = doc.add_paragraph()
            r = p.add_run("Índice"); r.bold = True; r.font.size = Pt(16); r.font.color.rgb = AZUL
            p = doc.add_paragraph(); _fld(p, 'TOC \\o "1-2" \\z \\u', "(Índice: use «Actualizar campo» en Word)")
            p = doc.add_paragraph()
            r = p.add_run("Índice de tablas"); r.bold = True; r.font.size = Pt(13); r.font.color.rgb = AZUL
            p = doc.add_paragraph(); _fld(p, 'TOC \\z \\c "Tabla"', "(Índice de tablas: actualizar campo)")
            p = doc.add_paragraph()
            r = p.add_run("Índice de figuras"); r.bold = True; r.font.size = Pt(13); r.font.color.rgb = AZUL
            p = doc.add_paragraph(); _fld(p, 'TOC \\z \\c "Figura"', "(Índice de figuras: actualizar campo)")
            saltar_indice = True; i += 1; continue
        if s == "<!--/INDICE-->":
            saltar_indice = False
            doc.add_page_break(); i += 1; continue
        if saltar_indice:
            i += 1; continue
        # ---- saltos y vacios
        if s == "<!--LANDSCAPE-->" and fusionar_landscape:
            fusionar_landscape = False
            i += 1; continue
        if s == "<!--LANDSCAPE-->":
            sec = doc.add_section(WD_SECTION.NEW_PAGE)
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width, sec.page_height = Cm(27.94), Cm(21.59)
            sec.top_margin = sec.bottom_margin = Cm(1.5)
            ancho_img = 22.6
            i += 1; continue
        if s == "<!--/LANDSCAPE-->":
            j = i + 1
            while j < n and not lines[j].strip():
                j += 1
            if j < n and lines[j].strip() == "<!--LANDSCAPE-->":
                # otra hoja apaisada inmediata: se mantiene la seccion apaisada (evita una hoja vertical en blanco)
                fusionar_landscape = True
                i += 1; continue
            sec = doc.add_section(WD_SECTION.NEW_PAGE)
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)
            sec.top_margin, sec.bottom_margin = m_orig[2], m_orig[3]
            ancho_img = 16.4
            i += 1; continue
        if s == "<!--PLANO-->":
            en_plano = True; i += 1; continue
        if s == "<!--/PLANO-->":
            en_plano = False
            j = i + 1
            while j < n and not lines[j].strip():
                j += 1
            if j < n and lines[j].strip() == "<!--PLANO-->":
                # otro plano inmediato: no se abre la seccion vertical intermedia (dejaria una hoja en blanco)
                i += 1; continue
            sec = doc.add_section(WD_SECTION.NEW_PAGE)   # vuelve a Carta vertical con los margenes originales
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)
            sec.left_margin, sec.right_margin = m_orig[0], m_orig[1]
            sec.top_margin, sec.bottom_margin = m_orig[2], m_orig[3]
            sec.header_distance, sec.footer_distance = m_orig[4], m_orig[5]
            ancho_img = 16.4
            i += 1; continue
        if s == "<!--pagebreak-->":
            doc.add_page_break(); i += 1; continue
        if not s or s.startswith("<!--") or s == "---":
            i += 1; continue
        # ---- encabezados
        m = re.match(r"^(#{2,4})\s+(.*)$", s)
        if m:
            nivel = len(m.group(1)) - 1
            p = doc.add_heading(m.group(2), level=nivel)
            p.clear()
            from estilo_docx import texto_plano
            inline(p, texto_plano(m.group(2)))     # encabezados en texto plano: el \u00edndice no admite OMML
            i += 1; continue
        # ---- ecuacion en bloque
        if s.startswith("$$") and s.endswith("$$") and len(s) > 4:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(4)
            insertar_matematica(p, s[2:-2].strip())
            i += 1; continue
        # ---- imagen
        m = re.match(r"^!\[(.*?)\]\((.*?)\)$", s)
        if m:
            ruta = (base_dir / m.group(2)).resolve()
            if not (ruta.exists() and en_plano):
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.space_after = Pt(2)
            if ruta.exists() and en_plano:
                # plano: seccion propia Tabloid (11x17 in), apaisada o vertical segun la proporcion; imagen ajustada al area util
                # sin reescalar el PNG (python-docx lo inserta tal cual). Se intercambian page_width/page_height ademas de la orientacion.
                from PIL import Image
                Image.MAX_IMAGE_PIXELS = None
                with Image.open(ruta) as im0:
                    pxw, pxh = im0.size
                sec = doc.add_section(WD_SECTION.NEW_PAGE)
                # página del tamaño real de la hoja (PNG a 400 dpi: px/400 in) más márgenes; Word admite 22 in como máximo,
                # y si la hoja no cabe se reduce lo justo (hoja 1: 17 x 22 in)
                esc = min(1.0, (22.0 - 1.75) / (pxh / 400.0))
                sec.orientation = WD_ORIENT.LANDSCAPE if pxw >= pxh else WD_ORIENT.PORTRAIT
                sec.page_width, sec.page_height = Inches(pxw / 400.0 * esc + 0.6), Inches(pxh / 400.0 * esc + 1.75)
                sec.left_margin = sec.right_margin = Inches(0.3)
                sec.top_margin = Inches(0.3)
                sec.bottom_margin = Inches(0.4)
                sec.header_distance = sec.footer_distance = Inches(0.12)
                util_w = sec.page_width - sec.left_margin - sec.right_margin
                util_h = sec.page_height - sec.top_margin - sec.bottom_margin - Inches(0.7)   # reserva para el pie de figura
                if util_w / util_h > pxw / pxh:
                    kw = dict(height=int(util_h))
                else:
                    kw = dict(width=int(util_w))
                p = doc.add_paragraph()   # despues de crear la seccion: queda dentro de ella
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.space_before = Pt(0)
                p.add_run().add_picture(str(ruta), **kw)
            elif ruta.exists():
                from PIL import Image
                Image.MAX_IMAGE_PIXELS = None
                with Image.open(ruta) as im0:
                    pxw, pxh = im0.size
                alto = Cm(ancho_img) * pxh / pxw
                if alto > Cm(19.0):   # recorte alto: se limita por la altura util de la pagina
                    p.add_run().add_picture(str(ruta), height=Cm(19.0))
                else:
                    p.add_run().add_picture(str(ruta), width=Cm(ancho_img))
            else:
                p.add_run("[figura no encontrada: %s]" % m.group(2))
            i += 1; continue
        # ---- leyenda
        m = re.match(r"^\*\*(Tabla|Figura)\s+(\d+)\.\*\*\s*(.*)$", s)
        if m:
            _leyenda(doc, m.group(1), m.group(2), m.group(3), arriba=(m.group(1) == "Tabla"))
            i += 1; continue
        # ---- tabla
        if s.startswith("|"):
            filas = []
            while i < n and lines[i].strip().startswith("|"):
                t = lines[i].strip()
                i += 1
                celdas = [c.strip() for c in t.strip("|").split("|")]
                if all(re.fullmatch(r":?-{2,}:?", c) for c in celdas):
                    continue
                filas.append(celdas)
            _tabla(doc, filas)
            continue
        # ---- lista
        if s.startswith("- "):
            p = doc.add_paragraph(style="List Bullet")
            inline(p, s[2:])
            p.paragraph_format.space_after = Pt(2)
            i += 1; continue
        m = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(-0.6)
            p.paragraph_format.space_after = Pt(2)
            inline(p, "%s.  %s" % (m.group(1), m.group(2)))
            i += 1; continue
        # ---- cita / nota
        if s.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8)
            inline(p, s[2:], size=10)
            for r in p.runs:
                r.font.color.rgb = GRIS
            i += 1; continue
        # ---- parrafo normal (une lineas consecutivas no especiales)
        buf = [s]
        i += 1
        while i < n:
            t = lines[i].strip()
            if (not t or t.startswith(("#", "|", "- ", "> ", "![", "<!--", "$$")) or re.match(r"^\d+\.\s", t)
                    or re.match(r"^\*\*(Tabla|Figura)\s+\d+\.\*\*", t)):
                break
            buf.append(t); i += 1
        _parrafo(doc, " ".join(buf))
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.core_properties.title = "Informe técnico"
    doc.core_properties.author = "Equipo"
    doc.core_properties.language = "es-MX"
    doc.save(str(out_path))
    return out_path
