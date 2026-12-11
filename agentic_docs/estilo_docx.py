"""Estilo académico de ingeniería. Requiere python-docx; ejecutar para crear muestra.docx.

Las funciones no evalúan campos Word: SEQ, REF, TOC y PAGE se actualizan en Word.
Las API públicas controlan estilos, tabulaciones y geometría; el resto usa OOXML.
No importa ni modifica archivos del proyecto. La CLI escribe junto a este módulo.
"""
from pathlib import Path
import re

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


# ---------------------------------------------------------------- texto plano (indices, encabezados y leyendas)
_GRIEGO = {"alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "Delta": "Δ", "epsilon": "ε", "varepsilon": "ε", "eta": "η",
           "theta": "θ", "lambda": "λ", "mu": "μ", "nu": "ν", "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "phi": "φ",
           "omega": "ω", "Omega": "Ω", "Sigma": "Σ"}
_SIMB = {"times": "×", "cdot": "·", "approx": "≈", "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "rightarrow": "→",
         "to": "→", "pm": "±", "neq": "≠", "infty": "∞", "sqrt": "√", "degree": "°", "circ": "°", "ldots": "…", "dots": "…"}
_SUB = dict(zip("0123456789+-=()aehijklmnoprstuvx", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓ"))
_SUP = dict(zip("0123456789+-=()in", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁱⁿ"))


def _grupo(s, i):
    """Devuelve (contenido, fin) del argumento que empieza en s[i]: {..} o un solo caracter."""
    while i < len(s) and s[i] == " ":
        i += 1
    if i >= len(s):
        return "", i
    if s[i] != "{":
        if s[i] == "\\":
            m = re.match(r"[\\][A-Za-z]+", s[i:])
            if m:
                return m.group(0), i + len(m.group(0))
        return s[i], i + 1
    nivel, j = 1, i + 1
    while j < len(s) and nivel:
        nivel += (s[j] == "{") - (s[j] == "}")
        j += 1
    return s[i + 1:j - 1], j


def _tex_plano(s):
    out, i = [], 0
    while i < len(s):
        c = s[i]
        if c == "\\":
            m = re.match(r"[\\]([A-Za-z]+)", s[i:])
            if not m:
                nxt = s[i + 1:i + 2]
                out.append({",": "\u2009", ";": " ", " ": " ", "!": "", "_": "_", "%": "%", "{": "{", "}": "}", "\\": " "}.get(nxt, nxt))
                i += 2
                continue
            cmd, i = m.group(1), i + len(m.group(0))
            if cmd in ("text", "textrm", "textsf", "texttt", "textnormal", "mathrm", "mathit", "mathbf", "operatorname", "mathsf", "boldsymbol"):
                g, i = _grupo(s, i)
                out.append(_tex_plano(g))
            elif cmd in ("frac", "dfrac", "tfrac"):
                a, i = _grupo(s, i)
                b, i = _grupo(s, i)
                a, b = _tex_plano(a), _tex_plano(b)
                out.append("%s/%s" % (a if re.fullmatch(r"[\w.·]+", a) else "(" + a + ")", b if re.fullmatch(r"[\w.·]+", b) else "(" + b + ")"))
            elif cmd in ("left", "right", "big", "Big", "bigl", "bigr", "displaystyle", "quad", "qquad"):
                out.append(" " if cmd in ("quad", "qquad") else "")
            else:
                out.append(_GRIEGO.get(cmd) or _SIMB.get(cmd) or cmd)
            continue
        if c in "_^":
            g, i = _grupo(s, i + 1)
            g = _tex_plano(g)
            tabla = _SUB if c == "_" else _SUP
            if g and all(ch in tabla for ch in g):
                out.append("".join(tabla[ch] for ch in g))
            else:
                out.append(c + g if c == "^" or len(g) > 0 else "")
            continue
        if c in "{}":
            i += 1
            continue
        out.append(c)
        i += 1
    return "".join(out)


def texto_plano(txt):
    """Sustituye cada $..$ / $$..$$ por Unicode plano (encabezados, indices y leyendas: sin OMML ni LaTeX crudo)."""
    return re.sub(r"\$\$?(.+?)\$\$?", lambda m: _tex_plano(m.group(1)), txt, flags=re.S).replace("\u2063", "")



def elemento(tag, **atributos):
    e = OxmlElement(tag)
    for clave, valor in atributos.items():
        e.set(qn(clave), str(valor))
    return e


def reemplazar(padre, hijo):
    for anterior in list(padre):
        if anterior.tag == hijo.tag:
            padre.remove(anterior)
    # Respetar el orden CT_TblPr; tblLook suele existir en tablas nuevas.
    orden = {
        qn("w:tblPr"): ("tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
                        "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
                        "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
                        "tblCaption", "tblDescription", "tblPrChange"),
    }.get(padre.tag)
    if orden and hijo.tag in [qn("w:" + x) for x in orden]:
        nombres = [qn("w:" + x) for x in orden]
        indice = nombres.index(hijo.tag)
        for otro in padre:
            if otro.tag in nombres and nombres.index(otro.tag) > indice:
                otro.addprevious(hijo)
                return hijo
    padre.append(hijo)
    return hijo


def fuente(estilo, puntos, negrita=False, familia="Times New Roman"):
    estilo.font.name = familia
    estilo.font.size = Pt(puntos)
    estilo.font.bold = negrita
    estilo.font.italic = False
    estilo.font.color.rgb = RGBColor(0, 0, 0)
    rpr = estilo.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = elemento("w:rFonts")
        rpr.insert(0, rf)
    for clave in list(rf.attrib):
        if "theme" in clave.lower():
            del rf.attrib[clave]
    for clave in ("ascii", "hAnsi", "eastAsia", "cs"):
        rf.set(qn("w:" + clave), familia)
    reemplazar(rpr, elemento("w:lang", **{"w:val": "es-MX"}))


def campo(parrafo, instruccion, cache=""):
    """Campo complejo editable con resultado inicial; no calcula la instrucción."""
    begin = elemento("w:fldChar", **{"w:fldCharType": "begin", "w:dirty": "true"})
    parrafo.add_run()._r.append(begin)
    it = elemento("w:instrText", **{"xml:space": "preserve"})
    it.text = " " + instruccion + " "
    parrafo.add_run()._r.append(it)
    parrafo.add_run()._r.append(elemento("w:fldChar", **{"w:fldCharType": "separate"}))
    parrafo.add_run(str(cache))
    parrafo.add_run()._r.append(elemento("w:fldChar", **{"w:fldCharType": "end"}))


def secuencia(parrafo, serie, marcador, cache="1"):
    """Marca solo el número para que REF no repita el título completo."""
    if serie not in ("Tabla", "Figura", "Ecuacion"):
        raise ValueError("Serie no admitida")
    if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,39}", marcador):
        raise ValueError("Marcador Word inválido")
    raiz = parrafo._p.getroottree().getroot()
    if raiz.xpath('.//w:bookmarkStart[@w:name="%s"]' % marcador):
        raise ValueError("Marcador duplicado")
    ids = [int(x.get(qn("w:id"))) for x in raiz.xpath(".//w:bookmarkStart")]
    bid = str(max(ids, default=-1) + 1)
    parrafo._p.append(elemento("w:bookmarkStart", **{"w:id": bid, "w:name": marcador}))
    campo(parrafo, "SEQ %s \\* ARABIC" % serie, cache)
    parrafo._p.append(elemento("w:bookmarkEnd", **{"w:id": bid}))


def referencia(parrafo, marcador, cache="1"):
    campo(parrafo, "REF %s \\h" % marcador, cache)


def numeracion_titulos(doc):
    """Lista multinivel real vinculada a Heading 1–3; llamar una vez por documento."""
    numbering = doc.part.numbering_part.element
    aids = [int(e.get(qn("w:abstractNumId"))) for e in numbering.findall(qn("w:abstractNum"))]
    nids = [int(e.get(qn("w:numId"))) for e in numbering.findall(qn("w:num"))]
    aid, nid = max(aids, default=-1) + 1, max(nids, default=0) + 1
    abstract = elemento("w:abstractNum", **{"w:abstractNumId": aid})
    abstract.append(elemento("w:multiLevelType", **{"w:val": "multilevel"}))
    for i in range(3):
        lvl = elemento("w:lvl", **{"w:ilvl": i})
        lvl.append(elemento("w:start", **{"w:val": 1}))
        lvl.append(elemento("w:numFmt", **{"w:val": "decimal"}))
        if i:
            lvl.append(elemento("w:lvlRestart", **{"w:val": i}))
        lvl.append(elemento("w:pStyle", **{"w:val": doc.styles[f"Heading {i+1}"].style_id}))
        lvl.append(elemento("w:suff", **{"w:val": "space"}))
        lvl.append(elemento("w:lvlText", **{"w:val": ".".join("%%%d" % j for j in range(1, i+2))}))
        lvl.append(elemento("w:lvlJc", **{"w:val": "left"}))
        ppr = elemento("w:pPr")
        ppr.append(elemento("w:ind", **{"w:left": 0, "w:hanging": 0}))
        lvl.append(ppr)
        abstract.append(lvl)
        numpr = doc.styles[f"Heading {i+1}"].element.get_or_add_pPr().get_or_add_numPr()
        for anterior in list(numpr):
            numpr.remove(anterior)
        numpr.append(elemento("w:ilvl", **{"w:val": i}))
        numpr.append(elemento("w:numId", **{"w:val": nid}))
    # abstractNum debe preceder a todos los num en numbering.xml.
    primer_num = numbering.find(qn("w:num"))
    if primer_num is None:
        numbering.append(abstract)
    else:
        primer_num.addprevious(abstract)
    num = elemento("w:num", **{"w:numId": nid})
    num.append(elemento("w:abstractNumId", **{"w:val": aid}))
    cleanup = numbering.find(qn("w:numIdMacAtCleanup"))
    if cleanup is None:
        numbering.append(num)
    else:
        cleanup.addprevious(num)
    return nid


def bordes_booktabs():
    borders = elemento("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        visible = lado in ("top", "bottom")
        borders.append(elemento("w:" + lado, **{
            "w:val": "single" if visible else "nil", "w:sz": 6, "w:color": "000000"}))
    return borders


def configurar(doc, encabezado="Informe técnico"):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.54)
    sec.header_distance = sec.footer_distance = Cm(1.27)
    sec.different_first_page_header_footer = True
    for nombre in ("Normal", "Body Text"):
        s = doc.styles[nombre]
        fuente(s, 12)
        f = s.paragraph_format
        f.alignment = WD_ALIGN_PARAGRAPH.LEFT
        f.line_spacing, f.space_before, f.space_after = 1.15, Pt(0), Pt(6)
        f.first_line_indent = Cm(0)
        f.widow_control = True
    for i, tam, antes, despues in ((1, 14, 12, 6), (2, 12, 10, 4), (3, 12, 8, 4)):
        s = doc.styles[f"Heading {i}"]
        fuente(s, tam, True)
        s.paragraph_format.space_before = Pt(antes)
        s.paragraph_format.space_after = Pt(despues)
        s.paragraph_format.line_spacing = 1.0
        s.paragraph_format.keep_with_next = True
        s.paragraph_format.keep_together = True
        s.next_paragraph_style = doc.styles["Normal"]
    for nombre, tam, bold in (("Title", 20, True), ("Caption", 10, False),
                              ("Header", 9, False), ("Footer", 9, False)):
        fuente(doc.styles[nombre], tam, bold)
        doc.styles[nombre].paragraph_format.line_spacing = 1.0
    ppr_t = doc.styles["Title"].element.get_or_add_pPr()
    for b in ppr_t.findall(qn("w:pBdr")):       # el estilo Title de Word trae un filete azul inferior
        ppr_t.remove(b)
    cap = doc.styles["Caption"].paragraph_format
    cap.space_before, cap.space_after = Pt(6), Pt(4)
    cap.keep_together = True
    for nombre in ("Preliminar", "Nota técnica", "Texto tabla", "Ecuación"):
        if nombre not in doc.styles:
            doc.styles.add_style(nombre, WD_STYLE_TYPE.PARAGRAPH)
        doc.styles[nombre].base_style = doc.styles["Normal"]
    fuente(doc.styles["Preliminar"], 14, True)
    doc.styles["Preliminar"].paragraph_format.keep_with_next = True
    for nombre in ("Nota técnica", "Texto tabla"):
        fuente(doc.styles[nombre], 10)
        doc.styles[nombre].paragraph_format.line_spacing = 1.0
        doc.styles[nombre].paragraph_format.space_after = Pt(4 if nombre == "Nota técnica" else 0)
    fuente(doc.styles["Ecuación"], 12, familia="Cambria Math")
    st = doc.styles["Table Grid"]
    fuente(st, 10)
    # Sin reglas condicionales que puedan restaurar la cuadrícula o el sombreado.
    for e in list(st.element.findall(qn("w:tblStylePr"))):
        st.element.remove(e)
    tblpr = st.element.find(qn("w:tblPr"))
    if tblpr is None:
        tblpr = elemento("w:tblPr")
        st.element.append(tblpr)
    reemplazar(tblpr, bordes_booktabs())
    numeracion_titulos(doc)
    sec.header.paragraphs[0].text = encabezado
    pie = sec.footer.paragraphs[0]
    pie.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pie.add_run("Página ")
    campo(pie, "PAGE", "2")
    reemplazar(doc.settings.element, elemento("w:updateFields", **{"w:val": "true"}))
    doc.core_properties.language = "es-MX"


def leyenda(doc, tipo, titulo, marcador, cache="1"):
    """Insertar antes de tabla o después de imagen. No acepta números escritos."""
    if tipo not in ("Tabla", "Figura"):
        raise ValueError("Tipo de leyenda inválido")
    if not titulo.strip():
        raise ValueError("Una leyenda numerada requiere título")
    p = doc.add_paragraph(style="Caption")
    p.add_run(tipo + " ")
    secuencia(p, tipo, marcador, cache)
    p.add_run(". ")
    from reporte_docx import inline
    inline(p, texto_plano(titulo))
    p.paragraph_format.keep_with_next = tipo == "Tabla"
    return p


def tabla_booktabs(doc, cabecera, filas, anchos_cm, columnas_numericas=()):
    if len(cabecera) != len(anchos_cm) or any(len(f) != len(cabecera) for f in filas):
        raise ValueError("Dimensiones de tabla incompatibles")
    sec = doc.sections[-1]
    if Cm(sum(anchos_cm)) > sec.page_width - sec.left_margin - sec.right_margin + 100:
        raise ValueError("La tabla excede el ancho útil")
    t = doc.add_table(rows=1, cols=len(cabecera))
    t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    reemplazar(t._tbl.tblPr, bordes_booktabs())
    margins = elemento("w:tblCellMar")
    for lado, valor in (("top", 80), ("bottom", 80), ("left", 100), ("right", 100)):
        margins.append(elemento("w:" + lado, **{"w:w": valor, "w:type": "dxa"}))
    reemplazar(t._tbl.tblPr, margins)
    for col, ancho in zip(t.columns, anchos_cm):
        col.width = Cm(ancho)
    for fila in filas:
        t.add_row()
    for i, datos in enumerate([cabecera, *filas]):
        row = t.rows[i]
        reemplazar(row._tr.get_or_add_trPr(), elemento("w:cantSplit"))
        for j, texto in enumerate(datos):
            c = row.cells[j]
            c.width = Cm(anchos_cm[j])
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = c.paragraphs[0]
            p.style = "Texto tabla"
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in columnas_numericas else WD_ALIGN_PARAGRAPH.LEFT
            p.add_run(str(texto)).bold = i == 0
            if i == 0:
                p.paragraph_format.keep_with_next = True
                cb = elemento("w:tcBorders")
                cb.append(elemento("w:bottom", **{"w:val": "single", "w:sz": 4, "w:color": "000000"}))
                reemplazar(c._tc.get_or_add_tcPr(), cb)
        if i == 0:
            reemplazar(row._tr.get_or_add_trPr(), elemento("w:tblHeader", **{"w:val": "true"}))
    return t


def ecuacion(doc, expresion, marcador, cache="1", omml=True):
    """Expresión corta. OMML lineal nativo; no convierte LaTeX ni analiza fracciones."""
    p = doc.add_paragraph(style="Ecuación")
    f = p.paragraph_format
    f.space_before, f.space_after = Pt(8), Pt(8)
    f.keep_together = True
    sec = doc.sections[-1]
    ancho = sec.page_width - sec.left_margin - sec.right_margin
    f.tab_stops.clear_all()
    f.tab_stops.add_tab_stop(int(ancho / 2), WD_TAB_ALIGNMENT.CENTER)
    f.tab_stops.add_tab_stop(ancho, WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    if omml:
        math = elemento("m:oMath")
        r = elemento("m:r")
        txt = elemento("m:t")
        txt.text = expresion
        r.append(txt)
        math.append(r)
        p._p.append(math)
    else:
        p.add_run(expresion)
    p.add_run("\t(")
    secuencia(p, "Ecuacion", marcador, cache)
    p.add_run(")")
    return p


def indice(doc, entradas_cache=None, titulo="Contenido", listas=None):
    """Índice de contenido (niveles 1-2) y, si se pasa `listas`, índices de tablas y de figuras (campos TOC \\c).
    listas = {"Tabla": [textos de leyenda], "Figura": [...]} solo para el resultado inicial del campo."""
    doc.add_paragraph(titulo, "Preliminar")
    p = doc.add_paragraph()
    ancho = doc.sections[-1].page_width - doc.sections[-1].left_margin - doc.sections[-1].right_margin
    p.paragraph_format.tab_stops.add_tab_stop(ancho, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    campo(p, 'TOC \\o "1-2" \\h \\z', entradas_cache or "Actualizar el índice en Word")
    if listas is not None:
        for serie, nombre in (("Tabla", "Índice de tablas"), ("Figura", "Índice de figuras")):
            doc.add_paragraph(nombre, "Preliminar")
            q = doc.add_paragraph()
            q.paragraph_format.tab_stops.add_tab_stop(ancho, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            campo(q, 'TOC \\h \\z \\c "%s"' % serie, "\n".join(listas.get(serie, [])) or "Actualizar el campo en Word")
    return p


def figura(doc, ruta, titulo, marcador, ancho_cm=12, cache="1"):
    """Mantiene imagen y leyenda juntas. Proporcionar archivo local existente."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(ruta), width=Cm(ancho_cm))
    return leyenda(doc, "Figura", titulo, marcador, cache)


def crear_muestra(destino):
    doc = Document()
    configurar(doc, "Informe técnico  |  Documento de muestra")
    p = doc.add_paragraph("[Nombre de la institución]", "Preliminar")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(30)
    p = doc.add_paragraph("[Facultad o departamento]\nIngeniería Mecánica")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph("Continuidad en una conducción de agua", "Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(64)
    p.paragraph_format.space_after = Pt(20)
    for texto in ("Informe técnico de ejemplo", "[Nombre del estudiante o integrantes]",
                  "Docente  [Nombre del docente]", "[Ciudad y estado]\n21 de noviembre de 2026"):
        p = doc.add_paragraph(texto)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(18)
    doc.add_page_break()
    indice(doc, "1 Comprobación de continuidad\t3\n1.1 Casos de cálculo\t3\n1.1.1 Relación de cálculo\t3")
    p = doc.add_paragraph("Alcance del informe", "Preliminar")
    p.paragraph_format.space_before = Pt(42)
    doc.add_paragraph("Se presenta una comprobación de continuidad para una conducción de agua "
                      "en régimen permanente. Se comparan tres casos de caudal con la misma área "
                      "de paso para mostrar la relación entre caudal y velocidad media.")
    doc.add_paragraph("Los valores son ilustrativos y no representan una validación del sistema "
                      "de tuberías del proyecto. La comprobación permite identificar la tendencia "
                      "de la velocidad; la selección de la tubería requiere además evaluar pérdidas "
                      "de carga y condiciones de operación.")
    doc.add_page_break()
    doc.add_heading("Comprobación de continuidad", 1)
    doc.add_paragraph("Se conserva el caudal volumétrico a lo largo de un tramo sin derivaciones "
                      "cuando el flujo es permanente y el agua se considera incompresible. "
                      "Para un área de paso constante, la velocidad media aumenta en proporción "
                      "directa al caudal. Esta relación se utiliza para comprobar los casos de cálculo.")
    doc.add_heading("Casos de cálculo", 2)
    p = doc.add_paragraph("La Tabla ")
    referencia(p, "tab_casos")
    p.add_run(" reúne los valores de entrada y las velocidades obtenidas. Se mantienen las "
              "unidades del sistema inglés para facilitar su comparación con el reporte del proyecto.")
    leyenda(doc, "Tabla", "Casos ilustrativos de flujo en una sección constante", "tab_casos")
    tabla_booktabs(doc, ["Caso", "Q (ft³/s)", "A (ft²)", "v (ft/s)"],
                   [("A", "0.0100", "0.0050", "2.00"),
                    ("B", "0.0150", "0.0050", "3.00"),
                    ("C", "0.0200", "0.0050", "4.00")], [4.0, 4.0, 4.0, 4.51], (1, 2, 3))
    doc.add_paragraph("Nota. Datos ilustrativos. El redondeo se aplica solo a los valores mostrados.", "Nota técnica")
    doc.add_heading("Relación de cálculo", 3)
    p = doc.add_paragraph("La ecuación (")
    referencia(p, "eq_continuidad")
    p.add_run(") relaciona el caudal volumétrico Q, el área de paso A y la velocidad media v.")
    ecuacion(doc, "Q = A v", "eq_continuidad")
    doc.add_paragraph("Para el caso B, el cociente de 0.0150 ft³/s entre 0.0050 ft² da una "
                      "velocidad de 3.00 ft/s. Al duplicar el caudal del caso A al C, la velocidad "
                      "también se duplica. El resultado es consistente con la conservación de masa "
                      "bajo las hipótesis indicadas.")
    doc.core_properties.title = "Continuidad en una conducción de agua"
    doc.core_properties.author = ""
    doc.core_properties.subject = "Muestra de formato académico para ingeniería mecánica"
    doc.save(destino)
    return Path(destino)


if __name__ == "__main__":
    print(crear_muestra(Path(__file__).resolve().parent / "muestra.docx"))


# ====================================================================================================
# Extensiones para reportes generados desde Markdown (usadas por proyecto_N/reporte/reporte_docx_pN.py;
# reutilizables). Todas operan sobre un Document ya configurado con configurar().
# ====================================================================================================
import copy
import subprocess
import tempfile
import zipfile
import io

NUMERICO = re.compile(r"^[-+−]?[\d\s.,]*\d(e[-+]?\d+)?\s*(%|psi|psig|ft|gpm)?$", re.I)


def ancho_util(doc):
    s = doc.sections[-1]
    return s.page_width - s.left_margin - s.right_margin


def tabla_md(doc, filas, tam=None):
    """Tabla de tres lineas (booktabs) desde filas de texto; ancho proporcional al contenido, numericas a la derecha."""
    ncols = max(len(f) for f in filas)
    filas = [[c.replace("**", "").strip() for c in f] + [""] * (ncols - len(f)) for f in filas]
    tam = tam or (10 if ncols <= 6 else 9 if ncols <= 9 else 8 if ncols <= 11 else 7)
    cuerpo = filas[1:]
    num = [bool([r[j] for r in cuerpo if r[j]]) and all(NUMERICO.match(r[j]) for r in cuerpo if r[j]) for j in range(ncols)]
    def peso_celda(texto):
        # Los comandos TeX no ocupan ancho impreso: contar sus caracteres
        # reservaba demasiado espacio a Le/D y recortaba productos numéricos K.
        # LibreOffice importa OMML a 12 pt aunque los runs pidan menos; reservar
        # ese ancho conservador mantiene íntegros los resultados en ambos lectores.
        partes = re.split(r"(\$[^$]+\$)", texto)
        ancho = 0
        for parte in partes:
            if parte.startswith("$") and parte.endswith("$"):
                from rutas import PANDOC as pandoc
                nodo = omml_desde_latex(parte[1:-1], pandoc)
                visible = "".join(nodo.itertext())
                ancho += len(visible) * max(1, 12 / tam)
            else:
                ancho += min(len(parte), 24)
        return max(4, ancho)
    pesos = [max(peso_celda(r[j]) for r in filas) + 3 for j in range(ncols)]
    total = ancho_util(doc)
    t = doc.add_table(rows=len(filas), cols=ncols)
    t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    reemplazar(t._tbl.tblPr, bordes_booktabs())
    margins = elemento("w:tblCellMar")
    for lado, valor in (("top", 40), ("bottom", 40), ("left", 70), ("right", 70)):
        margins.append(elemento("w:" + lado, **{"w:w": valor, "w:type": "dxa"}))
    reemplazar(t._tbl.tblPr, margins)
    # Una cifra decimal debe caber completa: no partir 0.02912 entre dos líneas
    # cuando otra celda contiene una sustitución larga y no divisible de OMML.
    minimos = []
    for j in range(ncols):
        numeros = [r[j] for r in cuerpo if re.fullmatch(r"[-+]?\d+(?:\.\d+)?", r[j])]
        minimos.append(int(Pt(max(map(len, numeros)) * tam * 0.5 + 9)) if numeros else 0)
    pendientes = set(range(ncols))
    anchos = [0] * ncols
    disponible = total
    while pendientes:
        suma = sum(pesos[j] for j in pendientes)
        cortas = [j for j in pendientes if disponible * pesos[j] / suma < minimos[j]]
        if not cortas:
            for j in pendientes:
                anchos[j] = int(disponible * pesos[j] / suma)
            break
        for j in cortas:
            anchos[j] = minimos[j]
            disponible -= anchos[j]
            pendientes.remove(j)
    for col, a in zip(t.columns, anchos):
        col.width = a
    for i, datos in enumerate(filas):
        row = t.rows[i]
        reemplazar(row._tr.get_or_add_trPr(), elemento("w:cantSplit"))
        for j, texto in enumerate(datos):
            c = row.cells[j]
            c.width = anchos[j]
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = c.paragraphs[0]
            p.style = "Texto tabla"
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if num[j] else WD_ALIGN_PARAGRAPH.LEFT
            from reporte_docx import inline
            inline(p, texto.replace("\u200b", ""), size=tam, bold=i == 0)
            if i == 0 or (len(filas) <= 22 and i < len(filas) - 1) or (len(filas) > 22 and i < 3):
                # tablas cortas enteras en una p\u00e1gina; en las largas, cabecera y primeras filas juntas
                p.paragraph_format.keep_with_next = True
            if i == 0:
                cb = elemento("w:tcBorders")
                cb.append(elemento("w:bottom", **{"w:val": "single", "w:sz": 4, "w:color": "000000"}))
                reemplazar(c._tc.get_or_add_tcPr(), cb)
        if i == 0:
            reemplazar(row._tr.get_or_add_trPr(), elemento("w:tblHeader", **{"w:val": "true"}))
    return t


_OMML_CACHE = {}


def omml_desde_latex(latex, pandoc):
    """TeX -> copias OMML: str devuelve un nodo; iterable convierte un lote.

    Caché por ejecutable y expresión. Precargar las expresiones de un documento
    requiere un solo proceso Pandoc; insertar copias nunca mueve el original.
    """
    individual = isinstance(latex, str)
    expresiones = [latex] if individual else list(latex)
    # pandoc convierte el espacio negativo "\!" en U+200B dentro del OMML; en Word no aporta nada: se quita en el origen
    expresiones = [s.replace("\u200b", "").replace("\\!", "").strip() for s in expresiones]
    exe = str(Path(pandoc).resolve())
    faltantes = list(dict.fromkeys(s for s in expresiones if (exe, s) not in _OMML_CACHE))
    if faltantes:
        fuente = "\n\n".join("$$" + s + "$$" for s in faltantes) + "\n"
        proc = subprocess.run([exe, "-f", "markdown", "-t", "docx", "-o", "-"],
                              input=fuente.encode("utf-8"), capture_output=True)
        if proc.returncode:
            raise RuntimeError(proc.stderr.decode("utf-8", errors="replace"))
        with zipfile.ZipFile(io.BytesIO(proc.stdout)) as z:
            xml = z.read("word/document.xml")
        from lxml import etree
        raiz = etree.fromstring(xml)
        ns = {"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
        nodos = raiz.findall(".//m:oMath", ns)
        if len(nodos) != len(faltantes):
            raise ValueError("pandoc produjo %d ecuaciones para %d expresiones: %s" %
                             (len(nodos), len(faltantes), proc.stderr.decode("utf-8", errors="replace")))
        _OMML_CACHE.update(((exe, s), copy.deepcopy(n)) for s, n in zip(faltantes, nodos))
    copias = [copy.deepcopy(_OMML_CACHE[(exe, s)]) for s in expresiones]
    return copias[0] if individual else copias


def ecuacion_omml(doc, omml, marcador, cache="1"):
    """Ecuacion centrada con numero (SEQ) entre parentesis a la derecha; omml = elemento m:oMath."""
    p = doc.add_paragraph(style="Ecuación")
    f = p.paragraph_format
    f.space_before, f.space_after = Pt(8), Pt(8)
    f.keep_together = True
    ancho = ancho_util(doc)
    f.tab_stops.clear_all()
    f.tab_stops.add_tab_stop(int(ancho / 2), WD_TAB_ALIGNMENT.CENTER)
    f.tab_stops.add_tab_stop(ancho, WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    p._p.append(omml)
    p.add_run("\t(")
    secuencia(p, "Ecuacion", marcador, cache)
    p.add_run(")")
    return p


def cubierta(doc, institucion, facultad, titulo, centrados, integrantes, cierre, imagen=None):
    """Portada sobria: institucion y facultad arriba, titulo (estilo Title), datos de la asignatura, integrantes."""
    p = doc.add_paragraph(institucion, "Preliminar")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(12)
    p = doc.add_paragraph(facultad)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph(titulo, "Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(120)
    p.paragraph_format.space_after = Pt(24)
    for t in centrados:
        p = doc.add_paragraph(t)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(6)
    if imagen:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(18)
        p.add_run().add_picture(str(imagen), height=Cm(10.5))
    for k, t in enumerate(integrantes):
        p = doc.add_paragraph(t)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        if k == 0:
            p.paragraph_format.space_before = Pt(90)
    for k, t in enumerate(cierre):
        p = doc.add_paragraph(t)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        if k == 0:
            p.paragraph_format.space_before = Pt(40)
    doc.add_page_break()


def titulo_sin_numero(par):
    """Quita la numeracion multinivel de un encabezado (anexos)."""
    ppr = par._p.get_or_add_pPr()
    numpr = ppr.get_or_add_numPr()
    for h in list(numpr):
        numpr.remove(h)
    numpr.append(elemento("w:ilvl", **{"w:val": 0}))
    numpr.append(elemento("w:numId", **{"w:val": 0}))


def secciones_con_pie(doc):
    """Las secciones nuevas (planos, paisaje) no deben heredar 'primera pagina distinta': conservan pie con folio."""
    for s in doc.sections[1:]:
        s.different_first_page_header_footer = False
