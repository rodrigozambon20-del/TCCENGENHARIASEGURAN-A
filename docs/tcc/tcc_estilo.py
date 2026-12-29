# -*- coding: utf-8 -*-
"""Estilos e utilidades de formatação do TCC (Guia Prático PECE 2025 e
Diretrizes USP 2024), extraídos de gerar_tcc_acidentes.py para reuso."""
import re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.text import WD_COLOR_INDEX
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---------------------------------------------------------------- estilos ----

def _plain_font(style, size, bold, italic=False):
    style.font.name = "Arial"
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts"); rpr.append(rfonts)
    for att in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rfonts.get(qn(att)) is not None:
            del rfonts.attrib[qn(att)]
    for att in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(att), "Arial")
    style.font.color.rgb = RGBColor(0, 0, 0)

def set_base_styles(doc):
    normal = doc.styles["Normal"]
    _plain_font(normal, 12, False)
    pf = normal.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    # Guia Prático: seção primária CAIXA ALTA negrito; secundária CAIXA ALTA
    # sem negrito; terciária caixa baixa negrito; quaternária sem negrito.
    for name, bold in (("Heading 1", True), ("Heading 2", False),
                       ("Heading 3", True), ("Heading 4", False)):
        h = doc.styles[name]
        _plain_font(h, 12, bold)
        hp = h.paragraph_format
        hp.space_before = Pt(18)
        hp.space_after = Pt(18)
        hp.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        hp.keep_with_next = True
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap = doc.styles["Caption"]
    _plain_font(cap, 10, False)
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    cap.paragraph_format.space_before = Pt(12)
    cap.paragraph_format.space_after = Pt(4)
    cap.paragraph_format.keep_with_next = True

def update_fields_on_open(doc):
    """Faz o Word oferecer a atualização de sumário e listas ao abrir."""
    settings = doc.settings.element
    el = OxmlElement("w:updateFields"); el.set(qn("w:val"), "true")
    settings.append(el)

# ---------------------------------------------------------------- seções -----

def set_margins(sec):
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.left_margin = Cm(3), Cm(3)
    sec.bottom_margin, sec.right_margin = Cm(2), Cm(2)

def new_section(doc, restart_at=None):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_margins(sec)
    sec.header.is_linked_to_previous = False
    inherited = sec._sectPr.find(qn("w:pgNumType"))
    if inherited is not None:
        sec._sectPr.remove(inherited)
    if restart_at is not None:
        pg = OxmlElement("w:pgNumType"); pg.set(qn("w:start"), str(restart_at))
        cols = sec._sectPr.find(qn("w:cols"))
        if cols is not None:
            cols.addprevious(pg)
        else:
            sec._sectPr.append(pg)
    return sec

def page_number_header(sec):
    """Número no canto superior direito, fonte menor (Diretrizes USP 2.2.2)."""
    p = sec.header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run(); run.font.size = Pt(10)
    for el, attrs, text in (
        ("w:fldChar", {"w:fldCharType": "begin"}, None),
        ("w:instrText", {"xml:space": "preserve"}, "PAGE"),
        ("w:fldChar", {"w:fldCharType": "end"}, None),
    ):
        node = OxmlElement(el)
        for k, v in attrs.items():
            node.set(qn(k), v)
        if text:
            node.text = text
        run._r.append(node)

# ---------------------------------------------------------------- texto ------

def _runs(p, text, size=None):
    """Texto com **negrito** e [PREENCHER: ...] realçado em amarelo."""
    for chunk in re.split(r"(\*\*.+?\*\*|\[PREENCHER[^\]]*\])", text):
        if not chunk:
            continue
        if chunk.startswith("**"):
            r = p.add_run(chunk[2:-2]); r.bold = True
        elif chunk.startswith("[PREENCHER"):
            r = p.add_run(chunk); r.bold = True
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            r = p.add_run(chunk)
        if size:
            r.font.size = Pt(size)

def center(doc, text, bold=False, size=12, space_after=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(space_after)
    _runs(p, f"**{text}**" if bold and text else text, size)
    return p

def blank(doc, n=1):
    for _ in range(n):
        doc.add_paragraph()

def body(doc, text, indent=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.25)
    _runs(p, text)
    return p

def alineas(doc, items):
    """Alíneas ABNT: a), b)... terminadas em ';' e a última em '.'."""
    for i, item in enumerate(items):
        end = "." if i == len(items) - 1 else ";"
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(1.25)
        p.paragraph_format.first_line_indent = Cm(-0.6)
        _runs(p, f"{chr(97 + i)}) {item}{end}")

def ref(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_after = Pt(12)
    _runs(p, text)

def pretextual_title(doc, text):
    """Títulos sem indicativo numérico: centralizados, fora do sumário."""
    center(doc, text, bold=True, space_after=18)

def h1(doc, t):
    doc.add_heading(t.upper(), level=1)

def h1_center(doc, t):
    """Pós-textuais (referências, apêndices): centralizados, no sumário."""
    h = doc.add_heading(t.upper(), level=1)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER

def h2(doc, t):
    doc.add_heading(t.upper(), level=2)

def h3(doc, t):
    doc.add_heading(t, level=3)

def _field(p, instr, cached):
    run = p.add_run()
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    i = OxmlElement("w:instrText"); i.set(qn("xml:space"), "preserve"); i.text = instr
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = cached
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    for el in (b, i, s): run._r.append(el)
    r2 = p.add_run(); r2._r.append(t)
    r3 = p.add_run(); r3._r.append(e)

def list_field(doc, instr, hint):
    p = doc.add_paragraph()
    _field(p, instr, hint)

COUNTERS = {"Figura": 0, "Quadro": 0, "Tabela": 0}

def caption(doc, kind, title):
    """Identificação na parte superior: 'Figura 1 – Título' (Guia Prático)."""
    COUNTERS[kind] += 1
    p = doc.add_paragraph(style="Caption")
    p.add_run(f"{kind} ")
    _field(p, f"SEQ {kind} \\* ARABIC", str(COUNTERS[kind]))
    _runs(p, f" – {title}")

def fonte(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_after = Pt(12)
    _runs(p, "Fonte: " + text, size=10)

def figura(doc, title, placeholder, source):
    caption(doc, "Figura", title)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    _runs(p, f"[PREENCHER: {placeholder}]")
    fonte(doc, source)

def equacao(doc, expr, n):
    """Equação centralizada com numeração entre parênteses à direita."""
    p = doc.add_paragraph()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(8), alignment=1)   # centro
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16), alignment=2)  # direita
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    _runs(p, f"\t{expr}\t({n})")

def _borders(el, spec):
    tag = "w:tblBorders" if el.tag == qn("w:tblPr") else "w:tcBorders"
    node = el.find(qn(tag))
    if node is None:
        node = OxmlElement(tag); el.append(node)
    for side, val in spec.items():
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), val)
        if val != "nil":
            b.set(qn("w:sz"), "8"); b.set(qn("w:color"), "000000")
        node.append(b)

def tabela(doc, kind, title, header, rows, source, widths=None):
    """Quadro: bordas fechadas. Tabela: padrão IBGE, laterais abertas."""
    caption(doc, kind, title)
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    if kind == "Quadro":
        _borders(tblPr, {s: "single" for s in
                         ("top", "left", "bottom", "right", "insideH", "insideV")})
    else:
        _borders(tblPr, {"top": "single", "bottom": "single", "left": "nil",
                         "right": "nil", "insideH": "nil", "insideV": "nil"})
    for r_i, values in enumerate([header] + rows):
        for c_i, val in enumerate(values):
            cell = t.cell(r_i, c_i)
            if widths:
                cell.width = Cm(widths[c_i])
            par = cell.paragraphs[0]
            par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            par.alignment = (WD_ALIGN_PARAGRAPH.CENTER
                             if kind == "Tabela" and c_i > 0
                             else WD_ALIGN_PARAGRAPH.LEFT)
            _runs(par, f"**{val}**" if r_i == 0 else val, size=10)
            if r_i == 0 and kind == "Tabela":
                _borders(cell._tc.get_or_add_tcPr(), {"bottom": "single"})
    fonte(doc, source)

