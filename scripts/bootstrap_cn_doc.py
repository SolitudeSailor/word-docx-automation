#!/usr/bin/env python3
"""生成符合中文排版规范的 docx 骨架。

解决三件事：中文字体回落、首行缩进用字符单位、图表与题注不分页。

可作为模块导入:
    import sys; sys.path.insert(0, r'...\\scripts')
    from bootstrap_cn_doc import new_doc, h1, h2, body, figure, three_line_table

也可直接运行生成示例:
    python bootstrap_cn_doc.py demo.docx
"""

import os
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

CN_BODY = "宋体"
CN_HEAD = "黑体"
EN_FONT = "Times New Roman"
BODY_PT = 12
LINE_PT = 22


def _rpr_fonts(el):
    rPr = el.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        rFonts.attrib.pop(qn("w:"+key), None)
    rFonts.set(qn("w:cs"), EN_FONT)
    return rFonts


def set_run_font(run, cn=CN_BODY, en=EN_FONT, size=BODY_PT, bold=None):
    rFonts = _rpr_fonts(run._element)
    rFonts.set(qn("w:ascii"), en)
    rFonts.set(qn("w:hAnsi"), en)
    rFonts.set(qn("w:eastAsia"), cn)
    rFonts.set(qn("w:cs"), en)
    run.font.color.rgb = _rgb(0, 0, 0)
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold


def _set_ind(pPr, first_line_chars=200, left_chars=0):
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(first_line_chars))
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:leftChars"), str(left_chars))
    ind.set(qn("w:left"), "0")


def clear_indent(p):
    _set_ind(p._p.get_or_add_pPr(), 0, 0)


def set_keep_next(p):
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("w:keepNext")) is None:
        pPr.append(parse_xml(r"<w:keepNext %s/>" % nsdecls("w")))


def setup_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.size = Pt(BODY_PT)
    normal.font.color.rgb = _rgb(0, 0, 0)
    rFonts = _rpr_fonts(normal.element)
    rFonts.set(qn("w:ascii"), EN_FONT)
    rFonts.set(qn("w:hAnsi"), EN_FONT)
    rFonts.set(qn("w:eastAsia"), CN_BODY)
    for name in ("Title", "Subtitle", "Caption"):
        st = doc.styles[name]
        rf = _rpr_fonts(st.element)
        for slot in ("ascii", "hAnsi"):
            rf.set(qn("w:"+slot), EN_FONT)
        rf.set(qn("w:eastAsia"), CN_HEAD if name=="Title" else CN_BODY)
        st.font.color.rgb = _rgb(0, 0, 0)
        st.font.size = Pt({"Title":30, "Subtitle":12, "Caption":10.5}[name])
        st.font.bold = name != "Subtitle"
        st.font.italic = False
        pr = st.element.get_or_add_pPr()
        for border in pr.findall(qn("w:pBdr")):
            pr.remove(border)
        _set_ind(pr, 0)
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        st.paragraph_format.line_spacing = Pt(37.5 if name=="Title" else 18)
    pf = normal.paragraph_format
    pf.line_spacing = Pt(LINE_PT)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _set_ind(normal.element.get_or_add_pPr(), 200)

    specs = {
        "Heading 1": (CN_HEAD, 16, 22, 10, 0),
        "Heading 2": (CN_HEAD, 14, 14, 6, 0),
        "Heading 3": (CN_BODY, 12, 8, 4, 0),
    }
    for name, (cn, size, before, after, left) in specs.items():
        st = doc.styles[name]
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.italic = False
        st.font.color.rgb = _rgb(0, 0, 0)
        rf = _rpr_fonts(st.element)
        rf.set(qn("w:ascii"), EN_FONT)
        rf.set(qn("w:hAnsi"), EN_FONT)
        rf.set(qn("w:eastAsia"), cn)
        pf = st.paragraph_format
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = Pt(26)
        pf.keep_with_next = True
        pf.keep_together = True
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _set_ind(st.element.get_or_add_pPr(), 0, left)


def _rgb(r, g, b):
    from docx.shared import RGBColor
    return RGBColor(r, g, b)


def setup_page(doc):
    s = doc.sections[0]
    s.page_width = Cm(21.0)
    s.page_height = Cm(29.7)
    s.top_margin = Cm(2.54)
    s.bottom_margin = Cm(2.54)
    s.left_margin = Cm(3.17)
    s.right_margin = Cm(3.17)
    s.header_distance = Cm(1.5)
    s.footer_distance = Cm(1.6)
    return s


def add_page_number(section, cn=CN_BODY, size=10.5):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    clear_indent(p)
    run = p.add_run()
    for tag, attr, text in (
        ("w:fldChar", "begin", None),
        ("w:instrText", None, " PAGE "),
        ("w:fldChar", "separate", None),
        ("w:t", None, "1"),
        ("w:fldChar", "end", None),
    ):
        el = OxmlElement(tag)
        if attr:
            el.set(qn("w:fldCharType"), attr)
        if text is not None:
            if tag == "w:instrText":
                el.set(qn("xml:space"), "preserve")
            el.text = text
        run._r.append(el)
    set_run_font(run, cn=cn, size=size)


def new_doc(page_number=True):
    doc = Document()
    setup_styles(doc)
    sec = setup_page(doc)
    if page_number:
        add_page_number(sec)
    return doc


def h1(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    run = p.add_run(text)
    set_run_font(run, cn=CN_HEAD, size=16, bold=True)
    return p


def h2(doc, text):
    p = doc.add_paragraph(style="Heading 2")
    run = p.add_run(text)
    set_run_font(run, cn=CN_HEAD, size=14, bold=True)
    return p


def h3(doc, text):
    p = doc.add_paragraph(style="Heading 3")
    run = p.add_run(text)
    set_run_font(run, cn=CN_BODY, size=12, bold=True)
    return p


def body(doc, text, indent=True):
    p = doc.add_paragraph()
    if not indent:
        clear_indent(p)
    run = p.add_run(text)
    set_run_font(run)
    return p


def code(doc, text):
    """等宽代码块，五号字，单倍行距，无缩进。"""
    p = doc.add_paragraph()
    clear_indent(p)
    pf = p.paragraph_format
    pf.line_spacing = 1.25
    pf.space_before = Pt(3)
    pf.space_after = Pt(3)
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    set_run_font(run, cn=CN_BODY, en="Consolas", size=10.5)
    return p


def figure(doc, img, caption, width_cm=14.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    clear_indent(p)
    p.paragraph_format.line_spacing = 1.0
    set_keep_next(p)
    p.add_run().add_picture(img, width=Cm(width_cm))

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    clear_indent(cap)
    cap.paragraph_format.line_spacing = 1.0
    cap.paragraph_format.space_before = Pt(4)
    cap.paragraph_format.space_after = Pt(4)
    set_run_font(cap.add_run(caption), size=10.5, bold=True)
    return p


def three_line_table(doc, header, rows, caption=None, widths_cm=None, font_pt=10.5, left_cols=(), bold_rows=()):
    if caption:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        clear_indent(cap)
        cap.paragraph_format.line_spacing = 1.0
        cap.paragraph_format.space_before = Pt(8)
        cap.paragraph_format.space_after = Pt(4)
        set_run_font(cap.add_run(caption), size=10.5, bold=True)
        set_keep_next(cap)

    ncol = len(header)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncol)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tblPr = tbl._tbl.tblPr
    tblPr.append(parse_xml(
        r"<w:tblBorders %s>"
        r'<w:top w:val="single" w:sz="12" w:color="000000"/>'
        r'<w:bottom w:val="single" w:sz="12" w:color="000000"/>'
        r'<w:left w:val="none" w:sz="0"/>'
        r'<w:right w:val="none" w:sz="0"/>'
        r'<w:insideH w:val="none" w:sz="0"/>'
        r'<w:insideV w:val="none" w:sz="0"/>'
        r"</w:tblBorders>" % nsdecls("w")
    ))
    tblPr.append(parse_xml(
        r"<w:tblCellMar %s>"
        r'<w:top w:w="30" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/>'
        r'<w:left w:w="85" w:type="dxa"/><w:right w:w="85" w:type="dxa"/>'
        r"</w:tblCellMar>" % nsdecls("w")
    ))

    if widths_cm:
        for i, w in enumerate(widths_cm):
            tbl.columns[i].width = Cm(w)
            for row in tbl.rows:
                row.cells[i].width = Cm(w)

    for r_idx, values in enumerate([header] + rows):
        row = tbl.rows[r_idx]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(r"<w:cantSplit %s/>" % nsdecls("w")))
        if r_idx == 0:
            trPr.append(parse_xml(r"<w:tblHeader %s/>" % nsdecls("w")))
        for c_idx, val in enumerate(values):
            cell = row.cells[c_idx]
            p = cell.paragraphs[0]
            p.alignment = (WD_ALIGN_PARAGRAPH.LEFT if r_idx and c_idx in left_cols
                           else WD_ALIGN_PARAGRAPH.CENTER)
            if not r_idx:
                set_keep_next(p)
            clear_indent(p)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            set_run_font(p.add_run(str(val)), size=font_pt, bold=(r_idx == 0 or r_idx in bold_rows))
            if r_idx == 0:
                cell._tc.get_or_add_tcPr().append(parse_xml(
                    r'<w:tcBorders %s><w:bottom w:val="single" w:sz="6" w:color="000000"/>'
                    r"</w:tcBorders>" % nsdecls("w")
                ))
    return tbl



def lead(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(text), cn="楷体")
    return p


def note(doc, text):
    """Optional restrained note, for important caveats only."""
    p = doc.add_paragraph()
    pr = p._p.get_or_add_pPr()
    pr.append(parse_xml('<w:pBdr %s><w:left w:val="single" w:sz="18" w:space="8" w:color="000000"/></w:pBdr>' % nsdecls("w")))
    pr.append(parse_xml('<w:shd %s w:val="clear" w:fill="F2F2F2"/>' % nsdecls("w")))
    pf = p.paragraph_format
    pf.left_indent = Pt(10)
    pf.space_before, pf.space_after, pf.line_spacing = Pt(6), Pt(8), Pt(20)
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_run_font(p.add_run(text), size=10.5)
    return p


def _center(doc, text, size, before=0, after=0, cn=CN_HEAD, bold=True):
    p = doc.add_paragraph()
    clear_indent(p)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.line_spacing = Pt(max(size*1.35, 16.2) if size<30 else 37.5)
    set_run_font(p.add_run(text), cn=cn, size=size, bold=bold)
    return p


def _report_section(doc, left, right, fmt):
    from docx.enum.text import WD_TAB_ALIGNMENT
    s = doc.add_section(WD_SECTION.NEW_PAGE)
    s.header.is_linked_to_previous = False
    s.footer.is_linked_to_previous = False
    num = s._sectPr.find(qn("w:pgNumType"))
    if num is None:
        num = OxmlElement("w:pgNumType")
        s._sectPr.insert_element_before(num, "w:cols", "w:docGrid")
    num.set(qn("w:fmt"), fmt)
    num.set(qn("w:start"), "1")
    if left or right:
        p = s.header.paragraphs[0]
        p.style = "Normal"
        clear_indent(p)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p._p.get_or_add_pPr().insert(0,parse_xml('<w:pBdr %s><w:bottom w:val="single" w:sz="4" w:space="4" w:color="808080"/></w:pBdr>' % nsdecls("w")))
        p.paragraph_format.line_spacing = Pt(14)
        p.paragraph_format.tab_stops.add_tab_stop(Pt((s.page_width-s.left_margin-s.right_margin)/12700-1), WD_TAB_ALIGNMENT.RIGHT)
        run=p.add_run(left + ("\t"+right if right else ""))
        set_run_font(run, size=9)
        run.font.color.rgb = _rgb(102,102,102)
    add_page_number(s)
    return s


def new_report(title, *, label="", subtitle="", meta="", header="", right="",
               roster=None, overview=None, date="", toc=True, toc_note=None):
    """Create front matter and return a document ready for body headings.
    roster is a dict of three_line_table arguments. overview is a (heading,text) pair. toc_note is an optional (heading,paragraphs) pair.
    Refresh TOC in a typesetting application before delivering.
    """
    from docx.enum.style import WD_STYLE_TYPE
    doc = new_doc(page_number=False)
    doc.core_properties.title = title.replace("\n", "")
    if label:
        _center(doc, label, 12, 24)
    for i, line in enumerate(title.splitlines()):
        title_p = _center(doc, line, 30, (58 if label else 72) if not i else 6)
        title_p.style = "Title"
    if subtitle:
        _center(doc, subtitle, 12, 20, cn=CN_BODY, bold=False)
    if meta:
        _center(doc, meta, 12, 32, 6, CN_BODY, False)
    if roster:
        three_line_table(doc, **roster)
    if overview:
        _center(doc, overview[0], 12, 30, 4)
        body(doc, overview[1])
    if date:
        _center(doc, date, 14, 48, bold=False)
    left = header or title.replace("\n", "")
    if toc:
        s = _report_section(doc, left, right, "upperRoman")
        _center(doc, "目　　录", 16, after=18)
        st = doc.styles["TOC 1"] if "TOC 1" in doc.styles else doc.styles.add_style("TOC 1", WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles["Normal"]
        _set_ind(st.element.get_or_add_pPr(), 0)
        st.font.color.rgb = _rgb(0,0,0)
        p=doc.add_paragraph(style=st)
        for kind in ("begin", "separate", "end"):
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), kind)
            p.add_run()._r.append(fld)
            if kind == "begin":
                ins=OxmlElement("w:instrText")
                ins.set(qn("xml:space"), "preserve")
                ins.text = ' TOC \\o "1-1" \\h \\z \\u '
                p.add_run()._r.append(ins)
        if toc_note:
            h2(doc,toc_note[0])
            for paragraph in toc_note[1]:
                body(doc,paragraph)
    _report_section(doc, left, right, "decimal")
    return doc


def demo(path):
    doc = new_doc()
    h1(doc, "一、示例章节")
    body(doc, "这是正文段落，宋体小四，两端对齐，首行缩进两字符，固定行距二十二磅。"
              "英文与数字使用 Times New Roman。")
    h2(doc, "1.1 二级标题")
    body(doc, "二级标题用黑体四号，不缩进，段前十四磅，段后六磅。")
    h3(doc, "1.1.1 三级标题")
    body(doc, "三级标题宋体小四加粗。")
    code(doc, "for (i = 0; i < 8; i++) {\n    P0DIR |= 0x01;\n}")
    three_line_table(
        doc,
        ["参数", "取值", "说明"],
        [["波特率", "115200", "8N1，无流控"],
         ["时钟", "32 MHz", "系统主频"]],
        caption="表 1  串口参数配置",
        widths_cm=[3.5, 3.5, 7.0],
    )
    h1(doc, "二、图表规范")
    body(doc, "图片宽度按栏宽计算，A4 减去左右边距约 14.6cm，取 14cm 安全。")
    doc.save(path)
    print("saved", path)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "demo.docx"
    demo(os.path.abspath(out))
