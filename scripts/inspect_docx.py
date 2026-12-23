#!/usr/bin/env python3
"""docx 体检：在交付前找出常见的空洞与排版隐患。

用法:
    python inspect_docx.py out.docx [--print]

输出是分级的提示，[!] 表示可能被读者注意到的问题。
"""

import sys

from docx import Document
from docx.oxml.ns import qn


def has_child(el, tag):
    return el.find(qn(tag)) is not None


def para_text(p):
    return p.text.strip()



def check_print(doc):
    """Inspect actual font/color overrides in used styles and runs, including tables."""
    from collections import Counter
    defects = Counter()
    def gray(v):
        return v in (None,"auto") or (len(v)==6 and v[:2]==v[2:4]==v[4:])
    def val(el,tag,attr="val"):
        node=el.find(qn("w:"+tag)) if el is not None else None
        return node.get(qn("w:"+attr)) if node is not None else None
    def inherited(pp,run,key):
        cascade=[run._r.rPr]
        for style in (run.style,pp.style):
            while style is not None:
                cascade.append(style.element.rPr)
                style=style.base_style
        for pr in cascade:
            match=val(pr,*key)
            if match is not None:
                return match
    for part in doc.part.package.parts:
        if part.partname.startswith(("/word/document.xml","/word/header","/word/footer")) and hasattr(part,"element"):
            for node in part.element.iter():
                if node.tag==qn("w:color") and not gray(node.get(qn("w:val"))):
                    defects["彩色文字"]+=1
                if node.tag==qn("w:shd") and not gray(node.get(qn("w:fill"))):
                    defects["彩色底纹"]+=1
                if not gray(node.get(qn("w:color"))):
                    defects["彩色边线或图案"]+=1
    specs={"Heading 1":("黑体",32,520),"Heading 2":("黑体",28,520),"Heading 3":("宋体",24,520)}
    for name,(east,sz,ln) in {**specs,"Normal":("宋体",24,440)}.items():
        if name not in doc.styles:
            continue
        st=doc.styles[name]
        if name!="Normal" and not any(p.style==st for p in doc.paragraphs):
            continue
        pr=st.element.rPr
        if not gray(val(pr,"color")):
            defects[name+" 样式有彩色文字"]+=1
        if name=="Normal" and (val(pr,"rFonts","eastAsia")!=east or val(pr,"sz")!=str(sz) or val(pr,"rFonts","ascii")!="Times New Roman"):
            defects["正文默认字体或字号偏离样本"]+=1
        if val(st.element.pPr,"spacing","line")!=str(ln) or val(st.element.pPr,"spacing","lineRule")!="exact":
            defects[name+" 固定行距偏离样本"]+=1
    for p in doc.paragraphs:
        if p.style.name in specs:
            east,sz,_=specs[p.style.name]
            for r in p.runs:
                if r.text.strip() and (inherited(p,r,("rFonts","eastAsia"))!=east or inherited(p,r,("sz",))!=str(sz)):
                    defects["标题字体或字号偏离样本"]+=1
                    break
    for tab in doc.tables:
        if any(x.get(qn("w:fill")) not in (None,"auto","FFFFFF","ffffff") for x in tab._tbl.iter(qn("w:shd"))):
            defects["表格含底色"]+=1
    for sec in doc.sections:
        dims=[sec.page_width,sec.page_height,sec.left_margin,sec.right_margin,sec.top_margin,sec.bottom_margin]
        if any(x is None or abs(x.cm-y)>.04 for x,y in zip(dims,[21,29.7,3.17,3.17,2.54,2.54])):
            defects["纸张或页边距偏离样本"]+=1
    for key,count in defects.items():
        print("[排版] %s，%s 处" % (key,count))
    if not defects:
        print("黑白版式检查通过。仍须复核导出的页面。")
    return bool(defects)


def check(path, print_style=False):
    issues = []
    try:
        doc = Document(path)
    except Exception as e:
        print("[X] 无法打开: %s" % e)
        return 1

    paras = doc.paragraphs
    tables = doc.tables
    shapes = doc.inline_shapes

    print("文件: %s" % path)
    print("段落 %d | 表格 %d | 内嵌图 %d | 节 %d" %
          (len(paras), len(tables), len(shapes), len(doc.sections)))

    # 1. 中文字体是否落到 eastAsia
    normal = doc.styles["Normal"]
    rf = normal.element.rPr.rFonts if normal.element.rPr is not None else None
    ea = rf.get(qn("w:eastAsia")) if rf is not None else None
    if not ea:
        issues.append("[!] Normal 样式未设置 eastAsia 中文字体，正文可能回落到默认字体")
    else:
        print("Normal 中文字体: %s" % ea)

    # 2. 标题是否用内建样式（决定目录能否生成）
    heads = {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}
    fake_heads = 0
    for p in paras:
        name = p.style.name if p.style is not None else ""
        if name in heads:
            heads[name] += 1
        elif para_text(p) and para_text(p)[0] in "一二三四五六七八九十" and len(para_text(p)) < 30:
            if p.runs and p.runs[0].font.bold and not name.startswith("Heading"):
                fake_heads += 1
    print("标题统计: 一级 %d / 二级 %d / 三级 %d" % (heads["Heading 1"], heads["Heading 2"], heads["Heading 3"]))
    if heads["Heading 1"] == 0:
        issues.append("[!] 没有使用 Heading 1 样式，目录域将为空")
    if fake_heads > 2:
        issues.append("[!] 发现 %d 处疑似手工加粗的假标题，目录抓不到" % fake_heads)

    # 3. 图片段落是否 keepNext（防止图与题注分页）
    img_paras = 0
    orphan_imgs = 0
    for p in paras:
        drawing = p._p.findall(".//" + qn("w:drawing"))
        if not drawing:
            continue
        img_paras += 1
        pPr = p._p.pPr
        if pPr is None or not has_child(pPr, "w:keepNext"):
            orphan_imgs += 1
    if orphan_imgs:
        issues.append("[!] %d/%d 个图片段落未设 keepNext，图与题注可能被分到两页" % (orphan_imgs, img_paras))

    # 4. 连续空段落
    run_empty = 0
    worst = 0
    for p in paras:
        if not para_text(p):
            run_empty += 1
            worst = max(worst, run_empty)
        else:
            run_empty = 0
    if worst >= 4:
        issues.append("[!] 出现连续 %d 个空段落，多半是在用空行凑版式，换分页符或段前段后距" % worst)

    # 5. 空表格 / 单元格全空的表
    for i, t in enumerate(tables, 1):
        filled = sum(1 for row in t.rows for c in row.cells if c.text.strip())
        if filled == 0:
            issues.append("[!] 第 %d 个表格所有单元格为空" % i)

    # 6. 表格是否贴边（缺 tblCellMar）
    for i, t in enumerate(tables, 1):
        if t._tbl.tblPr is None or not has_child(t._tbl.tblPr, "w:tblCellMar"):
            issues.append("[·] 第 %d 个表格未设内边距，文字可能贴边框" % i)

    # 7. 域代码检查（目录在正文，页码在页脚，位置不同）
    has_toc = "TOC" in doc.element.xml
    has_page = False
    for sec in doc.sections:
        for footer in (sec.footer, sec.first_page_footer, sec.even_page_footer):
            try:
                if "PAGE" in footer._element.xml:
                    has_page = True
                    break
            except Exception:
                pass
    print("目录域: %s | 页码域: %s" % ("有" if has_toc else "无", "有" if has_page else "无"))
    if not has_page:
        issues.append("[·] 未发现 PAGE 域，页码可能是手打的数字")
    if not has_toc:
        issues.append("[·] 未发现 TOC 域，文档没有自动目录")

    print("")
    if issues:
        print("发现 %d 处需要确认：" % len(issues))
        for s in issues:
            print("  " + s)
    else:
        print("未发现明显问题。仍建议导出 PDF 逐页确认视觉效果。")
    return 2 if print_style and check_print(doc) else 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    sys.exit(check(sys.argv[1], "--print" in sys.argv[2:]))
