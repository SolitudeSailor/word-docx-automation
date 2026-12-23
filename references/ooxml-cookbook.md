# OOXML 与 python-docx 排版速查

生成中文文档时最容易出错的地方，以及正确的写法。

## 1. 中文字体：eastAsia 必须单独设

Word 的字体分四路：`ascii`（西文）、`hAnsi`（西文备选）、`eastAsia`（中文）、`cs`（复杂文种）。只设 `font.name` 只会改 ascii，中文回落到主题默认字体（通常是等线/宋体）。

最可靠的写法，绕过 python-docx 的高层 API：

```python
from docx.oxml.ns import qn

def set_run_font(run, ascii_font='Times New Roman', cn_font='宋体', size_pt=None, bold=None):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), ascii_font)
    rFonts.set(qn('w:hAnsi'), ascii_font)
    rFonts.set(qn('w:eastAsia'), cn_font)
    if size_pt:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
```

样式级同理：

```python
style = doc.styles['Normal']
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
```

注意：样式继承有坑，`rPr` 不存在时会报错，用 `get_or_add_rPr()` 更安全。

## 2. 字号对照

| 中文号 | 磅值 pt | twips（×20） |
|---|---|---|
| 初号 | 42 | 840 |
| 小初 | 36 | 720 |
| 一号 | 26 | 520 |
| 小一 | 24 | 480 |
| 二号 | 22 | 440 |
| 小二 | 18 | 360 |
| 三号 | 16 | 320 |
| 小三 | 15 | 300 |
| 四号 | 14 | 280 |
| 小四 | 12 | 240 |
| 五号 | 10.5 | 210 |
| 小五 | 9 | 180 |

## 3. 段落：缩进与行距

**首行缩进必须用字符单位**，不要用 pt 换算。2 字符 = `firstLineChars="200"`（百分之一字符）。用 pt 的话，换字号后缩进位置就错了。

```python
p.paragraph_format.element.get_or_add_pPr().append(
    parse_xml(r'<w:ind %s w:firstLineChars="200" w:firstLine="0"/>' % nsdecls('w'))
)
```

或直接写 XML 段落属性：

```xml
<w:pPr>
  <w:spacing w:line="560" w:lineRule="exact"/>
  <w:ind w:firstLineChars="200" w:firstLine="0"/>
  <w:jc w:val="both"/>
</w:pPr>
```

**行距的两种规则**：

| 需求 | 写法 |
|---|---|
| 默认固定 22 磅 | `w:line="440" w:lineRule="exact"` |
| 另有要求时固定 28 磅 | `w:line="560" w:lineRule="exact"` |
| 1.5 倍行距 | `w:line="360" w:lineRule="auto"`（240 的倍数） |
| 最小值 | `w:lineRule="atLeast"` |

`w:line` 单位是 twips，1pt = 20 twips。**用 `auto` 时 w:line 不是磅值**，写 560 会变成 2.3 倍行距。

**段前段后**：`w:before` / `w:after`，单位 twips。

## 4. 标题层级

标题必须用内建的 Heading 样式（`Heading 1` / `Heading 2` ...），否则目录域抓不到。改外观时改样式，不要逐段改字体。

```python
h = doc.add_heading('实验目的', level=1)
h.style = doc.styles['Heading 1']
```

若要脱离主题色（默认是蓝色），显式覆盖：

```python
style = doc.styles['Heading 1']
style.font.color.rgb = RGBColor(0, 0, 0)
style.font.size = Pt(15)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
style.paragraph_format.space_before = Pt(12)
style.paragraph_format.space_after = Pt(6)
```

## 5. 三线表

学术文档的标准三线表：顶线、底线各 1.5 磅，表头下横线 0.75 磅，其余全部无框线。

`w:sz` 单位是 **1/8 磅**：1.5 磅 = 12，0.75 磅 = 6。

```xml
<w:tblBorders>
  <w:top w:val="single" w:sz="12" w:color="000000"/>
  <w:bottom w:val="single" w:sz="12" w:color="000000"/>
  <w:left w:val="none" w:sz="0"/>
  <w:right w:val="none" w:sz="0"/>
  <w:insideH w:val="none" w:sz="0"/>
  <w:insideV w:val="none" w:sz="0"/>
</w:tblBorders>
```

表头行的下横线设在单元格上：

```xml
<w:tcBorders>
  <w:bottom w:val="single" w:sz="6" w:color="000000"/>
</w:tcBorders>
```

python-docx 设置：

```python
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

tbl._tbl.tblPr.append(parse_xml(
    r'<w:tblBorders %s>'
    r'<w:top w:val="single" w:sz="12" w:color="000000"/>'
    r'<w:bottom w:val="single" w:sz="12" w:color="000000"/>'
    r'<w:left w:val="none" w:sz="0"/>'
    r'<w:right w:val="none" w:sz="0"/>'
    r'<w:insideH w:val="none" w:sz="0"/>'
    r'<w:insideV w:val="none" w:sz="0"/>'
    r'</w:tblBorders>' % nsdecls('w')
))
```

## 6. 表格内边距

不设的话文字会贴着边框。默认值虽然存在，但被主题覆盖后经常失效，显式写死最稳：

```xml
<w:tblCellMar>
  <w:left w:w="108" w:type="dxa"/>
  <w:right w:w="108" w:type="dxa"/>
  <w:top w:w="40" w:type="dxa"/>
  <w:bottom w:w="40" w:type="dxa"/>
</w:tblCellMar>
```

108 twips ≈ 0.19cm，是 Word 默认的左右页边距一半左右，视觉舒适。

## 7. 图与图名不分页

Word 不会自动把图和它的题注绑在一起。图落在页底时，图名会跑到下一页。

解决：**图片段落加 `keepNext`**，让它在分页时拖着下一段一起走。

```python
pPr = p._p.get_or_add_pPr()
pPr.append(parse_xml(r'<w:keepNext %s/>' % nsdecls('w')))
```

同理：
- 表名段落加 `keepNext`（表名在上，要拖着表格走）
- 图名段落加 `keepLines`（自身不被拆开）

如果整表不想跨页：`<w:trPr><w:cantSplit/></w:trPr>` 设在每行上；表格跨页需重复表头时，把表头行设 `tblHeader`。

## 8. 目录域（TOC）

python-docx 没有 API，必须手写域代码：

```xml
<w:p>
  <w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>
  <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>此处将生成目录，打开后按 F9 更新</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
```

`w:dirty="true"` 让 Word 打开时提示更新。`\o "1-3"` 表示抓 1-3 级标题。

**域本身不会自动算页码**，要么用 COM 调一次 `TablesOfContents(1).Update()`，要么交付时告知用户刷新。

## 9. 页码域（PAGE）

放在页脚段落里：

```xml
<w:p>
  <w:pPr><w:jc w:val="center"/></w:pPr>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>1</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
```

不要手写数字。多一节就全错。

封面不显示页码：`<w:titlePg/>` 加在 sectPr，然后用 `FirstPageFooter`。

## 10. 图片插入

```python
doc.add_picture('fig.png', width=Cm(14))
```

**宽度按栏宽算**，A4 纸 21cm 减去左右各 3.17cm 默认边距 = 14.6cm。图宽 14-15cm 是安全值。

不要同时指定 width 和 height，会拉伸变形。给一个，另一个按比例。

## 11. 分节与分页

- 分页：`<w:br w:type="page"/>`，python-docx 用 `doc.add_page_break()`
- 分节：`doc.add_section(WD_SECTION.NEW_PAGE)`

封面、目录、正文通常要三节，因为页脚页码和页面设置可能不同（比如目录用罗马数字）。

## 12. 校验方法

改完后不要凭感觉，导出 PDF 看：

```bash
soffice --headless --convert-to pdf --outdir ./out in.docx
# 或
python -c "import win32com..." # 见 com-pitfalls.md
```

再转成图片逐页查看。**只有看到图才知道有没有错位。**
