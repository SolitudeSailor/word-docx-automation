# 图表生产流水线：HTML → 截图 → 插入文档

文档里的示意图、流程图、拓扑图，用代码在 Word 里拼形状对象是自找麻烦：定位靠绝对坐标、缩放后错位、跨版本渲染不一致。用 HTML/SVG 画完截图插入，稳定得多。

## 为什么用 HTML/SVG

- 排版引擎帮你处理文字换行、居中、对齐
- 改一个数字就能重画，不用在 Word 里拖动
- 输出是位图，不会因打开软件不同而变形
- 可以先在浏览器里看效果，再决定要不要插进文档

## 截图命令

Windows 上 Edge 一定有，路径通常在 `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe`。

```bash
msedge.exe --headless=new --disable-gpu --hide-scrollbars \
  --force-device-scale-factor=2 \
  --window-size=1200,1300 \
  --screenshot="C:\out\fig.png" \
  "file:///C:/proj/fig.html"
```

要点：

- `--headless=new` 新版无头模式，老版 `--headless` 在新版 Edge 上已废弃
- `--force-device-scale-factor=2` 输出 2 倍像素（更清晰），**但不改变排版尺寸**，CSS 像素数不变
- `--window-size` 必须大于内容实际尺寸，否则会被裁切。宁可开大再裁白边
- `--hide-scrollbars` 避免右边缘出现滚动条痕迹
- 路径用 `file:///` 协议，Windows 盘符写成 `file:///C:/...`

## 字号倒推：先算再画

这是最容易返工的一步。画的时候字看着挺大，插进 A4 就变成蚂蚁。

**换算公式**：

```
最终打印字号(pt) ≈ 字号(px) × 28.35 × 插入宽度(cm) ÷ 画布宽度(px)
```

反推：

```
字号(px) = 目标pt × 画布宽度(px) ÷ (28.35 × 插入宽度cm)
```

常用场景查表（插入宽度 14cm）：

| 画布宽度 | 想要 8pt | 想要 9pt | 想要 10pt |
|---|---|---|---|
| 1000px | 20px | 23px | 25px |
| 1200px | 24px | 27px | 30px |
| 1400px | 28px | 31px | 35px |

**经验值**：画布压到 1000-1200px，正文字号 20-22px，插 14cm 宽，出图约 8-9pt，打印清晰可读。低于 7pt 就糊了。

画布越小、字号相对越大，是这个游戏的核心。不要用 2400px 大画布配 16px 字。

## 裁白边

无头截图会把整个 window 尺寸都截下来，四周大量空白。不裁的话插进文档会有莫名留白。

```python
from PIL import Image, ImageChops

def trim(path_in, path_out, pad=12):
    im = Image.open(path_in).convert('RGB')
    bg = Image.new('RGB', im.size, (255, 255, 255))
    diff = ImageChops.difference(im, bg)
    bbox = diff.getbbox()
    if bbox:
        l, t, r, b = bbox
        l, t = max(0, l - pad), max(0, t - pad)
        r, b = min(im.width, r + pad), min(im.height, b + pad)
        im.crop((l, t, r, b)).save(path_out)
```

`pad` 留 12px 保证边缘不贴死。

## 绘制避坑清单

画完必须看图，下面这些肉眼一秒能发现：

1. **文字溢出方框** —— 中文一字约等于一个字号宽。框宽 ≥ 最长行字数 × 字号 + 48px 才安全
2. **箭头穿过方框** —— 用正交折线（先竖后横），不要斜线直奔目标
3. **判断菱形的两个分支挤在同一边** —— "是"走一侧，"否"走另一侧，标签要标出来
4. **连线上有文字时压线** —— 给标签加白色描边或改成竖排放在线旁
5. **节点重叠** —— 同层节点间距至少 60px
6. **整体不对称** —— 主流程走中线，分支在两侧对称展开

## SVG 生成的组织方式

用 JS 在浏览器里拼 SVG 字符串比手写一大坨标签好维护：

```javascript
const nodes = [
  {id:'a', type:'proc', x:400, y:100, w:200, h:56, lines:['初始化']},
  {id:'b', type:'cond', x:400, y:220, w:220, h:90, lines:['收到数据？']},
];
const edges = [
  {a:'a', b:'b', label:'是'},
];
```

先定义节点数组和边数组，再循环生成 `<rect>` 和 `<path>`。改布局只动坐标数字。

箭头用 marker：

```svg
<defs>
  <marker id="ar" viewBox="0 0 10 10" refX="8" refY="5"
    markerWidth="7" markerHeight="7" orient="auto-start-reverse">
    <path d="M2 1L8 5L2 9" fill="none" stroke="#33526e"
      stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>
  </marker>
</defs>
```

## 检查流程

1. 截图后先看原图，确认没有排版问题
2. 裁白边
3. 插入文档，导出 PDF
4. **在 PDF 渲染图里再看一次** —— 缩放后的效果才是读者看到的，原图好看不代表插进去好看
