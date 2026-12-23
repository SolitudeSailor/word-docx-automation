#!/usr/bin/env python3
"""HTML 转 PNG 并裁掉白边，用于给 Word 文档生产图表。

用法:
    python shot_html.py fig.html -o fig.png -W 1200 -H 1300
    python shot_html.py fig.html -o fig.png -W 1000 -H 800 --scale 2 --pad 14

字号倒推（插入宽度 14cm 时）:
    字号px = 目标pt * 画布宽度px / (28.35 * 14)
    例：画布 1000px、要 9pt -> 23px
"""

import argparse
import os
import shutil
import subprocess
import sys

EDGE_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files (x86)\Microsoft\EdgeCore\msedge.exe",
]


def find_edge():
    for p in EDGE_CANDIDATES:
        if os.path.isfile(p):
            return p
    for name in ("msedge", "msedge.exe", "chrome", "chrome.exe"):
        hit = shutil.which(name)
        if hit:
            return hit
    for root in (os.environ.get("PROGRAMFILES(X86)", ""), os.environ.get("PROGRAMFILES", "")):
        if not root:
            continue
        for sub in ("Microsoft/Edge/Application/msedge.exe", "Google/Chrome/Application/chrome.exe"):
            p = os.path.join(root, sub)
            if os.path.isfile(p):
                return p
    return None


def shot(html, out, width, height, scale=2, edge=None):
    edge = edge or find_edge()
    if not edge:
        raise RuntimeError("未找到 Edge/Chrome，无法截图")
    if not os.path.isfile(html):
        raise FileNotFoundError(html)

    url = "file:///" + os.path.abspath(html).replace("\\", "/")
    cmd = [
        edge,
        "--headless=new",
        "--disable-gpu",
        "--hide-scrollbars",
        "--disable-extensions",
        "--force-device-scale-factor=%d" % scale,
        "--window-size=%d,%d" % (width, height),
        "--screenshot=" + os.path.abspath(out),
        url,
    ]
    subprocess.run(cmd, check=False, capture_output=True, timeout=120)
    if not os.path.isfile(out):
        raise RuntimeError("截图失败，检查 Edge 输出或页面是否有 JS 报错")
    return out


def trim(path, pad=12):
    """裁掉纯白边。没有 Pillow 时跳过。"""
    try:
        from PIL import Image, ImageChops
    except ImportError:
        return False
    im = Image.open(path).convert("RGB")
    bg = Image.new("RGB", im.size, (255, 255, 255))
    bbox = ImageChops.difference(im, bg).getbbox()
    if not bbox:
        return False
    l, t, r, b = bbox
    l, t = max(0, l - pad), max(0, t - pad)
    r, b = min(im.width, r + pad), min(im.height, b + pad)
    im.crop((l, t, r, b)).save(path)
    return True


def main():
    ap = argparse.ArgumentParser(description="HTML 截图 + 裁白边")
    ap.add_argument("html")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("-W", "--width", type=int, default=1200, help="视口宽度 px，也决定字号比例")
    ap.add_argument("-H", "--height", type=int, default=1300)
    ap.add_argument("-s", "--scale", type=int, default=2, help="像素倍率，不影响排版尺寸")
    ap.add_argument("-p", "--pad", type=int, default=12, help="裁剪后保留的边距 px")
    ap.add_argument("--no-trim", action="store_true")
    a = ap.parse_args()

    out = shot(a.html, a.out, a.width, a.height, a.scale)
    if not a.no_trim:
        ok = trim(out, a.pad)
        print("trim: %s" % ("ok" if ok else "skipped"))
    try:
        from PIL import Image
        w, h = Image.open(out).size
        print("saved %s  %dx%d" % (out, w, h))
    except Exception:
        print("saved %s" % out)


if __name__ == "__main__":
    sys.exit(main())
