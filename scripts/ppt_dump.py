# -*- coding: utf-8 -*-
"""ppt_dump.py · 把 pptx 某几页的形状结构打出来（名/几何/文字/组合递归/可选字体细节）

用法:
  python3 ppt_dump.py deck.pptx                    # 全部页，形状概要
  python3 ppt_dump.py deck.pptx -p 3,4,5           # 指定页（页号从 1 起）
  python3 ppt_dump.py deck.pptx -p 5 --runs        # 带每个 run 的字号/加粗/颜色/字体
  python3 ppt_dump.py deck.pptx -p 5 --text        # 只打文字（看文案用）
"""
import argparse
import sys

from pptx import Presentation


def color_of(font):
    try:
        c = font.color
        if c is None or c.type is None:
            return None
        if c.type == 1:  # MSO_THEME_COLOR.NOT_THEME_COLOR -> rgb
            return str(c.rgb)
        return "theme%s" % c.theme_color
    except Exception:
        return "?"


def shape_lines(sh, indent=0):
    pre = " " * indent
    g = f"{sh.shape_id:>6} {str(sh.shape_type):<24} {sh.name!r}"
    geo = f"L{sh.left} T{sh.top} W{sh.width} H{sh.height}"
    lines = [f"{pre}{g} {geo}" + (f" rot={sh.rotation}" if getattr(sh, "rotation", 0) else "")]
    if sh.has_text_frame and sh.text_frame.text.strip():
        t = sh.text_frame.text.replace("\n", "⏎")
        lines.append(f"{pre}      txt: {t[:160]}")
    return lines


def walk(shapes, indent=0, runs=False, text_only=False):
    out = []
    for sh in shapes:
        if text_only:
            if sh.has_text_frame and sh.text_frame.text.strip():
                out.append(f"{' ' * indent}{sh.name} | {sh.text_frame.text.replace(chr(10), '⏎')[:200]}")
            if hasattr(sh, "shapes"):
                out += walk(sh.shapes, indent + 2, runs, text_only)
            continue
        out += shape_lines(sh, indent)
        if runs and sh.has_text_frame and sh.text_frame.text.strip():
            for pi, para in enumerate(sh.text_frame.paragraphs):
                for r in para.runs:
                    f = r.font
                    sz = f.size.pt if f.size else None
                    out.append(
                        f"{' ' * (indent + 6)}P{pi} {r.text[:40]!r} sz={sz} b={f.bold} col={color_of(f)} font={f.name}"
                    )
        if hasattr(sh, "shapes"):
            out += walk(sh.shapes, indent + 2, runs, text_only)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("-p", "--pages", default="", help="页号，逗号分隔，从 1 起")
    ap.add_argument("--runs", action="store_true", help="打印 run 级字体/字号/颜色")
    ap.add_argument("--text", action="store_true", help="只打印文字")
    ap.add_argument("--maxlen", type=int, default=160)
    args = ap.parse_args()

    prs = Presentation(args.pptx)
    pages = [int(x) for x in args.pages.split(",") if x.strip()] or list(range(1, len(prs.slides) + 1))
    print(f"deck: {args.pptx}  size={prs.slide_width}x{prs.slide_height}  slides={len(prs.slides)}")
    for pg in pages:
        if pg < 1 or pg > len(prs.slides):
            print(f"!! 页号 {pg} 超出 1..{len(prs.slides)}")
            continue
        s = prs.slides[pg - 1]
        print("=" * 24, f"SLIDE {pg} (idx {pg - 1})  shapes={len(s.shapes)}")
        print("\n".join(walk(s.shapes, 0, args.runs, args.text)))


if __name__ == "__main__":
    sys.exit(main())
