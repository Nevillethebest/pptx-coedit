# -*- coding: utf-8 -*-
"""detect_overflow.py · 溢出自动反查（渲染后实测，不再只靠肉眼看图）

原理：LibreOffice 把 pptx 转成 PDF 后，逐页取出每个文字 span 的 bbox，把它归给「中心落在其中的
最小有文字形状」的矩形框，比四条边溢出多少 pt。> tol（默认 1.5pt）即报。

用法:
  python3 detect_overflow.py deck.pptx                        # 全本，先转 PDF 再查
  python3 detect_overflow.py deck.pptx -p 5,8,16              # 只查这几页
  python3 detect_overflow.py deck.pptx --pdf /tmp/x.pdf       # 复用已转好的 PDF（render_preview 出的）
  python3 detect_overflow.py deck.pptx --exempt "Subtitle#,文本框_等号,数字_数"
                                                              # 无害项白名单（按形状名，# = 数字通配）
  python3 detect_overflow.py deck.pptx --est                  # 不渲染，用估算器预判（改之前先算）
  python3 detect_overflow.py deck.pptx --json                 # 机器可读
  python3 detect_overflow.py deck.pptx --outdir /tmp/ov --keep-pdf

溢出分三类，先看是真溢出还是无害项再改（详见 references/pitfalls.md「溢出三分法」）：
  1) 真实越界：文字真的超出文本框（改文字/加宽/降字号/调行距）；
  2) 标点悬挂：行末顿号/逗号挂到框外（1-8pt 级）——放宽框宽或删 1-2 个字，别降字号；
  3) 折行末字压进相邻框、行距挤压（行距 1.15 时两行贴着）——调行距或改文案。
退出码：有非豁免越界 → 1。
"""
import argparse
import json
import os
import sys

from pptx import Presentation
from pptx.util import Emu

SKILL_SCRIPTS = os.path.dirname(os.path.abspath(__file__))
if SKILL_SCRIPTS not in sys.path:
    sys.path.insert(0, SKILL_SCRIPTS)


# ---------- 形状矩形（页面坐标，含组合变换） ----------
def iter_text_rects(shapes, aff=(0.0, 0.0, 1.0, 1.0)):
    """产出 (name, x0, y0, x1, y1)（EMU，页面坐标）。aff=(dx,dy,sx,sy)：页面 = d + s * 子坐标。"""
    dx, dy, sx, sy = aff
    for sh in shapes:
        try:
            l, t, w, h = sh.left, sh.top, sh.width, sh.height
        except Exception:
            continue
        if l is None:
            continue
        x0, y0 = dx + l * sx, dy + t * sy
        x1, y1 = x0 + w * sx, y0 + h * sy
        if hasattr(sh, "shapes"):  # 组合：向下递归，子坐标过组变换
            from pptx.oxml.ns import qn
            xf = sh._element.grpSpPr.find(qn("a:xfrm"))
            if xf is None:
                continue
            off, ext = xf.find(qn("a:off")), xf.find(qn("a:ext"))
            cho, che = xf.find(qn("a:chOff")), xf.find(qn("a:chExt"))
            gx, gy = int(off.get("x")), int(off.get("y"))
            gw, gh = int(ext.get("cx")), int(ext.get("cy"))
            cx, cy = int(cho.get("x")), int(cho.get("y"))
            cw, ch = int(che.get("cx")) or 1, int(che.get("cy")) or 1
            nsx, nsy = sx * gw / cw, sy * gh / ch
            ndx, ndy = dx + gx * sx - cx * nsx, dy + gy * sy - cy * nsy
            yield from iter_text_rects(sh.shapes, (ndx, ndy, nsx, nsy))
            continue
        if sh.has_text_frame and sh.text_frame.text.strip():
            yield (sh.name, x0, y0, x1, y1)


def _regex(pattern):
    import re
    parts = [re.escape(p) for p in pattern.split("#")]
    return re.compile("^" + r"\d+".join(parts) + "$")


def is_exempt(name, patterns):
    return any(_regex(p).match(name) for p in patterns)


# ---------- 渲染后实测 ----------
def measure(pptx, pdf, pages=None, tol=1.5, exempt=()):
    import pymupdf
    prs = Presentation(pptx)
    doc = pymupdf.open(pdf)
    findings = []  # (page, name, over_pt, text)
    exempt_hits = []
    for pi, (page, slide) in enumerate(zip(doc, prs.slides), 1):
        if pages and pi not in pages:
            continue
        rects = [((x0 / 12700, y0 / 12700, x1 / 12700, y1 / 12700), n)
                 for n, x0, y0, x1, y1 in iter_text_rects(slide.shapes)]
        worst = {}
        d = page.get_text("dict")
        for b in d["blocks"]:
            for l in b.get("lines", []):
                for s in l["spans"]:
                    t = s["text"].strip()
                    if not t:
                        continue
                    sb = pymupdf.Rect(s["bbox"])
                    cx, cy = (sb.x0 + sb.x1) / 2, (sb.y0 + sb.y1) / 2
                    cand = []
                    for (rx0, ry0, rx1, ry1), n in rects:
                        if rx0 <= cx <= rx1 and ry0 <= cy <= ry1:
                            cand.append((max(1e-6, (rx1 - rx0) * (ry1 - ry0)), n, rx0, ry0, rx1, ry1))
                    if not cand:
                        continue
                    cand.sort()
                    _, name, rx0, ry0, rx1, ry1 = cand[0]
                    over = max(rx0 - sb.x0, sb.x1 - rx1, ry0 - sb.y0, sb.y1 - ry1)
                    if over > tol:
                        if over > worst.get(name, (0, ""))[0]:
                            worst[name] = (round(over, 1), t[:24])
        for name, (over, txt) in worst.items():
            if is_exempt(name, exempt):
                exempt_hits.append((pi, name, over))
            else:
                findings.append((pi, name, over, txt))
    return findings, exempt_hits


# ---------- 估算器（不渲染预判） ----------
def _char_w(ch, sz):
    # 渲染实测偏宽 ~6% 的余量：CJK 1.06 / ASCII 0.57 / 空格 0.33
    return sz * (0.33 if ch == " " else (0.57 if ord(ch) < 128 else 1.06))


def _para_pitch_pt(para, mx):
    ls = para.line_spacing
    if ls is None:
        return mx * 1.22
    try:
        return mx * float(ls) * 1.2
    except Exception:
        try:
            return ls.pt
        except Exception:
            return mx * 1.22


def _height_pt(tf, avail_w):
    total = 0.0
    for para in tf.paragraphs:
        runs = [r for r in para.runs if r.text]
        if runs:
            mx = max((r.font.size.pt if r.font.size else 18) for r in runs)
            lines, cur = 1, 0.0
            for r in runs:
                s = r.font.size.pt if r.font.size else 18
                for ch in r.text:
                    if ch == "\n":
                        lines += 1
                        cur = 0.0
                        continue
                    cw = _char_w(ch, s)
                    if cur + cw > avail_w and cur > 0:
                        lines += 1
                        cur = cw
                    else:
                        cur += cw
            total += lines * _para_pitch_pt(para, mx)
        if para.space_before is not None:
            total += para.space_before.pt
        if para.space_after is not None:
            total += para.space_after.pt
    return total


def _fit_ratio(tf, w_pt, h_pt):
    ml = tf.margin_left.pt if tf.margin_left is not None else 7.2
    mr = tf.margin_right.pt if tf.margin_right is not None else 7.2
    mt = tf.margin_top.pt if tf.margin_top is not None else 3.6
    mb = tf.margin_bottom.pt if tf.margin_bottom is not None else 3.6
    aw = max(w_pt - ml - mr, 8)
    ah = max(h_pt - mt - mb, 4)
    return _height_pt(tf, aw) / ah


def estimate(pptx, pages=None, exempt=()):
    """估算每个文字框「文字高 / 框可用高」，> 0.96 报（越接近 1 越危险）。"""
    prs = Presentation(pptx)
    out = []
    for pi, slide in enumerate(prs.slides, 1):
        if pages and pi not in pages:
            continue
        for name, x0, y0, x1, y1 in iter_text_rects(slide.shapes):
            sh = None
            for s in slide.shapes:  # top-level 定位（组合内估算略）
                if s.name == name:
                    sh = s
                    break
            if sh is None or not sh.has_text_frame:
                continue
            r = _fit_ratio(sh.text_frame, Emu(sh.width).pt, Emu(sh.height).pt)
            if r > 0.96 and not is_exempt(name, exempt):
                out.append((pi, name, round(r, 2), sh.text_frame.text.replace("\n", " ")[:24]))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("-p", "--pages", default="", help="页号，逗号分隔，从 1 起；空=全部")
    ap.add_argument("--pdf", default=None, help="复用已转好的 PDF（不给则调用 LibreOffice）")
    ap.add_argument("--outdir", default="/tmp/ppt_coedit_ov", help="转 PDF 的临时目录")
    ap.add_argument("--tol", type=float, default=1.5, help="越界容差 pt（默认 1.5）")
    ap.add_argument("--exempt", default="", help="无害项白名单：形状名模式，逗号分隔，# = 数字通配")
    ap.add_argument("--show-exempt", action="store_true", help="同时列出被豁免的命中")
    ap.add_argument("--est", action="store_true", help="不渲染，用估算器预判（改前先算）")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    pages = {int(x) for x in args.pages.split(",") if x.strip()} or None
    exempt = [x.strip() for x in args.exempt.replace("，", ",").split(",") if x.strip()]

    if args.est:
        est = estimate(args.pptx, pages, exempt)
        if args.json:
            print(json.dumps({"est": [{"page": p, "name": n, "ratio": r, "text": t} for p, n, r, t in est]},
                             ensure_ascii=False, indent=2))
        else:
            print(f"[est] {args.pptx}  （文字高/框高 > 0.96 的框；估算器偏保守，只作改前预判）")
            for p, n, r, t in est:
                print(f"  P{p:<2} ratio={r:<5} {n}  “{t}”")
            print(f"共 {len(est)} 个疑似")
        return 1 if est else 0

    pdf = args.pdf
    if not pdf:
        from render_preview import to_pdf
        os.makedirs(args.outdir, exist_ok=True)
        pdf = to_pdf(os.path.abspath(args.pptx), args.outdir)
    findings, exempt_hits = measure(args.pptx, pdf, pages, args.tol, exempt)
    if args.json:
        print(json.dumps({
            "pptx": args.pptx, "pdf": pdf, "tol": args.tol,
            "findings": [{"page": p, "name": n, "over_pt": o, "text": t} for p, n, o, t in findings],
            "exempt_hits": [{"page": p, "name": n, "over_pt": o} for p, n, o in exempt_hits],
        }, ensure_ascii=False, indent=2))
    else:
        by_page = {}
        for p, n, o, t in findings:
            by_page.setdefault(p, []).append((n, o, t))
        print(f"[overflow] {args.pptx}  tol={args.tol}pt  pages={sorted(pages) if pages else 'all'}")
        for p in sorted(by_page):
            print(f"  P{p:<2} {len(by_page[p])} 处: " + "; ".join(f"{n} {o}pt “{t}”" for n, o, t in by_page[p]))
        print(f"越界 {len(findings)} 处（非豁免）" + (f"，豁免命中 {len(exempt_hits)} 处" if exempt else ""))
        if args.show_exempt and exempt_hits:
            for p, n, o in exempt_hits:
                print(f"    exempt P{p} {n} {o}pt")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
