# -*- coding: utf-8 -*-
"""write_notes.py · 讲稿/备注 md ↔ 演讲者备注（讲稿版、备注版共用一份 md 作唯一来源）

一个大纲 md，每页一节（`## P1 标题` 或 `## 第 1 页`）：
    ## P1 封面（约 30 秒）
    各位领导好，今天汇报……

用法:
  python3 write_notes.py deck.pptx 讲稿.md -o 讲稿版.pptx            # md → 每页备注（默认居中）
  python3 write_notes.py deck.pptx 讲稿.md -o 讲稿版.pptx --align left
  python3 write_notes.py deck.pptx 讲稿.md --check                  # 只核对：缺页/多页/每页字数/估时
  python3 write_notes.py deck.pptx --export-md out.md               # 反向：把现有备注导出成 md
  python3 write_notes.py deck.pptx --clear -o out.pptx              # 清空备注文字（部件保留）

规矩：
  - 讲稿 md 是唯一来源：讲稿版（给演讲者看的）与讲稿文件（要单独发的）都由它生成，别各写一套；
  - 讲稿只依据「外发版」页面文字写，不新增数据、不口播外发版上没有的指标；
  - 缺页（md 没写到的页）默认报错退出；确实要留空传 --allow-missing；
  - 估时 = 字数 / cps（默认 3.5 字/秒，中文口语偏慢口径）。
"""
import argparse
import os
import re
import sys

from pptx import Presentation
from pptx.enum.text import PP_ALIGN

HEAD_RE = re.compile(r"^##\s*(?:P|第)\s*(\d+)\b")


def parse_md(path):
    secs, cur, buf = {}, None, []
    for line in open(path, encoding="utf-8"):
        m = HEAD_RE.match(line)
        if m:
            if cur is not None:
                secs[cur] = "\n".join(buf).strip()
            cur, buf = int(m.group(1)), []
            continue
        if cur is not None:
            if re.match(r"^#\s", line):  # 一级标题结束正文
                secs[cur] = "\n".join(buf).strip()
                cur, buf = None, []
                continue
            buf.append(line.rstrip("\n") if line.strip() else "")
    if cur is not None:
        secs[cur] = "\n".join(buf).strip()
    return {k: re.sub(r"\n{3,}", "\n\n", v) for k, v in secs.items()}


def nchars(t):
    return sum(1 for ch in (t or "") if not ch.isspace())


def export_md(prs):
    parts = []
    for i, s in enumerate(prs.slides, 1):
        t = ""
        if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
            t = s.notes_slide.notes_text_frame.text.strip()
        parts.append(f"## P{i}\n\n{t}\n")
    return "\n".join(parts)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("md", nargs="?")
    ap.add_argument("-o", "--out", default=None)
    ap.add_argument("--align", choices=["center", "left"], default="center")
    ap.add_argument("--cps", type=float, default=3.5, help="每秒字数（估时用，默认 3.5）")
    ap.add_argument("--allow-missing", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--export-md", default=None)
    ap.add_argument("--clear", action="store_true")
    a = ap.parse_args()

    prs = Presentation(a.pptx)
    n = len(prs.slides)

    if a.export_md:
        open(a.export_md, "w", encoding="utf-8").write(export_md(prs))
        print(f"已导出备注 md: {a.export_md}（{n} 页）")
        return 0

    if a.clear:
        if not a.out:
            ap.error("--clear 要给 -o 输出")
        for s in prs.slides:
            if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
                s.notes_slide.notes_text_frame.text = ""
        prs.save(a.out)
        print("已清空备注文字:", a.out)
        return 0

    if not a.md:
        ap.error("需要 md（或用 --export-md / --clear）")
    secs = parse_md(a.md)
    missing = [i for i in range(1, n + 1) if not secs.get(i)]
    extra = sorted(k for k in secs if k < 1 or k > n)
    total = sum(nchars(secs.get(i, "")) for i in range(1, n + 1))
    print(f"md: {a.md}  节数={len(secs)}  页数={n}  缺页={missing or '无'}  超页={extra or '无'}")
    for i in range(1, n + 1):
        t = secs.get(i, "")
        c = nchars(t)
        print(f"  P{i:<2} {c:>4} 字  约 {c / a.cps:>5.1f} 秒")
    print(f"合计 {total} 字  约 {total / a.cps / 60:.1f} 分钟（cps={a.cps}）")
    if extra:
        print(f"!! md 里有超出页数的节: {extra}")
        return 1
    if missing and not (a.allow_missing or a.check):
        print(f"!! 缺页 {missing}：md 每页都要有一节（确需留空加 --allow-missing）")
        return 1
    if a.check:
        return 0
    if not a.out:
        ap.error("要给 -o 输出 pptx（或加 --check 只核对）")
    for i, s in enumerate(prs.slides, 1):
        t = secs.get(i, "")
        if not t and not a.allow_missing:
            continue
        tf = s.notes_slide.notes_text_frame
        tf.text = t
        for p in tf.paragraphs:
            p.alignment = PP_ALIGN.CENTER if a.align == "center" else PP_ALIGN.LEFT
    prs.save(a.out)
    print("已写备注:", a.out, f"（{sum(1 for i in range(1, n + 1) if secs.get(i))} 页有备注）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
