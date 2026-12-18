# -*- coding: utf-8 -*-
"""render_preview.py · 用 LibreOffice 把 pptx 转 PDF，再按页出 PNG（校验/交付预览）

用法:
  python3 render_preview.py deck.pptx -p 3,4,5 --outdir /tmp/render --prefix before_
  python3 render_preview.py deck.pptx -p 5 --dpi 170 --outdir 产出/04_预览图 --prefix 预览_第05页_v1_

说明:
  - soffice 查找顺序: 环境变量 SOFFICE → ~/Applications/LibreOffice.app/... → /Applications/... → PATH 里的 soffice
  - 固定 -env:UserInstallation=file:///tmp/lo_profile，避免与已开着的 LibreOffice 抢用户配置
  - 输出名: <outdir>/<prefix>p<页号>.png（prefix 为空则 p3.png）
  - 只导 PDF 的页：pymupdf 按页渲染，不改 pptx
"""
import argparse
import os
import shutil
import subprocess
import sys
import tempfile

SOFFICE_CANDIDATES = [
    os.environ.get("SOFFICE", ""),
    os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/opt/homebrew/bin/soffice",
    "/usr/local/bin/soffice",
]


def find_soffice():
    for c in SOFFICE_CANDIDATES:
        if c and os.path.exists(c):
            return c
    w = shutil.which("soffice") or shutil.which("libreoffice")
    if w:
        return w
    raise SystemExit("找不到 soffice：设置环境变量 SOFFICE 或装 LibreOffice")


def to_pdf(pptx, outdir):
    os.makedirs(outdir, exist_ok=True)
    soffice = find_soffice()
    profile = "file://" + os.path.join(tempfile.gettempdir(), "lo_profile")
    cmd = [soffice, "-env:UserInstallation=" + profile, "--headless",
           "--convert-to", "pdf", "--outdir", outdir, pptx]
    r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if not os.path.exists(pdf):
        raise SystemExit(f"转换失败: {r.stdout}\n{r.stderr}")
    return pdf


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("-p", "--pages", default="", help="页号，逗号分隔，从 1 起；空=全部")
    ap.add_argument("--dpi", type=int, default=170)
    ap.add_argument("--outdir", default=tempfile.gettempdir())
    ap.add_argument("--prefix", default="")
    ap.add_argument("--pdf-only", action="store_true")
    args = ap.parse_args()

    import pymupdf  # 本地为 pymupdf>=1.24

    pdf = to_pdf(os.path.abspath(args.pptx), args.outdir)
    doc = pymupdf.open(pdf)
    n = doc.page_count
    pages = [int(x) for x in args.pages.split(",") if x.strip()] or list(range(1, n + 1))
    print(f"pdf: {pdf}  pages={n}")
    if args.pdf_only:
        return 0
    for pg in pages:
        if pg < 1 or pg > n:
            print(f"!! 页号 {pg} 超出 1..{n}")
            continue
        out = os.path.join(args.outdir, f"{args.prefix}p{pg}.png")
        pix = doc[pg - 1].get_pixmap(dpi=args.dpi)
        pix.save(out)
        print(f"png: {out}  {pix.width}x{pix.height}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
