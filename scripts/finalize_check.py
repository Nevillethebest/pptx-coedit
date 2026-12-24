# -*- coding: utf-8 -*-
"""finalize_check.py · 一轮改完后的收尾一致性检查（三件套 + 工作版 + 过程账 + 底稿）

每改完一页要同步六个落点：脚本 / 页版 / 预览图 / 工作版 / 过程账 / 底稿 docx（+ memory 日志，本脚本不查）。
这个脚本把能机械核的几条一次核掉，省得「脚本做好了但预览没出」「过程账忘了记 md5」这类漏。

用法:
  python3 finalize_check.py --page 5 --ver v2 --date 20260101
  python3 finalize_check.py --page 5 --ver v2 --date 20260101 --workdir <工作目录>
  python3 finalize_check.py --all            # 列出所有页版的缺件（缺预览/缺脚本）
  python3 finalize_check.py --all --md5      # 顺便看哪些页版 md5 与工作版一致（只有最新一版会一致）
  python3 finalize_check.py --round r15      # 整本轮：脚本/预览/过程账/工作版 md5 都带这轮标识
  python3 finalize_check.py --snapshots      # 核对 02_基准快照/清单一览.md 与快照文件 md5 一致

退出码: 有 FAIL → 1；只有 WARN → 0。
"""
import argparse
import glob
import hashlib
import os
import re
import sys


def md5(path):
    return hashlib.md5(open(path, "rb").read()).hexdigest()


def find_one(pattern):
    hits = sorted(glob.glob(pattern))
    return hits[-1] if hits else None


def check(page, ver, date, workdir, process):
    nn = f"{page:02d}"
    fails, warns = [], []
    print(f"[check] 第 {page} 页 {ver} {date}  @ {os.path.abspath(workdir)}")

    page_file = find_one(os.path.join(workdir, "产出/03_分页版本", f"第{nn}页_*_{ver}_{date}.pptx"))
    png_file = find_one(os.path.join(workdir, "产出/04_预览图", f"预览_第{nn}页_{ver}_{date}.png"))
    py_file = find_one(os.path.join(workdir, "产出/05_脚本", f"脚本_第{nn}页_{ver}.py"))
    work_file = find_one(os.path.join(workdir, "产出/01_工作版", "*工作版.pptx"))

    for label, f in (("页版", page_file), ("预览图", png_file), ("脚本", py_file)):
        if f:
            print(f"  OK   {label}: {os.path.relpath(f, workdir)}")
        else:
            fails.append(f"缺{label}")
            print(f"  FAIL 缺{label}")

    if page_file and work_file:
        m1, m2 = md5(page_file), md5(work_file)
        if m1 == m2:
            print(f"  OK   工作版已同步 (md5 {m1[:8]}…)")
        else:
            fails.append("工作版未同步")
            print(f"  FAIL 工作版未同步: 页版 {m1[:8]}… ≠ 工作版 {m2[:8]}…")

    if os.path.exists(process):
        txt = open(process, encoding="utf-8").read()
        head_re = re.compile(rf"^#+\s*第\s*{page}\s*页.*{re.escape(ver)}", re.M)
        if not head_re.search(txt):
            warns.append("过程账未见本页本版小节标题")
            print(f"  WARN 过程账未见「第 {page} 页 … {ver}」小节标题")
        else:
            print("  OK   过程账有本页本版小节")
        if page_file and md5(page_file)[:8] not in txt:
            warns.append("过程账未见本版 md5")
            print(f"  WARN 过程账未记本版 md5（{md5(page_file)[:8]}…）")
        else:
            print("  OK   过程账记了本版 md5")
    else:
        print(f"  SKIP 未找到过程账 {process}")

    htmls = glob.glob(os.path.join(workdir, "00_过程文档/源", "*.html"))
    docxs = glob.glob(os.path.join(workdir, "00_过程文档", "*.docx"))
    if htmls and docxs:
        h, d = max(htmls, key=os.path.getmtime), max(docxs, key=os.path.getmtime)
        if os.path.getmtime(d) + 1 >= os.path.getmtime(h):
            print("  OK   底稿 docx 不早于 html")
        else:
            warns.append("底稿 docx 早于 html（需重转）")
            print("  WARN 底稿 docx 比 html 旧，记得重转")
    else:
        print("  SKIP 无底稿 html/docx（本套交付不需要底稿就忽略）")

    for w in warns:
        print(f"  WARN {w}")
    for f in fails:
        print(f"  FAIL {f}")
    return not fails


def check_all(workdir, with_md5):
    files = sorted(glob.glob(os.path.join(workdir, "产出/03_分页版本", "第*页_*.pptx")))
    if not files:
        print("产出/03_分页版本 下没有页版")
        return True
    work_file = find_one(os.path.join(workdir, "产出/01_工作版", "*工作版.pptx"))
    wmd5 = md5(work_file) if work_file else None
    pat = re.compile(r"第(\d+)页_.*_(v\d+)_(\d{8})\.pptx$")
    bad = 0
    for f in files:
        m = pat.search(f)
        if not m:
            print(f"  WARN 文件名不合规: {os.path.basename(f)}")
            continue
        nn, ver, date = f"{int(m.group(1)):02d}", m.group(2), m.group(3)
        png = glob.glob(os.path.join(workdir, "产出/04_预览图", f"预览_第{nn}页_{ver}_{date}.png"))
        py = glob.glob(os.path.join(workdir, "产出/05_脚本", f"脚本_第{nn}页_{ver}.py"))
        miss = []
        if not png:
            miss.append("预览")
        if not py:
            miss.append("脚本")
        tag = ""
        if with_md5 and wmd5:
            tag = "  [md5==工作版]" if md5(f) == wmd5 else ""
        if miss:
            bad += 1
            print(f"  FAIL {os.path.basename(f)} 缺 {','.join(miss)}{tag}")
        else:
            print(f"  OK   {os.path.basename(f)}{tag}")
    print(f"共 {len(files)} 个页版，缺件 {bad} 个")
    return bad == 0


def check_round(rnd, workdir, process):
    """整本修订轮次 rN（一改多页的整本另存，不走「一页一版」）：脚本/预览/过程账/md5 对得到。"""
    r = rnd if not rnd.isdigit() else "r" + rnd
    fails, warns = [], []
    print(f"[round] {r}  @ {os.path.abspath(workdir)}")
    scripts = sorted(glob.glob(os.path.join(workdir, "产出/05_脚本", f"脚本_*{r}*.py")))
    pngs = sorted(glob.glob(os.path.join(workdir, "产出/04_预览图", f"*_{r}_*.png")) +
                  glob.glob(os.path.join(workdir, "产出/04_预览图", f"*{r}*.png")))
    work_file = find_one(os.path.join(workdir, "产出/01_工作版", "*工作版.pptx"))
    if scripts:
        print(f"  OK   脚本 {len(scripts)} 个: " + ", ".join(os.path.basename(s) for s in scripts[:6]))
    else:
        fails.append("缺脚本")
        print(f"  FAIL 产出/05_脚本 下没有带 {r} 的脚本")
    if pngs:
        print(f"  OK   预览 {len(set(pngs))} 张")
    else:
        warns.append("缺预览图")
        print(f"  WARN 产出/04_预览图 下没有带 {r} 的预览")
    if os.path.exists(process):
        txt = open(process, encoding="utf-8").read()
        if r in txt:
            print(f"  OK   过程账/版本账提到 {r}")
        else:
            warns.append("过程账未记本轮")
            print(f"  WARN 过程账未提到 {r}")
        if work_file:
            if md5(work_file)[:8] in txt or md5(work_file) in txt:
                print(f"  OK   过程账记了当前工作版 md5（{md5(work_file)[:8]}…）")
            else:
                warns.append("过程账未见当前工作版 md5")
                print(f"  WARN 过程账未见当前工作版 md5（{md5(work_file)[:8]}…）")
    else:
        print(f"  SKIP 未找到过程账 {process}")
    for w in warns:
        print(f"  WARN {w}")
    for f in fails:
        print(f"  FAIL {f}")
    return not fails


def check_snapshots(workdir):
    """基准快照清单核对：每个快照文件都要在 02_基准快照/清单一览.md 里记到 md5；清单里挂空的要标出来。"""
    d = os.path.join(workdir, "产出/02_基准快照")
    files = sorted(glob.glob(os.path.join(d, "*.pptx")))
    lst = os.path.join(d, "清单一览.md")
    print(f"[snapshots] {d}  快照 {len(files)} 个")
    if not os.path.exists(lst):
        print("  FAIL 缺 清单一览.md（把每个快照的 编号/日期/md5/页数/对应轮次 记进去）")
        return False
    txt = open(lst, encoding="utf-8").read()
    bad = 0
    for f in files:
        m = md5(f)
        has_name, has_md5 = os.path.basename(f) in txt, (m[:8] in txt or m in txt)
        if has_name and has_md5:
            tag, ok_line = "已在清单", True
        elif has_name:
            tag, ok_line = f"清单有文件名但 md5 未记/不符（实际 {m[:8]}…）", False
        else:
            tag, ok_line = "清单未登记", False
        if not ok_line:
            bad += 1
        print(f"  {'OK  ' if ok_line else 'WARN'} {os.path.basename(f)}  ({tag})")
    rows = [l for l in txt.splitlines() if l.strip().startswith("|") and ".pptx" in l]
    for l in rows:
        for cell in l.split("|"):
            cell = cell.strip().strip("`")
            if cell.endswith(".pptx"):
                if not os.path.exists(os.path.join(d, os.path.basename(cell))):
                    print(f"  WARN 清单里的文件不存在: {os.path.basename(cell)}")
    print(f"快照 {len(files)} 个，缺登记 {bad} 个")
    return bad == 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--page", type=int)
    ap.add_argument("--ver")
    ap.add_argument("--date")
    ap.add_argument("--round", default=None, help="整本修订轮标识（如 r15，或文件名里的轮名如 字号统一与防溢出）：查 脚本/预览/过程账/工作版 md5")
    ap.add_argument("--snapshots", action="store_true", help="只核基准快照清单（02_基准快照/清单一览.md）")
    ap.add_argument("--workdir", default=".")
    ap.add_argument("--process", default="00_过程文档/01_制作计划与过程记录.md")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--md5", action="store_true", help="配合 --all：标出 md5 与工作版一致的页版")
    a = ap.parse_args()
    proc = a.process if os.path.isabs(a.process) else os.path.join(a.workdir, a.process)
    if a.snapshots:
        return 0 if check_snapshots(a.workdir) else 1
    if a.all:
        return 0 if check_all(a.workdir, a.md5) else 1
    if a.round:
        return 0 if check_round(a.round, a.workdir, proc) else 1
    if not (a.page and a.ver and a.date):
        ap.error("要么 --all / --round rN / --snapshots，要么同时给 --page --ver --date")
    return 0 if check(a.page, a.ver, a.date, a.workdir, proc) else 1


if __name__ == "__main__":
    sys.exit(main())
