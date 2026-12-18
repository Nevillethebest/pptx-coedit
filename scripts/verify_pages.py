# -*- coding: utf-8 -*-
"""verify_pages.py · 两份 pptx 逐页语义比对 + 包完整性检查

用法:
  python3 verify_pages.py old.pptx new.pptx            # 每页 SAME / CHANGED
  python3 verify_pages.py old.pptx new.pptx --verbose  # 变更页列出形状级差异（新增/删除/变化的形状名）
  python3 verify_pages.py old.pptx new.pptx --expect 19     # 本轮只该改第 19 页；不符 → 退出码 1
  python3 verify_pages.py old.pptx new.pptx --expect 19,20  # 本轮该改 19、20 两页（顺序无关）
  python3 verify_pages.py new.pptx --zip               # 只查包：重复条目 / CRC / 页数 / md5

注意：对比对象要选「上一轮的工作版副本/上一轮页版」，不要永远拿最初模板比——
差异页只增不减（13 → 14 → …），信号会越来越弱，--expect 才能证明「本轮只有这几页变了」。

为什么不用 zip md5: PowerPoint 存盘会产生重复 media 条目、python-pptx 存回会去重，
字节级比对必然不等；这里比的是每页「形状 id/name/几何/文字/形状类型 + 组合递归」的语义签名。
"""
import argparse
import hashlib
import sys
import zipfile
from collections import Counter

from pptx import Presentation


def _shape_sig(sh):
    txt = sh.text_frame.text if sh.has_text_frame else ""
    t = (sh.shape_id, sh.name, sh.left, sh.top, sh.width, sh.height, txt, str(sh.shape_type))
    if hasattr(sh, "shapes"):
        t = t + (tuple(_shape_sig(c) for c in sh.shapes),)
    return t


def page_sigs(path):
    prs = Presentation(path)
    sigs, shapes, texts = [], [], []
    for s in prs.slides:
        items = [_shape_sig(sh) for sh in s.shapes]
        sigs.append(hashlib.md5(repr(items).encode()).hexdigest())
        shapes.append({sh.name for sh in s.shapes})
        texts.append(s)
    return prs, sigs, shapes, texts


def zip_check(path):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    c = Counter(names)
    dups = [k for k, v in c.items() if v > 1]
    bad = z.testzip()
    md5 = hashlib.md5(open(path, "rb").read()).hexdigest()
    print(f"[zip] {path}")
    print(f"      md5={md5}  entries={len(names)}  crc_bad={bad}  dup_entries={len(dups)}")
    for d in dups[:12]:
        print("      dup:", d)
    return not dups and bad is None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("old", nargs="?")
    ap.add_argument("new", nargs="?")
    ap.add_argument("--verbose", action="store_true")
    ap.add_argument("--expect", default=None, help="本轮期望变更的页号，逗号分隔，如 19 或 19,20；与实测不符即失败")
    ap.add_argument("--zip", action="store_true", help="只做包检查（此时第一个参数即目标文件）")
    args = ap.parse_args()

    if args.zip:
        if not args.old:
            ap.error("--zip 需要给一个 pptx")
        return 0 if zip_check(args.old) else 1
    if not (args.old and args.new):
        ap.error("需要 old.pptx 和 new.pptx 两个参数")

    po, so, no, _ = page_sigs(args.old)
    pn, sn, nn, _ = page_sigs(args.new)
    no_cnt = [len(s.shapes) for s in po.slides]
    nn_cnt = [len(s.shapes) for s in pn.slides]
    print(f"old: {args.old}  slides={len(po.slides)}")
    print(f"new: {args.new}  slides={len(pn.slides)}")
    if len(so) != len(sn):
        print(f"!! 页数不同: {len(so)} -> {len(sn)}")
    changed = []
    for i, (a, b) in enumerate(zip(so, sn), start=1):
        if a == b:
            print(f"{i:>3}  SAME     shapes={nn_cnt[i - 1]}")
        else:
            changed.append(i)
            print(f"{i:>3}  CHANGED  shapes={no_cnt[i - 1]} -> {nn_cnt[i - 1]}")
    print(f"changed pages ({len(changed)}): {changed}")
    if args.verbose:
        for i in changed:
            old_sh = {sh.name: sha for sh, sha in zip(po.slides[i - 1].shapes, [_shape_sig(x) for x in po.slides[i - 1].shapes])}
            new_sh = {sh.name: sha for sh, sha in zip(pn.slides[i - 1].shapes, [_shape_sig(x) for x in pn.slides[i - 1].shapes])}
            added = [k for k in new_sh if k not in old_sh]
            removed = [k for k in old_sh if k not in new_sh]
            mod = [k for k in new_sh if k in old_sh and new_sh[k] != old_sh[k]]
            print(f"--- page {i}: +{len(added)} -{len(removed)} ~{len(mod)}")
            if removed:
                print("    - 删:", removed[:20])
            if added:
                print("    + 增:", added[:20])
            if mod:
                print("    ~ 改:", mod[:40])
    ok_old = zip_check(args.old)
    ok_new = zip_check(args.new)
    ok = ok_old and ok_new
    if args.expect is not None:
        exp = sorted({int(x) for x in args.expect.replace("，", ",").split(",") if x.strip()})
        hit = (sorted(changed) == exp)
        print(f"[expect] 期望变更页 {exp} / 实测 {sorted(changed)} -> {'PASS' if hit else 'FAIL'}")
        ok = ok and hit
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
