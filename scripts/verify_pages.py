# -*- coding: utf-8 -*-
"""verify_pages.py · 两份 pptx 逐页语义比对 + 包完整性检查

用法:
  python3 verify_pages.py old.pptx new.pptx            # 每页 SAME / CHANGED
  python3 verify_pages.py old.pptx new.pptx --verbose  # 变更页列出形状级差异（新增/删除/变化的形状名）
  python3 verify_pages.py old.pptx new.pptx --expect 19     # 本轮只该改第 19 页；不符 → 退出码 1
  python3 verify_pages.py old.pptx new.pptx --expect 19,20  # 本轮该改 19、20 两页（顺序无关）
  python3 verify_pages.py old.pptx new.pptx --notes-only --expect 1,2,3
                                                       # 只比演讲者备注（写讲稿/备注轮专查）
  python3 verify_pages.py old.pptx new.pptx --notes    # 签名里并入备注文字（默认备注不参与比对）
  python3 verify_pages.py old.pptx new.pptx --no-style # 退回旧签名（只比几何+文字，不比字号/颜色/表格）
  python3 verify_pages.py new.pptx --zip               # 只查包：重复条目 / CRC / 页数 / md5
  python3 verify_pages.py deck.pptx --fonts            # 字体检查：按名字族列字号集合，标出同族不一致
  python3 verify_pages.py old.pptx new.pptx --json     # 机器可读结果（过程账可直接引用）

签名维度（style=True，默认）：
  形状 id/名/几何/类型 + 文字 + 文本样式（每段 对齐/行距/段前段后 + 每 run 字号/粗斜/颜色/字体/高亮）
  + 表格（逐格文字与样式） + 组合递归 + （--notes 时）演讲者备注文字
  为什么要加样式：只改字号/颜色/加粗或只改表格单元格文字，旧签名会判 SAME，导致「其余全 SAME」的
  保证失真（踩过：整套降字号 6 页全 SAME；表格改科目也检不出）。
  备注单列 --notes-only：写备注/讲稿轮用它可以证明「页面 0 改动、只有备注变了」。

注意：对比对象要选「上一轮的工作版副本/上一轮页版」，不要永远拿最初模板比——
差异页只增不减（13 → 14 → …），信号会越来越弱，--expect 才能证明「本轮只有这几页变了」。

为什么不用 zip md5: PowerPoint 存盘会产生重复 media 条目、python-pptx 存回会去重，
字节级比对必然不等；这里比的是每页的语义签名。
"""
import argparse
import hashlib
import json
import re
import sys
import zipfile
from collections import Counter, defaultdict

from pptx import Presentation
from pptx.oxml.ns import qn


# ---------- 样式提取 ----------
def _color_of(font):
    try:
        c = font.color
        if c is None or c.type is None:
            return None
        if c.type == 1:  # NOT_THEME_COLOR -> rgb
            return str(c.rgb)
        return "theme:%s" % c.theme_color
    except Exception:
        return "?"


def _ls_of(para):
    ls = para.line_spacing
    if ls is None:
        return None
    try:
        return ("x", round(float(ls), 3))
    except Exception:
        try:
            return ("pt", round(ls.pt, 2))
        except Exception:
            return str(ls)


def _run_sig(r):
    f = r.font
    rPr = r._r.find(qn("a:rPr"))
    hl = ea = None
    if rPr is not None:
        h = rPr.find(qn("a:highlight"))
        if h is not None:
            e = h.find(qn("a:srgbClr"))
            hl = e.get("val") if e is not None else "?"
        e = rPr.find(qn("a:ea"))
        if e is not None:
            ea = e.get("typeface")
    return (
        r.text,
        round(f.size.pt, 2) if f.size is not None else None,
        f.bold,
        f.italic,
        f.underline,
        _color_of(f),
        f.name,
        ea,
        hl,
    )


def _para_sig(p):
    sp = p.space_before
    sa = p.space_after
    return (
        int(p.alignment) if p.alignment is not None else None,
        _ls_of(p),
        round(sp.pt, 2) if sp is not None else None,
        round(sa.pt, 2) if sa is not None else None,
        p.level,
        tuple(_run_sig(r) for r in p.runs),
    )


def _tf_sig(tf):
    return (
        tf.word_wrap,
        int(tf.auto_size) if tf.auto_size is not None else None,
        tf.vertical_anchor,
        *(int(m) if m is not None else None for m in (tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom)),
        tuple(_para_sig(p) for p in tf.paragraphs),
    )


def _table_sig(table):
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            cells.append((cell.text_frame.text, tuple(_para_sig(p) for p in cell.text_frame.paragraphs)))
        rows.append(tuple(cells))
    return tuple(rows)


def _shape_sig(sh, style=True):
    txt = sh.text_frame.text if sh.has_text_frame else ""
    t = (sh.shape_id, sh.name, sh.left, sh.top, sh.width, sh.height, txt, str(sh.shape_type))
    if style:
        if sh.has_text_frame:
            t = t + (_tf_sig(sh.text_frame),)
        if getattr(sh, "has_table", False) and sh.has_table:
            t = t + (_table_sig(sh.table),)
    if hasattr(sh, "shapes"):
        t = t + (tuple(_shape_sig(c, style) for c in sh.shapes),)
    return t


def _notes_text(slide):
    if not slide.has_notes_slide:
        return None
    tf = slide.notes_slide.notes_text_frame
    return tf.text if tf is not None else ""


def page_sigs(path, style=True, notes=False, notes_only=False):
    prs = Presentation(path)
    sigs, names = [], []
    for s in prs.slides:
        notes_txt = _notes_text(s)
        if notes_only:
            sigs.append(hashlib.md5(repr(notes_txt).encode()).hexdigest())
            names.append({"(notes)": notes_txt})
            continue
        items = [_shape_sig(sh, style) for sh in s.shapes]
        if notes:
            items = items + [("__notes__", notes_txt)]
        sigs.append(hashlib.md5(repr(items).encode()).hexdigest())
        names.append({sh.name: _shape_sig(sh, style) for sh in s.shapes})
    return prs, sigs, names


def zip_check(path, quiet=False):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    c = Counter(names)
    dups = [k for k, v in c.items() if v > 1]
    bad = z.testzip()
    md5 = hashlib.md5(open(path, "rb").read()).hexdigest()
    info = {
        "path": path, "md5": md5, "entries": len(names), "crc_bad": bad, "dup_entries": len(dups),
        "notes_parts": sum(1 for n in names if n.startswith("ppt/notesSlides/") and "/_rels/" not in n and n.endswith(".xml")),
        "notes_master": sum(1 for n in names if n.startswith("ppt/notesMasters/") and "/_rels/" not in n and n.endswith(".xml")),
        "dups": dups[:12],
    }
    if not quiet:
        print(f"[zip] {path}")
        print(f"      md5={md5}  entries={len(names)}  crc_bad={bad}  dup_entries={len(dups)}"
              f"  notesSlides={info['notes_parts']}")
        for d in dups[:12]:
            print("      dup:", d)
    return info, (not dups and bad is None)


# ---------- 同族字号检查 --fonts ----------
def family_of(name):
    """形状名族：名字里「贴着非空白字符」的数字归一成 #（文本框_条目12_述 -> 文本框_条目#_述）。
    「文本框 28」「文本框 29」这种空格后跟数字的默认名不归族（避免把无关形状凑成一族误报）。"""
    return re.sub(r"(?<![ \u3000\d])\d+", "#", name)


def fonts_report(path):
    """同族形状的「字号集合」是否一致（形状内混排 如 标签 11.5+正文 10 是设计，不算问题）。"""
    prs = Presentation(path)
    ok = True
    for i, s in enumerate(prs.slides, 1):
        fam = defaultdict(dict)
        for sh in s.shapes:
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            sizes = frozenset(round(r.font.size.pt, 1) for p in sh.text_frame.paragraphs
                              for r in p.runs if r.text.strip() and r.font.size is not None)
            if sizes:
                fam[family_of(sh.name)][sh.name] = sizes
        mixed = []
        for f, shapes in sorted(fam.items()):
            if len(shapes) < 2:
                continue
            variants = sorted({tuple(sorted(v)) for v in shapes.values()})
            if len(variants) > 1:
                mixed.append((f, variants))
        print(f"P{i:<2} families={len(fam)}  " + ("同族字号不一致: " + "; ".join(
            f"{f}->{v}" for f, v in mixed) if mixed else "同族字号一致"))
        if mixed:
            ok = False
    return ok


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("old", nargs="?")
    ap.add_argument("new", nargs="?")
    ap.add_argument("--verbose", action="store_true")
    ap.add_argument("--expect", default=None, help="本轮期望变更的页号，逗号分隔，如 19 或 19,20；与实测不符即失败")
    ap.add_argument("--zip", action="store_true", help="只做包检查（此时第一个参数即目标文件）")
    ap.add_argument("--notes", action="store_true", help="签名里并入演讲者备注文字（备注变了也算 CHANGED）")
    ap.add_argument("--notes-only", action="store_true", help="只比演讲者备注（页面改动不参与）")
    ap.add_argument("--no-style", action="store_true", help="旧签名：只比几何+文字，不比字号/颜色/表格/备注")
    ap.add_argument("--fonts", action="store_true", help="只查字体：按名字族列字号集合，同族多字号标出来")
    ap.add_argument("--json", action="store_true", help="输出 JSON（不打印人类可读行）")
    args = ap.parse_args()

    if args.fonts:
        if not args.old:
            ap.error("--fonts 需要给一个 pptx")
        return 0 if fonts_report(args.old) else 1
    if args.zip:
        if not args.old:
            ap.error("--zip 需要给一个 pptx")
        info, ok = zip_check(args.old, quiet=args.json)
        if args.json:
            print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0 if ok else 1
    if not (args.old and args.new):
        ap.error("需要 old.pptx 和 new.pptx 两个参数")

    style = not args.no_style
    po, so, no = page_sigs(args.old, style=style, notes=args.notes, notes_only=args.notes_only)
    pn, sn, nn = page_sigs(args.new, style=style, notes=args.notes, notes_only=args.notes_only)
    no_cnt = [len(s.shapes) for s in po.slides]
    nn_cnt = [len(s.shapes) for s in pn.slides]
    lines = []
    if not args.json:
        lines.append(f"old: {args.old}  slides={len(po.slides)}")
        lines.append(f"new: {args.new}  slides={len(pn.slides)}"
                     + ("  [notes-only]" if args.notes_only else ("  [with notes]" if args.notes else "")))
        if len(so) != len(sn):
            lines.append(f"!! 页数不同: {len(so)} -> {len(sn)}")
    changed = []
    for i, (a, b) in enumerate(zip(so, sn), start=1):
        if a == b:
            if not args.json:
                lines.append(f"{i:>3}  SAME     shapes={nn_cnt[i - 1]}")
        else:
            changed.append(i)
            if not args.json:
                lines.append(f"{i:>3}  CHANGED  shapes={no_cnt[i - 1]} -> {nn_cnt[i - 1]}")
    if not args.json:
        lines.append(f"changed pages ({len(changed)}): {changed}")
    if args.verbose and not args.json:
        for i in changed:
            old_sh, new_sh = no[i - 1], nn[i - 1]
            added = [k for k in new_sh if k not in old_sh]
            removed = [k for k in old_sh if k not in new_sh]
            mod = [k for k in new_sh if k in old_sh and new_sh[k] != old_sh[k]]
            lines.append(f"--- page {i}: +{len(added)} -{len(removed)} ~{len(mod)}")
            if removed:
                lines.append("    - 删: " + ", ".join(removed[:20]))
            if added:
                lines.append("    + 增: " + ", ".join(added[:20]))
            if mod:
                lines.append("    ~ 改: " + ", ".join(mod[:40]))
    info_old, ok_old = zip_check(args.old, quiet=args.json)
    info_new, ok_new = zip_check(args.new, quiet=args.json)
    if not args.json:
        lines.append("")
        lines.append(f"[zip] md5={info_new['md5']}  entries={info_new['entries']}  "
                     f"crc_bad={info_new['crc_bad']}  dup_entries={info_new['dup_entries']}  "
                     f"notesSlides={info_new['notes_parts']}")
        # 去备注外发版的直接证据：新旧 notesSlides 部件数
        if info_old["notes_parts"] != info_new["notes_parts"] or info_old["notes_master"] != info_new["notes_master"]:
            lines.append(f"      notes 部件: notesSlides {info_old['notes_parts']}->{info_new['notes_parts']}"
                         f"  notesMasters {info_old['notes_master']}->{info_new['notes_master']}")
    ok = ok_old and ok_new
    exp = None
    hit = None
    if args.expect is not None:
        exp = sorted({int(x) for x in args.expect.replace("，", ",").split(",") if x.strip()})
        hit = (sorted(changed) == exp)
        ok = ok and hit
        if not args.json:
            lines.append(f"[expect] 期望变更页 {exp} / 实测 {sorted(changed)} -> {'PASS' if hit else 'FAIL'}")
    if args.json:
        print(json.dumps({
            "old": args.old, "new": args.new, "slides": [len(so), len(sn)],
            "changed": changed, "expect": exp, "expect_pass": hit,
            "zip": {"old": info_old, "new": info_new}, "ok": ok,
        }, ensure_ascii=False, indent=2))
    else:
        print("\n".join(lines))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
