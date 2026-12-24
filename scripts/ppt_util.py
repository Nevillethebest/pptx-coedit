# -*- coding: utf-8 -*-
"""ppt_util.py · 改页脚本最常用的几个动作（删形状 / 跨文件搬形状 / 调几何 / 换 run 文字）

用法:
    import os, sys
    home = os.environ.get("PPT_COEDIT_HOME", os.path.expanduser("~/.workbuddy/skills/ppt-coedit"))
    sys.path.insert(0, os.path.join(home, "scripts"))
    from ppt_util import delete_shapes, copy_shapes, set_xfrm, shape_by_name, set_run_text

前置核对（copy_shapes 前提）:
  - 源页形状不含 <p:style> 主题引用（否则会用目标文件主题的快配色渲染）；
  - 颜色都是显式 srgb；若出现 <a:schemeClr> 也只应是 tx1/bg1（两套 Office 主题下都是黑/白）。
  扫法见 references/pitfalls.md「主题色」一节。
"""
import copy
import io

from pptx.oxml.ns import qn
from pptx.util import Pt


# ---------- 查 / 删 ----------
def shape_by_name(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(f"找不到形状 {name!r}；现有: {[s.name for s in slide.shapes][:30]}")


def delete_shapes(slide, names):
    """按顶层形状名删除，返回删掉的名字列表（找不到的忽略）。"""
    names = set(names)
    gone = []
    for sh in list(slide.shapes):
        if sh.name in names:
            sh._element.getparent().remove(sh._element)
            gone.append(sh.name)
    return gone


def keep_only(slide, keep_names):
    """只保留指定顶层形状（常用于「模板只留标题/页码」）。返回删掉的名字列表。"""
    keep = set(keep_names)
    gone = []
    for sh in list(slide.shapes):
        if sh.name not in keep:
            sh._element.getparent().remove(sh._element)
            gone.append(sh.name)
    return gone


# ---------- 几何 ----------
def set_xfrm(shape, left=None, top=None, width=None, height=None):
    """改形状几何（EMU，int），只动传入项。"""
    if left is not None:
        shape.left = int(left)
    if top is not None:
        shape.top = int(top)
    if width is not None:
        shape.width = int(width)
    if height is not None:
        shape.height = int(height)


def group_child_rects(group, name_contains=""):
    """把组合内子形状换算成页面坐标 [(name, x, y, w, h)]。组合内坐标是子坐标系，必须过组变换。"""
    xfrm = group._element.grpSpPr.find(qn("a:xfrm"))
    off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
    ch_off, ch_ext = xfrm.find(qn("a:chOff")), xfrm.find(qn("a:chExt"))
    gx, gy = int(off.get("x")), int(off.get("y"))
    gw, gh = int(ext.get("cx")), int(ext.get("cy"))
    cx0, cy0 = int(ch_off.get("x")), int(ch_off.get("y"))
    cw, ch = int(ch_ext.get("cx")), int(ch_ext.get("cy"))
    out = []
    for sh in group.shapes:
        if name_contains and name_contains not in sh.name:
            continue
        out.append((
            sh.name,
            int(gx + (sh.left - cx0) * gw / cw),
            int(gy + (sh.top - cy0) * gh / ch),
            int(sh.width * gw / cw),
            int(sh.height * gh / ch),
        ))
    return out


# ---------- 文字 ----------
def set_run_text(shape, texts):
    """按 run 顺序逐个换文字（run 数必须相等，保留原字号/颜色/字体）。返回换后的全文。"""
    runs = shape.text_frame.paragraphs[0].runs
    assert len(runs) == len(texts), f"{shape.name}: run 数 {len(runs)} != 给定 {len(texts)}"
    for r, t in zip(runs, texts):
        r.text = t
    return shape.text_frame.text


def drop_runs(shape, texts_to_drop):
    """删掉文字等于 texts_to_drop 中任一项的 run（如标题里的「（人名）」批注后缀）。"""
    for para in shape.text_frame.paragraphs:
        for r in list(para.runs):
            if r.text in texts_to_drop:
                r._r.getparent().remove(r._r)


# ---------- 跨文件搬形状 ----------
def _max_shape_id(spTree):
    ids = [0]
    for el in spTree.iter(qn("p:cNvPr")):
        try:
            ids.append(int(el.get("id")))
        except (TypeError, ValueError):
            pass
    return max(ids)


def _top_xfrm(el):
    pr = el.find(qn("p:spPr"))
    if pr is None:
        pr = el.find(qn("p:grpSpPr"))
    if pr is None:
        return None
    return pr.find(qn("a:xfrm"))


def copy_shapes(src_slide, dst_slide, skip_names=(), skip_contains=(), only_names=None, dx=0, dy=0):
    """把 src_slide 的顶层形状按原顺序搬到 dst_slide 末尾。

    skip_names / skip_contains 跳过源形状；only_names 白名单；dx/dy 整体平移（只动顶层 xfrm）。
    做三件事: ① cNvPr id 重新编号（含组合内）② 图片按字节在目标包 get_or_add_image_part 重挂
    ③ 平移。返回搬入的形状名列表。
    """
    skip_names = set(skip_names)
    skip_contains = tuple(skip_contains)
    dst_tree = dst_slide.shapes._spTree
    cur_id = _max_shape_id(dst_tree)
    ext = dst_tree.find(qn("p:extLst"))
    moved = []

    for sh in src_slide.shapes:
        name = sh.name
        if name in skip_names or any(k in name for k in skip_contains):
            continue
        if only_names is not None and name not in only_names:
            continue
        el = copy.deepcopy(sh._element)

        for c in el.iter(qn("p:cNvPr")):
            cur_id += 1
            c.set("id", str(cur_id))

        # 图片重挂：不能 dst_slide.part.relate_to(src_part)（partname 会撞车产生 zip 重复条目）
        for blip in el.iter(qn("a:blip")):
            for attr in (qn("r:embed"), qn("r:link")):
                rid = blip.get(attr)
                if not rid:
                    continue
                blob = src_slide.part.related_part(rid).blob
                _, new_rid = dst_slide.part.get_or_add_image_part(io.BytesIO(blob))
                blip.set(attr, new_rid)

        if dx or dy:
            xf = _top_xfrm(el)
            if xf is not None:
                off = xf.find(qn("a:off"))
                if off is not None:
                    if dx:
                        off.set("x", str(int(off.get("x")) + dx))
                    if dy:
                        off.set("y", str(int(off.get("y")) + dy))

        if ext is not None:
            ext.addprevious(el)
        else:
            dst_tree.append(el)
        moved.append(name)
    return moved

# ---------- 文本框高度估算（先算再改，省一轮渲染） ----------
DEFAULT_MARGIN_LR_EMU = 182880   # 文本框默认左右内边距各 0.1in
BASE_PITCH_EMU_9PT = 200000      # 9pt 正文每行约 200000 EMU（本类汇报模板实测经验值）


def estimate_lines(text, width_emu, font_pt=9, margin_lr_emu=DEFAULT_MARGIN_LR_EMU):
    """按「中文每字≈1 字号」粗估折行数（一个 \n 强制换行）。"""
    avail_pt = max(0.0, (width_emu - margin_lr_emu) / 12700.0)
    cpl = max(1, int(avail_pt // font_pt))
    n = 0
    for seg in str(text).split("\n"):
        n += max(1, -(-len(seg) // cpl))
    return n


def recommend_height(text, width_emu, font_pt=9, extra_rows=1,
                     margin_lr_emu=DEFAULT_MARGIN_LR_EMU,
                     pitch_emu_9pt=BASE_PITCH_EMU_9PT):
    """建议文本框高度（EMU）：(折行数 + extra_rows 余量) × 行距。

    为什么 extra_rows 默认 1：LibreOffice 预览不裁字，但客户端 PowerPoint 行高更紧/末行贴底会被切
    （踩过：4 行按 760000「正好」，客户端显示「截断了？」）。正文 3 行起一律多留一行空白。
    返回 (高度EMU, 折行数)。
    """
    lines = estimate_lines(text, width_emu, font_pt, margin_lr_emu)
    pitch = int(round(pitch_emu_9pt * font_pt / 9.0))
    return int((lines + extra_rows) * pitch), lines


# ---------- 同类形状规则引擎（字号统一 / 行距 / 放宽 / 覆盖检查） ----------
def fam_match(pattern, name):
    """形状名族匹配：`#` 匹配一段数字，其余按字面。
    例："文本框_条目#_述" 匹配 "文本框_条目0_述"、"文本框_条目12_述"，不匹配 "文本框_条目1_述_2"。"""
    import re
    rx = "^" + r"\d+".join(re.escape(p) for p in pattern.split("#")) + "$"
    return re.match(rx, name) is not None


def match_shapes(slide, pattern):
    return [sh for sh in slide.shapes if fam_match(pattern, sh.name)]


def _set_runs_size(para, size):
    changed = 0
    for r in para.runs:
        if r.text:
            r.font.size = Pt(size)
            changed += 1
    return changed


def lint_families(slide, ignore=()):
    """同族字号检查：同族各形状的「字号集合」是否一致（形状内混排=标签+正文，属设计不算问题）。
    族名：名字里贴着非空白字符的数字归一为 #（「文本框 28」这类默认名不归族）。
    返回 [(family, 各变体, 形状名列表)]，只含有不一致的族。"""
    import re
    fam = {}
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        if any(fam_match(p, sh.name) for p in ignore):
            continue
        f = re.sub(r"(?<![ \u3000])\d+", "#", sh.name)
        sizes = frozenset(round(r.font.size.pt, 1) for p in sh.text_frame.paragraphs
                          for r in p.runs if r.text.strip() and r.font.size is not None)
        if sizes:
            fam.setdefault(f, {})[sh.name] = sizes
    bad = []
    for f, shapes in sorted(fam.items()):
        if len(shapes) < 2:
            continue
        variants = sorted({tuple(sorted(v)) for v in shapes.values()})
        if len(variants) > 1:
            bad.append((f, variants, list(shapes)))
    return bad


def apply_text_rules(slide, rules, verbose=True, check_uniform=True):
    """按名字族批量改字号/行距/框宽，并做覆盖检查。rules 例：

        rules = {
          "unify":       {"文本框_条目#_述": 11.0},                       # 整形状所有 run 统一字号
          "unify_para":  {"文本框_阶段#_述": {"all": 11.0, 2: 10.0}},     # 按段（dict 里 None/"all" = 其余段）
          "runfix":      {"文本框_措施#_行": {0: {0: 11.5, 1: 11.5, 2: 10.0}}},  # 按 (段, run)；简写 {run: sz} = 段0
          "line_spacing": {"文本框_风险#_述": 1.0},                        # 倍数；或 {段号: 倍数}
          "widen_in":    {"文本框_阶段3_交付": 0.14},                       # 加宽（英寸，右边界外扩）
          "exempt":      ["Subtitle#", "文本框_等号"],                     # 不参与统一/检查的族
        }

    覆盖检查：
      - 每条规则的 pattern 必须至少命中 1 个形状，否则记进 report["empty"]（防族名写错/该页没有这个族）；
      - unify 后逐形状核一遍「有文字 run 字号 == 目标」，不符记进 report["violations"]；
      - check_uniform 时，最后跑 lint_families，非豁免族的残余混排也记进 violations。
    返回 report = {"applied": {key: [名…]}, "empty": [...], "violations": [...]}；verbose 时直接打印。
    """
    from pptx.util import Emu
    tells = rules.get("unify") or {}
    tp = rules.get("unify_para") or {}
    rf = rules.get("runfix") or {}
    ls = rules.get("line_spacing") or {}
    wd = rules.get("widen_in") or {}
    exempt = rules.get("exempt") or []
    report = {"applied": {}, "empty": [], "violations": []}

    def _pick(pattern, key):
        shapes = match_shapes(slide, pattern)
        if not shapes:
            report["empty"].append(f"{key}:{pattern}")
        report["applied"][f"{key}:{pattern}"] = [s.name for s in shapes]
        return shapes

    for pattern, size in tells.items():
        for sh in _pick(pattern, "unify"):
            for p in sh.text_frame.paragraphs:
                _set_runs_size(p, size)
                if len(p.runs) == 0 and p.font is not None:
                    p.font.size = Pt(size)
            # 复核
            got = {round(r.font.size.pt, 1) for p in sh.text_frame.paragraphs for r in p.runs if r.text and r.font.size}
            if got and got != {round(size, 1)}:
                report["violations"].append(f"{sh.name} 统一 {size} 后仍有 {sorted(got)}")

    for pattern, spec in tp.items():
        spec = spec if isinstance(spec, dict) else {"all": spec}
        for sh in _pick(pattern, "unify_para"):
            for pi, p in enumerate(sh.text_frame.paragraphs):
                if pi in spec:
                    _set_runs_size(p, spec[pi])
                elif "all" in spec:
                    _set_runs_size(p, spec["all"])
                elif None in spec:
                    _set_runs_size(p, spec[None])

    for pattern, spec in rf.items():
        for sh in _pick(pattern, "runfix"):
            paras = sh.text_frame.paragraphs
            for pk, v in spec.items():
                if isinstance(v, dict):
                    pi, rmap = int(pk), v
                else:
                    pi, rmap = 0, spec
                    if int(pk) >= len(paras[0].runs):
                        report["violations"].append(f"{sh.name} 段0 只有 {len(paras[0].runs)} 个 run，越界 {pk}")
                        continue
                if pi >= len(paras):
                    report["violations"].append(f"{sh.name} 只有 {len(paras)} 段，越界 {pi}")
                    continue
                runs = paras[pi].runs
                for ri, sz in rmap.items():
                    ri = int(ri)
                    if ri >= len(runs):
                        report["violations"].append(f"{sh.name} 段{pi} 只有 {len(runs)} 个 run，越界 {ri}")
                        continue
                    if runs[ri].text:
                        runs[ri].font.size = Pt(sz)
                if not isinstance(v, dict):
                    break

    for pattern, spec in ls.items():
        spec = spec if isinstance(spec, dict) else {"all": spec}
        for sh in _pick(pattern, "line_spacing"):
            for pi, p in enumerate(sh.text_frame.paragraphs):
                if pi in spec:
                    p.line_spacing = spec[pi]
                elif "all" in spec:
                    p.line_spacing = spec["all"]
                elif None in spec:
                    p.line_spacing = spec[None]

    for pattern, dw in wd.items():
        for sh in _pick(pattern, "widen_in"):
            sh.width = Emu(int(sh.width + dw * 914400))

    if check_uniform:
        for f, variants, names in lint_families(slide, ignore=exempt):
            report["violations"].append(f"同族字号不一致 {f} -> {variants}（{names[:6]}）")

    if verbose:
        for k, names in report["applied"].items():
            print(f"  [rule] {k:<34} 命中 {len(names)}: {names[:6]}{'…' if len(names) > 6 else ''}")
        for e in report["empty"]:
            print(f"  [rule!] 0 命中: {e}")
        for v in report["violations"]:
            print(f"  [rule!] {v}")
    return report
