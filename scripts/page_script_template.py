# -*- coding: utf-8 -*-
"""第 NN 页 · 页面名 vX（YYYY-MM-DD）

基线：产出/01_工作版/<工作版名>.pptx（md5 xxxx…，第 … 页已 … 的版本）
来源：素材/…/<别人交来的文件>.pptx（若为搬运场景）

用户口径（原话）：「……」

改动清单：
  - ……
"""
import os
import sys

# ppt_util 在技能目录的 scripts/ 下：优先环境变量 PPT_COEDIT_HOME，否则按常见 skills 目录找
def _skill_scripts_dir():
    cands = [os.environ.get("PPT_COEDIT_HOME")]
    for base in ("~/.workbuddy/skills", "~/.claude/skills", "~/.codex/skills"):
        cands.append(os.path.expanduser(f"{base}/ppt-coedit"))
    for c in cands:
        if c and os.path.isfile(os.path.join(c, "scripts", "ppt_util.py")):
            return os.path.join(c, "scripts")
    raise SystemExit("找不到 ppt_util.py：设环境变量 PPT_COEDIT_HOME 指向 ppt-coedit 技能目录（见 README 安装）")


SKILL_SCRIPTS = _skill_scripts_dir()
if SKILL_SCRIPTS not in sys.path:
    sys.path.insert(0, SKILL_SCRIPTS)
from ppt_util import copy_shapes, delete_shapes, drop_runs, set_run_text, set_xfrm, shape_by_name  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.util import Pt  # noqa: E402

BASE = "产出/01_工作版/<工作版名>.pptx"
OUT = "产出/03_分页版本/第NN页_页面名_vX_YYYYMMDD.pptx"
SLIDE_IDX = 0  # = 页号 - 1；页号会随插页前移，先对过程账
BASE_MD5 = ""  # 过程账里记的工作版 md5；填了就先核对，防「工作版早被人又改过」


def assert_base_md5(path, expect):
    """BASE 的 md5 必须等于过程账记录（expect 为空跳过）。旧脚本重跑会不会悄悄改错版本就靠它。"""
    if not expect:
        return
    import hashlib
    got = hashlib.md5(open(path, "rb").read()).hexdigest()
    if got != expect:
        raise SystemExit(f"BASE md5 不符: 实际 {got} != 记录 {expect}；先查过程账/工作版是否被人改过")


def main():
    assert_base_md5(BASE, BASE_MD5)
    prs = Presentation(BASE)
    slide = prs.slides[SLIDE_IDX]

    # 1) 删占位/批注（名字先 ppt_dump.py 看清）
    print("删形状:", delete_shapes(slide, ["矩形 5"]))

    # 2) 换文字：改 run 文本，继承原字号/颜色/字体；run 不够就按需改字号或重建段落
    bar = shape_by_name(slide, "文本框 8")
    print("新文字:", set_run_text(bar, ["前缀", "红字1", "、", "红字2", "、", "红字3", "等", "后缀。"]))

    # 3) 调几何（撑不住时的最小改动）
    # set_xfrm(bar, left=360000, width=11473200)

    # 4) 有别人文件的内容块要搬：skip 他的标题/引导条，整块平移
    # src = Presentation("素材/…/<同事的>.pptx")
    # moved = copy_shapes(src.slides[0], slide, skip_names={"Text 2", "intro_bar_1", "intro_text_2"}, dy=60000)
    # print(f"搬入 {len(moved)} 个形状")

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    prs.save(OUT)
    print("已保存:", OUT)


if __name__ == "__main__":
    main()
