#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""make_demo.py · 生成一份 3 页虚构演示 deck，用来试跑本技能的脚本（不含任何真实项目内容）

用法:
    python3 examples/make_demo.py                 # 写到 examples/demo/启动会_工作版.pptx
    python3 examples/make_demo.py /tmp/demo.pptx  # 写到指定路径

生成的页面故意带两类「待办痕迹」，供你练手：
  - 第 2 页有一个黄色批注块「矩形 1」，写着「（人名）待填」
  - 第 2、3 页正文里有占位文字 “xxx” / “待补充”
"""
import os
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt


def add_text(slide, name, left, top, width, height, text, size=18, bold=False, rgb=None):
    box = slide.shapes.add_textbox(left, top, width, height)
    box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = line
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = "Microsoft YaHei"
        if rgb:
            r.font.color.rgb = RGBColor(*rgb)
    return box


def main(out_path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # 第 1 页 · 封面
    s1 = prs.slides.add_slide(blank)
    add_text(s1, "标题", Inches(0.8), Inches(2.4), Inches(11.7), Inches(1.0),
             "示例项目启动会", size=36, bold=True, rgb=(0x0B, 0x31, 0x91))
    add_text(s1, "副标题", Inches(0.8), Inches(3.6), Inches(11.7), Inches(0.6),
             "（虚构演示数据 · 仅用于试跑脚本）", size=20, rgb=(0x59, 0x59, 0x59))

    # 第 2 页 · 研究进展（带批注块和占位）
    s2 = prs.slides.add_slide(blank)
    add_text(s2, "标题", Inches(0.5), Inches(0.4), Inches(12.0), Inches(0.8),
             "二、研究进展", size=28, bold=True, rgb=(0x0B, 0x31, 0x91))
    add_text(s2, "正文", Inches(0.5), Inches(1.6), Inches(11.3), Inches(1.8),
             "已制定实施方案，明确技术路线；\n"
             "正在开展可行性验证，下一步 xxx。", size=18)
    note = add_text(s2, "矩形 1", Inches(10.2), Inches(5.6), Inches(2.4), Inches(0.7),
                    "（人名）待填", size=16, bold=True, rgb=(0xC0, 0x00, 0x00))
    note.fill.solid()
    note.fill.fore_color.rgb = RGBColor(0xFF, 0xF2, 0xA8)

    # 第 3 页 · 下一步计划（带表格）
    s3 = prs.slides.add_slide(blank)
    add_text(s3, "标题", Inches(0.5), Inches(0.4), Inches(12.0), Inches(0.8),
             "三、下一步计划", size=28, bold=True, rgb=(0x0B, 0x31, 0x91))
    tbl = s3.shapes.add_table(4, 3, Inches(0.5), Inches(1.6), Inches(12.0), Inches(3.0)).table
    rows = [("时间", "节点", "说明"),
            ("2026 Q3", "方案评审", "待补充"),
            ("2026 Q4", "原型验证", "待补充"),
            ("2027 Q1", "试点上线", "待补充")]
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.text = val
            if ri == 0:
                for r in cell.text_frame.paragraphs[0].runs:
                    r.font.bold = True

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    prs.save(out_path)
    print("已生成:", out_path, f"({len(prs.slides)} 页)")


if __name__ == "__main__":
    default = os.path.join(os.path.dirname(os.path.abspath(__file__)), "demo", "启动会_工作版.pptx")
    main(sys.argv[1] if len(sys.argv) > 1 else default)
