# references/pitfalls.md · 技法片段与踩过的坑（ppt-coedit）

## 1. 版面估算（先算再改，省两轮渲染）

- EMU 换算：`1 in = 914400 EMU`，`1 pt = 12700 EMU`。页 16:9 = `12192000 × 6858000 EMU`（13.333in × 7.5in）。
- **中文字宽 ≈ 1 em = 字号**：N 个汉字在 F pt 下占 N×F pt。每行能放多少字 = 可用宽(pt) / F。
- 可用宽 = 形状 `W` − 左内边距 − 右内边距。**文本框默认左右内边距各 0.1in = 91440 EMU（共 182880）**；只有显式 `tf.margin_left = 0` 才为零。`aa` 里很多文本框 margin=0（比如别人用代码生成的那种）。
- 行高 ≈ 1.2 × 字号（`lnSpc` 120%）；100% 行距时仍按 ≈1.2×。`lnSpc 150%` → 1.5×字号。段前 `spcBef 6pt` 要加进去。
- 形状高 `H` 要 ≥ 行数×行高 + 上下内边距（默认 45720×2）。**`spAutoFit` 的形状高度会跟着文字变**（1 行 28pt 文本的条 ≈ 518000 EMU）。
- 常见判断例：30 字 @28pt = 840pt；宽 11353165 EMU 的条可用 879pt → 刚好一行。再长 3 字就得换 26pt。
- 标点压缩：PowerPoint/LO 会让行尾逗号「，」悬挂，容得下比「N 字×字号」多 1~2pt；不要依赖它，按精确算，差 2pt 以内才赌。
- 缩放整块内容（改 L/T/W/H+字号×s）会改换行点与字号档位，**能不缩放就不缩放**；块宽差 40000~60000 EMU 时宁可直接平移。

## 1·补 文本框高度与客户端裁字

**现象**：LO 渲染看起来「正好占满」，用户打开 PowerPoint 却说「怎么截断了？」——客户端行高更紧、末行贴底被切。
**规矩**：正文 3 行起一律多留 1 行空白；宁可下部留白，不要贴底。

估算：`ppt_util.recommend_height(text, width_emu, font_pt=9)` → `(高度EMU, 折行数)`，默认 `extra_rows=1`；
`estimate_lines` 按「中文每字≈1 字号、每行字数=可用宽pt//字号」折行，`pitch_emu_9pt=200000`（9pt 正文经验行距）。

本类汇报模板（文本框宽 ~11176000、9pt 正文）实测档位：

| 内容 | 建议条高（EMU） |
|---|---|
| 标题 1 行 + 正文 2 行 | 330200 |
| + 3 行 | 560000 |
| + 4 行 | 760000 |
| + 5 行 | 960000 |
| + 6 行 | 1160000 |
| 每再加 1 行 | +200000 |

- 折行后若末行只剩 1–2 个字（孤字），优先缩到 1 行（换标点/删「的」）而不是继续加高。
- 条是「组合外独立文本框」时改 `box.height` 不会带动别的东西；若条是表格行/组合子形状，改高会影响相邻条，先看 `ppt_dump`。
- LO 预览之后仍要**看图确认末行没贴到框底**；不确定就按 `recommend_height` 再抬一档。

## 2. python-pptx 常用片段

```python
# 改文字保留格式（run 级）
runs = sh.text_frame.paragraphs[0].runs           # 原模板红字/蓝标签都在这
assert len(runs) == len(NEW)                      # 不符先想清楚再动
for r, t in zip(runs, NEW): r.text = t

# 删掉某几个 run（如标题后缀「（人名）」「xxx」）
for r in list(para.runs):
    if r.text in ("（", "人名", "）"): r._r.getparent().remove(r._r)

# 字号/颜色/字体/加粗
from pptx.util import Pt
from pptx.dml.color import RGBColor
r.font.size = Pt(14)                              # 只能给 Length（Pt()），直接给 int 会报错
r.font.bold = True
r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
r.font.name = "Microsoft YaHei"                   # 中文字体还要补 <a:ea>/<a:cs> typeface

# 段落：对齐/垂直居中/边距/行距
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
tf.word_wrap = True
tf.margin_left = tf.margin_right = 0
p.alignment = PP_ALIGN.CENTER
tf.paragraphs[0].line_spacing = 1.2               # line_spacing 可直接设倍数（写 lnSpc）

# 新增文本框（分层最省事、不碰原沿用框架）
box = slide.shapes.add_textbox(L, T, W, H); box.name = "科学问题1_文本框"

# 删除形状 / 只留白名单
for sh in list(slide.shapes):
    if sh.name in DEL: sh._element.getparent().remove(sh._element)

# 改几何（注意用 EMU int）
sh.left, sh.top, sh.width, sh.height = 360000, 1050000, 11473200, 790000

# 表格改单元格（只改首 run，删其余）
cell = table.cell(ri, 0)
p = cell.text_frame.paragraphs[0]
p.runs[0].text = "T+28"
for r in p.runs[1:]: r._r.getparent().remove(r._r)
```

**单一文本框 + 空行排版多条**的坑：`文本框` 里 4 条科学问题用段间空行撑到 4 条灰条上，只要任一条折成 2 行，**后面全错位**（行高是叠加的）。解法：删原文本框（先记灰条几何），改为每条一个 `add_textbox(L, T, W, H)` 贴灰条，`anchor=MIDDLE`，坐标就是灰条自己的 L/T/W/H（左缩进按原文本框偏移如 60776）。

**组合内形状定位**：`sh.left/top` 是子坐标系。换算：`x = grp.off.x + (sh.left - chOff.x) * grp.ext.cx / chExt.cx`（见 `ppt_util.group_child_rects`）。

## 3. 跨文件搬内容块（copy_shapes）

- **不要** `dst_slide.part.relate_to(src_part, RT.IMAGE)`：跨包把源 part 硬挂到目标包 → 目标包里出现两个同名 `ppt/media/imageN.png`，python-pptx 保存会打 `UserWarning: Duplicate name: 'ppt/media/image1.png'` 并把两条同名的条目写进 zip，PowerPoint 可能读错图/报修复。正确做法：`blob = src_slide.part.related_part(rid).blob; _, rId = dst_slide.part.get_or_add_image_part(io.BytesIO(blob))`（`get_or_add` 会按哈希去重并分配合法 partname）。
- 搬完必须跑 `verify_pages.py <新文件> --zip`，确认 `dup_entries=0`、`crc_bad=None`。
- 形状 id 重新编号：目标页 spTree 里 `max(cNvPr/@id)+1` 起步，**组合内也要重编**（遍历 `el.iter(qn('p:cNvPr'))`）。
- 只平移顶层 `a:off`（sp: `p:spPr/a:xfrm/a:off`；pic 同；grpSp: `p:grpSpPr/a:xfrm/a:off`）。**别遍历所有 a:off** → 会把组合内子坐标也移一遍（组合里子坐标重启子空间，右移会飞出去）。
- 追加位置：插到 spTree 末尾但要在 `<p:extLst>` 之前；按源顺序 copy 以保留 z-order（如截图盖在栏面板上）。
- 搬完记得跳过占位提示：名字含 `screenshot_hint` 的“截图位”文字、源文件自己的标题/引导条、批注块之类。

## 4. 主题色（两套文件配色不同的坑）

- 直接搬过来的形状若用了 `<a:schemeClr val="accent1">`，在目标文件会按**目标文件的主题**取色（Office 主题 accent1=4472C4，可能是另一套「Review Navy」accent1=0A3192）→ 颜色变了不自知。
- 搬前先扫:

```python
import zipfile
from lxml import etree
ns={'a':'http://schemas.openxmlformats.org/drawingml/2006/main','p':'http://schemas.openxmlformats.org/presentationml/2006/main'}
z=zipfile.ZipFile('src.pptx'); x=etree.fromstring(z.read('ppt/slides/slide1.xml'))
for sc in x.iter('{%s}schemeClr'%ns['a']): print(sc.get('val'), [etree.QName(c).localname+':'+str(c.get('val')) for c in sc])
```

- 同时检查 `<p:style>`（形状内隐引主题 lnRef/fillRef/effectRef）。源页 `p:style` 数为 0 最安全；否则要么逐个去掉 style 改为显式，要么换算。
- 两套主题的 dk1 都是黑、lt1 都是白：只出现 `tx1`/`bg1` 的 schemeClr 可以放心搬。

## 5. 渲染与校验链

```bash
~/Applications/LibreOffice.app/Contents/MacOS/soffice \
  -env:UserInstallation=file:///tmp/lo_profile --headless --convert-to pdf \
  --outdir /tmp/lo_out x.pptx
python3 -c "import pymupdf; d=pymupdf.open('/tmp/lo_out/x.pdf'); d[i].get_pixmap(dpi=170).save('/tmp/p.png')"
```

- 170dpi → 2267×1275（交付）；140dpi 看版面够用更快。
- 大字体在 LO 里的换行点与 PowerPoint 略有差异（LO 对标点悬挂更宽），临界行要留 2pt 余量或降一档字号。
- 直接读 PNG 看：低分辨率缩略图里蓝色块可能“看不见”——先裁图放大确认再喊错（`get_pixmap(clip=...)`）。
- zip 校验：PowerPoint 存过的文件常带重复 media 条目，python-pptx 存回会去重、体积变小（56M→54.7M），内容不丢；`verify_pages.py` 的语义哈希能证明其余页零差异（zip md5 不行）。

## 6. 文字/格式的隐性规矩（示例模板；换模板以新模板为准，别照搬数值）

- 标题占位符：主标 36pt `Microsoft YaHei`；后半段浅灰 `E7E6E6` 32pt；**后缀（人名）是分工批注，填完删掉**。
- 黄底批注块（`矩形 N`，填人名/待办）：是分工标记不是内容，交付前删干净（它的注记要写进过程账）。
- 正文常用：红字 `C00000` 加粗、蓝标签 `0B3191` / `0A3192`、黑 `000000`、灰出处 `595959` / 来源 `767171`；字体 `Microsoft YaHei` / `微软雅黑`。
- 中文字号下限 16（规范里写死的最小 16）；模板字号撑不住时**先想加宽/换排法，再降字号**，降了要在汇报里单列「待拍板」。
- 模板里常见 `<a:endParaRPr>` 残留：删 run 不用管它；新建段落时重新 set 即可。
