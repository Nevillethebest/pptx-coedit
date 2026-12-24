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

## 7. 溢出三分法（detect_overflow 的数怎么读）

先跑脚本再动手，别靠肉眼：`detect_overflow.py deck.pptx -p 5,8,16 --exempt "Subtitle#,文本框_等号"`。

| 类 | 现象（实测） | 怎么修 |
|---|---|---|
| **真实越界** | 整行/整段超出框（5pt 以上，尾行压底或出右界） | 精简文字（先删修饰词，**不删数据**）→ 加宽框 → 降字号（最后手段）；改完复测 |
| **标点悬挂** | 行末顿号/逗号挂在右框外 1~8pt（例 P5 阶段3_交付 3.9pt、P8 条目1_述 6.5pt） | 是悬挂不是放不下：`widen_in` 框宽 +0.1~0.15in 或删 1–2 字，**别降字号** |
| **折行压字** | 框够但末字/末标点折到下一行撞到相邻框（例 13pt「量化 LLM 解码」折行「码」压到述框 5.7pt） | 文案缩到单行（换词/删字），或整族降一档（12.0）后复测单行 |

- 行距挤压不溢出但会撞：11pt 行距 1.15 两行间只剩 2pt → `line_spacing` 1.0。
- 无害项（副标题 `Subtitle`、等号、单独数字框、原版引进页）→ 进 `--exempt`，**汇报里点名「豁免 N 处」**，不要删它。
- `--est` 估算器偏保守（CJK 1.06em 留余量），只作改前预判；以 LO 实测为准。修完 `--exempt` 后非豁免应为 0 处，最后再过一眼渲染图。

## 8. 同族字号统一 & 文案精简（apply_text_rules）

- 「同族」= 形状名里贴着非空白的数字换 `#`（`文本框_条目12_述` → `文本框_条目#_述`）；族内各框的**字号集合**要一致；框内「加粗标签 11.5 + 正文 10」是设计，不算不一致。
- 先诊断再改：`verify_pages.py deck.pptx --fonts`（一次列全 deck 不一致族），再写规则 `apply_text_rules(slide, {...})`；`rep["empty"]` 抓族名写错/该页没这族，`rep["violations"]` 抓「统一后仍有混字号 / 同族不一致」，assert 两者为空。
- **`runfix` 坑**：整族 `unify` 会把一条里加粗的「编号+名」一起压小（11.5→10.0，名字变灰）→ 用 `runfix {"文本框_措施#_行": {0: {0: 11.5, 1: 11.5, 2: 10.0}}}` 按 run，别整框 set。
- `widen_in` 只扩右边界（left 不动）；居中框两头都裁就手工 `set_xfrm(left=…, width=…)` 左右各扩。加宽后宽度可能超页边，核对 `left+width <= 12192000`。
- 文案精简要可回溯：脚本 `TRIMS = {页: {形状: {段号: 新文字}}}` + `print` 出改前改后 md5，过程账贴「旧→新」对照表；**只删修饰词/重复词，不删数据、不换口径**。
- 改完 `verify_pages --expect` 列全变了的页——**含「只降字号没删字」的页**（新签名会报 CHANGED，旧签名会漏）。

## 9. 备注 / 外发版 / 讲稿版

- **去备注 = 摘部件，不是清文字**：`strip_notes.py` drop 每页 notesSlide 关系 + notesMasterIdLst；zip 条目从 143 降到 100（示例数字）、notesSlides 0；用「清空文字」只删文字，部件还在包里，解包能看到结构。
- **外发前查元数据**：`docProps/core.xml` 的 `dc:creator`/`lastModifiedBy` 常带模板原作者（例如模板作者 `Zhang San` / 编辑器 `WPS_deadbeef`）；要清用 `strip_notes.py --scrub-author`（作者与最后修改者一起改）；顺带看 `title` 是不是「PowerPoint 演示文稿」。
- **讲稿 md 是唯一源**：单独发的讲稿文件与讲稿版备注都从它生成（`write_notes.py`）；改讲稿只改 md 重跑，别一边改 md 一边改 pptx 备注。
- 讲稿 md 格式：每页 `## Pn 标题（约 XX 秒）`，3–5 句口语；内容**只依据外发版页面文字**，不新增数据、不口播外发版没有的指标；`--check` 看缺页/字数/估时（默认 3.5 字/秒；例：20 页 ≈ 3000 字 ≈ 14 分钟）。
- 写备注后校验：默认签名（页面）应 0 页 CHANGED；备注用 `--notes-only --expect 1,…,N`。**别拿默认签名的「全 SAME」当「备注写进去了」**——备注不在默认签名里。
- 讲稿版从**外发版**出（不从工作版出）：外发版无内部备注，讲稿就是唯一备注；内部「页面备注 md」（【第 N 页】/来源/加工）与讲稿是两套，别混。

## 10. verify_pages 的盲区（升级后）与旧版对比

- 旧签名只看「形状 id/名/几何/文字/类型」：**只改字号/颜色/加粗、或只改表格单元格文字 → 判 SAME**（踩过：整套降字号 6 页全 SAME；表格改科目检不出）。
- 新签名（默认）已含：每段 对齐/行距/段前段后 + 每 run 字号/粗斜/颜色/字体/高亮 + 表格逐格文字与样式 + 组合递归；备注要 `--notes`/`--notes-only` 才比；`--no-style` 退回旧签名。
- `verify_pages --fonts` 的报法：同族各框「字号集合」不一致才报；单个框内部混排（标签+正文）不报；「文本框 28」这类默认名不归族（不会把无关框凑成族）。
- 加了样式的代价：纯字号轮（r15 那类）CHANGED 页数会变多（15 页里 6 页仅字号），**这是真实变化，不是误报**；汇报里把「几何/文字变的页」和「仅字号变的页」分开写。
