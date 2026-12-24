# pptx-coedit

> **给一份已经在改的 .pptx 做多轮协同修改的 Agent Skill。**
> 工作版唯一在改；每改一页落一个可回跑的脚本、一个整本页版、一张预览图；逐页语义校验（含字号/颜色/表格/高亮）+ 溢出实测 + 同族字号检查；每一轮都答得出四个问题：
> **改了哪几页 / 没改的是不是真没动 / 怎么回退 / 下次从哪份接着改。**
> 收尾还能派生三样东西：**封板基准快照**、**去备注外发版**、**讲稿版（讲稿 md ↔ 演讲者备注）**。

![演示 deck 第 2 页](assets/preview.png)

> 上图是 `examples/make_demo.py` 生成的虚构演示 deck 第 2 页（改前），故意埋了几类「待办痕迹 / 待体检项」：
> 黄底分工批注块 `矩形 1`（交付前要删）、占位文字 `xxx`、同族字号不一致的 `要点1`(18pt) / `要点2`(16pt)（`verify_pages --fonts` 会报）、以及红框标出的矮框 `溢出条`（两行字越出下边界，`detect_overflow.py` 会报 8.8pt）。这些正是这套流程里校验、溢出检查与收尾检查要防的事。

仓库名叫 **pptx-coedit**，技能名与安装目录名是 **`ppt-coedit`**（见「安装」，`git clone` 时目录改成它即可）。

---

## 什么时候用

- 一份**已经在改的**汇报演示稿（十几页到几十页），多人在不同页上各自补内容，负责人反复交回新版本；
- 你要按页做增量修改：改第 N 页文字/时间列、把同事交来的内容块按现模板填进来、在某个版本上新增一页导致页号整体前移、把两份各做几页的稿子合成合稿、把某个阶段版封板当新基准；
- 整本修订轮次：全稿统一字号/行距/版式并防溢出；
- 收尾派生：把当前版存成只读基准快照、去备注做外发版、拿外发版写讲稿并灌进演讲者备注；
- 每一轮都要能拿出来交代：改了哪几页、为什么、别的页一页没动。

**不用**：从零新建一套 PPT（生成类工具的事）；**从页面内容起草讲稿正文**（讲稿由你写，本技能负责把讲稿 md 灌成演讲者备注、核对缺页/字数/估时、并反向导出防漂移）；做格式转换。

## 为什么不是「让 AI 直接改 pptx」

直接让模型对 pptx 动手，常见的翻车是：改崩了不知道从哪回退；说「只改了第 5 页」但别的页被顺手动了（或者只改了字号/表格文字，旧比对看不出来）；排版溢出要到发出去才发现；备注带着内部口径就外发了；上一轮改的哪几页这轮已经说不清。

这套打法把每一轮拆成六件有实物的事：

| 环节 | 产物 | 回答什么问题 |
|---|---|---|
| 唯一在改的**工作版** | `产出/01_工作版/…_工作版.pptx` | 现在以哪份为准 |
| 可回跑的**脚本** | `产出/05_脚本/脚本_第NN页_vX.py`（头里写死 `BASE_MD5`） | 这一页到底怎么改的、能不能重放 |
| 整本另存的**页版** | `产出/03_分页版本/第NN页_页面名_vX_MMDD.pptx` | 改坏了退回哪一版、想挑着用怎么办 |
| 逐页**语义比对** | `verify_pages.py old new --expect N` | 是不是只有这一页变了（多改少改直接 FAIL；字号/颜色/行距/表格/高亮/备注都能检出） |
| **溢出实测 + 同族字号** | `detect_overflow.py`、`verify_pages.py --fonts` | 字是不是真的越出框、同族形状字号一不一致 |
| **预览图 + 过程账** | `产出/04_预览图/…png`、`00_过程文档/01_…记录.md` | 版面长什么样、这轮口径和待定项是什么 |

## 三个文件角色（类比 git）

| 角色 | 是什么 | git 类比 |
|---|---|---|
| **页版** | 某页某轮的历史留痕：从当时工作版改这一页、整本另存。**只增不盖**，不继续在它上面改 | 历次提交里的改动 |
| **基准快照** | 某人交回那一刻、或阶段封板的整本只读副本：`产出/02_基准快照/<名>_基准_YYYYMMDD_HHMM.pptx`（`chmod 444`），建 `清单一览.md` 记编号/md5/页数/对应轮次 | tag |
| **工作版** | 此刻的整本：`cp 页版 工作版` 累积出来的唯一在改起点，也是每轮脚本的 `BASE` | 分支 HEAD |

铁律一句话：**永远不要拿某个页版当 BASE**——它生成之后别人再改的页，它里面没有。

### 两类版本号：页版 vX 与修订轮次 rN

| 形态 | 什么时候 | 产物与命名 |
|---|---|---|
| **页版 vX** | 单页小改（改字、改时间列、填一页内容） | `第NN页_页面名_vX_MMDD.pptx` + `预览_第NN页_vX_MMDD.png` + `脚本_第NN页_vX.py` |
| **轮次 rN** | 一轮动多页/整本（字号统一与防溢出、全稿重排、合稿后整体调） | 整本另存（名里带轮名或 `rN`）、脚本 `脚本_<页>_<轮名>_vX.py`、预览 `预览_第NN页_<轮名>_vX.png`，过程账「版本账」记一行 |

轮次里落脚本、出预览、做校验一样不能少；轮次名/`rN` 必须出现在文件名里（`finalize_check --round` 靠它找）。

## 一轮的固定节奏

0. **接单核对**：查锁文件（`.~<名>`）、`md5` 对齐过程账、看页号表（页号会因插页前移）
1. **读结构**：`ppt_dump.py` 看目标页的形状名、几何、run 结构（不猜）
2. **看现状图**：`render_preview.py` 渲染目标页（和源页，如果是搬运场景）
3. **写脚本**：一页一个 `脚本_第NN页_vX.py`，头注释写清基线、口径原话、改动清单；头里 `BASE_MD5` + `assert_base_md5()` 防改错版本；批量统一字号/行距用 `ppt_util.apply_text_rules(slide, rules)`
4. **校验四道**：
   - **溢出实测**：`detect_overflow.py 新.pptx -p 目标页`（LibreOffice 转 PDF + PyMuPDF 逐段文字量与形状框比边；`--est` 改前预估，`--exempt` 无害项白名单）
   - **渲染看图**：肉眼查压边、折行、批注没删净、字号比例
   - **语义比对**：`verify_pages.py 上一版 新版 --expect N`（只有目标页 CHANGED 才 PASS；`--fonts` 查同族字号一致；`--notes-only` 查只有备注变；`--no-style` 退回旧签名）
   - **包检查**：zip 重复条目、CRC、notesSlides 部件数（`verify_pages.py` 自动报）
5. **落盘同步**：存页版 → `cp 页版 工作版` → 出 170dpi 预览 → `finalize_check.py`（`--page` / `--all` / `--round` / `--snapshots`）机械核对
6. **记录 + 汇报**：过程账加一节（输入/改动/产物/待确认），汇报附预览与待拍板项

详细规则、过程账模板、基线切换、封板与合稿、整本轮与派生交付流程在 [`references/workflow.md`](references/workflow.md)；
python-pptx 技法片段与踩过的坑（中文版面估算、文本框高度与客户端裁字、跨文件搬形状、主题色、溢出三分法、同族字号与精简、备注/外发/讲稿、zip 重复条目、LibreOffice 渲染链）在 [`references/pitfalls.md`](references/pitfalls.md)；
每轮收尾八件套与派生交付 checklist 在 [`references/checklist.md`](references/checklist.md)；
给 Agent 读的操作说明在 [`SKILL.md`](SKILL.md)。

## 目录约定（项目内，周期开始时建一次）

```
<工作目录>/
├── 00_过程文档/
│   ├── 01_制作计划与过程记录.md   # 唯一过程账：进度表、基线声明、逐页「输入/改动/取舍/待确认」
│   └── 00_素材清单.md             # 只读素材清单（别人交来的原文件进来就留档）
├── 产出/
│   ├── 01_工作版/                 # 唯一在改的累积版（HEAD）
│   ├── 02_基准快照/               # 交回/封板的只读副本：<名>_基准_YYYYMMDD_HHMM.pptx + 清单一览.md
│   ├── 03_分页版本/               # 第NN页_页面名_vX_MMDD.pptx（整本另存，只改目标页）
│   ├── 04_预览图/                 # 预览_第NN页_vX_MMDD.png（LibreOffice→PyMuPDF，170dpi）
│   ├── 05_脚本/                   # 脚本_第NN页_vX.py
│   ├── 06_合稿/                   # （可选）与别人合稿的整本
│   ├── 07_外发版/                 # （派生）去备注整部件的外发版：<名>_外发版_YYYYMMDD.pptx
│   └── 08_讲稿版/                 # （派生）讲稿 md + 讲稿版 pptx（备注=讲稿）
└── 素材/                          # 只读：模板/参考/同事交来的原文件
```

## 安装

**它是一份 Agent Skill**：`SKILL.md` 给 Agent 读，`scripts/` 是随技能走的命令行工具。装到 Agent 的 skills 目录即可，以 WorkBuddy 为例：

```bash
# 目录名必须是 ppt-coedit（SKILL.md 里的 name 与脚本自定位默认都按这个名）
git clone https://github.com/Nevillethebest/pptx-coedit.git ~/.workbuddy/skills/ppt-coedit
```

其他 Agent（Claude Code 等）放到它自己的 skills 目录，如 `~/.claude/skills/ppt-coedit`；
脚本会按 `PPT_COEDIT_HOME` → `~/.workbuddy/skills` → `~/.claude/skills` → `~/.codex/skills` 的顺序找 `ppt_util.py`，也可显式指定：

```bash
export PPT_COEDIT_HOME=/你的路径/pptx-coedit
```

依赖（都不大，装一次；或 `pip install -r requirements.txt`）：

| 依赖 | 用来做什么 | 安装 |
|---|---|---|
| Python 3.9+ | 跑脚本 | — |
| `python-pptx` | 读/改 pptx（`ppt_dump` / `verify_pages` / 改页脚本都需要） | `pip install python-pptx` |
| `pymupdf` | 把 PDF 渲成 PNG 预览、把文字量出坐标来查溢出 | `pip install pymupdf` |
| LibreOffice（`soffice`） | pptx → PDF（预览图与 `detect_overflow` 实测需要） | `brew install --cask libreoffice`；非标准路径用 `SOFFICE=/path/to/soffice` 指定 |

没装 LibreOffice 时其余工具照常可用，`detect_overflow.py --est` 也能用估算器预判。

## 60 秒试跑（用虚构演示 deck，不碰你的文件）

```bash
cd examples
python3 make_demo.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx   # 生成 3 页演示稿（含批注块/占位/同族字号不一/溢出框/备注）

# 1) 看第 2 页结构（形状名、几何、文字）
python3 ../scripts/ppt_dump.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx -p 2

# 2) 看现状图
python3 ../scripts/render_preview.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx -p 2 --outdir /tmp/demo/out

# 3) 体检：同族字号不一致 + 溢出各一处（都故意埋在第 2 页，退出码 1）
python3 ../scripts/verify_pages.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx --fonts
python3 ../scripts/detect_overflow.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx

# 4) 写一个改第 2 页的脚本（改完存成整本页版）——下面是全部内容
cat > /tmp/demo/改第2页.py <<'EOF'
import os, sys
sys.path.insert(0, os.path.join(os.environ["PPT_COEDIT_HOME"], "scripts"))
from pptx import Presentation
from ppt_util import delete_shapes, shape_by_name

prs = Presentation("/tmp/demo/产出/01_工作版/启动会_工作版.pptx")
slide = prs.slides[1]                                # 第 2 页（索引 = 页号 - 1）
delete_shapes(slide, ["矩形 1"])                     # 删黄底分工批注块
shape_by_name(slide, "正文").text_frame.paragraphs[1].runs[0].text = "正在开展可行性验证，下一步启动原型验证。"
os.makedirs("/tmp/demo/产出/03_分页版本", exist_ok=True)
prs.save("/tmp/demo/产出/03_分页版本/第02页_研究进展_v1_20261224.pptx")
EOF
PPT_COEDIT_HOME=$(cd .. && pwd) python3 /tmp/demo/改第2页.py

# 5) 校验：只有第 2 页变了（多改少改都 FAIL，退出码 1）
python3 ../scripts/verify_pages.py \
  /tmp/demo/产出/01_工作版/启动会_工作版.pptx \
  /tmp/demo/产出/03_分页版本/第02页_研究进展_v1_20261224.pptx --expect 2

# 6) 派生：讲稿 md ↔ 备注、去备注外发版
mkdir -p /tmp/demo/产出/07_外发版 /tmp/demo/产出/08_讲稿版
printf '## P1 封面\n\n各位好。\n\n## P2 研究进展\n\n研究进展一页。\n\n## P3 下一步计划\n\n下一步按三个阶段推进。\n' > /tmp/demo/讲稿.md
python3 ../scripts/write_notes.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx /tmp/demo/讲稿.md -o /tmp/demo/产出/08_讲稿版/启动会_讲稿版.pptx
python3 ../scripts/write_notes.py /tmp/demo/产出/08_讲稿版/启动会_讲稿版.pptx --export-md /tmp/demo/导出.md   # 反向导出防漂移
python3 ../scripts/strip_notes.py /tmp/demo/产出/01_工作版/启动会_工作版.pptx /tmp/demo/产出/07_外发版/启动会_外发版.pptx --scrub-author
```

第 5 步输出应为 `changed pages (1): [2]` 与 `[expect] 期望变更页 [2] / 实测 [2] -> PASS`；
写备注后 `verify_pages.py 工作版 讲稿版` 应为 `changed pages (0)`（默认签名不含备注，页面一页没动），加 `--notes-only --expect 1,2,3` 则三页都 CHANGED。

真正干活时，每页脚本从 `scripts/page_script_template.py` 拷改常量；一轮收尾跑 `finalize_check.py --page N --ver vX --date YYYYMMDD` 核对六个落点（脚本 / 页版 / 预览 / 工作版 md5 / 过程账 / 底稿），整本修订轮跑 `--round rN`，封板后跑 `--snapshots`。

## 脚本一览

| 脚本 | 用途 |
|---|---|
| `scripts/ppt_dump.py` | 看 deck：某几页的形状名/几何/文字，`--runs` 带字体字号颜色，`--text` 只看文字 |
| `scripts/render_preview.py` | LibreOffice 渲染成 PDF → PyMuPDF 出 PNG（`-p 页`、`--dpi`、`--prefix`、`--pdf-only`） |
| `scripts/verify_pages.py` | 两版逐页语义比对：形状 id/名/几何/文字 + **字号/字体/颜色/加粗/下划线/高亮/行距/对齐/段距/文本框属性** + **表格逐格内容与段落样式** + 组合递归。`--expect N[,M]` 断言变更页；`--notes` / `--notes-only` 比备注；`--no-style` 旧签名；`--fonts` 同族字号检查；`--zip` 包检查；`--json` |
| `scripts/detect_overflow.py` | 溢出反查：LibreOffice→PDF→PyMuPDF 逐段文字量出真实坐标，与所在形状框比边报越界 pt（`-p` 页、`--tol` 容差、`--exempt` 白名单、`--show-exempt`、`--est` 不渲染估算、`--pdf` 复用、`--json`） |
| `scripts/strip_notes.py` | 去备注外发版：逐页 drop notesSlide 关系 + 删 notesMaster，备注部件整件从包里消失；`--scrub-author [名]` 改写/清空 core.xml 元数据；`--check` 体检 |
| `scripts/write_notes.py` | 讲稿 md ↔ 演讲者备注：`-o` 写入（`--align`）、`--check` 核对缺页/字数/估时、`--export-md` 反向导出、`--clear` 清空文字、`--allow-missing` |
| `scripts/ppt_util.py` | 改页常用动作：`copy_shapes`（跨文件搬形状，图片走 `get_or_add_image_part` 防重名）、`delete_shapes`、`drop_runs`、`set_run_text`、`set_xfrm`、`shape_by_name`、`recommend_height`、`apply_text_rules` / `lint_families`（按名字族统一字号/行距/框宽 + 覆盖检查） |
| `scripts/page_script_template.py` | 分页改稿脚本骨架（含 `BASE_MD5` 基线断言），拷到 `产出/05_脚本/` 改常量 |
| `scripts/finalize_check.py` | 收尾一致性检查：`--page N --ver vX --date YYYYMMDD` 核三件套/工作版 md5/过程账；`--all [--md5]` 扫缺件；`--round rN` 核整本轮；`--snapshots` 核基准清单 md5 |
| `examples/make_demo.py` | 生成上面试跑用的虚构 3 页演示 deck（含批注块/占位/同族字号不一/溢出框/备注） |
| `tests/selftest.py` | 自检（stdlib unittest）：用演示 deck 把 9 个脚本跑一遍，缺 LibreOffice 自动跳过渲染两项 |

## 自检

```bash
pip install -r requirements.txt
python3 tests/selftest.py -v
```

覆盖：演示 deck 生成、语义比对（含「只改字号旧签名看不见」与「表格改一格」）、`--fonts`、`apply_text_rules`、备注写入/导出/缺页报错、`--notes-only`、去备注与元数据改写、溢出实测与豁免、`--round` 与 `--snapshots`。

## 已知限制

- **只做已有 .pptx 的增量修改与派生交付**：不负责从零生成 PPT，也不负责从页面内容起草讲稿正文（讲稿内容由你写，技能负责灌进备注、核对与导出）。
- **需要 Agent 能执行 shell / python**；纯聊天窗口的 Agent 用不了脚本，只能读 SKILL.md 里的方法论。
- **预览是 LibreOffice 渲染，不是 PowerPoint**：大字体换行点、标点悬挂、缺失字体的回退都可能与客户端略有差异；预览用来排查溢出，临界行要留余量。页数也会随字体漂移，所以**页号不是地址**——形状名 + 文本指纹才是锚点。
- **`detect_overflow` 的判定是几何近似**：按文字外框与形状框比边，再把无害项（标点悬挂等）列进 `--exempt`；它报的是「字有没有出框」，不替代肉眼看图。
- **备注支持读写文字与整部件摘除**，不做备注页版式级的复杂编辑；批注只做清理与记录；动画、切换、母版级别的改动不在范围。
- **Windows 未测**；Linux 需自备 `soffice`。
- 目录约定与过程账是「约定的打法」，不是强制的程序规则——团队可以按自己的目录改名，校验脚本本身不关心路径。

## 出处

这套流程是从一份十几页、多人分页协作的汇报演示稿的真实多轮修改里沉淀出来的：改字、搬内容块、封板、合稿、整本统一字号与防溢出、出去备注外发版、再按外发版写讲稿灌备注，每一轮都靠这套脚本做语义比对、溢出实测与收尾检查。
仓库内容已全部脱敏：示例与截图来自 `examples/make_demo.py` 生成的虚构 deck，文档里的数字均为示例，不含任何真实项目、机构或个人信息。

## 协议

[Apache-2.0](LICENSE)。分发时请保留 [NOTICE](NOTICE)。
