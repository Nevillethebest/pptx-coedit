# 更新记录

本仓库的版本号对应 GitHub 的 tag / Release；技能目录名仍是 `ppt-coedit`。

## v0.2.0（2026-12-24）

从「逐页改稿 + 语义比对」扩到「整本修订轮次 + 派生交付」，并补上测试与自检。旧命令与旧产物命名全部兼容。

### 新增脚本

- `scripts/detect_overflow.py`：溢出反查。LibreOffice 转 PDF → PyMuPDF 逐段文字量出真实坐标，与所在形状框比边，报越界 pt；`--tol` 容差、`--exempt` 无害项白名单（`#` 为数字通配）、`--show-exempt`、`--est` 不渲染估算、`--pdf` 复用已转 PDF、`--json`。有非豁免越界退出码 1。
- `scripts/strip_notes.py`：去备注外发版。逐页 drop `notesSlide` 关系并删 `notesMaster`，备注部件从包里整件消失（不是清空备注文字）；`--scrub-author [名]` 改/清 core.xml 的 `author`/`last_modified_by`；`--check` 体检。
- `scripts/write_notes.py`：讲稿 md ↔ 演讲者备注。`-o` 写入（`--align center|left`）、`--check` 核对缺页/每页字数/估时（`--cps`）、`--export-md` 反向导出防漂移、`--clear` 清空文字、`--allow-missing`。

### 脚本升级

- `scripts/verify_pages.py`：
  - 新签名：字号/字体/颜色/加粗/斜体/下划线/高亮/对齐/行距/段前段后/大纲级别/文本框属性（换行、自动调整、锚点、内边距），表格逐格文字 + 段落样式，组合递归；`--no-style` 退回旧签名。
  - `--notes` 把备注并入签名、`--notes-only` 只比备注。
  - `--fonts` 同族字号检查：按形状名族（贴着非空白字符的数字归一为 `#`）比较各形状字号集合，同族不一致才报。
  - `--json` 机器可读输出；zip 信息加 `notes_master`。
- `scripts/ppt_util.py`：新增 `fam_match` / `match_shapes` / `lint_families` / `apply_text_rules(slide, rules)`——按名字族批量统一字号（整形状 / 按段 / 按 run）、行距、框宽，并回报「规则没命中（族名写错）」与「统一后仍有混排」。
- `scripts/finalize_check.py`：新增 `--round <轮名或rN>`（核整本轮脚本/预览/过程账/工作版 md5）与 `--snapshots`（核 `02_基准快照/清单一览.md` 与快照文件 md5 一致）。
- `scripts/page_script_template.py`：模板加 `BASE_MD5` 与 `assert_base_md5()`，基线被改过时旧脚本重跑会直接失败而不是改错版本。

### 文档

- `SKILL.md`：补「两类版本号：页版 vX 与修订轮次 rN」、四道校验、改法 A–H（含封板、合稿、外发版、讲稿版、整本轮）、派生目录 `07_外发版/` `08_讲稿版/`、参考清单。
- `references/workflow.md`：补 §10 整本修订轮次 rN、§11 派生交付（基准清单、外发版、讲稿版）。
- `references/pitfalls.md`：补 §7 溢出三分法、§8 同族字号统一与文案精简、§9 备注/外发版/讲稿版的坑、§10 verify_pages 新签名的盲区。
- 新增 `references/checklist.md`：每轮收尾八件套、封板、外发、讲稿四张 checklist。

### 示例、测试与工程

- `examples/make_demo.py`：演示 deck 增加同族字号不一致（`要点1` 18pt / `要点2` 16pt）、溢出矮框（`溢出条`）与 3 页演讲者备注，`assets/preview.png` 同步更新。
- 新增 `tests/selftest.py`：stdlib unittest 自检，用演示 deck 把 9 个脚本跑一遍（缺 LibreOffice 自动跳过渲染相关项）。
- 新增 `requirements.txt`（`python-pptx` / `pymupdf`）。
- README 全面更新：四道校验、60 秒试跑覆盖 `--fonts` / 溢出 / 备注 / 外发、9 个脚本一览、目录与已知限制。

## v0.1.0（2026-12-18）

初始公开版本。

- `SKILL.md` + `references/workflow.md` + `references/pitfalls.md`
- 脚本：`ppt_dump.py`、`render_preview.py`、`verify_pages.py`（几何 + 文字）、`ppt_util.py`（搬形状等）、`page_script_template.py`、`finalize_check.py`
- `examples/make_demo.py` 与 `assets/preview.png`
- 工作版 / 页版 / 基准快照三件套，一轮的固定节奏与过程账模板
