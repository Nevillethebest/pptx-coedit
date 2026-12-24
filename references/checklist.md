# references/checklist.md · 每轮收尾与派生的机械清单

## A. 每轮（页版 vX 或整本轮 rN）收尾八件套

| # | 落点 | 怎么核 |
|---|---|---|
| 1 | **脚本**落盘可复跑（`BASE_MD5` 已填） | `ls 产出/05_脚本`；重跑一次输出 md5 不变 |
| 2 | **页版/整本轮产物**另存不覆盖旧版 | 旧文件 md5 没变 |
| 3 | `verify_pages.py 上一轮 本轮 --expect <变了的页>` | PASS（含字号/颜色/表格/备注按需加 `--notes`/`--notes-only`） |
| 4 | `detect_overflow.py 本轮` 真溢出 0 | 退出码 0；豁免项在汇报里点名 |
| 5 | `verify_pages.py 本轮 --fonts` 同族一致 | 退出码 0（或差异已列「待拍板」） |
| 6 | **预览图**（交付 170dpi；改动页 + 接缝页） | 看图确认无压边/折行错位/批注残留 |
| 7 | **工作版**已 `cp` 同步、md5 记进过程账 | `finalize_check.py --page N --ver vX --date YYYYMMDD` 或 `--round <轮名>` |
| 8 | **汇报**：结论 → 逐页做法 → 校验数字 → 产物 → 待拍板 2–3 条 | 用 `present_files` 附预览/成品 |

> 过程账没记 md5 = 未交付；预览没出 = 未交付；「待拍板」为 0 条也要写「无」。
> 日常还该记一条 `finalize_check.py --all --md5` 看页版三件套是否齐全。

## B. 封板基准（派生）

1. `cp 工作版 产出/02_基准快照/<名>_基准[_vN]_YYYYMMDD[_页数][ _rN].pptx`；
2. `chmod 444`；md5 写进 `产出/02_基准快照/清单一览.md`（编号 ①②③ / 日期 / md5 / 页数 / 对应轮次 / 是否现行）；
3. 过程账「基线声明」加一段；旧快照保留只读；
4. `finalize_check.py --snapshots` PASS。

## C. 去备注外发版（派生）

1. `strip_notes.py 工作版.pptx 产出/07_外发版/<名>_外发版_YYYYMMDD.pptx`；
2. 看输出：`notesSlides 0 / notesMasters 0`、zip 条目变少（例 143→100）；
3. `verify_pages.py 工作版 外发版`：正文页全 SAME、notes 部件 N→0、dup=0；
4. 看元数据 `author/last_modified_by`（模板原带作者名）→ 要清就 `--scrub-author`；
5. 全包搜一遍旧备注正文（`zipgrep 备注关键字`）命中 0。

## D. 讲稿版（派生）

1. 讲稿 md 一页一节 `## Pn 标题（约 XX 秒）`，每页 3–5 句口语，**只依据外发版页面文字、不新增数据**；
2. `write_notes.py 外发版.pptx 讲稿.md --check`：缺页 0、字数与估时合理（3.5 字/秒）；
3. `write_notes.py 外发版.pptx 讲稿.md -o 产出/08_讲稿版/<名>_讲稿版_YYYYMMDD.pptx`；
4. `verify_pages.py 外发版 讲稿版 --expect <无>` 不行（备注不参与默认签名）→ 用 `--notes-only --expect 1,…,N` PASS；再跑默认签名应 0 页 CHANGED（页面没动）；
5. 讲稿文件（md/docx/pdf）与讲稿版备注同源；改讲稿只改 md，重新跑第 3 步。
