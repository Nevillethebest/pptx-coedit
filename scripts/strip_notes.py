# -*- coding: utf-8 -*-
"""strip_notes.py · 去备注外发版（把演讲者备注整部件摘掉，比「清空文字」干净）

做法：逐页 drop 掉 slide→notesSlide 的关系，再删 presentation 的 notesMasterIdLst 与 notesMaster 关系。
不做任何文字清空——部件从包里整个消失（zip 条目数会少一截，notesSlides 数变 0）。

用法:
  python3 strip_notes.py 工作版.pptx 外发版.pptx
  python3 strip_notes.py 工作版.pptx 外发版.pptx --scrub-author "张三"
  python3 strip_notes.py 工作版.pptx 外发版.pptx --scrub-author      # 作者/最后修改者清空
  python3 strip_notes.py 外发版.pptx --check                        # 只体检：还有没有备注部件/元数据是什么

为什么不用「把备注文字清空」：清空只删文字，notesSlide 部件、notesMaster、版式仍在包里，
对一份 143 个条目的 pptx 只是少了文字，外发时别人解包还能看到结构；drop rel 后整包只剩 100 个条目（示例数字）。
元数据提醒：外发前看一眼 author / last_modified_by（模板原带的例如 Zhang San / WPS_deadbeef），
文件属性里会露出原作者，要改就传 --scrub-author。
"""
import argparse
import hashlib
import sys
import zipfile

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn


def md5(path):
    return hashlib.md5(open(path, "rb").read()).hexdigest()


def notes_rels(part):
    return [(rid, rel) for rid, rel in part.rels.items() if rel.reltype == RT.NOTES_SLIDE]


def inspect(path):
    prs = Presentation(path)
    z = zipfile.ZipFile(path)
    names = z.namelist()
    notes_parts = sum(1 for n in names if n.startswith("ppt/notesSlides/") and "/_rels/" not in n and n.endswith(".xml"))
    notes_master = sum(1 for n in names if n.startswith("ppt/notesMasters/") and "/_rels/" not in n and n.endswith(".xml"))
    with_notes = sum(1 for s in prs.slides if s.has_notes_slide)
    cp = prs.core_properties
    print(f"[inspect] {path}")
    print(f"  md5={md5(path)}  slides={len(prs.slides)}  zip_entries={len(names)}"
          f"  notesSlides部件={notes_parts}  notesMasters部件={notes_master}  有备注的页={with_notes}")
    print(f"  元数据: author={cp.author!r}  last_modified_by={cp.last_modified_by!r}"
          f"  title={cp.title!r}  modified={cp.modified}")
    return notes_parts == 0 and notes_master == 0


def strip(src, out, scrub_author=None):
    prs = Presentation(src)
    dropped = 0
    for s in prs.slides:
        for rid, _rel in notes_rels(s.part):
            s.part.drop_rel(rid)
            dropped += 1
    # presentation 级的 notesMasterIdLst + notesMaster 关系
    pres_el = prs.part._element
    lst = pres_el.find(qn("p:notesMasterIdLst"))
    if lst is not None:
        pres_el.remove(lst)
    dropped_master = 0
    for rid, rel in list(prs.part.rels.items()):
        if rel.reltype == RT.NOTES_MASTER:
            prs.part.drop_rel(rid)
            dropped_master += 1
    if scrub_author is not None:
        prs.core_properties.author = scrub_author
        prs.core_properties.last_modified_by = scrub_author
    prs.save(out)
    print(f"saved: {out}")
    print(f"  摘掉 notesSlide 关系 {dropped} 条、notesMaster 关系 {dropped_master} 条")
    ok = inspect(out)
    print("  结果: " + ("无备注部件 ✔" if ok else "!! 仍残留备注部件"))
    return ok


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--scrub-author", nargs="?", const="", default=None, help="改写 author/last_modified_by；不给值=清空")
    ap.add_argument("--check", action="store_true", help="只体检不生成")
    a = ap.parse_args()
    if a.check:
        return 0 if inspect(a.src) else 1
    if not a.out:
        ap.error("要么给 src 和 out，要么用 --check")
    return 0 if strip(a.src, a.out, a.scrub_author) else 1


if __name__ == "__main__":
    sys.exit(main())
