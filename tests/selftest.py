#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""selftest.py · 不依赖 pytest 的自检：拿 examples/make_demo.py 的虚构 deck 把各脚本跑一遍

用法:
    python3 tests/selftest.py            # 全部（没装 LibreOffice 时自动跳过需要渲染的 2 项）
    python3 tests/selftest.py -v         # 看每条用例名

只读仓库文件，所有产物写进 tempfile 建的临时目录，跑完自动清。
"""
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(ROOT, "scripts")
DEMO = os.path.join(ROOT, "examples", "make_demo.py")
PY = sys.executable
sys.path.insert(0, SCRIPTS)


def run(*args, cwd=None):
    p = subprocess.run([PY, *args], cwd=cwd or ROOT, capture_output=True, text=True)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def md5(path):
    with open(path, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()


def wtext(path, text, mode="w"):
    with open(path, mode, encoding="utf-8") as f:
        f.write(text)


def has_soffice():
    return bool(shutil.which("soffice")) or os.path.exists(
        os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"))


class Base(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="pptx_coedit_selftest_")
        cls.demo = os.path.join(cls.tmp, "demo.pptx")
        rc, out = run(DEMO, cls.demo)
        assert rc == 0, out

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def copy(self, name):
        dst = os.path.join(self.tmp, name)
        shutil.copy(self.demo, dst)
        return dst


class TestDemoDeck(Base):
    def test_demo_has_three_pages_and_signals(self):
        from pptx import Presentation
        prs = Presentation(self.demo)
        self.assertEqual(len(prs.slides), 3)
        p2 = prs.slides[1]
        names = {sh.name for sh in p2.shapes}
        self.assertTrue({"标题", "正文", "要点1", "要点2", "矩形 1", "溢出条"} <= names, names)
        self.assertIn("xxx", prs.slides[1].notes_slide.notes_text_frame.text)
        self.assertTrue(prs.slides[2].notes_slide.notes_text_frame.text.strip())

    def test_family_of(self):
        from verify_pages import family_of
        self.assertEqual(family_of("要点1"), "要点#")
        self.assertEqual(family_of("文本框 28"), "文本框 28")   # 空格后的数字是默认名，不归族


class TestVerifyPages(Base):
    def _edit(self, dst, fn):
        from pptx import Presentation
        prs = Presentation(self.demo)
        fn(prs)
        prs.save(dst)
        return dst

    def test_expect_pass_and_fail(self):
        def edit(prs):
            p = prs.slides[1].shapes
            for sh in p:
                if sh.name == "标题":
                    sh.text_frame.paragraphs[0].runs[0].text = "二、研究进展（修订）"
        new = self._edit(os.path.join(self.tmp, "p2_text.pptx"), edit)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, new, "--expect", "2")
        self.assertEqual(rc, 0, out)
        self.assertIn("PASS", out)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, new, "--expect", "1,3")
        self.assertEqual(rc, 1, out)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, self.demo, "--expect", "2")
        self.assertEqual(rc, 1, out)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, self.demo)
        self.assertEqual(rc, 0, out)
        self.assertIn("changed pages (0)", out)

    def test_style_only_change_needs_new_signature(self):
        def edit(prs):
            from pptx.util import Pt
            for sh in prs.slides[0].shapes:
                if sh.name == "标题":
                    sh.text_frame.paragraphs[0].runs[0].font.size = Pt(30)   # 只改字号
        new = self._edit(os.path.join(self.tmp, "p1_size.pptx"), edit)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, new, "--expect", "1")
        self.assertEqual(rc, 0, out)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, new, "--no-style", "--expect", "1")
        self.assertEqual(rc, 1, out)   # 旧签名只看几何+文字：字号变了它看不见

    def test_fonts_lint_catches_and_passes(self):
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, "--fonts")
        self.assertEqual(rc, 1, out)
        self.assertIn("要点#", out)
        def edit(prs):
            from pptx.util import Pt
            for sh in prs.slides[1].shapes:
                if sh.name == "要点2":
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = Pt(18)
        new = self._edit(os.path.join(self.tmp, "fixed_fonts.pptx"), edit)
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), new, "--fonts")
        self.assertEqual(rc, 0, out)

    def test_zip_check(self):
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, "--zip")
        self.assertEqual(rc, 0, out)

    def test_json_output(self):
        rc, out = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, self.demo, "--json")
        self.assertEqual(rc, 0, out)
        self.assertIn("changed", out)


class TestTextRules(Base):
    def test_apply_rules_unify_and_report(self):
        from pptx import Presentation
        from ppt_util import apply_text_rules
        src = self.copy("rules_in.pptx")
        prs = Presentation(src)
        rep = apply_text_rules(prs.slides[1], {"unify": {"要点#": 18.0}}, verbose=False)
        self.assertEqual(rep["empty"], [])
        self.assertEqual(rep["violations"], [])
        self.assertEqual(sorted(rep["applied"]["unify:要点#"]), ["要点1", "要点2"])
        rep2 = apply_text_rules(prs.slides[1], {"unify": {"不存在的族#": 12.0}}, verbose=False)
        self.assertTrue(rep2["empty"])
        out = os.path.join(self.tmp, "rules_out.pptx")
        prs.save(out)
        rc, msg = run(os.path.join(SCRIPTS, "verify_pages.py"), out, "--fonts")
        self.assertEqual(rc, 0, msg)


class TestNotes(Base):
    MD = ("## P1 封面（约 10 秒）\n\n各位好，这是虚构示例。\n\n"
          "## P2 研究进展（约 15 秒）\n\n研究进展一页，还有占位待补。\n\n"
          "## P3 下一步计划（约 12 秒）\n\n下一步按三个阶段推进。\n")

    def test_write_verify_export_roundtrip(self):
        md = os.path.join(self.tmp, "talk.md")
        wtext(md, self.MD)
        out = os.path.join(self.tmp, "with_notes.pptx")
        rc, msg = run(os.path.join(SCRIPTS, "write_notes.py"), self.demo, md, "-o", out)
        self.assertEqual(rc, 0, msg)
        # 只写备注不改页面：默认签名应 0 页 CHANGED（备注不进默认签名）
        rc, msg = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, out)
        self.assertEqual(rc, 0, msg)
        self.assertIn("changed pages (0)", msg)
        rc, msg = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, out,
                      "--notes-only", "--expect", "1,2,3")
        self.assertEqual(rc, 0, msg)
        rc, msg = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, out, "--notes", "--expect", "1,2,3")
        self.assertEqual(rc, 0, msg)
        back = os.path.join(self.tmp, "back.md")
        rc, msg = run(os.path.join(SCRIPTS, "write_notes.py"), out, "--export-md", back)
        self.assertEqual(rc, 0, msg)
        with open(back, encoding="utf-8") as f:
            txt = f.read()
        self.assertIn("各位好", txt)
        self.assertIn("下一步按三个阶段推进", txt)

    def test_missing_section_fails(self):
        md = os.path.join(self.tmp, "short.md")
        wtext(md, "## P1 封面\n\n只有一页。\n")
        out = os.path.join(self.tmp, "short.pptx")
        rc, msg = run(os.path.join(SCRIPTS, "write_notes.py"), self.demo, md, "-o", out)
        self.assertEqual(rc, 1, msg)
        self.assertIn("缺页", msg)
        rc, msg = run(os.path.join(SCRIPTS, "write_notes.py"), self.demo, md, "-o", out, "--allow-missing")
        self.assertEqual(rc, 0, msg)

    def test_strip_notes_and_scrub_author(self):
        out = os.path.join(self.tmp, "ext.pptx")
        rc, msg = run(os.path.join(SCRIPTS, "strip_notes.py"), self.demo, out, "--scrub-author", "Tester")
        self.assertEqual(rc, 0, msg)
        rc, msg = run(os.path.join(SCRIPTS, "strip_notes.py"), out, "--check")
        self.assertEqual(rc, 0, msg)
        self.assertIn("notesSlides部件=0", msg)
        self.assertIn("Tester", msg)
        rc, msg = run(os.path.join(SCRIPTS, "verify_pages.py"), self.demo, out)
        self.assertEqual(rc, 0, msg)
        self.assertIn("notesSlides 3->0", msg)


class TestOverflow(Base):
    def test_est_mode_runs(self):
        rc, msg = run(os.path.join(SCRIPTS, "detect_overflow.py"), self.demo, "--est")
        self.assertIn(rc, (0, 1), msg)

    @unittest.skipUnless(has_soffice(), "需要 LibreOffice（soffice）渲染")
    def test_render_detect_and_exempt(self):
        rc, msg = run(os.path.join(SCRIPTS, "detect_overflow.py"), self.demo,
                      "--outdir", os.path.join(self.tmp, "ov"))
        self.assertEqual(rc, 1, msg)
        self.assertIn("溢出条", msg)
        rc, msg = run(os.path.join(SCRIPTS, "detect_overflow.py"), self.demo,
                      "--outdir", os.path.join(self.tmp, "ov"), "--exempt", "溢出条")
        self.assertEqual(rc, 0, msg)


class TestFinalize(Base):
    def _tree(self, with_script=True):
        wd = tempfile.mkdtemp(dir=self.tmp, prefix="wd_")
        work = os.path.join(wd, "产出", "01_工作版")
        os.makedirs(work)
        shutil.copy(self.demo, os.path.join(work, "演示_工作版.pptx"))
        if with_script:
            os.makedirs(os.path.join(wd, "产出", "05_脚本"))
            wtext(os.path.join(wd, "产出", "05_脚本", "脚本_第02页_r9.py"), "# stub\n")
        os.makedirs(os.path.join(wd, "产出", "04_预览图"))
        with open(os.path.join(wd, "产出", "04_预览图", "预览_第02页_r9.png"), "wb") as f:
            f.write(b"\x89PNG\r\n")
        os.makedirs(os.path.join(wd, "00_过程文档"))
        md5work = md5(os.path.join(work, "演示_工作版.pptx"))
        wtext(os.path.join(wd, "00_过程文档", "01_制作计划与过程记录.md"),
              f"# 过程账\n\n| r9 | 2026-01-01 | 字号统一 | {md5work} | [2] |\n")
        return wd

    def test_round_check(self):
        wd = self._tree(with_script=True)
        rc, msg = run(os.path.join(SCRIPTS, "finalize_check.py"), "--round", "r9", "--workdir", wd)
        self.assertEqual(rc, 0, msg)
        rc, msg = run(os.path.join(SCRIPTS, "finalize_check.py"), "--round", "9", "--workdir", wd)
        self.assertEqual(rc, 0, msg)   # 纯数字自动补 r
        wd2 = self._tree(with_script=False)
        rc, msg = run(os.path.join(SCRIPTS, "finalize_check.py"), "--round", "r9", "--workdir", wd2)
        self.assertEqual(rc, 1, msg)

    def test_snapshots_check(self):
        wd = self._tree()
        snapd = os.path.join(wd, "产出", "02_基准快照")
        os.makedirs(snapd)
        snap = os.path.join(snapd, "演示_基准_20260101_1200.pptx")
        shutil.copy(self.demo, snap)
        rc, msg = run(os.path.join(SCRIPTS, "finalize_check.py"), "--snapshots", "--workdir", wd)
        self.assertEqual(rc, 1, msg)   # 缺清单一览.md
        wtext(os.path.join(snapd, "清单一览.md"),
              "| 编号 | 文件 | md5 | 页数 | 轮次 |\n|---|---|---|---|---|\n"
              f"| ① | {os.path.basename(snap)} | {md5(snap)[:8]} | 3 | r9 |\n")
        rc, msg = run(os.path.join(SCRIPTS, "finalize_check.py"), "--snapshots", "--workdir", wd)
        self.assertEqual(rc, 0, msg)
        with open(snap, "ab") as f:
            f.write(b"\0")   # 改坏 md5
        rc, msg = run(os.path.join(SCRIPTS, "finalize_check.py"), "--snapshots", "--workdir", wd)
        self.assertEqual(rc, 1, msg)


if __name__ == "__main__":
    unittest.main(verbosity=2)
