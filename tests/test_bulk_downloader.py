#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Automated unit and mocked end-to-end integration tests for
notebooklm_win_bulk_download.py.

Run on Windows or macOS/Linux:
    python -m unittest discover -s tests -v
"""

from __future__ import annotations

import asyncio
import csv
import json
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import notebooklm_win_bulk_download as mod  # noqa: E402


class FakeRun:
    """Minimal run stub for testing inline Markdown token rendering."""

    def __init__(self, text: str) -> None:
        self.text = text
        self.bold = False
        self.font = SimpleNamespace(name="")


class FakeParagraph:
    """Minimal paragraph stub capturing runs and hyperlinks."""

    def __init__(self) -> None:
        self.runs: list[FakeRun] = []
        self.hyperlinks: list[tuple[str, str]] = []

    def add_run(self, text: str) -> FakeRun:
        run = FakeRun(text)
        self.runs.append(run)
        return run


class TestWindowsCompatibility(unittest.TestCase):
    """Tests for Windows path, filename, and encoding safety."""

    def test_tc01_illegal_chars_and_whitespace(self) -> None:
        cleaned = mod.sanitize_windows_name('  a<b>c:d"e/f\\g|h?i*j . ')
        self.assertEqual(cleaned, "a_b_c_d_e_f_g_h_i_j")

    def test_tc02_reserved_device_names(self) -> None:
        for name in ("CON", "prn", "Aux", "NUL", "COM1", "LPT9"):
            self.assertEqual(mod.sanitize_windows_name(name), f"_{name}")

    def test_tc03_empty_and_max_path_stem_guard(self) -> None:
        self.assertEqual(mod.sanitize_windows_name("   ...  "), "untitled")
        stem = mod.build_unique_stem("超长标题" * 30, "1234567890abcdef")
        self.assertTrue(stem.endswith("_12345678"))
        self.assertLessEqual(len(stem), 65 + 1 + 8)


class TestArtifactAndCliParsing(unittest.TestCase):
    """Tests for SDK artifact normalization, readiness checks, and CLI flags."""

    def test_tc04_normalize_artifact_kind_variants(self) -> None:
        class DummyEnum:
            def __init__(self, name: str) -> None:
                self.name = name

        cases = [
            (SimpleNamespace(kind=DummyEnum("REPORT")), "report"),
            (SimpleNamespace(kind=DummyEnum("STUDY_GUIDE")), "report"),
            (SimpleNamespace(kind=DummyEnum("SLIDE_DECK")), "slides"),
            (SimpleNamespace(type="SLIDES"), "slides"),
            (SimpleNamespace(kind=DummyEnum("CINEMATIC_VIDEO")), "video"),
            (SimpleNamespace(kind="VIDEO"), "video"),
            (SimpleNamespace(kind="AUDIO"), "audio"),
            (SimpleNamespace(kind="INFOGRAPHIC"), "infographic"),
            (SimpleNamespace(kind="MIND_MAP"), "mindmap"),
            (SimpleNamespace(kind="QUIZ"), "quiz"),
            (SimpleNamespace(kind="FLASHCARDS"), "flashcards"),
            (SimpleNamespace(kind="DATA_TABLE"), "table"),
        ]
        for artifact, expected in cases:
            self.assertEqual(mod.normalize_artifact_kind(artifact), expected)

    def test_tc05_is_artifact_ready(self) -> None:
        self.assertEqual(mod.is_artifact_ready(SimpleNamespace(is_completed=True, status="COMPLETED")), (True, "COMPLETED"))
        self.assertEqual(mod.is_artifact_ready(SimpleNamespace(is_completed=False, status="PROCESSING")), (False, "PROCESSING"))
        self.assertEqual(mod.is_artifact_ready(SimpleNamespace(status="FAILED")), (False, "FAILED"))

    def test_tc06_parse_types_filter(self) -> None:
        self.assertEqual(mod.parse_types_filter(None), mod.ALL_TARGET_TYPES)
        self.assertEqual(mod.parse_types_filter("report,ppt,quiz,data-table"), {"report", "slides", "quiz", "table"})
        with self.assertRaises(ValueError):
            mod.parse_types_filter("report,nonexistent_type")

    def test_tc07_cli_defaults_and_offline_toggles(self) -> None:
        parser = mod.build_arg_parser()
        default_args = parser.parse_args([])
        self.assertTrue(default_args.convert_docx)
        self.assertTrue(default_args.rewrite_links)
        self.assertTrue(default_args.offline_html)
        self.assertEqual(default_args.concurrency, 3)
        self.assertEqual(default_args.retries, 4)
        self.assertEqual(default_args.slide_format, "both")

        toggled = parser.parse_args(["--no-convert-docx", "--no-rewrite-links", "--no-offline-html"])
        self.assertFalse(toggled.convert_docx)
        self.assertFalse(toggled.rewrite_links)
        self.assertFalse(toggled.offline_html)


class TestConvertersAndInlineFormatting(unittest.TestCase):
    """Tests for CSV BOM export, inline Word run parsing, and Markdown-to-HTML rendering."""

    def test_tc08_flashcards_csv_utf8_sig_bom(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            json_p = tmp_path / "cards.json"
            csv_p = tmp_path / "cards.csv"
            json_p.write_text(
                json.dumps({"cards": [{"front": "问题1", "back": "答案1"}, {"question": "Q2", "answer": "A2"}]}),
                encoding="utf-8",
            )
            self.assertTrue(mod.export_flashcards_csv(json_p, csv_p))
            raw = csv_p.read_bytes()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
            with csv_p.open("r", encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows, [["Front_问题", "Back_答案"], ["问题1", "答案1"], ["Q2", "A2"]])

    def test_tc09_append_inline_markdown_runs(self) -> None:
        para = FakeParagraph()

        def fake_add_link(p: FakeParagraph, text: str, url: str) -> None:
            p.hyperlinks.append((text, url))

        with patch.object(mod, "add_docx_hyperlink", side_effect=fake_add_link):
            mod.append_inline_markdown_runs(
                para,
                "查看 **重点** `[code]` 与 [视频](../04_Videos/demo.mp4) 结束",
            )

        self.assertEqual(para.hyperlinks, [("视频", "../04_Videos/demo.mp4")])
        self.assertTrue(any(r.text == "重点" and r.bold for r in para.runs))
        self.assertTrue(any(r.text == "[code]" and r.font.name == "Consolas" for r in para.runs))

    def test_tc10_inline_image_in_word_runs(self) -> None:
        para = FakeParagraph()

        def fake_add_link(p: FakeParagraph, text: str, url: str) -> None:
            p.hyperlinks.append((text, url))

        with patch.object(mod, "add_docx_hyperlink", side_effect=fake_add_link):
            mod.append_inline_markdown_runs(para, "说明见 ![图解](../06_Infographics/a.png) 即可")

        self.assertEqual(para.hyperlinks, [("[图片: 图解]", "../06_Infographics/a.png")])
        self.assertFalse(any("!" in r.text for r in para.runs))

    def test_tc11_markdown_to_html_body_escaping_and_structure(self) -> None:
        md = "# 标题\n\n- 条目 [本地](../04_Videos/a.mp4)\n\n> 引用\n\n```py\nx = 1 < 2\n```\n"
        rendered = mod.markdown_to_html_body(md)
        self.assertIn("<h1>标题</h1>", rendered)
        self.assertIn('href="../04_Videos/a.mp4"', rendered)
        self.assertIn("<blockquote>引用</blockquote>", rendered)
        self.assertIn("x = 1 &lt; 2", rendered)


class TestCodeReviewRegressions(unittest.TestCase):
    """Regression tests for Code Review P1/P2 fixes."""

    def test_tc15_percent_encoding_special_chars_and_portal(self) -> None:
        encoded = mod.encode_md_url("04_Videos/第1章 #核心 100% (2026).mp4")
        self.assertEqual(encoded, "04_Videos/%E7%AC%AC1%E7%AB%A0%20%23%E6%A0%B8%E5%BF%83%20100%25%20%282026%29.mp4")
        self.assertNotIn("#", encoded)
        self.assertNotIn("(", encoded)
        self.assertNotIn(")", encoded)

    def test_tc16_rule_c_word_boundary_guard(self) -> None:
        self.assertFalse(mod.title_mentioned_in_text("Test", "This is a Test report."))
        self.assertFalse(mod.title_mentioned_in_text("Overview", "Multiple Overviews exist here."))
        self.assertTrue(mod.title_mentioned_in_text("Overview", "Please watch the Overview video."))
        self.assertTrue(mod.title_mentioned_in_text("高频考点闪卡", "请复习高频考点闪卡加深记忆"))

    def test_tc17_atomic_part_download_and_cleanup(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            sem = asyncio.Semaphore(1)

            async def run_cases():
                ok_target = tmp_path / "ok.mp4"

                async def write_ok(p: Path):
                    self.assertTrue(p.name.endswith(".part"))
                    p.write_bytes(b"video-bytes")

                rec_ok = await mod.download_single_job(
                    sem, "video", "ok", "id1", "mp4", ok_target, "04_Videos/ok.mp4", False, 1, write_ok
                )
                self.assertEqual(rec_ok.status, "downloaded")
                self.assertTrue(ok_target.is_file())
                self.assertFalse(ok_target.with_name("ok.mp4.part").exists())

                fail_target = tmp_path / "fail.mp4"

                async def write_partial_then_fail(p: Path):
                    p.write_bytes(b"half-corrupt")
                    raise RuntimeError("network drop")

                rec_fail = await mod.download_single_job(
                    sem, "video", "fail", "id2", "mp4", fail_target, "04_Videos/fail.mp4", False, 0, write_partial_then_fail
                )
                self.assertEqual(rec_fail.status, "failed")
                self.assertFalse(fail_target.exists())
                self.assertFalse(fail_target.with_name("fail.mp4.part").exists())

            asyncio.run(run_cases())

    def test_tc18_retry_async_and_open_client_variants(self) -> None:
        attempts = {"n": 0}

        async def flaky():
            attempts["n"] += 1
            if attempts["n"] < 2:
                raise ConnectionError("transient")
            return "ok"

        with patch.object(mod.asyncio, "sleep", return_value=None):
            res = asyncio.run(mod.retry_async("flaky", flaky, max_retries=2))
        self.assertEqual(res, "ok")
        self.assertEqual(attempts["n"], 2)

        async def always_fail():
            raise RuntimeError("perm")

        with patch.object(mod.asyncio, "sleep", return_value=None):
            with self.assertRaises(RuntimeError):
                asyncio.run(mod.retry_async("perm", always_fail, max_retries=1))

        # Test open_client sync & async from_storage compatibility
        fake_cm = object()

        class SyncClientCls:
            @staticmethod
            def from_storage(**kwargs):
                return fake_cm

        class AsyncClientCls:
            @staticmethod
            async def from_storage(**kwargs):
                return fake_cm

        with patch.dict(sys.modules, {"notebooklm": SimpleNamespace(NotebookLMClient=SyncClientCls)}):
            self.assertIs(asyncio.run(mod.open_client()), fake_cm)
        with patch.dict(sys.modules, {"notebooklm": SimpleNamespace(NotebookLMClient=AsyncClientCls)}):
            self.assertIs(asyncio.run(mod.open_client()), fake_cm)


class TestMockedEndToEndPipeline(unittest.TestCase):
    """End-to-end mocked async integration tests for process_notebook()."""

    def test_tc12_to_tc14_full_download_rewrite_html_audit_and_idempotency(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)

            class FakeSources:
                async def list(self, nb_id: str):
                    return [SimpleNamespace(id="src1", title="来源A", url="https://example.com", kind="WEB")]

            class FakeNotes:
                async def list(self, nb_id: str):
                    return [
                        SimpleNamespace(
                            id="note1111",
                            title="笔记1",
                            content="见 [核心讲解视频](https://notebooklm.google.com/artifact/vid33333aaa)",
                        )
                    ]

                async def list_mind_maps(self, nb_id: str):
                    return [SimpleNamespace(id="notemm7777", title="思维导图B", data={"nodes": []})]

            class FakeArtifacts:
                async def list(self, nb_id: str):
                    return [
                        SimpleNamespace(id="rep11111aaa", title="核心研究报告", kind="REPORT", is_completed=True),
                        SimpleNamespace(id="sld22222aaa", title="产品架构幻灯片", kind="SLIDE_DECK", is_completed=True),
                        SimpleNamespace(id="vid33333aaa", title="核心讲解视频", kind="VIDEO", is_completed=True),
                        SimpleNamespace(id="aud44444aaa", title="主题音频播客", kind="AUDIO", is_completed=True),
                        SimpleNamespace(id="inf55555aaa", title="系统知识图解", kind="INFOGRAPHIC", is_completed=True),
                        SimpleNamespace(id="fls66666aaa", title="高频考点闪卡", kind="FLASHCARDS", is_completed=True),
                        SimpleNamespace(id="quz77777aaa", title="章节测验题库", kind="QUIZ", is_completed=True),
                        SimpleNamespace(id="tbl88888aaa", title="参数对比表格", kind="DATA_TABLE", is_completed=True),
                        SimpleNamespace(id="inc99999aaa", title="未完成测验", kind="QUIZ", is_completed=False),
                    ]

                async def download_report(self, nb_id: str, path: str, artifact_id: str | None = None):
                    content = (
                        "# 核心研究报告\n\n"
                        "1. 点击观看：[视频教程](https://notebooklm.google.com/notebook/nb999/artifact/vid33333aaa)\n"
                        "2. 点击查看 PPT：[产品架构幻灯片](https://notebooklm.google.com/studio/slide)\n"
                        "3. 裸链接图解：https://notebooklm.google.com/artifact/inf55555aaa\n"
                        "4. 正文提到：请顺便复习 高频考点闪卡 和 章节测验题库。\n\n"
                        "```text\n"
                        "https://notebooklm.google.com/artifact/vid33333aaa\n"
                        "```\n"
                    )
                    Path(path).write_text(content, encoding="utf-8")

                async def download_slide_deck(
                    self, nb_id: str, path: str, artifact_id: str | None = None, output_format: str = "pdf"
                ):
                    Path(path).write_bytes(b"fake-slide-" + output_format.encode())

                async def download_video(self, nb_id: str, path: str, artifact_id: str | None = None):
                    Path(path).write_bytes(b"fake-mp4")

                async def download_audio(self, nb_id: str, path: str, artifact_id: str | None = None):
                    Path(path).write_bytes(b"fake-m4a")

                async def download_infographic(self, nb_id: str, path: str, artifact_id: str | None = None):
                    Path(path).write_bytes(b"\x89PNG\r\n\x1a\nfake-png")

                async def download_flashcards(
                    self, nb_id: str, path: str, artifact_id: str | None = None, output_format: str = "markdown"
                ):
                    if output_format == "json":
                        Path(path).write_text(
                            json.dumps({"cards": [{"front": "Q1", "back": "A1"}]}),
                            encoding="utf-8",
                        )
                    else:
                        Path(path).write_text("# 闪卡\nQ1 -> A1\n", encoding="utf-8")

                async def download_quiz(
                    self, nb_id: str, path: str, artifact_id: str | None = None, output_format: str = "markdown"
                ):
                    if output_format == "json":
                        Path(path).write_text(json.dumps({"questions": []}), encoding="utf-8")
                    else:
                        Path(path).write_text("# 测验\n1. 问题\n", encoding="utf-8")

                async def download_data_table(self, nb_id: str, path: str, artifact_id: str | None = None):
                    Path(path).write_text("col1,col2\n1,2\n", encoding="utf-8")

            fake_client = SimpleNamespace(sources=FakeSources(), notes=FakeNotes(), artifacts=FakeArtifacts())
            args = mod.build_arg_parser().parse_args(
                ["--output", str(tmp_path / "out"), "--no-convert-docx", "--concurrency", "2"]
            )
            nb = SimpleNamespace(id="nb99999999", title="测试笔记本:Demo")

            # TC-12: Full download + link rewriting + HTML portal generation
            tally1 = asyncio.run(mod.process_notebook(fake_client, nb, args, mod.ALL_TARGET_TYPES, False))
            self.assertEqual(tally1.get("incomplete", 0), 1)
            self.assertEqual(tally1.get("failed", 0), 0)

            nb_out = tmp_path / "out" / "测试笔记本_Demo_nb999999"
            report_md = nb_out / "01_Reports" / "核心研究报告_rep11111.md"
            report_html = nb_out / "01_Reports" / "核心研究报告_rep11111.html"
            note_md = nb_out / "02_Notes" / "笔记1_note1111.md"
            portal_html = nb_out / "00_离线浏览总入口.html"
            catalog_md = nb_out / "00_总目录清单.md"
            audit_csv = nb_out / "00_下载结果报告.csv"
            rewrite_log = nb_out / "99_Raw_Metadata" / "link_rewrite_log.json"
            manifest_json = nb_out / "99_Raw_Metadata" / "download_manifest.json"
            raw_backup = nb_out / "99_Raw_Metadata" / "raw_markdown" / "report_核心研究报告_rep11111.md"

            for p in (report_md, report_html, note_md, portal_html, catalog_md, audit_csv, rewrite_log, manifest_json, raw_backup):
                self.assertTrue(p.is_file(), f"Missing expected output: {p}")

            # TC-12: Full download + link rewriting + audit verification
            md_text = report_md.read_text(encoding="utf-8")
            self.assertIn(mod.encode_md_url("../04_Videos/核心讲解视频_vid33333.mp4"), md_text)
            self.assertIn(mod.encode_md_url("../03_Slides_PPT/产品架构幻灯片_sld22222.pptx"), md_text)
            self.assertIn(mod.encode_md_url("../03_Slides_PPT/产品架构幻灯片_sld22222.pdf"), md_text)
            self.assertIn(mod.encode_md_url("../06_Infographics/系统知识图解_inf55555.png"), md_text)
            self.assertIn(mod.encode_md_url("../09_Flashcards/高频考点闪卡_fls66666.csv"), md_text)
            self.assertIn(mod.encode_md_url("../08_Quizzes/章节测验题库_quz77777.md"), md_text)
            self.assertIn("## 📎 本报告关联的本地离线资源", md_text)
            self.assertIn("```text\nhttps://notebooklm.google.com/artifact/vid33333aaa\n```", md_text)

            # Note also had its embedded video link rewritten
            self.assertIn(
                mod.encode_md_url("../04_Videos/核心讲解视频_vid33333.mp4"),
                note_md.read_text(encoding="utf-8"),
            )

            # TC-13: Offline HTML verification (preload="none" + inline preview + portal)
            html_text = report_html.read_text(encoding="utf-8")
            self.assertIn('<video controls preload="none"', html_text)
            self.assertIn("../04_Videos/%E6%A0%B8%E5%BF%83%E8%AE%B2%E8%A7%A3%E8%A7%86%E9%A2%91_vid33333.mp4", html_text)
            self.assertIn("<img", html_text)
            self.assertIn("../00_%E7%A6%BB%E7%BA%BF%E6%B5%8F%E8%A7%88%E6%80%BB%E5%85%A5%E5%8F%A3.html", html_text)

            portal_text = portal_html.read_text(encoding="utf-8")
            self.assertIn('id="searchInput"', portal_text)
            self.assertIn("01_Reports/%E6%A0%B8%E5%BF%83%E7%A0%94%E7%A9%B6%E6%8A%A5%E5%91%8A_rep11111.html", portal_text)

            # Audit CSV has utf-8-sig BOM
            self.assertTrue(audit_csv.read_bytes().startswith(b"\xef\xbb\xbf"))

            # TC-14: Idempotency on second run (resume mode)
            tally2 = asyncio.run(mod.process_notebook(fake_client, nb, args, mod.ALL_TARGET_TYPES, False))
            self.assertEqual(tally2.get("failed", 0), 0)
            self.assertGreater(tally2.get("skipped_existing", 0), 0)
            md_text_second = report_md.read_text(encoding="utf-8")
            self.assertEqual(md_text_second, md_text)
            self.assertEqual(md_text_second.count("## 📎 本报告关联的本地离线资源"), 1)


class TestAstInplaceOfflineRebuilds(unittest.TestCase):
    """Regression tests for interactive AST parsing, MathML/OMML, type=4 mindmaps, CSV, and --rebuild-offline."""

    def test_tc19_interactive_ast_preserves_short_math_lists_and_inline_embeds(self) -> None:
        src_uuid = "11111111-1111-1111-1111-111111111111"
        embed_slide_uuid = "22222222-2222-2222-2222-222222222222"
        embed_quiz_uuid = "33333333-3333-3333-3333-333333333333"
        ast_nodes = [
            [None, None, [[[None, None, ["导言"]]], [None, 5]]],
            [0, 20, [[[0, 4, ["计算", [True]]], [4, 5, ["："]], [5, 13, ["0.\\dot{3}", [None, None, None, None, None, None, None, None, None, 1]]], [13, 18, [" 面积 "]], [18, 20, ["56", [None, None, None, None, None, None, None, None, None, 1]]]]]],
            [None, None, None, None, None, None, None, None, None, None, None, None, [embed_slide_uuid, 1]],
            [20, 40, [[[20, 40, ["步骤一"]]], [None, 1], None, [None, None, 0, {"101": "1.", "102": 2, "103": 1, "104": 1}]]],
            [40, 60, [[[40, 60, ["公式推导"]]], [None, 1], None, [None, None, 1, {"101": "◦", "102": 1, "103": 1, "104": 0}]]],
            [60, 70, [[[60, 70, ["\\frac{1}{3}", [None, None, None, None, None, None, None, None, None, 2]]]]]],
            [70, 80, [[[70, 80, ["小贴士：注意验算"]]], [None, None, True]]],
            [80, 81, None, None, None, None, None, None, None, None, None, []],
            [None, None, None, None, None, None, None, None, None, None, None, None, [embed_quiz_uuid, 1]],
        ]
        payload = [[
            "rep-id-0001",
            "测试奥数报告",
            11,
            [[[src_uuid], None, 14, "application/pdf", None, "fake-drive-id"]],
            3,
            *([None] * 29),
            [[[ast_nodes]], ["USER_PROMPT_SHOULD_NOT_LEAK", "zh-Hans", True]],
        ]]
        md_text, _raw_html, refs = mod.extract_interactive_report_content(payload, None, "测试奥数报告", "nb1", "rep-id-0001")
        self.assertIn("## 导言", md_text)
        self.assertIn("**计算**：$0.\\dot{3}$ 面积 $56$", md_text)
        self.assertIn("1. 步骤一", md_text)
        self.assertIn("  - 公式推导", md_text)
        self.assertIn("$$\n\\frac{1}{3}\n$$", md_text)
        self.assertIn("> 小贴士：注意验算", md_text)
        self.assertIn("---", md_text)
        self.assertEqual(refs, [embed_slide_uuid, embed_quiz_uuid])
        self.assertNotIn(src_uuid, md_text)
        self.assertNotIn("USER_PROMPT_SHOULD_NOT_LEAK", md_text)
        self.assertNotIn("https://notebooklm.google.com/artifact/", md_text)
        # Order check: slide embed appears before quiz embed, and before list item
        self.assertLess(md_text.index(f"<!-- NLM_EMBED:{embed_slide_uuid} -->"), md_text.index("1. 步骤一"))
        self.assertLess(md_text.index("1. 步骤一"), md_text.index(f"<!-- NLM_EMBED:{embed_quiz_uuid} -->"))

    def test_tc20_latex_to_mathml_and_docx_math(self) -> None:
        ml = mod.latex_to_mathml(r"\frac{1}{3} + 0.\dot{6} \times 2 \ge 1", display=False)
        self.assertIn("<math ", ml)
        self.assertIn("<mfrac>", ml)
        self.assertIn("<mover accent=\"true\">", ml)
        self.assertIn("×", ml)
        self.assertIn("≥", ml)
        self.assertNotIn("http://cdn", ml)

        if mod.check_docx_available():
            from docx import Document

            with tempfile.TemporaryDirectory() as tmp:
                tmp_path = Path(tmp)
                md_p = tmp_path / "math.md"
                docx_p = tmp_path / "math.docx"
                md_p.write_text("# 数学测试\n\n计算 $0.\\dot{3} + \\frac{1}{6}$。\n\n$$\n\\frac{1}{2}\n$$\n", encoding="utf-8")
                self.assertTrue(mod.convert_markdown_to_docx(md_p, docx_p))
                doc = Document(str(docx_p))
                full_xml = "".join(p._p.xml for p in doc.paragraphs)
                self.assertIn("oMath", full_xml)

    def test_tc21_type4_variant4_mindmap_and_flashcards_nested_csv(self) -> None:
        mm_art = SimpleNamespace(id="mm444", title="数论导图", _artifact_type=4, _variant=4, kind="UNKNOWN")
        self.assertEqual(mod.normalize_artifact_kind(mm_art), "mindmap")
        raw_row = ["mm444", "数论导图", 4, None, 3, None, None, None, None, ["", [4, None, "desc"]]]
        self.assertEqual(mod.normalize_artifact_kind(SimpleNamespace(id="mm444", kind="UNKNOWN"), raw_type_code=4, raw_row=raw_row), "mindmap")

        tree = {"name": "数论", "children": [{"name": "整除", "children": [{"name": "奇偶性"}]}]}
        encoded_tree = mod.html.escape(json.dumps(tree, ensure_ascii=False), quote=True)
        fake_v9 = [[
            "mm444", "数论导图", 4, None, 3, None, None, None, None,
            [f'<html><body><div data-app-data="{encoded_tree}"></div></body></html>'],
        ]]
        extracted = mod.extract_mindmap_tree_from_v9rmvd(fake_v9)
        self.assertEqual(extracted, tree)
        mm_md = mod.mindmap_tree_to_markdown(extracted, "数论导图")
        self.assertIn("- 整除", mm_md)
        self.assertIn("  - 奇偶性", mm_md)

        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            fc_json = tmp_path / "fc.json"
            fc_csv = tmp_path / "fc.csv"
            fc_json.write_text(
                json.dumps({
                    "cards": [{
                        "front": {"flashcardContentBlock": [{"type": "text", "content": "什么是本金？"}]},
                        "back": {"flashcardContentBlock": [{"type": "text", "content": "存入银行的资金。"}]},
                    }]
                }, ensure_ascii=False),
                encoding="utf-8",
            )
            self.assertTrue(mod.export_flashcards_csv(fc_json, fc_csv))
            with fc_csv.open("r", encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows, [["Front_问题", "Back_答案"], ["什么是本金？", "存入银行的资金。"]])

    def test_tc22_inplace_embed_no_online_links_and_offline_rebuild(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            nb_dir = root / "测试奥数_nb111111"
            raw_dir = nb_dir / "99_Raw_Metadata"
            (raw_dir / "interactive_raw").mkdir(parents=True, exist_ok=True)
            (nb_dir / "06_Infographics").mkdir(parents=True, exist_ok=True)
            (nb_dir / "08_Quizzes").mkdir(parents=True, exist_ok=True)
            (nb_dir / "11_Unknown_Extra").mkdir(parents=True, exist_ok=True)

            inf_id = "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa"
            quz_id = "bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb"
            mm_id = "cccccccc-cccc-cccc-cccc-cccccccccccc"
            sug_id = "dddddddd-dddd-dddd-dddd-dddddddddddd"
            rep_id = "eeeeeeee-eeee-eeee-eeee-eeeeeeeeeeee"

            (nb_dir / "06_Infographics" / f"图解_{inf_id[:8]}.png").write_bytes(b"\x89PNG\r\n\x1a\nfake")
            (nb_dir / "08_Quizzes" / f"测验_{quz_id[:8]}.json").write_text(
                json.dumps({"title": "测验", "questions": [{"question": "1+1=?", "answerOptions": [{"text": "2", "isCorrect": True, "rationale": "显然"}]}]}, ensure_ascii=False),
                encoding="utf-8",
            )
            (nb_dir / "08_Quizzes" / f"测验_{quz_id[:8]}.md").write_text("# 测验\n1+1=?\n", encoding="utf-8")

            # Put a type=4 variant=4 mindmap in 11_Unknown_Extra to verify migration
            mm_tree = {"name": "导图根", "children": [{"name": "分支A"}]}
            enc = mod.html.escape(json.dumps(mm_tree, ensure_ascii=False), quote=True)
            (nb_dir / "11_Unknown_Extra" / f"导图_{mm_id[:8]}.json").write_text(
                json.dumps({"id": mm_id, "title": "导图", "raw_type_code": 4, "payload": [[mm_id, "导图", 4, None, 3, None, None, None, None, [f'<div data-app-data="{enc}"></div>']]]}, ensure_ascii=False),
                encoding="utf-8",
            )

            # Save suggested meta
            (raw_dir / "artifacts_suggested_raw.json").write_text(
                json.dumps({sug_id: {"id": sug_id, "title": "建议幻灯片", "category": "slides", "status": 5}}, ensure_ascii=False),
                encoding="utf-8",
            )
            # Save artifacts_raw and download_manifest
            (raw_dir / "artifacts_raw.json").write_text(
                json.dumps([
                    {"id": inf_id, "title": "图解"},
                    {"id": quz_id, "title": "测验"},
                    {"id": mm_id, "title": "导图"},
                    {"id": rep_id, "title": "测试报告"},
                ], ensure_ascii=False),
                encoding="utf-8",
            )
            (raw_dir / "download_manifest.json").write_text(
                json.dumps({"notebook_id": "nb111111", "notebook_title": "测试奥数", "records": []}, ensure_ascii=False),
                encoding="utf-8",
            )
            # Save interactive_raw report
            ast_nodes = [
                [0, 4, [[[0, 4, ["正文前段"]]]]],
                [None, None, None, None, None, None, None, None, None, None, None, None, [inf_id, 1]],
                [4, 8, [[[4, 8, ["正文中段"]]]]],
                [None, None, None, None, None, None, None, None, None, None, None, None, [quz_id, 1]],
                [None, None, None, None, None, None, None, None, None, None, None, None, [mm_id, 1]],
                [None, None, None, None, None, None, None, None, None, None, None, None, [sug_id, 1]],
                [8, 12, [[[8, 12, ["正文尾段"]]]]],
            ]
            (raw_dir / "interactive_raw" / f"测试报告_{rep_id[:8]}.json").write_text(
                json.dumps([[rep_id, "测试报告", 11, [], 3, *([None] * 29), [[[ast_nodes]]]]], ensure_ascii=False),
                encoding="utf-8",
            )

            args = mod.build_arg_parser().parse_args(["--rebuild-offline", "--output", str(root)])
            rc = asyncio.run(mod.async_main(args))
            self.assertEqual(rc, 0)

            rep_md = nb_dir / "01_Reports" / f"测试报告_{rep_id[:8]}.md"
            rep_html = nb_dir / "01_Reports" / f"测试报告_{rep_id[:8]}.html"
            mm_json = nb_dir / "07_MindMaps" / f"导图_{mm_id[:8]}.json"
            mm_html = nb_dir / "07_MindMaps" / f"导图_{mm_id[:8]}.html"
            quz_html = nb_dir / "08_Quizzes" / f"测验_{quz_id[:8]}.html"
            self.assertTrue(rep_md.is_file())
            self.assertTrue(rep_html.is_file())
            self.assertTrue(mm_json.is_file())
            self.assertTrue(mm_html.is_file())
            self.assertTrue(quz_html.is_file())
            self.assertFalse((nb_dir / "11_Unknown_Extra" / f"导图_{mm_id[:8]}.json").exists())

            md_txt = rep_md.read_text(encoding="utf-8")
            self.assertNotIn("https://notebooklm.google.com/artifact/", md_txt)
            self.assertNotIn("## 📎 本报告关联的本地离线资源", md_txt)
            self.assertLess(md_txt.index("正文前段"), md_txt.index("图解"))
            self.assertLess(md_txt.index("图解"), md_txt.index("正文中段"))
            self.assertLess(md_txt.index("正文中段"), md_txt.index("测验"))
            self.assertLess(md_txt.index("建议幻灯片"), md_txt.index("正文尾段"))

            html_txt = rep_html.read_text(encoding="utf-8")
            self.assertNotIn("https://notebooklm.google.com/artifact/", html_txt)
            self.assertIn("nlmQuizPick", html_txt)
            self.assertIn("inline-embed-card", html_txt)

            # Second rebuild run must be idempotent
            rc2 = asyncio.run(mod.async_main(args))
            self.assertEqual(rc2, 0)
            self.assertEqual(rep_md.read_text(encoding="utf-8"), md_txt)


if __name__ == "__main__":
    unittest.main(verbosity=2)
