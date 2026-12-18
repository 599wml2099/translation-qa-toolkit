"""Parser, rules, and client-helper tests. No network and no API key."""

import io
import os
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import translation_qa_runner as qa


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def write_docx(directory, name, body_xml):
    path = os.path.join(directory, name)
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="%s">\n'
        "<w:body>%s</w:body>\n"
        "</w:document>\n" % (W_NS, body_xml)
    )
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", document.encode("utf-8"))
    return path


def run(text):
    return "<w:r><w:t>%s</w:t></w:r>" % text


def sym(code):
    return '<w:r><w:sym w:font="Symbol" w:char="%s"/></w:r>' % code


def paragraph(*parts):
    return "<w:p>%s</w:p>" % "".join(parts)


def cell(inner):
    return "<w:tc>%s</w:tc>" % paragraph(inner)


def table_row(cells):
    return "<w:tr>%s</w:tr>" % "".join(cells)


class DocxParserTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def test_symbol_map_and_symbol_font_preservation(self):
        self.assertEqual(qa.SYMBOL_MAP["F0B1"], "±")
        self.assertEqual(qa.SYMBOL_MAP["00B1"], "±")
        self.assertEqual(qa.SYMBOL_MAP["F0B0"], "°")
        self.assertEqual(qa.SYMBOL_MAP["00B0"], "°")
        self.assertEqual(qa.SYMBOL_MAP["F0A3"], "≤")
        self.assertEqual(qa.SYMBOL_MAP["F0B3"], "≥")
        self.assertEqual(qa.SYMBOL_MAP["F0B4"], "×")
        self.assertEqual(qa.symbol_from_char_code("f0b4"), "×")

        body = paragraph(
            run("value "),
            sym("F0B1"),
            run("1 "),
            sym("00B0"),
            run(" "),
            sym("F0A3"),
            sym("F0B3"),
            sym("F0B4"),
        ) + paragraph(sym("F0B1"))
        path = write_docx(self.tmp.name, "symbols.docx", body)
        kind, paragraphs = qa.parse_docx(path)
        self.assertEqual(kind, "paragraphs")
        self.assertEqual(paragraphs, ["value ±1 ° ≤≥×", "±"])
        for glyph in ("±", "°", "≤", "≥", "×"):
            self.assertIn(glyph, paragraphs[0])

    def test_tracked_deletions_are_stripped(self):
        body = (
            paragraph(
                run("Keep"),
                '<w:del w:id="1"><w:r><w:delText>GONE</w:delText></w:r></w:del>',
                (
                    '<w:del w:id="2"><w:r><w:t>ALSO</w:t></w:r>'
                    + sym("F0B1")
                    + "</w:del>"
                ),
                run(" this"),
            )
            + paragraph(
                '<w:del w:id="3"><w:r><w:delText>entire</w:delText></w:r></w:del>'
            )
            + paragraph(run("A"), '<w:del w:id="4"><w:r><w:delText>9</w:delText></w:r></w:del>', run("B"))
        )
        path = write_docx(self.tmp.name, "deletions.docx", body)
        kind, paragraphs = qa.parse_docx(path)
        self.assertEqual(kind, "paragraphs")
        self.assertEqual(paragraphs, ["Keep this", "AB"])
        self.assertNotIn("GONE", " ".join(paragraphs))
        self.assertNotIn("ALSO", " ".join(paragraphs))
        self.assertNotIn("entire", " ".join(paragraphs))

    def test_cat_bilingual_table_autodetect(self):
        source = run("温度 23") + sym("00B0") + run("C")
        target = run("temperature 23 °C")
        deleted_target = (
            run("pressure")
            + '<w:del w:id="9"><w:r><w:delText>OLD</w:delText></w:r></w:del>'
        )
        body = (
            "<w:tbl>"
            + table_row([cell(run("#")), cell(run("Source")), cell(run("Target"))])
            + table_row([cell(run("1")), cell(source), cell(target)])
            + table_row([cell(run("2")), cell(run("压力")), cell(deleted_target)])
            + "</w:tbl>"
        )
        path = write_docx(self.tmp.name, "cat.docx", body)
        kind, rows = qa.parse_docx(path)
        self.assertEqual(kind, "cat_table")
        self.assertEqual(
            rows,
            [
                {"row": "1", "source": "温度 23°C", "target": "temperature 23 °C"},
                {"row": "2", "source": "压力", "target": "pressure"},
            ],
        )

    def test_cat_without_number_column_uses_sequence(self):
        body = (
            "<w:tbl>"
            + table_row([cell(run("Source")), cell(run("Target"))])
            + table_row([cell(run("甲")), cell(run("A"))])
            + "</w:tbl>"
        )
        path = write_docx(self.tmp.name, "cat-noseq.docx", body)
        kind, rows = qa.parse_docx(path)
        self.assertEqual(kind, "cat_table")
        self.assertEqual(rows, [{"row": "1", "source": "甲", "target": "A"}])

    def test_two_tables_stay_paragraphs(self):
        one = (
            "<w:tbl>"
            + table_row([cell(run("#")), cell(run("Source")), cell(run("Target"))])
            + table_row([cell(run("1")), cell(run("甲")), cell(run("A"))])
            + "</w:tbl>"
        )
        path = write_docx(self.tmp.name, "two.docx", one + one)
        kind, _data = qa.parse_docx(path)
        self.assertEqual(kind, "paragraphs")

    def test_regular_paragraphs_and_chunking(self):
        body = (
            paragraph(run("Alpha"))
            + paragraph(run("   "))
            + paragraph(run("Beta"))
            + paragraph(run("Gamma"))
        )
        path = write_docx(self.tmp.name, "prose.docx", body)
        kind, paragraphs = qa.parse_docx(path)
        self.assertEqual(kind, "paragraphs")
        self.assertEqual(paragraphs, ["Alpha", "Beta", "Gamma"])
        self.assertEqual(
            qa.chunk_paragraphs(paragraphs, max_chars=12),
            [["Alpha", "Beta"], ["Gamma"]],
        )
        self.assertEqual(qa.chunk_paragraphs(["aa", "bb"], 6), [["aa", "bb"]])
        self.assertEqual(qa.chunk_paragraphs(["aa", "bb"], 5), [["aa"], ["bb"]])
        self.assertEqual(qa.chunk_paragraphs(["ABCDEFGHIJK"], 5), [["ABCDEFGHIJK"]])
        self.assertEqual(qa.chunk_paragraphs(["  ", ""], 100), [])

    def test_nested_paragraph_is_not_duplicated(self):
        body = (
            "<w:p>"
            + run("Outer")
            + "<w:r><w:p>"
            + run("Inner")
            + "</w:p></w:r></w:p>"
        )
        path = write_docx(self.tmp.name, "nested.docx", body)
        _kind, paragraphs = qa.parse_docx(path)
        self.assertEqual(paragraphs, ["Outer", "Inner"])

    def test_alternate_content_fallback_is_skipped(self):
        body = (
            "<w:p>"
            + run("Hello")
            + "<w:r>"
            + '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            + "<mc:Choice>"
            + run("Choice")
            + "</mc:Choice>"
            + "<mc:Fallback>"
            + run("FallbackDup")
            + "</mc:Fallback>"
            + "</mc:AlternateContent></w:r></w:p>"
        )
        path = write_docx(self.tmp.name, "alt.docx", body)
        _kind, paragraphs = qa.parse_docx(path)
        self.assertEqual(paragraphs, ["HelloChoice"])

    def test_text_and_markdown_inputs(self):
        prose = os.path.join(self.tmp.name, "a.txt")
        with open(prose, "w", encoding="utf-8") as handle:
            handle.write("one\ntwo\n\nthree\n")
        kind, data = qa.load_input(prose)
        self.assertEqual(kind, "paragraphs")
        self.assertEqual(data, ["one\ntwo", "three"])

        lines = os.path.join(self.tmp.name, "b.md")
        with open(lines, "w", encoding="utf-8") as handle:
            handle.write("\ufeffa\nb\n")
        self.assertEqual(qa.load_input(lines)[1], ["a", "b"])

    def test_invalid_docx_and_unsupported_type(self):
        bad = os.path.join(self.tmp.name, "bad.docx")
        with zipfile.ZipFile(bad, "w") as archive:
            archive.writestr("word/other.xml", b"<x/>")
        with self.assertRaises(ValueError):
            qa.parse_docx(bad)

        other = os.path.join(self.tmp.name, "notes.pdf")
        with open(other, "w", encoding="utf-8") as handle:
            handle.write("x")
        with self.assertRaises(ValueError):
            qa.load_input(other)
        with self.assertRaises(FileNotFoundError):
            qa.load_input(os.path.join(self.tmp.name, "missing.docx"))


class RulesAndClientTests(unittest.TestCase):
    def test_load_system_rules_honors_rules_dir_and_extra_rules(self):
        with tempfile.TemporaryDirectory() as directory:
            rules = os.path.join(directory, "rules")
            os.makedirs(rules)
            with open(os.path.join(rules, "zh2en_rules.md"), "w", encoding="utf-8") as handle:
                handle.write("ZH2EN BASE\n")
            with open(os.path.join(rules, "en2zh_rules.md"), "w", encoding="utf-8") as handle:
                handle.write("EN2ZH BASE\n")
            extra = os.path.join(directory, "domain.md")
            with open(extra, "w", encoding="utf-8") as handle:
                handle.write("EXTRA STYLE\n")

            args = qa.build_parser().parse_args(
                ["--rules-dir", rules, "--extra-rules", extra, "--mode", "zh2en_low_err"]
            )
            zh = qa.load_system_rules(args.mode, args.rules_dir, args.extra_rules)
            self.assertIn("ZH2EN BASE", zh)
            self.assertIn("EXTRA STYLE", zh)
            self.assertNotIn("EN2ZH BASE", zh)
            self.assertLess(zh.index("ZH2EN BASE"), zh.index("EXTRA STYLE"))

            for mode in ("zh2en_qa", "zh2en_trans"):
                text = qa.load_system_rules(mode, rules, extra)
                self.assertIn("ZH2EN BASE", text)
                self.assertNotIn("EN2ZH BASE", text)

            en_args = qa.build_parser().parse_args(
                ["--rules-dir", rules, "--extra-rules", extra, "--mode", "en2zh"]
            )
            en = qa.load_system_rules(en_args.mode, en_args.rules_dir, en_args.extra_rules)
            self.assertIn("EN2ZH BASE", en)
            self.assertIn("EXTRA STYLE", en)
            self.assertNotIn("ZH2EN BASE", en)

            bare = qa.load_system_rules("zh2en_qa", rules, None)
            self.assertEqual(bare, "ZH2EN BASE")
            self.assertEqual(qa.load_system_rules("zh2en_trans", os.path.join(directory, "empty"), None), "")

    def test_cli_defaults(self):
        args = qa.build_parser().parse_args([])
        self.assertEqual(args.mode, "zh2en_low_err")
        self.assertEqual(args.batch_rows, 25)
        self.assertEqual(args.max_chars, 3500)
        self.assertIsNone(args.model)
        self.assertIsNone(args.rules_dir)
        self.assertIsNone(args.extra_rules)
        self.assertIsNone(args.file)
        self.assertFalse(args.self_test)

    def test_mode_prompts_cover_the_review_contract(self):
        low = qa.build_system_instruction("zh2en_low_err", "").lower()
        for phrase in ("omission", "mistranslation", "grammar", "reference", "term inconsistency"):
            self.assertIn(phrase, low)
        self.assertIn("±", qa.build_system_instruction("zh2en_low_err", ""))

        en = qa.build_system_instruction("en2zh", "NO SPACE RULE")
        self.assertIn("23°C", en)
        self.assertIn("6MPa", en)
        self.assertIn("NO SPACE RULE", en)

    def test_latest_pro_model_selection(self):
        models = [
            {"name": "models/gemini-3.1-flash", "supportedGenerationMethods": ["generateContent"]},
            {"name": "models/gemini-2.5-pro", "supportedGenerationMethods": ["generateContent"]},
            {"name": "models/gemini-1.5-pro", "supportedGenerationMethods": ["generateContent"]},
            {"name": "models/gemini-2.5-pro-preview-06-05", "supportedGenerationMethods": ["generateContent"]},
            {"name": "models/gemini-9-pro", "supportedGenerationMethods": ["embedContent"]},
            {"name": "models/text-embedding-004", "supportedGenerationMethods": ["embedContent"]},
            {"name": "models/gemini-3-pro", "supportedGenerationMethods": ["generateContent"]},
        ]
        self.assertEqual(qa.select_latest_pro_model(models), "gemini-3-pro")

    def test_thought_parts_are_omitted(self):
        payload = {
            "candidates": [
                {
                    "content": {
                        "parts": [
                            {"text": "hidden", "thought": True},
                            {"text": "vis", "thought": False},
                            {"text": "ible"},
                        ]
                    }
                }
            ],
            "usageMetadata": {"promptTokenCount": 3, "candidatesTokenCount": 4, "thoughtsTokenCount": 2},
        }
        text, usage = qa.response_text_and_usage(payload)
        self.assertEqual(text, "visible")
        self.assertEqual(qa.billable_tokens(usage), (3, 4, 2))

    def test_cost_and_report_do_not_replace_the_source_name(self):
        self.assertEqual(qa.report_path_for(os.path.join("jobs", "spec.docx")), os.path.join("jobs", "spec_qa_report.md"))
        self.assertAlmostEqual(qa.estimate_cost(1000, 250, 1.25, 10.0), 0.00375)
        report = qa.render_report(
            source="sample.docx",
            mode="zh2en_low_err",
            model="gemini-test",
            kind="cat_table",
            sections=[("Batch 1/1 (rows 1–1)", "No hard errors in this batch.")],
            prompt_tokens=1000,
            candidate_tokens=200,
            thinking_tokens=50,
            input_rate=1.25,
            output_rate=10.0,
        )
        self.assertIn("`sample.docx`", report)
        self.assertIn("No hard errors in this batch.", report)
        self.assertIn("0.003750", report)
        self.assertIn("Input tokens: 1000", report)
        self.assertNotIn("sample_qa_report", report)

    def test_self_test_checks_rules_and_key_without_calling_api(self):
        buffer = io.StringIO()
        with redirect_stdout(buffer):
            code = qa.main(["--self-test"])
        output = buffer.getvalue()
        self.assertEqual(code, 0)
        self.assertIn("rules dir:", output)
        self.assertIn("self-test: ok", output)
        self.assertIn("key:", output)
        self.assertNotIn("AIza", output)


if __name__ == "__main__":
    unittest.main()
