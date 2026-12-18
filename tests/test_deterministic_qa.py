"""Offline deterministic QA checks. No network."""

import io
import json
import os
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import deterministic_qa as dqa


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


def paragraph(inner):
    return "<w:p>%s</w:p>" % inner


def cell(inner):
    return "<w:tc>%s</w:tc>" % paragraph(inner)


def table_row(cells):
    return "<w:tr>%s</w:tr>" % "".join(cells)


def cat_docx(directory, rows, name="review.docx"):
    """rows are (id, source_xml, target_xml) already wrapped as run/sym markup."""
    body = ["<w:tbl>", table_row([cell(run("#")), cell(run("Source")), cell(run("Target"))])]
    for row_id, source_xml, target_xml in rows:
        body.append(table_row([cell(run(row_id)), cell(source_xml), cell(target_xml)]))
    body.append("</w:tbl>")
    return write_docx(directory, name, "".join(body))


def codes_for(issues, segment):
    return [issue.code for issue in issues if issue.segment == segment]


class NumberSymbolGlossaryTests(unittest.TestCase):
    def test_numbers_ranges_thousands_and_decimals(self):
        self.assertEqual(dqa.extract_numbers("1,000 kg and 1,000,000"), ["1000", "1000000"])
        self.assertEqual(dqa.extract_numbers("10-12 mm"), ["10", "12"])
        self.assertEqual(dqa.extract_numbers("10 – 12"), ["10", "12"])
        self.assertEqual(dqa.extract_numbers("from -5 to 1.50"), ["-5", "1.50"])
        self.assertEqual(dqa.extract_numbers("50%"), ["50"])

        clean = dqa.check_segments(
            [
                {"id": "1", "source": "范围10-12mm", "target": "Range 10 to 12 mm"},
                {"id": "2", "source": "质量1,000kg", "target": "Mass 1000 kg"},
            ]
        )
        self.assertEqual(clean, [])

        decimal = dqa.check_segments([{"id": "1", "source": "1.0 kg", "target": "1 kg"}])
        self.assertEqual([issue.code for issue in decimal], ["number_mismatch"])
        self.assertIn("1.0", decimal[0].message)
        self.assertIn("1", decimal[0].message)

        percent = dqa.check_segments([{"id": "1", "source": "成品率50%", "target": "Yield 50"}])
        self.assertEqual([issue.code for issue in percent], ["symbol_mismatch"])
        self.assertIn("%", percent[0].message)

    def test_symbols_units_and_degree_celsius(self):
        bare = dqa.check_segments([{"id": "1", "source": "转角90°", "target": "Angle 90"}])
        self.assertEqual([issue.code for issue in bare], ["symbol_mismatch"])
        self.assertIn("°", bare[0].message)
        self.assertNotIn("°C", bare[0].message)

        both = dqa.check_segments(
            [{"id": "1", "source": "温度23°C", "target": "Temperature 23 °C"}]
        )
        self.assertEqual(both, [])

        split_degree = dqa.check_segments([{"id": "1", "source": "温度23°C", "target": "23°"}])
        self.assertEqual(codes_for(split_degree, "1"), ["symbol_mismatch", "unit_mismatch"])

        marks = dqa.check_segments(
            [{"id": "1", "source": "a≠b≈c≤d≥e", "target": "abc"}]
        )
        self.assertEqual([issue.code for issue in marks], ["symbol_mismatch"])
        for glyph in ("≠", "≈", "≤", "≥"):
            self.assertIn(glyph, marks[0].message)

        units = dqa.check_segments(
            [{"id": "1", "source": "压力6MPa", "target": "Pressure 6 kPa"}]
        )
        self.assertEqual([issue.code for issue in units], ["unit_mismatch"])
        self.assertIn("MPa", units[0].message)
        self.assertIn("kPa", units[0].message)

    def test_empty_and_untranslated_rules(self):
        issues = dqa.check_segments(
            [
                {"id": "1", "source": "", "target": ""},
                {"id": "2", "source": "OK", "target": "OK"},
                {"id": "3", "source": "你好", "target": ""},
                {"id": "4", "source": "未译句", "target": "未译句"},
                {"id": "5", "source": "压力", "target": "Pressure"},
            ]
        )
        self.assertEqual([(issue.segment, issue.code) for issue in issues], [
            ("3", "empty_target"),
            ("4", "untranslated"),
        ])

    def test_glossary_substring_and_column_order(self):
        with tempfile.TemporaryDirectory() as directory:
            glossary = os.path.join(directory, "terms.csv")
            with open(glossary, "w", encoding="utf-8") as handle:
                handle.write("target,source\nvalve,阀门\npressure gauge,压力表\n")
            terms = dqa.load_glossary(glossary)
            self.assertEqual(terms[0], ("压力表", "pressure gauge"))
            issues = dqa.check_segments(
                [
                    {"id": "1", "source": "关闭阀门", "target": "Close the lid"},
                    {"id": "2", "source": "关闭阀门", "target": "Close the valve"},
                    {"id": "3", "source": "合格", "target": "Accepted"},
                ],
                terms,
            )
            self.assertEqual([(issue.segment, issue.code) for issue in issues], [("1", "glossary")])
            self.assertIn("阀门", issues[0].message)
            self.assertIn("valve", issues[0].message)

            tsv = os.path.join(directory, "terms.tsv")
            with open(tsv, "w", encoding="utf-8") as handle:
                handle.write("source\ttarget\n阀门\tvalve\n")
            self.assertEqual(dqa.load_glossary(tsv), [("阀门", "valve")])


class DocxIntegrationTests(unittest.TestCase):
    def test_cat_docx_reuses_parser_for_symbols_and_deletions(self):
        with tempfile.TemporaryDirectory() as directory:
            path = cat_docx(
                directory,
                [
                    ("1", run("合格"), run("Accepted")),
                    ("2", run("你好"), run("")),
                    ("3", run("未译句"), run("未译句")),
                    ("4", run("长度10.5mm"), run("Length 10 mm")),
                    ("5", sym("F0B1") + run("0.1mm"), run("0.1 mm")),
                    ("6", run("压力6MPa"), run("Pressure 6 kPa")),
                    ("7", run("关闭阀门"), run("Close the lid")),
                    (
                        "8",
                        run("值10")
                        + '<w:del w:id="1"><w:r><w:delText>±99</w:delText></w:r></w:del>',
                        run("Value 10"),
                    ),
                ],
            )
            glossary = os.path.join(directory, "terms.tsv")
            with open(glossary, "w", encoding="utf-8") as handle:
                handle.write("source\ttarget\n阀门\tvalve\n")
            report = dqa.analyze(path, glossary)
            self.assertEqual(report.kind, "cat_table")
            self.assertEqual(codes_for(report.issues, "1"), [])
            self.assertEqual(codes_for(report.issues, "2"), ["empty_target"])
            self.assertEqual(codes_for(report.issues, "3"), ["untranslated"])
            self.assertEqual(codes_for(report.issues, "4"), ["number_mismatch"])
            self.assertIn("10.5", report.issues[[i.segment for i in report.issues].index("4")].message)
            symbol = next(issue for issue in report.issues if issue.segment == "5")
            self.assertEqual(symbol.code, "symbol_mismatch")
            self.assertIn("±", symbol.source)
            self.assertIn("±", symbol.message)
            self.assertEqual(codes_for(report.issues, "6"), ["unit_mismatch"])
            self.assertEqual(codes_for(report.issues, "7"), ["glossary"])
            self.assertEqual(codes_for(report.issues, "8"), [])

            prose = write_docx(directory, "prose.docx", paragraph(run("Just a paragraph")))
            with self.assertRaises(ValueError):
                dqa.analyze(prose)


class SrtTests(unittest.TestCase):
    def test_overlap_timestamp_length_and_numbering(self):
        text = "\n".join(
            [
                "1",
                "00:00:01,000 --> 00:00:05,000",
                "Hello",
                "",
                "2",
                "00:00:04,500 --> 00:00:06,000",
                "World",
                "",
                "4",
                "00:00:09,000 --> 00:00:01,000",
                "Backwards",
                "",
                "5",
                "not a timestamp",
                "Broken",
                "",
                "6",
                "00:00:10.000 --> 00:00:12.000",
                "a" * 42,
                "b" * 43,
                "",
            ]
        )
        cues = dqa.parse_srt(text)
        self.assertEqual([cue["index"] for cue in cues], [1, 2, 4, 5, 6])
        self.assertEqual(cues[0]["start_ms"], 1000)
        self.assertEqual(cues[0]["end_ms"], 5000)
        self.assertIsNotNone(cues[4]["start_ms"])
        issues = dqa.check_cues(cues, max_line_chars=42)
        codes = [(issue.segment, issue.code) for issue in issues]
        self.assertIn(("2", "srt_overlap"), codes)
        self.assertIn(("4", "srt_numbering"), codes)
        self.assertIn(("4", "srt_timestamp"), codes)
        self.assertIn(("5", "srt_timestamp"), codes)
        self.assertIn(("6", "srt_length"), codes)
        self.assertNotIn(("6", "srt_timestamp"), codes)
        length = next(issue for issue in issues if issue.code == "srt_length")
        self.assertIn("43", length.message)
        overlap = next(issue for issue in issues if issue.code == "srt_overlap")
        self.assertIn("00:00:01,000", overlap.message)
        self.assertIn("00:00:04,500", overlap.message)

    def test_touching_cues_are_not_overlaps(self):
        text = "\n".join(
            [
                "1",
                "00:00:01,000 --> 00:00:04,000",
                "Hello",
                "",
                "2",
                "00:00:04,000 --> 00:00:06,000",
                "World",
                "",
            ]
        )
        issues = dqa.check_cues(dqa.parse_srt(text))
        self.assertEqual(issues, [])

    def test_zero_length_timestamp_and_bilingual_cue(self):
        text = "\n".join(
            [
                "1",
                "00:00:01,000 --> 00:00:01,000",
                "Hi",
                "",
                "2",
                "00:00:02,000 --> 00:00:04,000",
                "压力6MPa",
                "Pressure",
                "",
            ]
        )
        issues = dqa.check_cues(dqa.parse_srt(text))
        self.assertEqual(codes_for(issues, "1"), ["srt_timestamp"])
        self.assertIn("start >= end", issues[0].message)
        self.assertEqual(codes_for(issues, "2"), ["number_mismatch", "unit_mismatch"])


class CommandTests(unittest.TestCase):
    def test_report_json_and_exit_codes(self):
        with tempfile.TemporaryDirectory() as directory:
            path = cat_docx(
                directory,
                [("1", run("长度10.5mm"), run("Length 10 mm"))],
            )
            with open(path, "rb") as handle:
                before = handle.read()
            markdown = os.path.join(directory, "out.md")
            summary = os.path.join(directory, "out.json")
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = dqa.main([path, "--output", markdown, "--json", summary])
            self.assertEqual(code, 0)
            with open(path, "rb") as handle:
                self.assertEqual(handle.read(), before)
            with open(markdown, encoding="utf-8") as handle:
                self.assertIn("number_mismatch", handle.read())
            with open(summary, encoding="utf-8") as handle:
                payload = json.loads(handle.read())
            self.assertFalse(payload["clean"])
            self.assertEqual(payload["issue_count"], 1)
            self.assertEqual(payload["issues"][0]["code"], "number_mismatch")
            self.assertIn("Wrote", stdout.getvalue())

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                strict = dqa.main([path, "--output", markdown, "--strict"])
            self.assertEqual(strict, 1)

            clean = cat_docx(directory, [("1", run("合格"), run("Accepted"))], name="clean.docx")
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                clean_code = dqa.main([clean, "--strict"])
            self.assertEqual(clean_code, 0)
            with open(dqa.default_report_path(clean), encoding="utf-8") as handle:
                self.assertIn("No issues found.", handle.read())

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                missing = dqa.main([os.path.join(directory, "missing.docx")])
            self.assertEqual(missing, 2)

    def test_srt_cli_flags_overlap(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "captions.srt")
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(
                    "1\n00:00:01,000 --> 00:00:05,000\nHello\n\n"
                    "2\n00:00:04,000 --> 00:00:06,000\nWorld\n"
                )
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = dqa.main([path, "--strict", "--max-line-chars", "42", "--json"])
            self.assertEqual(code, 1)
            with open(dqa.default_report_path(path), encoding="utf-8") as handle:
                report = handle.read()
            self.assertIn("srt_overlap", report)
            with open(dqa.default_json_path(path), encoding="utf-8") as handle:
                payload = json.loads(handle.read())
            self.assertEqual(payload["kind"], "srt")
            self.assertGreaterEqual(payload["issue_count"], 1)


if __name__ == "__main__":
    unittest.main()
