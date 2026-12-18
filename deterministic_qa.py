#!/usr/bin/env python3
"""Offline, deterministic pre-delivery checks for bilingual reviews and subtitles.

No model calls and no third-party packages. CAT `.docx` files are read with
`translation_qa_runner.parse_docx`, so Symbol-font characters and tracked
deletions match the batch runner. The source file is only opened for reading.
"""

import argparse
import csv
import json
import os
import re
import sys
from collections import Counter

from translation_qa_runner import parse_docx

SYMBOL_NAMES = ("±", "°", "≤", "≥", "≠", "≈", "%")
UNIT_NAMES = ("°C", "MPa", "kPa", "mm", "cm", "kg", "kW", "Hz", "m", "V")

# Longer units are scanned first. A degree sign that belongs to °C is consumed
# there, so it is not also counted as a bare °.
MARK_PATTERNS = (
    ("°C", re.compile(r"°\s*C(?![A-Za-z])|℃")),
    ("MPa", re.compile(r"(?<![A-Za-z])MPa(?![A-Za-z])")),
    ("kPa", re.compile(r"(?<![A-Za-z])kPa(?![A-Za-z])")),
    ("mm", re.compile(r"(?<![A-Za-z])mm(?![A-Za-z])")),
    ("cm", re.compile(r"(?<![A-Za-z])cm(?![A-Za-z])")),
    ("kg", re.compile(r"(?<![A-Za-z])kg(?![A-Za-z])")),
    ("kW", re.compile(r"(?<![A-Za-z])kW(?![A-Za-z])")),
    ("Hz", re.compile(r"(?<![A-Za-z])Hz(?![A-Za-z])")),
    ("m", re.compile(r"(?<![A-Za-z])m(?![A-Za-z])")),
    ("V", re.compile(r"(?<![A-Za-z])V(?![A-Za-z])")),
    ("°", re.compile(r"°")),
    ("±", re.compile(r"±")),
    ("≤", re.compile(r"≤")),
    ("≥", re.compile(r"≥")),
    ("≠", re.compile(r"≠")),
    ("≈", re.compile(r"≈")),
    ("%", re.compile(r"%")),
)

RANGE_RE = re.compile(
    r"(?P<a>\d+(?:\.\d+)*)\s*[-–—~～]\s*(?P<b>\d+(?:\.\d+)*)"
)
NUMBER_RE = re.compile(r"(?<![\d.])-?\d+(?:\.\d+)*")
THOUSANDS_RE = re.compile(r"(?<=\d),(?=\d{3}(?!\d))")
TIME_RE = re.compile(r"^(?P<h>\d{2}):(?P<m>\d{2}):(?P<s>\d{2})[,.](?P<ms>\d{3})$")
ARROW_RE = re.compile(
    r"^(?P<start>\d{2}:\d{2}:\d{2}[,.]\d{3})\s*-->\s*(?P<end>\d{2}:\d{2}:\d{2}[,.]\d{3})"
)
INDEX_RE = re.compile(r"\d+")


class Issue:
    """One deterministic finding. Fields are plain strings so reports stay stable."""

    def __init__(self, code, segment, message, source="", target=""):
        self.code = code
        self.segment = str(segment)
        self.message = message
        self.source = source or ""
        self.target = target or ""

    def to_dict(self):
        return {
            "code": self.code,
            "segment": self.segment,
            "message": self.message,
            "source": self.source,
            "target": self.target,
        }


class Report:
    def __init__(self, path, kind, segment_count, issues):
        self.path = path
        self.kind = kind
        self.segment_count = segment_count
        self.issues = list(issues)

    def counts(self):
        totals = Counter(issue.code for issue in self.issues)
        return dict(totals)

    def to_dict(self):
        return {
            "file": self.path,
            "kind": self.kind,
            "segments": self.segment_count,
            "issue_count": len(self.issues),
            "clean": not self.issues,
            "counts": self.counts(),
            "issues": [issue.to_dict() for issue in self.issues],
        }

    def to_json(self):
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=2) + "\n"

    def to_markdown(self):
        counts = self.counts()
        lines = [
            "# Deterministic QA report",
            "",
            "- File: %s" % md_code(self.path),
            "- Kind: %s" % md_code(self.kind),
            "- Segments: %d" % self.segment_count,
            "- Issues: %d" % len(self.issues),
            "",
        ]
        if counts:
            lines.append("| Check | Count |")
            lines.append("| --- | ---: |")
            for code in sorted(counts):
                lines.append("| %s | %d |" % (code, counts[code]))
            lines.append("")
        if not self.issues:
            lines.extend(["No issues found.", ""])
            return "\n".join(lines)
        lines.extend(["## Issues", ""])
        for issue in self.issues:
            lines.append("### Segment %s · %s" % (issue.segment, issue.code))
            lines.append("")
            lines.append(issue.message)
            lines.append("")
            if issue.source or issue.target:
                lines.append("- Source: %s" % md_code(issue.source))
                lines.append("- Target: %s" % md_code(issue.target or "(empty)"))
                lines.append("")
        return "\n".join(lines)


def md_code(value):
    return "`" + str(value).replace("`", "'") + "`"


def configure_stdio():
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="replace")
        except (OSError, ValueError):
            continue


def contains_cjk(text):
    for char in text:
        code = ord(char)
        if (
            0x3400 <= code <= 0x4DBF
            or 0x4E00 <= code <= 0x9FFF
            or 0xF900 <= code <= 0xFAFF
            or 0x3040 <= code <= 0x30FF
            or 0xAC00 <= code <= 0xD7AF
        ):
            return True
    return False


def normalize_for_numbers(text):
    cleaned = text.replace("，", ",").replace("％", "%")
    previous = None
    while previous != cleaned:
        previous = cleaned
        cleaned = THOUSANDS_RE.sub("", cleaned)
    previous = None
    while previous != cleaned:
        previous = cleaned
        cleaned = RANGE_RE.sub(lambda match: match.group("a") + " " + match.group("b"), cleaned)
    return cleaned


def extract_numbers(text):
    """Integers, decimals, and the endpoints of ranges, as written.

    `1,000` and `1000` are the same token. `1.0` and `1` stay distinct.
    A range such as `10-12` contributes `10` and `12`.
    """
    return NUMBER_RE.findall(normalize_for_numbers(text))


def number_sort_key(token):
    try:
        return (0, float(token), token)
    except ValueError:
        return (1, 0.0, token)


def format_token(token, count):
    if count == 1:
        return token
    return "%s x%d" % (token, count)


def counter_diff(source_tokens, target_tokens):
    source = Counter(source_tokens)
    target = Counter(target_tokens)
    missing = []
    extra = []
    names = sorted(set(source) | set(target), key=number_sort_key)
    for name in names:
        diff = source[name] - target[name]
        if diff > 0:
            missing.append((name, diff))
        elif diff < 0:
            extra.append((name, -diff))
    return missing, extra


def format_diff(title, missing, extra):
    parts = []
    if missing:
        parts.append("missing " + ", ".join(format_token(token, count) for token, count in missing))
    if extra:
        parts.append("extra " + ", ".join(format_token(token, count) for token, count in extra))
    if not parts:
        return ""
    return "%s: %s." % (title, "; ".join(parts))


def count_marks(text):
    cleaned = text.replace("％", "%")
    occupied = [False] * len(cleaned)
    counts = Counter()
    for name, pattern in MARK_PATTERNS:
        for match in pattern.finditer(cleaned):
            start, end = match.span()
            if any(occupied[start:end]):
                continue
            for index in range(start, end):
                occupied[index] = True
            counts[name] += 1
    return counts


def mark_diff(source_text, target_text, names):
    source = count_marks(source_text)
    target = count_marks(target_text)
    missing = []
    extra = []
    for name in names:
        diff = source[name] - target[name]
        if diff > 0:
            missing.append((name, diff))
        elif diff < 0:
            extra.append((name, -diff))
    return missing, extra


def load_glossary(path):
    """Load `source` and `target` columns from a `.tsv` or `.csv` file."""
    ext = os.path.splitext(path)[1].lower()
    delimiter = "\t" if ext == ".tsv" else ","
    with open(path, encoding="utf-8-sig", newline="") as handle:
        rows = [row for row in csv.reader(handle, delimiter=delimiter) if any(cell.strip() for cell in row)]
    if not rows:
        return []
    header = [cell.strip().lower() for cell in rows[0]]
    if "source" in header and "target" in header:
        source_index = header.index("source")
        target_index = header.index("target")
        data = rows[1:]
    else:
        source_index, target_index = 0, 1
        data = rows
    terms = []
    needed = max(source_index, target_index)
    for row in data:
        if len(row) <= needed:
            continue
        source = row[source_index].strip()
        target = row[target_index].strip()
        if source and target:
            terms.append((source, target))
    terms.sort(key=lambda item: len(item[0]), reverse=True)
    return terms


def check_pair(segment, source, target, glossary):
    """Bilingual checks for one segment. `segment` is the id shown in the report."""
    issues = []
    source_stripped = source.strip()
    target_stripped = target.strip()
    if source_stripped and not target_stripped:
        issues.append(Issue("empty_target", segment, "Target is empty.", source, target))
        return issues
    if source_stripped and source_stripped == target_stripped and contains_cjk(source_stripped):
        issues.append(
            Issue("untranslated", segment, "Target repeats the CJK source.", source, target)
        )
    missing, extra = counter_diff(extract_numbers(source), extract_numbers(target))
    message = format_diff("Number mismatch", missing, extra)
    if message:
        issues.append(Issue("number_mismatch", segment, message, source, target))
    missing, extra = mark_diff(source, target, SYMBOL_NAMES)
    message = format_diff("Symbol mismatch", missing, extra)
    if message:
        issues.append(Issue("symbol_mismatch", segment, message, source, target))
    missing, extra = mark_diff(source, target, UNIT_NAMES)
    message = format_diff("Unit mismatch", missing, extra)
    if message:
        issues.append(Issue("unit_mismatch", segment, message, source, target))
    for term, approved in glossary or ():
        if term in source and approved not in target:
            issues.append(
                Issue(
                    "glossary",
                    segment,
                    'Glossary term "%s" is missing its approved rendering "%s".' % (term, approved),
                    source,
                    target,
                )
            )
    return issues


def check_segments(segments, glossary=None):
    issues = []
    for segment in segments:
        issues.extend(
            check_pair(segment["id"], segment.get("source") or "", segment.get("target") or "", glossary)
        )
    return issues


def load_cat_segments(path):
    kind, rows = parse_docx(path)
    if kind != "cat_table":
        raise ValueError(
            "Deterministic QA needs a one-table CAT .docx whose header contains "
            "Source and Target."
        )
    return [{"id": row["row"], "source": row["source"], "target": row["target"]} for row in rows]


def parse_timestamp(value):
    match = TIME_RE.match((value or "").strip())
    if not match:
        return None
    minutes = int(match.group("m"))
    seconds = int(match.group("s"))
    if minutes > 59 or seconds > 59:
        return None
    hours = int(match.group("h"))
    millis = int(match.group("ms"))
    return ((hours * 60 + minutes) * 60 + seconds) * 1000 + millis


def parse_srt(text):
    """Parse cue index, start, end, and text lines from an `.srt` document."""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff").strip()
    if not normalized:
        return []
    cues = []
    for order, block in enumerate(re.split(r"\n[ \t]*\n", normalized)):
        lines = block.split("\n")
        cursor = 0
        index = None
        index_text = ""
        if lines and INDEX_RE.fullmatch(lines[0].strip()):
            index_text = lines[0].strip()
            index = int(index_text)
            cursor = 1
        time_line = lines[cursor].strip() if cursor < len(lines) else ""
        match = ARROW_RE.match(time_line)
        if match:
            start_text = match.group("start")
            end_text = match.group("end")
            text_lines = lines[cursor + 1:]
        else:
            start_text = time_line
            end_text = ""
            text_lines = lines[cursor + 1:]
        cues.append(
            {
                "order": order,
                "index": index,
                "index_text": index_text,
                "start_text": start_text,
                "end_text": end_text,
                "start_ms": parse_timestamp(start_text) if match else None,
                "end_ms": parse_timestamp(end_text) if match else None,
                "lines": text_lines,
            }
        )
    return cues


def cue_label(cue):
    if cue["index_text"]:
        return cue["index_text"]
    return str(cue["order"] + 1)


def bilingual_lines(cue):
    """Split a cue that carries both a CJK source line and a translation line."""
    cjk = []
    other = []
    for line in cue["lines"]:
        if not line.strip():
            continue
        if contains_cjk(line):
            cjk.append(line)
        else:
            other.append(line)
    if cjk and other:
        return "\n".join(cjk), "\n".join(other)
    return None


def check_cues(cues, glossary=None, max_line_chars=42):
    issues = []
    expected = 1
    for cue in cues:
        label = cue_label(cue)
        if cue["index"] != expected:
            found = cue["index_text"] or "missing"
            issues.append(
                Issue(
                    "srt_numbering",
                    label,
                    "Cue number %s breaks the sequence (expected %d)." % (found, expected),
                )
            )
        if cue["index"] is None:
            expected += 1
        else:
            expected = cue["index"] + 1
        if cue["start_ms"] is None or cue["end_ms"] is None:
            issues.append(
                Issue(
                    "srt_timestamp",
                    label,
                    "Timestamp is unreadable: %s --> %s."
                    % (cue["start_text"] or "(missing)", cue["end_text"] or "(missing)"),
                )
            )
        elif cue["start_ms"] >= cue["end_ms"]:
            issues.append(
                Issue(
                    "srt_timestamp",
                    label,
                    "Timestamp is inverted or zero-length (start >= end): %s --> %s."
                    % (cue["start_text"], cue["end_text"]),
                )
            )
        for line_number, line in enumerate(cue["lines"], start=1):
            if len(line) > max_line_chars:
                issues.append(
                    Issue(
                        "srt_length",
                        label,
                        "Line %d has %d characters (limit %d)."
                        % (line_number, len(line), max_line_chars),
                        target=line,
                    )
                )
        pair = bilingual_lines(cue)
        if pair:
            issues.extend(check_pair(label, pair[0], pair[1], glossary))
    timed = [
        cue
        for cue in cues
        if cue["start_ms"] is not None
        and cue["end_ms"] is not None
        and cue["start_ms"] < cue["end_ms"]
    ]
    timed.sort(key=lambda cue: (cue["start_ms"], cue["end_ms"], cue["order"]))
    for index, earlier in enumerate(timed):
        for later in timed[index + 1:]:
            if later["start_ms"] >= earlier["end_ms"]:
                break
            issues.append(
                Issue(
                    "srt_overlap",
                    cue_label(later),
                    "Cues %s and %s overlap (%s --> %s and %s --> %s)."
                    % (
                        cue_label(earlier),
                        cue_label(later),
                        earlier["start_text"],
                        earlier["end_text"],
                        later["start_text"],
                        later["end_text"],
                    ),
                )
            )
    return issues


def analyze(path, glossary_path=None, max_line_chars=42):
    glossary = load_glossary(glossary_path) if glossary_path else []
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        segments = load_cat_segments(path)
        return Report(path, "cat_table", len(segments), check_segments(segments, glossary))
    if ext == ".srt":
        with open(path, encoding="utf-8-sig") as handle:
            cues = parse_srt(handle.read())
        return Report(path, "srt", len(cues), check_cues(cues, glossary, max_line_chars))
    raise ValueError("Unsupported file type: %s" % (ext or path))


def default_report_path(path):
    base, _ext = os.path.splitext(path)
    return base + "_deterministic_qa.md"


def default_json_path(path):
    base, _ext = os.path.splitext(path)
    return base + "_deterministic_qa.json"


def write_text(path, text):
    temporary = path + ".tmp"
    try:
        with open(temporary, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text)
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            try:
                os.remove(temporary)
            except OSError:
                pass


def build_parser():
    parser = argparse.ArgumentParser(
        prog="deterministic_qa.py",
        description="Offline deterministic QA for a CAT .docx review or an .srt subtitle file.",
    )
    parser.add_argument("file", help="CAT bilingual .docx or .srt file.")
    parser.add_argument(
        "--glossary",
        help="Optional .tsv or .csv with source and target columns.",
    )
    parser.add_argument(
        "--max-line-chars",
        type=int,
        default=42,
        help="Maximum characters per subtitle line (default: 42).",
    )
    parser.add_argument(
        "--output",
        help="Markdown report path. Default: <stem>_deterministic_qa.md next to the source.",
    )
    parser.add_argument(
        "--json",
        nargs="?",
        const="AUTO",
        default=None,
        metavar="PATH",
        help="Also write a JSON summary. With no path, use <stem>_deterministic_qa.json.",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Exit 1 when any issue is found. Without this flag the report is still written and the exit code is 0.",
    )
    return parser


def main(argv=None):
    configure_stdio()
    args = build_parser().parse_args(argv)
    if args.max_line_chars < 1:
        print("--max-line-chars must be at least 1.", file=sys.stderr)
        return 2
    if not os.path.isfile(args.file):
        print("File not found: %s" % args.file, file=sys.stderr)
        return 2
    if args.glossary and not os.path.isfile(args.glossary):
        print("Glossary not found: %s" % args.glossary, file=sys.stderr)
        return 2
    try:
        report = analyze(args.file, args.glossary, args.max_line_chars)
    except (OSError, ValueError, csv.Error) as exc:
        print("Error: %s" % exc, file=sys.stderr)
        return 2
    out_path = args.output or default_report_path(args.file)
    if os.path.abspath(out_path) == os.path.abspath(args.file):
        print("Refusing to write the report over the source file.", file=sys.stderr)
        return 2
    write_text(out_path, report.to_markdown())
    print("Wrote %s" % out_path)
    if args.json is not None:
        json_path = default_json_path(args.file) if args.json == "AUTO" else args.json
        if os.path.abspath(json_path) == os.path.abspath(args.file):
            print("Refusing to write JSON over the source file.", file=sys.stderr)
            return 2
        write_text(json_path, report.to_json())
        print("Wrote %s" % json_path)
    print("%d issue(s)." % len(report.issues))
    if report.issues and args.strict:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
