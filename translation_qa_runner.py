#!/usr/bin/env python3
"""Batch translation and QA for technical translators.

Reads a .docx, .txt, or .md file, sends it to the Gemini generateContent API
in batches, and writes a Markdown report next to the source. The source file
is only ever opened for reading.

The Gemini API key comes from the GEMINI_API_KEY environment variable, or from
a Windows DPAPI ciphertext at ~/.gemini/local_aistudio_key.dpapi.

Standard library only.
"""

import argparse
import json
import os
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile

API_BASE = "https://generativelanguage.googleapis.com/v1beta"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS

# Symbol-font private-use codes that Word writes as <w:sym w:char="..."/>.
# F0xx values are the Symbol font encoding. 00B1 and 00B0 are the Unicode
# code points some producers emit for the same two glyphs.
SYMBOL_MAP = {
    "F0B1": "±",
    "00B1": "±",
    "F0B0": "°",
    "00B0": "°",
    "F0B2": "″",
    "F0A3": "≤",
    "F0B3": "≥",
    "F0B4": "×",
    "F0B8": "÷",
    "F0BB": "≈",
    "F0B9": "≠",
}

MODES = ("zh2en_low_err", "zh2en_qa", "zh2en_trans", "en2zh")
ZH2EN_MODES = ("zh2en_low_err", "zh2en_qa", "zh2en_trans")

# One request, then up to three retries on the status codes listed below.
MAX_ATTEMPTS = 4
RETRY_STATUSES = {429, 500, 502, 503, 504}
REQUEST_TIMEOUT = 180

# Stand-in list prices for a Gemini Pro model, in USD per 1,000,000 tokens.
# The report uses these only as an estimate. Override them when the published
# price of the model you call is different.
DEFAULT_INPUT_USD_PER_M = 1.25
DEFAULT_OUTPUT_USD_PER_M = 10.0

MODE_INSTRUCTIONS = {
    "zh2en_low_err": """You are a technical translation reviewer working from Chinese into English.

Report hard errors only:
- omissions (source meaning missing from the target)
- mistranslations (the target says something the source does not)
- numbers, symbols, or units that differ, including a missing or altered ±
- grammar that makes the claim wrong or unreadable
- ambiguous reference (a pronoun or an omitted actor the reader cannot resolve)
- term inconsistency (one source term rendered as two English terms with no reason)

Leave a correct sentence untouched. Do not comment on style, tone, or optional rewording.
Do not rewrite a clean segment.
If the batch has no hard errors, answer exactly: No hard errors in this batch.
If a paragraph or segment has Chinese source text and no English target, say that the target is missing. Do not translate it.
Otherwise, for each problem only:

### <segment id>
- Type: omission, mistranslation, number-symbol-unit, grammar, reference, or terminology
- Source: the source text
- Target: the target text
- Why: one sentence
- Fix: the corrected English sentence only
""",
    "zh2en_qa": """You are a technical translation reviewer working from Chinese into English.

Review every segment for fidelity, logic, terminology, grammar, numbers, symbols, and units, including ±.
Flag real issues. For a clean segment, write OK and the segment id only.
For a problem, give the segment id, the error type, why it is wrong, and a corrected English sentence.
Priority when two comments conflict: fidelity, then logic, then term consistency, then concision, then style.
""",
    "zh2en_trans": """You are a technical translator working from Chinese into English.

Translate the source. Priority: fidelity, then logic, then consistent terminology, then concision, then style.
Keep numbers, symbols, and units exact, including ±.
Return only the translation, with the same segment ids or paragraph breaks as the input.
Do not explain the translation.
""",
    "en2zh": """You are a technical translator and reviewer working from English into Chinese.

Priority: fidelity, then logic, then consistent terminology, then concision, then style.
When the input is English only, translate it into Chinese.
When a Chinese target is present, review it. If it is correct, answer OK and the segment id. If it is wrong, give a short reason and the corrected Chinese only.
Never put a space between a CJK character and a number, unit, or symbol. Write 23°C and 6MPa, not a spaced form.
Keep ±, °, ≤, ≥, ×, ÷, ≈, and ≠ as symbols.
Keep the segment ids from the input.
""",
}

MODE_MENU = (
    ("1", "zh2en_low_err", "Chinese to English, hard errors only"),
    ("2", "zh2en_qa", "Chinese to English, full QA"),
    ("3", "zh2en_trans", "Chinese to English translation"),
    ("4", "en2zh", "English to Chinese translation and QA"),
)


def script_dir():
    return os.path.dirname(os.path.abspath(__file__))


def dpapi_key_path():
    return os.path.join(os.path.expanduser("~"), ".gemini", "local_aistudio_key.dpapi")


def configure_stdio():
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="replace")
        except (OSError, ValueError):
            continue


def fail(message, code):
    print(message, file=sys.stderr)
    return code


def clean_path(text):
    value = (text or "").strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
        value = value[1:-1].strip()
    return value


def local_name(tag):
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


def xml_attr(elem, name):
    value = elem.get(W + name)
    if value is None:
        value = elem.get(name)
    return value or ""


def symbol_from_char_code(code):
    key = (code or "").strip().upper()
    return SYMBOL_MAP.get(key, "")


def extract_xml_text(elem):
    """Text of an OOXML element, without tracked deletions.

    Nested paragraphs are left for the caller that walks each w:p, so a text
    box inside a paragraph is not emitted twice.
    """
    parts = []

    def add_node(node, inside_paragraph):
        name = local_name(node.tag)
        if inside_paragraph and name == "p":
            return
        # Tracked deletions, field codes, and the legacy half of AlternateContent.
        if name in ("del", "instrText", "delInstrText", "Fallback"):
            return
        if name == "sym":
            parts.append(symbol_from_char_code(xml_attr(node, "char")))
            return
        if name == "t":
            if node.text:
                parts.append(node.text)
            return
        if name == "tab":
            parts.append("\t")
            return
        if name in ("br", "cr"):
            parts.append("\n")
            return
        child_inside = inside_paragraph or name == "p"
        for child in list(node):
            add_node(child, child_inside)

    add_node(elem, False)
    return "".join(parts)


def paragraph_text(paragraph):
    return extract_xml_text(paragraph).strip()


def cell_text(cell):
    parts = []
    for paragraph in cell.iter(W + "p"):
        text = paragraph_text(paragraph)
        if text:
            parts.append(text)
    return "\n".join(parts)


def table_matrix(table):
    rows = []
    for row in table.findall(W + "tr"):
        rows.append([cell_text(cell) for cell in row.findall(W + "tc")])
    return rows


def column_index(header, needle, used):
    needle = needle.lower()
    for index, cell in enumerate(header):
        if index in used:
            continue
        if needle in cell.strip().lower():
            return index
    return None


def cat_columns(header):
    used = set()
    source_i = column_index(header, "source", used)
    if source_i is None:
        return None
    used.add(source_i)
    target_i = column_index(header, "target", used)
    if target_i is None:
        return None
    used.add(target_i)
    number_i = None
    for index, cell in enumerate(header):
        if index in used:
            continue
        label = cell.strip().lower()
        if label in {"#", "no", "no.", "id", "row", "序号"}:
            number_i = index
            break
    return number_i, source_i, target_i


def cell_at(cells, index):
    if index is None or index >= len(cells):
        return ""
    return cells[index].strip()


def cat_records(matrix):
    columns = cat_columns(matrix[0])
    if columns is None:
        return None
    number_i, source_i, target_i = columns
    records = []
    for offset, cells in enumerate(matrix[1:], start=1):
        source = cell_at(cells, source_i)
        target = cell_at(cells, target_i)
        if not source and not target:
            continue
        row_id = cell_at(cells, number_i) if number_i is not None else ""
        if not row_id:
            row_id = str(offset)
        records.append({"row": row_id, "source": source, "target": target})
    return records


def top_level_tables(body):
    found = []

    def walk(node, inside_table):
        for child in list(node):
            name = local_name(child.tag)
            if name == "tbl":
                if not inside_table:
                    found.append(child)
                walk(child, True)
            else:
                walk(child, inside_table)

    walk(body, False)
    return found


def read_document_xml(archive):
    wanted = "word/document.xml"
    for name in archive.namelist():
        normalized = name.replace("\\", "/").lstrip("/").lower()
        if normalized == wanted:
            return archive.read(name)
    raise ValueError("Invalid .docx: missing word/document.xml")


def parse_docx(path):
    """Return ("cat_table", rows) or ("paragraphs", paragraphs).

    A file is a CAT bilingual table when it contains one top-level table and
    that table's header row contains both "source" and "target". The optional
    "#" column becomes the row id.
    """
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError("Invalid .docx: %s" % path) from exc
    try:
        xml_bytes = read_document_xml(archive)
    finally:
        archive.close()
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        raise ValueError("Invalid word/document.xml in %s" % path) from exc
    body = root.find(W + "body")
    if body is None:
        return ("paragraphs", [])
    tables = top_level_tables(body)
    if len(tables) == 1:
        matrix = table_matrix(tables[0])
        if matrix and cat_columns(matrix[0]):
            return ("cat_table", cat_records(matrix) or [])
    paragraphs = []
    for paragraph in body.iter(W + "p"):
        text = paragraph_text(paragraph)
        if text:
            paragraphs.append(text)
    return ("paragraphs", paragraphs)


def split_paragraphs(text):
    """Split prose on blank lines.

    A file with no blank line is treated as one segment per non-empty line,
    which matches a CAT export that puts each segment on its own line.
    """
    normalized = text.replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff")
    lines = normalized.split("\n")
    # split() keeps the empty field after a final newline. That is not a blank line.
    if lines and lines[-1] == "":
        lines.pop()
    has_blank = any(not line.strip() for line in lines)
    has_text = any(line.strip() for line in lines)
    if not (has_blank and has_text):
        return [line.strip() for line in lines if line.strip()]
    blocks = []
    current = []
    for line in lines:
        if line.strip():
            current.append(line)
        elif current:
            blocks.append("\n".join(current).strip())
            current = []
    if current:
        blocks.append("\n".join(current).strip())
    return [block for block in blocks if block]


def read_text_paragraphs(path):
    with open(path, encoding="utf-8-sig") as handle:
        return split_paragraphs(handle.read())


def load_input(path):
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return parse_docx(path)
    if ext in (".txt", ".md"):
        return ("paragraphs", read_text_paragraphs(path))
    raise ValueError("Unsupported file type: %s" % (ext or path))


def chunk_paragraphs(paragraphs, max_chars=3500):
    """Group paragraphs so each group stays within max_chars.

    Paragraphs inside a group are joined with a blank line (two characters)
    when the size is measured. A single paragraph longer than max_chars is
    kept whole in its own group.
    """
    if max_chars < 1:
        raise ValueError("max_chars must be at least 1")
    chunks = []
    current = []
    size = 0
    for paragraph in paragraphs:
        text = paragraph.strip()
        if not text:
            continue
        extra = len(text) if not current else len(text) + 2
        if current and size + extra > max_chars:
            chunks.append(current)
            current = [text]
            size = len(text)
        else:
            current.append(text)
            size += extra
    if current:
        chunks.append(current)
    return chunks


def batch_items(items, size):
    if size < 1:
        raise ValueError("batch size must be at least 1")
    return [items[index:index + size] for index in range(0, len(items), size)]


def resolve_rules_dir(value):
    if value:
        return value
    env = os.environ.get("TRANSLATION_RULES_DIR", "").strip()
    if env:
        return env
    return os.path.join(script_dir(), "rules")


def rules_filename(mode):
    if mode == "en2zh":
        return "en2zh_rules.md"
    if mode in ZH2EN_MODES:
        return "zh2en_rules.md"
    raise ValueError("Unknown mode: %s" % mode)


def read_optional_text(path):
    if not path or not os.path.isfile(path):
        return ""
    with open(path, encoding="utf-8-sig") as handle:
        return handle.read().strip()


def load_system_rules(mode, rules_dir, extra_rules=None):
    """Load the mode's style guide plus an optional extra Markdown file.

    ``rules_dir`` is the --rules-dir value. ``extra_rules`` is the
    --extra-rules path. Missing files contribute no text.
    """
    parts = []
    base = read_optional_text(os.path.join(rules_dir or "", rules_filename(mode)))
    if base:
        parts.append(base)
    extra = read_optional_text(extra_rules)
    if extra:
        parts.append(extra)
    return "\n\n".join(parts)


def build_system_instruction(mode, rules_text):
    if mode not in MODE_INSTRUCTIONS:
        raise ValueError("Unknown mode: %s" % mode)
    parts = [MODE_INSTRUCTIONS[mode].strip()]
    guide = (rules_text or "").strip()
    if guide:
        parts.append(
            "Project style guide. When the guide is more specific than the "
            "instructions above, follow the guide.\n\n" + guide
        )
    return "\n\n".join(parts)


def api_key_source():
    if os.environ.get("GEMINI_API_KEY", "").strip():
        return "env"
    if os.path.isfile(dpapi_key_path()):
        return "dpapi"
    return ""


def decrypt_dpapi_key(path):
    """Decrypt a Windows DPAPI secure-string file. The key stays off argv."""
    if os.name != "nt":
        raise RuntimeError(
            "The DPAPI key file can only be decrypted on Windows. Set GEMINI_API_KEY instead."
        )
    script = (
        "$ErrorActionPreference = 'Stop'\n"
        "$ProgressPreference = 'SilentlyContinue'\n"
        "$enc = Get-Content -Raw -LiteralPath $env:QA_DPAPI_PATH\n"
        "$sec = ConvertTo-SecureString ($enc.Trim())\n"
        "$bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)\n"
        "try {\n"
        "    [Console]::Out.Write([Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr))\n"
        "} finally {\n"
        "    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)\n"
        "}\n"
    )
    env = os.environ.copy()
    env["QA_DPAPI_PATH"] = path
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
            capture_output=True,
            env=env,
            check=False,
        )
    except FileNotFoundError as exc:
        raise RuntimeError("PowerShell is required to decrypt the DPAPI key file.") from exc
    if proc.returncode != 0:
        detail = proc.stderr.decode("utf-8", errors="replace").strip()
        message = "Could not decrypt the DPAPI key file."
        if detail:
            message = "%s %s" % (message, detail[:400])
        raise RuntimeError(message)
    key = proc.stdout.decode("utf-8", errors="replace").strip()
    if not key:
        raise RuntimeError("The DPAPI key file decrypted to an empty value.")
    return key


def get_api_key():
    env_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key
    path = dpapi_key_path()
    if os.path.isfile(path):
        return decrypt_dpapi_key(path)
    raise RuntimeError(
        "No Gemini API key. Set GEMINI_API_KEY, or on Windows run "
        "scripts/bind_api_key.bat to save a DPAPI-encrypted key at "
        "~/.gemini/local_aistudio_key.dpapi."
    )


def public_error(api_key, message):
    if api_key and api_key in message:
        message = message.replace(api_key, "[redacted]")
    return message


def open_request(req, timeout):
    proxies = urllib.request.getproxies()
    opener = urllib.request.build_opener(urllib.request.ProxyHandler(proxies))
    return opener.open(req, timeout=timeout)


def retryable_network(reason):
    name = type(reason).__name__.lower()
    if "ssl" in name or "certificate" in name:
        return False
    return True


def request_json(make_request, api_key, timeout):
    last_error = None
    for attempt in range(MAX_ATTEMPTS):
        req = make_request()
        try:
            with open_request(req, timeout) as resp:
                raw = resp.read().decode("utf-8")
            try:
                return json.loads(raw)
            except json.JSONDecodeError as exc:
                raise RuntimeError("The API returned invalid JSON.") from exc
        except urllib.error.HTTPError as exc:
            # HTTPError is a URLError subclass, so it has to be handled first.
            try:
                detail = exc.read().decode("utf-8", errors="replace")
            except OSError:
                detail = ""
            message = public_error(api_key, "HTTP %s: %s" % (exc.code, detail[:500]))
            last_error = RuntimeError(message.strip())
            if exc.code in RETRY_STATUSES and attempt + 1 < MAX_ATTEMPTS:
                delay = 2 ** attempt
                print(
                    "Transient HTTP %s, retry %s/%s in %ss."
                    % (exc.code, attempt + 1, MAX_ATTEMPTS - 1, delay),
                    file=sys.stderr,
                )
                time.sleep(delay)
                continue
            raise last_error from exc
        except (urllib.error.URLError, TimeoutError, ConnectionError, OSError) as exc:
            reason = getattr(exc, "reason", exc)
            last_error = RuntimeError(public_error(api_key, "Request failed: %s" % reason))
            if retryable_network(reason) and attempt + 1 < MAX_ATTEMPTS:
                delay = 2 ** attempt
                print(
                    "Transient network error, retry %s/%s in %ss."
                    % (attempt + 1, MAX_ATTEMPTS - 1, delay),
                    file=sys.stderr,
                )
                time.sleep(delay)
                continue
            raise last_error from exc
    raise last_error


def get_json(url, api_key, timeout):
    def make_request():
        return urllib.request.Request(
            url,
            headers={"x-goog-api-key": api_key},
            method="GET",
        )

    return request_json(make_request, api_key, timeout)


def post_json(url, api_key, payload, timeout):
    data = json.dumps(payload).encode("utf-8")

    def make_request():
        return urllib.request.Request(
            url,
            data=data,
            headers={
                "Content-Type": "application/json; charset=utf-8",
                "x-goog-api-key": api_key,
            },
            method="POST",
        )

    return request_json(make_request, api_key, timeout)


def response_text_and_usage(payload):
    """Join candidate text, dropping parts marked thought: true."""
    pieces = []
    candidates = payload.get("candidates") or []
    if candidates:
        content = candidates[0].get("content") or {}
        for part in content.get("parts") or []:
            if part.get("thought") is True:
                continue
            text = part.get("text")
            if isinstance(text, str) and text:
                pieces.append(text)
    out = "".join(pieces).strip()
    if not out:
        feedback = payload.get("promptFeedback") or {}
        reason = feedback.get("blockReason") or ""
        if not reason and candidates:
            reason = candidates[0].get("finishReason") or ""
        out = "(no visible text: %s)" % (reason or "empty response")
    usage = payload.get("usageMetadata") or {}
    return out, usage


def call_gemini(api_key, model, system_text, user_text):
    url = "%s/models/%s:generateContent" % (API_BASE, model)
    payload = {
        "system_instruction": {"parts": [{"text": system_text}]},
        "contents": [{"role": "user", "parts": [{"text": user_text}]}],
        "generationConfig": {"temperature": 0.2},
    }
    data = post_json(url, api_key, payload, REQUEST_TIMEOUT)
    return response_text_and_usage(data)


def version_tuple(name):
    numbers = []
    buffer = ""
    for char in name:
        if char.isdigit():
            buffer += char
            continue
        if buffer:
            numbers.append(int(buffer))
            buffer = ""
    if buffer:
        numbers.append(int(buffer))
    return tuple(numbers)


def model_id(raw_name):
    name = (raw_name or "").strip()
    if name.lower().startswith("models/"):
        name = name.split("/", 1)[1]
    return name


def is_pro_generate_model(entry):
    methods = entry.get("supportedGenerationMethods") or entry.get("supported_generation_methods") or []
    if "generateContent" not in methods:
        return False
    short = model_id(entry.get("name") or "").lower()
    if not short.startswith("gemini"):
        return False
    segments = short.split("-")
    if "pro" not in segments:
        return False
    banned = ("embed", "flash", "lite", "image", "imagen", "tts", "audio", "aqa", "robotics")
    if any(token in short for token in banned):
        return False
    return True


def select_latest_pro_model(models):
    """Pick the Gemini Pro generateContent model with the highest version."""
    candidates = []
    for entry in models:
        if not is_pro_generate_model(entry):
            continue
        short = model_id(entry.get("name") or "")
        candidates.append(short)
    if not candidates:
        preview = ", ".join(model_id(entry.get("name") or "") for entry in models[:12])
        raise RuntimeError(
            "No Gemini Pro model with generateContent was returned. First models: %s" % preview
        )
    candidates.sort(key=lambda name: (version_tuple(name), name))
    return candidates[-1]


def normalize_model_name(name):
    short = model_id(name)
    if not short or any(char in short for char in " /:\\?#"):
        raise RuntimeError("Invalid model name: %s" % name)
    return short


def list_models(api_key):
    models = []
    token = ""
    for _ in range(20):
        url = API_BASE + "/models"
        if token:
            url += "?" + urllib.parse.urlencode({"pageToken": token})
        data = get_json(url, api_key, REQUEST_TIMEOUT)
        models.extend(data.get("models") or [])
        token = data.get("nextPageToken") or ""
        if not token:
            break
    return models


def resolve_model(api_key, override):
    if override:
        return normalize_model_name(override)
    return normalize_model_name(select_latest_pro_model(list_models(api_key)))


def usage_int(usage, *names):
    for name in names:
        if name in usage and usage[name] is not None:
            try:
                return int(usage[name])
            except (TypeError, ValueError):
                return 0
    return 0


def billable_tokens(usage):
    prompt = usage_int(usage, "promptTokenCount", "prompt_token_count")
    candidate = usage_int(usage, "candidatesTokenCount", "candidates_token_count")
    thinking = usage_int(usage, "thoughtsTokenCount", "thoughts_token_count")
    return prompt, candidate, thinking


def token_rates():
    def one(name, default):
        raw = os.environ.get(name, "").strip()
        if not raw:
            return default
        try:
            value = float(raw)
        except ValueError as exc:
            raise RuntimeError("%s must be a number of USD per 1,000,000 tokens." % name) from exc
        if value < 0:
            raise RuntimeError("%s must be zero or greater." % name)
        return value

    return (
        one("GEMINI_PRICE_INPUT_PER_M", DEFAULT_INPUT_USD_PER_M),
        one("GEMINI_PRICE_OUTPUT_PER_M", DEFAULT_OUTPUT_USD_PER_M),
    )


def estimate_cost(input_tokens, output_tokens, input_rate, output_rate):
    return (input_tokens / 1000000.0) * input_rate + (output_tokens / 1000000.0) * output_rate


def md_code(value):
    return "`" + str(value).replace("`", "'") + "`"


def render_report(
    source,
    mode,
    model,
    kind,
    sections,
    prompt_tokens,
    candidate_tokens,
    thinking_tokens,
    input_rate,
    output_rate,
):
    output_tokens = candidate_tokens + thinking_tokens
    cost = estimate_cost(prompt_tokens, output_tokens, input_rate, output_rate)
    generated = time.strftime("%Y-%m-%d %H:%M:%S UTC", time.gmtime())
    lines = [
        "# Translation QA report",
        "",
        "- Source: %s" % md_code(source),
        "- Mode: %s" % md_code(mode),
        "- Model: %s" % md_code(model),
        "- Input: %s" % md_code(kind),
        "- Generated: %s" % generated,
        "",
    ]
    if not sections:
        lines.extend(["No text to process.", ""])
    for title, body in sections:
        lines.extend(["## %s" % title, "", (body or "").rstrip(), ""])
    lines.extend(
        [
            "## Usage",
            "",
            "- Input tokens: %d" % prompt_tokens,
            "- Output tokens: %d" % candidate_tokens,
            "- Thinking tokens: %d" % thinking_tokens,
            "- Estimated API cost (USD): %.6f" % cost,
            "",
            (
                "The estimate prices input tokens at %.4f USD per million and "
                "output plus thinking tokens at %.4f USD per million. "
                "Set GEMINI_PRICE_INPUT_PER_M and GEMINI_PRICE_OUTPUT_PER_M to the "
                "list price of the model you call. This is an estimate, not an invoice."
            )
            % (input_rate, output_rate),
            "",
        ]
    )
    return "\n".join(lines)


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


def report_path_for(source_path):
    base, _ext = os.path.splitext(source_path)
    return base + "_qa_report.md"


def format_cat_batch(rows, mode):
    lines = ["Segments in this batch: %d." % len(rows)]
    if mode == "zh2en_trans":
        lines.append("Translate each Chinese source into English.")
    elif mode == "en2zh":
        lines.append("Source is English. Target is the Chinese draft when one is present.")
    else:
        lines.append("Source is Chinese. Target is English.")
    lines.append("")
    for row in rows:
        lines.append("[%s]" % row["row"])
        lines.append("Source:")
        lines.append(row["source"])
        if mode != "zh2en_trans":
            lines.append("Target:")
            lines.append(row["target"] if row["target"] else "(empty)")
        lines.append("")
    return "\n".join(lines).strip() + "\n"


def format_paragraph_batch(paragraphs, start_index, mode):
    lines = ["Paragraphs in this batch: %d." % len(paragraphs)]
    if mode == "zh2en_trans":
        lines.append("Translate each Chinese paragraph into English. Keep the paragraph ids.")
    elif mode == "en2zh":
        lines.append("Translate each English paragraph into Chinese. Keep the paragraph ids.")
        lines.append("Do not insert spaces between CJK text and numbers or units.")
    elif mode == "zh2en_low_err":
        lines.append(
            "Review for hard errors only. If a paragraph has no English target, "
            "do not translate it; say that the target is missing."
        )
    else:
        lines.append("Review the text. Compare Chinese and English when both are present.")
    lines.append("")
    for offset, paragraph in enumerate(paragraphs):
        lines.append("[%d]" % (start_index + offset))
        lines.append(paragraph)
        lines.append("")
    return "\n".join(lines).strip() + "\n"


def cat_batch_title(index, total, rows):
    first = rows[0]["row"]
    last = rows[-1]["row"]
    span = first if first == last else "%s–%s" % (first, last)
    return "Batch %d/%d (rows %s)" % (index, total, span)


def paragraph_batch_title(index, total, start, count):
    end = start + count - 1
    span = str(start) if start == end else "%d–%d" % (start, end)
    return "Batch %d/%d (paragraphs %s)" % (index, total, span)


def iter_work(kind, data, args):
    if kind == "cat_table":
        groups = batch_items(data, args.batch_rows)
        total = len(groups)
        for index, group in enumerate(groups, start=1):
            yield cat_batch_title(index, total, group), format_cat_batch(group, args.mode)
        return
    chunks = chunk_paragraphs(data, args.max_chars)
    total = len(chunks)
    start = 1
    for index, chunk in enumerate(chunks, start=1):
        title = paragraph_batch_title(index, total, start, len(chunk))
        yield title, format_paragraph_batch(chunk, start, args.mode)
        start += len(chunk)


def run_on_content(source_label, kind, data, args):
    rules_dir = resolve_rules_dir(args.rules_dir)
    rules = load_system_rules(args.mode, rules_dir, args.extra_rules)
    system = build_system_instruction(args.mode, rules)
    input_rate, output_rate = token_rates()
    sections = []
    prompt_tokens = 0
    candidate_tokens = 0
    thinking_tokens = 0
    failed = False
    model = "(not called)"
    if data:
        api_key = get_api_key()
        model = resolve_model(api_key, args.model)
        for title, user_text in iter_work(kind, data, args):
            print(title + " ...", file=sys.stderr)
            try:
                out_text, usage = call_gemini(api_key, model, system, user_text)
            except (RuntimeError, ValueError, OSError) as exc:
                sections.append((title, "Request failed: %s" % exc))
                failed = True
                break
            prompt, candidate, thinking = billable_tokens(usage)
            prompt_tokens += prompt
            candidate_tokens += candidate
            thinking_tokens += thinking
            sections.append((title, out_text))
    report = render_report(
        source=source_label,
        mode=args.mode,
        model=model,
        kind=kind,
        sections=sections,
        prompt_tokens=prompt_tokens,
        candidate_tokens=candidate_tokens,
        thinking_tokens=thinking_tokens,
        input_rate=input_rate,
        output_rate=output_rate,
    )
    if model != "(not called)":
        output_tokens = candidate_tokens + thinking_tokens
        cost = estimate_cost(prompt_tokens, output_tokens, input_rate, output_rate)
        print(
            "Tokens in=%d out=%d thinking=%d estimated_usd=%.6f"
            % (prompt_tokens, candidate_tokens, thinking_tokens, cost),
            file=sys.stderr,
        )
    return report, (1 if failed else 0)


def validate_job_args(args):
    if args.batch_rows < 1:
        return fail("--batch-rows must be at least 1.", 2)
    if args.max_chars < 1:
        return fail("--max-chars must be at least 1.", 2)
    if args.mode not in MODES:
        return fail("Unknown mode: %s" % args.mode, 2)
    if args.rules_dir and not os.path.isdir(args.rules_dir):
        return fail("Rules directory not found: %s" % args.rules_dir, 2)
    if args.extra_rules and not os.path.isfile(args.extra_rules):
        return fail("Extra rules file not found: %s" % args.extra_rules, 2)
    return None


def process_file(path, args):
    path = clean_path(path)
    problem = validate_job_args(args)
    if problem is not None:
        return problem
    try:
        kind, data = load_input(path)
    except (OSError, ValueError, FileNotFoundError) as exc:
        return fail("Error: %s" % exc, 1)
    out_path = report_path_for(path)
    if os.path.abspath(out_path) == os.path.abspath(path):
        return fail("Refusing to write the report over the source file.", 1)
    try:
        report, code = run_on_content(path, kind, data, args)
    except (RuntimeError, ValueError, OSError) as exc:
        return fail("Error: %s" % exc, 1)
    write_text(out_path, report)
    print("Wrote %s" % out_path, file=sys.stderr)
    return code


def process_pasted(text, args):
    problem = validate_job_args(args)
    if problem is not None:
        return problem
    paragraphs = split_paragraphs(text)
    out_path = os.path.join(os.getcwd(), "pasted_qa_report.md")
    try:
        report, code = run_on_content("pasted text", "paragraphs", paragraphs, args)
    except (RuntimeError, ValueError, OSError) as exc:
        return fail("Error: %s" % exc, 1)
    write_text(out_path, report)
    print("Wrote %s" % out_path, file=sys.stderr)
    return code


def prompt_line(label):
    try:
        return input(label)
    except EOFError:
        print("")
        return None


def choose_mode(current):
    print("Modes:")
    for number, mode, description in MODE_MENU:
        marker = " (current)" if mode == current else ""
        print("  %s  %s  %s%s" % (number, mode, description, marker))
    print("Press Enter to keep %s. q quits." % current)
    while True:
        entered = prompt_line("Mode [%s]: " % current)
        if entered is None:
            return None
        choice = entered.strip()
        if choice.lower() == "q":
            return None
        if choice == "":
            return current
        for number, mode, _description in MODE_MENU:
            if choice == number or choice == mode:
                return mode
        print("Enter 1, 2, 3, 4, or a mode name.")


def read_drop_or_paste():
    print("Drop a file path, or paste text and finish with a line that is only END.")
    print("q quits.")
    first = prompt_line("> ")
    if first is None:
        return None
    stripped = first.strip()
    if stripped.lower() == "q":
        return None
    if stripped == "END":
        print("No text to process.")
        return ("again", None)
    path = clean_path(stripped)
    if path and os.path.isfile(path):
        return ("file", path)
    if path.lower().endswith((".docx", ".txt", ".md")):
        print("File not found: %s" % path)
        return ("again", None)
    lines = [first]
    while True:
        line = prompt_line("")
        if line is None:
            break
        if line.strip() == "END":
            break
        lines.append(line)
    text = "\n".join(lines).strip()
    if not text:
        print("No text to process.")
        return ("again", None)
    return ("text", text)


class QuitInteractive(Exception):
    pass


def choose_extra_rules(current):
    shown = current or "none"
    print("Optional extra style-guide Markdown file. Press Enter to keep %s. q quits." % shown)
    while True:
        entered = prompt_line("Extra rules: ")
        if entered is None or entered.strip().lower() == "q":
            raise QuitInteractive()
        choice = entered.strip()
        if choice == "":
            return current
        path = clean_path(choice)
        if os.path.isfile(path):
            return path
        print("File not found: %s" % path)


def interactive(args):
    print("Translation QA toolkit")
    try:
        mode = choose_mode(args.mode)
        if mode is None:
            return 0
        args.mode = mode
        args.extra_rules = choose_extra_rules(args.extra_rules)
        while True:
            item = read_drop_or_paste()
            if item is None:
                return 0
            kind, payload = item
            if kind == "again":
                continue
            if kind == "file":
                code = process_file(payload, args)
            else:
                code = process_pasted(payload, args)
            if code not in (0, 1):
                return code
            print("Ready for the next file. q quits.")
    except QuitInteractive:
        return 0


def run_self_test(args):
    rules_dir = resolve_rules_dir(args.rules_dir)
    print("rules dir: %s" % rules_dir)
    if args.rules_dir and not os.path.isdir(rules_dir):
        print("rules dir: missing")
        return 1
    if args.extra_rules:
        if not os.path.isfile(args.extra_rules):
            print("extra rules: missing file %s" % args.extra_rules)
            return 1
        print("extra rules: %s" % args.extra_rules)
    else:
        print("extra rules: none")
    for mode in MODES:
        text = load_system_rules(mode, rules_dir, args.extra_rules)
        filename = rules_filename(mode)
        path = os.path.join(rules_dir, filename)
        if os.path.isfile(path):
            print("mode %s: loaded %s (%d chars)" % (mode, filename, len(text)))
            continue
        example_name = filename.replace(".md", ".example.md")
        example = os.path.join(rules_dir, example_name)
        if os.path.isfile(example):
            print(
                "mode %s: %s not found (optional). Example: %s"
                % (mode, filename, example)
            )
        else:
            print("mode %s: %s not found (optional)." % (mode, filename))
    source = api_key_source()
    if source == "env":
        print("key: GEMINI_API_KEY is set")
    elif source == "dpapi":
        print("key: DPAPI file found at %s" % dpapi_key_path())
    else:
        print("key: not configured")
        print("Set GEMINI_API_KEY, or on Windows run scripts/bind_api_key.bat")
        print("DPAPI path: ~/.gemini/local_aistudio_key.dpapi")
    print("self-test: ok")
    return 0


def build_parser():
    parser = argparse.ArgumentParser(
        prog="translation_qa_runner.py",
        description="Batch technical translation and QA with the Gemini API. Standard library only.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "examples:\n"
            "  python translation_qa_runner.py --self-test\n"
            "  python translation_qa_runner.py specs.docx\n"
            "  python translation_qa_runner.py --mode en2zh --extra-rules guide.md notes.md\n"
        ),
    )
    parser.add_argument(
        "file",
        nargs="?",
        help="Input .docx, .txt, or .md file. Omit it to open the interactive prompt.",
    )
    parser.add_argument(
        "--rules-dir",
        default=None,
        help=(
            "Directory with optional zh2en_rules.md and en2zh_rules.md "
            "(default: TRANSLATION_RULES_DIR, or ./rules next to this script)."
        ),
    )
    parser.add_argument(
        "--extra-rules",
        default=None,
        help="Optional extra domain or product style-guide Markdown file.",
    )
    parser.add_argument(
        "--mode",
        default="zh2en_low_err",
        choices=MODES,
        help="zh2en_low_err (default), zh2en_qa, zh2en_trans, or en2zh.",
    )
    parser.add_argument(
        "--model",
        default=None,
        help="Gemini model id. Omit it to use the latest Gemini Pro generateContent model.",
    )
    parser.add_argument(
        "--batch-rows",
        type=int,
        default=25,
        help="Rows per CAT-table request (default: 25).",
    )
    parser.add_argument(
        "--max-chars",
        type=int,
        default=3500,
        help="Maximum characters per paragraph chunk (default: 3500).",
    )
    parser.add_argument(
        "--self-test",
        action="store_true",
        help="Check rule loading and key configuration. Does not call the API.",
    )
    return parser


def main(argv=None):
    configure_stdio()
    args = build_parser().parse_args(argv)
    if args.file:
        args.file = clean_path(args.file)
    try:
        if args.self_test:
            return run_self_test(args)
        if args.file:
            return process_file(args.file, args)
        if not sys.stdin.isatty():
            return fail("Pass a .docx, .txt, or .md file, or run in a terminal for interactive mode.", 2)
        return interactive(args)
    except KeyboardInterrupt:
        print("\nStopped.", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
