# Translation QA toolkit

A zero-dependency Python tool for technical translators. It reads a Word bilingual review file, a plain-text export, or a Markdown note, sends the text to the Gemini API in batches, and writes a Markdown report beside the source. The source file is only opened for reading.

## 简要说明

这是一个面向技术翻译的批量翻译与质检工具，只使用 Python 标准库。它直接读取 Word `.docx`（CAT 双语表、Symbol 字体符号、修订删除），调用 Gemini 做中英翻译或质检。在 Windows 上，API 密钥用 DPAPI 加密后保存在当前用户目录。源文件不会被修改，结果写入同名的 `*_qa_report.md`。

## Why it has no third-party packages

The toolkit is meant to run on a translator's machine without `pip install`. A `.docx` file is a zip of XML, so the parser uses `zipfile` and `xml.etree.ElementTree`. The model call is one HTTPS POST through `urllib`. On Windows, the API key is encrypted with DPAPI through PowerShell, which is already installed.

## Features

- CAT bilingual `.docx` tables are detected when the file has one table and the header row contains both `source` and `target`. An optional `#` column is kept as the segment id.
- Symbol-font characters (`<w:sym w:char="..."/>`) are turned back into `±`, `°`, `″`, `≤`, `≥`, `×`, `÷`, `≈`, and `≠`.
- Tracked deletions (`<w:del>`) are dropped, so the review sees the text that is still in the document.
- `zh2en_low_err` reports hard errors only: omissions, mistranslations, numbers, symbols, and units (including `±`), grammar that breaks the claim, ambiguous reference, and term inconsistency. A good sentence is left alone.
- `en2zh` keeps CJK text against numbers and units, as in `23°C` and `6MPa`.
- The Gemini key can live in `GEMINI_API_KEY`, or in a Windows DPAPI file at `~/.gemini/local_aistudio_key.dpapi`.

## Modes

| Mode | What it does |
| --- | --- |
| `zh2en_low_err` | Chinese to English. Hard errors only. This is the default. |
| `zh2en_qa` | Chinese to English. Full QA. |
| `zh2en_trans` | Chinese to English translation. |
| `en2zh` | English to Chinese translation, and QA when a Chinese target is already present. |

Style guides are optional. Copy the examples and edit them:

```bash
cp rules/zh2en_rules.example.md rules/zh2en_rules.md
cp rules/en2zh_rules.example.md rules/en2zh_rules.md
```

`--rules-dir` (or `TRANSLATION_RULES_DIR`) points at that folder. `--extra-rules` adds one more Markdown file, such as a product line guide. The built-in mode instructions still apply when those files are absent. The guide is sent with every batch, so a long guide raises the token count.

## Quick start

Python 3.8 or newer. No install step.

```bash
python3 translation_qa_runner.py --self-test
export GEMINI_API_KEY="your-key"
python3 translation_qa_runner.py --mode zh2en_low_err specs.docx
```

The report is `specs_qa_report.md` in the same folder as `specs.docx`.

Other useful calls:

```bash
python3 translation_qa_runner.py --mode en2zh notes.md
python3 translation_qa_runner.py --extra-rules rules/product.md --batch-rows 20 review.docx
python3 translation_qa_runner.py --model gemini-2.5-pro specs.docx
```

Run `python3 translation_qa_runner.py` with no file to open the interactive prompt. It asks for a mode, an optional extra rules file, then a path. You can also paste source text and finish with a line that contains only `END`. `q` quits.

With no `--model`, the tool asks `https://generativelanguage.googleapis.com/v1beta/models` for the Gemini Pro model that supports `generateContent` and picks the highest version in the model id. Pass `--model` to pin one. HTTP calls use the proxies reported by `urllib.request.getproxies()`.

### Windows

`scripts\bind_api_key.bat` prompts for a key, checks it against the Gemini model list, and stores the DPAPI ciphertext. The clear key is not written to disk. The file opens only for the Windows user who created it.

`scripts\run_batch_qa.bat` launches the runner with UTF-8 mode. Drag a `.docx`, `.txt`, or `.md` file onto that batch file, or call it from a console:

```bat
scripts\run_batch_qa.bat --mode zh2en_low_err specs.docx
```

`GEMINI_API_KEY` wins over the DPAPI file when both are present.

## What the report contains

Each batch is a section. The end of the file lists input tokens, output tokens, thinking tokens, and an estimated USD cost.

The default rates are 1.25 USD per million input tokens and 10 USD per million output tokens, a stand-in for published Gemini 2.5 Pro list prices. Thinking tokens are priced with the output rate. Set `GEMINI_PRICE_INPUT_PER_M` and `GEMINI_PRICE_OUTPUT_PER_M` to the list price of the model you actually call. The figure is an estimate for the run, not an invoice.

A hard-error finding looks like this:

```markdown
### 14
- Type: number-symbol-unit
- Source: 压力为6MPa±0.2MPa
- Target: The pressure is 6 MPa.
- Why: The tolerance ±0.2 MPa is missing.
- Fix: The pressure is 6 MPa ± 0.2 MPa.
```

## Input the parser understands

- `.docx`: `word/document.xml` only. Headers, footers, footnotes, and comments live in other parts and are not read.
- One top-level table whose header contains `source` and `target` is read as a CAT table. Rows are sent `--batch-rows` at a time (default 25).
- Any other `.docx` is read as paragraphs. Paragraphs are packed up to `--max-chars` (default 3500). A paragraph longer than that limit stays in one chunk.
- `.txt` and `.md`: a blank line starts a new paragraph. With no blank line, each non-empty line is a segment.

## Project layout

```text
translation_qa_runner.py    batch runner
scripts/set_api_key.ps1     prompt, validate, DPAPI-encrypt the key
scripts/bind_api_key.bat    Windows launcher for the PowerShell script
scripts/run_batch_qa.bat    Windows launcher for the Python runner
rules/*.example.md          style-guide examples
tests/test_docx_parser.py   parser and rules tests
```

## Tests

```bash
python3 -m unittest discover -s tests -v
python3 translation_qa_runner.py --self-test
```

`--self-test` checks that the rules directory loads and reports whether a key is configured. It does not call the API.

## License

MIT. See [LICENSE](LICENSE).
