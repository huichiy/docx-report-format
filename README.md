# docx-report-format

A [Claude Code](https://claude.com/claude-code) skill that audits and fixes the **formatting** of a report `.docx` — and proves it left the **text** alone.

It was built while fixing a university group report exported from Google Docs: tables ran past the margin, header rows were shaded blue, captions sat above some tables and below others, and nine different paragraph formats were mixed together. The same scripts also catch the usual traces of pasted AI text: white backgrounds that show up in eye-care mode, manual line breaks, stray spaces and highlights.

## What it does

1. **Audit** (read-only): 20 checks across tables, captions, paragraphs and pasted-content traces. See [`checks.md`](checks.md).
2. **Decide**: when the document already does something one way throughout, it keeps that. Where the document is mixed, it falls back to the defaults (caption below the table, 1.27 cm first-line indent, left-aligned cells).
3. **Fix**: writes a **new** file and leaves the original untouched.
4. **Verify**: checks that every paragraph's text is unchanged, validates the XML, re-audits the result, renders it to PDF and makes a contact sheet of every page.

It tells two kinds of document apart:

- **direct**: every paragraph carries its own formatting, typical of Google Docs exports. The skill rewrites the formatting of each paragraph.
- **styled**: the document uses Word styles (`BodyText`, `Caption`, SEQ fields, a TOC). The skill fixes only the tables and leaves paragraph formatting to the styles.

## Install

```bash
git clone https://github.com/huichiy/docx-report-format ~/.claude/skills/docx-report-format
```

Requirements:

- Python 3 with `lxml`
- LibreOffice (`soffice`)
- Poppler (`pdfinfo`, `pdftotext`, `pdftoppm`)
- ImageMagick 7 (`magick`)

If Anthropic's `docx` skill is installed, `verify.py` also runs its `validate.py`; without it, that step is skipped.

## Use

Claude Code picks the skill up on its own after it creates or edits a `.docx`, or when you complain about the formatting. You can also run the scripts directly:

```bash
cd ~/.claude/skills/docx-report-format/scripts
python3 audit.py report.docx                       # add --json for machine output
python3 fix.py report.docx "report formatted.docx"   # decides mode and choices from the audit
python3 fix.py report.docx "report formatted.docx" --caption above   # override one choice
python3 verify.py report.docx "report formatted.docx" --out-dir /tmp/verify
python3 preview.py report.docx --find "Table 3.2:" --out compare.png \
        --variant "A=--mode direct --caption above" --variant "B=--mode direct --caption below"
```

## Tested on

The scripts have been run against these documents:

- a Google Docs report exported to Word, plus the same report with merged cells and with pasted-text traces added
- a Word-styled thesis chapter
- 18 edge-case documents:
  - landscape sections
  - nested tables
  - breaks inside links and fields
  - documents with no headings
  - empty and single-column tables
  - caption variants
  - tracked changes
  - TOC and SEQ fields
  - code blocks
  - over-long words in narrow columns
  - missing page setup
  - a Title-styled cover
- 50 documents written by two independent testers (Claude Sonnet and Gemini):
  - vertically merged cells, pct and stale table widths, tables in content controls
  - multi-level lists, equations, footnotes, comments, pictures in cells
  - Chinese Word styles and `表` captions, right-to-left text
  - files saved by LibreOffice, a 204-page document
  - white header text on a coloured fill, adjacent tables
  - wide pictures in shrinking columns, equations next to line breaks
  - a document whose captions already share one look
  - damaged, truncated and non-.docx files

## Tests

```bash
python3 tests/run.py                       # every case; about a minute, 4 at a time
python3 tests/run.py -k c25                # one case
git config core.hooksPath .githooks        # once per clone: a push runs the tests first
```

Each document in `tests/cases/` must fix and verify cleanly, keep the original's bytes, and come out the same when fixed twice. `tests/expect.py` adds the checks `verify.py` cannot see, one per bug the test rounds found. Real reports used as tests go in `tests/private/<group>/` with their own `expect.py`; that folder stays out of git.

## Boundaries

- Only formatting changes. The text stays the same: `verify.py` fails if any paragraph's text, tracked deletions or field codes differ, and `fix.py` never writes over its input.
- Writing signals, such as template connectors ("Furthermore", "In conclusion"), are reported but never rewritten.
- Document properties (author, edit time, version history) are not touched.

## License

MIT
