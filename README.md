# docx-report-format

A [Claude Code](https://claude.com/claude-code) skill that audits and fixes the **formatting** of a report `.docx` — and proves it left the **text** alone.

It was built while fixing a university group report exported from Google Docs: tables ran past the margin, header rows were shaded blue, captions sat above some tables and below others, and nine different paragraph formats were mixed together. The same scripts also clear formatting left over from pasted text: white backgrounds that show up in eye-care mode, manual line breaks, stray spaces and highlights.

## What it does

1. **Audit** (read-only): 42 checks across tables, captions, pictures, page breaks, paragraphs and pasted-content traces, including what only you can fix in Word (a stale table of contents, broken cross-references, typed headings). See [`checks.md`](checks.md).
2. **Decide**: when the document already does something one way throughout, it keeps that, and the odd paragraph or cell size follows the rest. Where the document is mixed, it falls back to the defaults (caption below the table, 1.27 cm first-line indent, left-aligned cells).
3. **Fix**: writes a **new** file and leaves the original untouched.
4. **Verify**: checks that every paragraph's text is unchanged, validates the XML, re-audits the result, renders it to PDF and makes a contact sheet of every page.

It tells two kinds of document apart:

- **direct**: every paragraph carries its own formatting, typical of Google Docs exports. The skill rewrites the formatting of each paragraph.
- **styled**: the document uses Word styles (`BodyText`, `Caption`, SEQ fields, a TOC). The skill fixes the tables, page breaks, pictures and pasted-content traces, and leaves paragraph formatting to the styles.

## Before and after

One page with the usual problems, and the same page after one run:

![Before: grey and highlighted text, a shaded table, an oversized picture. After: the same text in one format](docs/images/overall.png)

All 42 checks, one sample page each. The "before" pages are made-up samples of common problems, not a real report. "Fixed by the skill" is what `fix.py` wrote; "fixed by hand" shows the page after you follow the advice.

<details>
<summary><b>Tables</b> (8): <code>fix.py</code> repairs these</summary>

**`table-overflow`** Table wider than the page → scaled to the text width

![Table wider than the page, before and after](docs/images/table-overflow.png)

**`table-shading`** Coloured header and stripes → fills removed, thin black borders

![Coloured header and stripes, before and after](docs/images/table-shading.png)

**`table-cell-align`** Cells aligned at random → one alignment

![Cells aligned at random, before and after](docs/images/table-cell-align.png)

**`table-borders`** Borders in several colours → one thin black border

![Borders in several colours, before and after](docs/images/table-borders.png)

**`table-font-size`** Several text sizes in one table → one size

![Several text sizes in one table, before and after](docs/images/table-font-size.png)

**`layout-table-borders`** Frame around side-by-side pictures → frame removed

![Frame around side-by-side pictures, before and after](docs/images/layout-table-borders.png)

**`table-header-repeat`** Header missing on the next page → header row repeats

![Header missing on the next page, before and after](docs/images/table-header-repeat.png)

**`table-row-split`** Row cut in half by the page end → the row moves as a whole

![Row cut in half by the page end, before and after](docs/images/table-row-split.png)

</details>

<details>
<summary><b>Pictures</b> (3): <code>fix.py</code> repairs these</summary>

**`picture-overflow`** Picture past the margin → scaled down in proportion

![Picture past the margin, before and after](docs/images/picture-overflow.png)

**`picture-clipped`** Picture cut to a strip by an exact line height → shown whole

![Picture cut to a strip by an exact line height, before and after](docs/images/picture-clipped.png)

**`picture-align`** Pictures aligned differently → all centred

![Pictures aligned differently, before and after](docs/images/picture-align.png)

</details>

<details>
<summary><b>Captions</b> (3): <code>fix.py</code> repairs these</summary>

**`caption-position`** Captions above some tables, below others → all on one side

![Captions above some tables, below others, before and after](docs/images/caption-position.png)

**`caption-format`** Captions in different sizes, slants and positions → one look

![Captions in different sizes, slants and positions, before and after](docs/images/caption-format.png)

**`caption-split`** Caption on another page than its figure → kept together

![Caption on another page than its figure, before and after](docs/images/caption-split.png)

</details>

<details>
<summary><b>Paragraphs and lists</b> (8): <code>fix.py</code> repairs these</summary>

**`para-variants`** Mixed indents, spacing and alignment → one format

![Mixed indents, spacing and alignment, before and after](docs/images/para-variants.png)

**`reference-indent`** APA references without a hanging indent → 1.27 cm hanging

![APA references without a hanging indent, before and after](docs/images/reference-indent.png)

**`empty-paras`** Empty lines used as spacing → removed

![Empty lines used as spacing, before and after](docs/images/empty-paras.png)

**`para-after-table`** Text glued to the table above → space added

![Text glued to the table above, before and after](docs/images/para-after-table.png)

**`list-indent`** Uneven list indents → aligned per level

![Uneven list indents, before and after](docs/images/list-indent.png)

**`soft-breaks`** Manual line breaks that stretch the words → real paragraphs

![Manual line breaks that stretch the words, before and after](docs/images/soft-breaks.png)

**`double-spaces`** Runs of spaces → one space

![Runs of spaces, before and after](docs/images/double-spaces.png)

**`widow-lines`** One line left alone on a page → at least two lines move together

![One line left alone on a page, before and after](docs/images/widow-lines.png)

</details>

<details>
<summary><b>Headings</b> (2): <code>fix.py</code> repairs these</summary>

**`heading-overrides`** A heading formatted unlike its peers → follows its style

![A heading formatted unlike its peers, before and after](docs/images/heading-overrides.png)

**`heading-stranded`** Heading alone at the bottom of a page → moves with its text

![Heading alone at the bottom of a page, before and after](docs/images/heading-stranded.png)

</details>

<details>
<summary><b>Fonts and colour</b> (5): <code>fix.py</code> repairs these</summary>

**`fonts`** Several body fonts → the main font

![Several body fonts, before and after](docs/images/fonts.png)

**`body-size`** Body text in several sizes → the main size

![Body text in several sizes, before and after](docs/images/body-size.png)

**`text-colour`** Dark grey text pasted from a chat window → black; a real colour stays

![Dark grey text pasted from a chat window, before and after](docs/images/text-colour.png)

**`paragraph-shading`** Grey background from a web page → removed

![Grey background from a web page, before and after](docs/images/paragraph-shading.png)

**`highlight`** Highlighter left in → removed

![Highlighter left in, before and after](docs/images/highlight.png)

</details>

<details>
<summary><b>Reported only</b> (13): the cure changes the text or needs Word, so the skill tells you where and how</summary>

**`toc-stale`** Table of contents misses headings → update the entire table

![Table of contents misses headings, before and after](docs/images/toc-stale.png)

**`broken-refs`** Broken cross-reference → insert it again

![Broken cross-reference, before and after](docs/images/broken-refs.png)

**`caption-numbers`** Skipped caption number → renumber

![Skipped caption number, before and after](docs/images/caption-numbers.png)

**`caption-refs`** Figure never mentioned in the text → mention it

![Figure never mentioned in the text, before and after](docs/images/caption-refs.png)

**`fake-headings`** Bold line posing as a heading → apply a heading style

![Bold line posing as a heading, before and after](docs/images/fake-headings.png)

**`typed-lists`** List numbers typed by hand → use a Word list

![List numbers typed by hand, before and after](docs/images/typed-lists.png)

**`markdown-traces`** Markdown marks left in → remove them

![Markdown marks left in, before and after](docs/images/markdown-traces.png)

**`table-floating`** Text wrapped around a table → set Text wrapping to None

![Text wrapped around a table, before and after](docs/images/table-floating.png)

**`page-setup`** Pages of different sizes and margins → make the sections agree

![Pages of different sizes and margins, before and after](docs/images/page-setup.png)

**`page-numbers`** No page numbers → insert them

![No page numbers, before and after](docs/images/page-numbers.png)

**`cjk-punctuation`** English punctuation in Chinese text → use full-width marks

![English punctuation in Chinese text, before and after](docs/images/cjk-punctuation.png)

**`edge-spaces`** Spaces typed as an indent → delete them

![Spaces typed as an indent, before and after](docs/images/edge-spaces.png)

**`connectors`** Too many template connectors → rewrite the sentences

![Too many template connectors, before and after](docs/images/connectors.png)

</details>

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

Claude Code picks the skill up on its own after it creates or edits a `.docx`, or when you complain about the formatting. You can also start it yourself with `/docx-report-format path/to/report.docx`.

To run it **only** when you type that command, add this to `~/.claude/settings.json` (or open `/skills`, highlight the skill and press `Space` until it says `user-only`, then `Esc`):

```json
{
  "skillOverrides": {
    "docx-report-format": "user-invocable-only"
  }
}
```

If the file already has settings, add only the `skillOverrides` part to them.

You can also run the scripts directly:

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
- 14 documents for the majority rule, APA references, captions between tables, layouts to leave alone (references, quotations, equations), text sizes, Chinese numbering, and the page-break, picture and report-only checks, one of them correct throughout to catch false alarms

## Tests

```bash
python3 tests/run.py                       # every case; one to two minutes, 4 at a time
for i in 1 2 3; do python3 tests/run.py -j 2 --shard $i/3 & done; wait   # the same cases in three parallel parts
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
