# Checks

What each `audit.py` row means, how `fix.py` treats it, and its exceptions. ❌ = fixed automatically; ⚠️ = report to the user.

- **Cover vs body.** The body starts at the first numbered heading (`Heading 1`, `Heading2`, …). A `Title` or `Subtitle` paragraph stays on the cover. Without any numbered heading, the body starts at the first paragraph of 200+ characters. `audit.py` prints where it decided the body starts. Apart from highlights, the cover is left alone.
- **Code.** A paragraph whose visible text is mostly in a code font (Courier New, Consolas, Menlo, …) is R or console output. Its spaces line columns up and its shading marks the block, so every check and fix skips it. Blank lines inside a code block count as code: code font on the paragraph mark, or code on both sides. A body paragraph with one inline code run is still body text.
- **Text check.** `verify.py` compares every paragraph's text, including tracked deletions and field codes, with whitespace collapsed and manual line breaks treated as paragraph breaks.

Origin: a 31-item list of format problems found while fixing a real group-assignment report (2026-12), merged with a common checklist for traces of pasted AI text (white backgrounds in eye-care mode, stray spaces, manual line breaks), then hardened against 18 edge-case documents.

## Tables

| id | Checks | Fix |
|---|---|---|
| `table-overflow` | grid width > the text width of the table's own section (page width − left − right margin), so a table on a landscape page gets the landscape width | shrink columns, each keeping room for its longest word. When even the longest words do not fit, cut only the widest columns, down to a common cap, so narrow columns of short words keep their width |
| `table-shading` | coloured cell fills (white and `auto` are fine) | remove fills |
| `table-cell-align` | more than one explicit alignment in body cells. "Numbers centred, text left" counts as uniform (`mixed`) | direct: per `--cell` (`left` = everything left, `mixed` = header and numbers centred, text left); styled: untouched |
| `table-borders` | more than one border colour (`auto` counts as black) | direct: one thin black border set on the table, its own cell borders removed |
| `table-font-size` ⚠️ | more than one run size inside tables | direct: 10 pt, header row bold |
| `layout-table-borders` | image-only layout tables (figures side by side) with visible borders | direct: borders set to none |

Direct mode also centres every top-level table and keeps tables of ≤ 10 rows on one page. A table nested in a cell gets the same treatment, sized to its cell. Merged cells (`gridSpan`, `gridBefore`) keep the summed width of the columns they span.

## Captions

| id | Checks | Fix |
|---|---|---|
| `caption-position` | table captions on both sides of their tables | move to `--caption`. A caption between two tables belongs below the first when the second has its own caption underneath. A caption with no table next to it stays where it is |
| `caption-format` | direct: more than one (alignment, size, bold) signature; styled: more than two caption styles (table + figure) | direct: Arial 11 pt bold, centred, 12 pt gap on the table side |

Captions are found either by style (`Caption`, `TableCaption`, …) or by text:
- `Table 3.2:`, `Table 3.2.1:`, `Table 3:` and `Table D.1:` all match.
- `Table 4.1. Title`, with a period followed by a space, matches.
- `Table 4.2 – Title`, with a dash, matches.
- `Table 4.2 Title`, with no separator, matches only when it sits next to a table and does not end with a period.

Some lines that look like captions are not:
- `Table 2.1 lists…` in running text.
- List-of-tables entries (`TOC…` and `Tableof…` styles).
- Code lines.

## Paragraphs

| id | Checks | Fix |
|---|---|---|
| `para-variants` | direct: more than one (alignment, left indent, first-line indent, after, line) signature; styled ⚠️: body paragraphs overriding their style | direct: justified, 1.5 lines, first line 1.27 cm + 6 pt after (`indent`) or no indent + 8 pt after (`block`); styled: only with `--clear-direct`. TOC entries keep their format |
| `empty-paras` | paragraphs with nothing in them. A paragraph holding a bookmark, symbol, field, footnote or comment reference, tracked change, object, equation, page or section break, or a code blank line is not empty | direct: removed (after soft breaks are split); styled ⚠️: kept unless `--drop-empty` |
| `list-indent` | more than one left indent across list items | direct: 1.27 cm hanging |
| `heading-overrides` | headings with their own spacing/alignment (styled ⚠️: may be deliberate, e.g. centred chapter titles) | direct: removed, headings follow their style |
| `para-after-table` ⚠️ | body text glued to the table above | direct: 12 pt before |
| `fonts` | more than one body font (code fonts excluded) | direct: odd fonts → the majority body font; styled: report (e.g. one pasted paragraph in a CJK font) |

## Pasted-content traces

| id | Checks | Fix |
|---|---|---|
| `soft-breaks` | manual line breaks (`^l`, the ↓ mark) in body paragraphs and table cells. Breaks inside a link, a field result or a list item are left alone and only reported (⚠️) | the rest are split into real paragraphs. A section break stays on the last piece, and empty pieces are not created |
| `paragraph-shading` | fills on body paragraphs or runs (the white blocks that show in WPS/Word eye-care mode) | removed |
| `highlight` | highlighted runs anywhere, cover included | removed |
| `double-spaces` | runs of spaces between words, also across runs. Deleted text, field codes, tabs and breaks separate the spaces on either side | collapsed to one |
| `edge-spaces` ⚠️ | spaces at the start or end of a paragraph | reported |
| `connectors` ⚠️ | template connectors (Furthermore, Moreover, In conclusion, …); fails above 5 | reported only: rewriting is the authors' job |

## Safety

- `fix.py` refuses to write over its own input.
- `verify.py` exits 1 when the text changed, the XML fails validation, or rendering fails. It prints the validator's actual error lines.
- Run properties are written in schema order, with tracked formatting changes (`rPrChange`) kept last.
- Missing page size or margins fall back to A4 with 2.54 cm margins.
