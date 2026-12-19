# Checks

What each `audit.py` row means, how `fix.py` treats it, and its exceptions. ❌ = fixed automatically; ⚠️ = report to the user. The "body" starts at the first heading: the cover above it is left alone (except highlights). Paragraphs in a code font (Courier New, Consolas, Menlo, …) are R/console output: their spaces line columns up, so space and font checks skip them.

Origin: a 31-item list of format problems found while fixing a real group-assignment report (2026-12), merged with a common checklist for traces of pasted AI text (white backgrounds in eye-care mode, stray spaces, manual line breaks).

## Tables

| id | Checks | Fix |
|---|---|---|
| `table-overflow` | grid width > page text width (page width − left − right margin) | shrink columns; each keeps room for its longest word so headers do not break mid-word |
| `table-shading` | coloured cell fills (white and `auto` are fine) | remove fills |
| `table-cell-align` | more than one explicit alignment in body cells | direct: per `--cell` (`left` = everything left, `mixed` = header/numbers centred, text left); styled: untouched |
| `table-borders` | more than one border colour | direct: one thin black border set on the table, cell borders removed |
| `table-font-size` ⚠️ | more than one run size inside tables | direct: 10 pt, header row bold |
| `layout-table-borders` | image-only layout tables (figures side by side) with visible borders | direct: borders set to none |

Direct mode also centres every table on the page and keeps tables of ≤ 10 rows on one page.

## Captions

| id | Checks | Fix |
|---|---|---|
| `caption-position` | table captions on both sides of their tables | move to `--caption`. A caption between two tables belongs below the first when the second has its own caption underneath |
| `caption-format` | direct: more than one (alignment, size, bold) signature; styled: more than two caption styles (table + figure) | direct: Arial 11 pt bold, centred, 12 pt gap on the table side |

Captions are found by style (`Caption`, `TableCaption`, …) or text `Table 3.2:` / `Figure 4.1:` / `Table D.1:`. List-of-tables entries (`TOC…`, `Tableof…` styles) are not captions.

## Paragraphs

| id | Checks | Fix |
|---|---|---|
| `para-variants` | direct: more than one (alignment, left indent, first-line indent, after, line) signature; styled ⚠️: body paragraphs overriding their style | direct: justified, 1.5 lines, first line 1.27 cm + 6 pt after (`indent`) or no indent + 8 pt after (`block`); styled: only with `--clear-direct` |
| `empty-paras` | empty paragraphs (page breaks, section breaks, fields and images do not count) | direct: removed; styled ⚠️: kept unless `--drop-empty` |
| `list-indent` | more than one left indent across list items | direct: 1.27 cm hanging |
| `heading-overrides` | headings with their own spacing/alignment (styled ⚠️: may be deliberate, e.g. centred chapter titles) | direct: removed, headings follow their style |
| `para-after-table` ⚠️ | body text glued to the table above | direct: 12 pt before |
| `fonts` | more than one body font | direct: odd fonts → the majority body font; styled: report (e.g. one pasted paragraph in a CJK font) |

## Pasted-content traces

| id | Checks | Fix |
|---|---|---|
| `soft-breaks` | manual line breaks (`^l`, the ↓ mark) | split into real paragraphs; breaks inside links or fields stay |
| `paragraph-shading` | fills on body paragraphs or runs (the white blocks that show in WPS/Word eye-care mode) | removed |
| `highlight` | highlighted runs anywhere, cover included | removed |
| `double-spaces` | runs of spaces between words in body text | collapsed to one |
| `edge-spaces` ⚠️ | spaces at the start or end of a paragraph | reported |
| `connectors` ⚠️ | template connectors (Furthermore, Moreover, In conclusion, …); fails above 5 | reported only: rewriting is the authors' job |
