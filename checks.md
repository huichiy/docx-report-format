# Checks

What each `audit.py` row means, how `fix.py` treats it, and its exceptions. ❌ = fixed automatically; ⚠️ = report to the user.

- **Cover vs body.** The body starts at the first numbered heading (`Heading 1`, `Heading2`, …). A `Title` or `Subtitle` paragraph stays on the cover. Without any numbered heading, the body starts at the first paragraph of 200+ characters. `audit.py` prints where it decided the body starts. Apart from highlights, the cover is left alone.
- **Code.** A paragraph whose visible text is mostly in a code font (Courier New, Consolas, Menlo, …) is R or console output. Its spaces line columns up and its shading marks the block, so every check and fix skips it. Blank lines inside a code block count as code: code font on the paragraph mark, or code on both sides. A body paragraph with one inline code run is still body text.
- **Text check.** `verify.py` compares every paragraph's text, including tracked deletions, field codes and equations, with whitespace collapsed and manual line breaks treated as paragraph breaks. Pictures, symbols and footnote marks count as a character, so a space lost beside one shows up.
- **Styles** are read by name from `styles.xml`, so Word in other languages (Chinese Word writes the id `1` for Heading 1 and `a5` for Caption) is read the same way.
- **Direct or styled.** `audit.py` calls a document styled when most body paragraphs carry a style other than Normal. List items (`ListParagraph`) and captions carry a style in direct documents too, so they do not count.
- **Equations** keep their own font (Cambria Math), and a space next to one is a real space.
- **Out of scope.** Tables in headers, footers and text boxes, fills inside text boxes, and paragraphs inside block content controls are left as written. Fonts inherited from `docDefaults` are not read, so a document whose body text names no font at all is not checked for odd fonts.

Origin: a 31-item list of format problems found while fixing a real group-assignment report (2026-12), merged with a common checklist for traces of pasted AI text (white backgrounds in eye-care mode, stray spaces, manual line breaks), then hardened against 18 edge-case documents and 50 more written by two independent testers.

## Tables

| id | Checks | Fix |
|---|---|---|
| `table-overflow` | table width + left indent > the text width of the table's own section (page width − left − right margin), so a table on a landscape page gets the landscape width. The width is the widest of the grid, the table width (dxa, or pct of the text width) and any row's summed cell widths, since Word lays a table out from those even when the grid is stale. Tables inside a block content control count | shrink columns, each keeping room for its longest word (each CJK character counts on its own, since CJK text breaks anywhere) and for its widest picture. When even the longest words do not fit, cut only the widest columns, down to a common cap, so narrow columns of short words keep their width. Grid, cell and table widths are rewritten to agree. A picture still wider than its cell is scaled down, keeping its shape. Styled: fitted to the text width minus the table's indent |
| `table-shading` | coloured cell fills (white and `auto` are fine) | remove fills. White or near-white text that sat on a removed fill goes back to the default colour |
| `table-cell-align` | more than one explicit alignment in body cells. "Numbers centred, text left" counts as uniform (`mixed`) | per `--cell` (`left` = everything left, `mixed` = header and numbers centred, text left). Styled: alignment only |
| `table-borders` | more than one border colour (`auto` counts as black) | one thin black border set on the table, its own cell borders removed (styled: only when the colours are mixed) |
| `table-font-size` ⚠️ | more than one run size inside tables | direct: 10 pt in the body's main font, header row bold. Italics and the indents of list items in cells are kept |
| `layout-table-borders` | image-only layout tables (figures side by side) with visible borders, on the table or its cells | borders set to none |

Direct mode also centres every top-level table and keeps tables of ≤ 10 rows on one page. A table nested in a cell gets the same treatment, sized to its cell (a pct cell width is read as a share of the text width). Merged cells (`gridSpan`, `gridBefore`) keep the summed width of the columns they span.

## Captions

| id | Checks | Fix |
|---|---|---|
| `caption-position` | table captions on both sides of their tables | move to `--caption`. A caption between two tables belongs below the first when the second has its own caption underneath. A caption with no table next to it stays where it is |
| `caption-format` | direct: more than one (alignment, size, bold) signature; styled: more than two caption styles (table + figure) | direct, mixed: the body's main font, 11 pt bold, centred, 12 pt gap on the table or picture side. Captions that already share one look keep it; only the gap is set. A figure caption is above its picture when the picture follows it and none comes before it |

Captions are found either by style (`Caption`, `TableCaption`, …) or by text:
- `Table 3.2:`, `Table 3.2.1:`, `Table 3:` and `Table D.1:` all match, as do `TABLE 3:`, `Tab. 3:` and `表 3：`.
- `Table 4.1. Title`, with a period followed by a space, matches.
- `Table 4.2 – Title`, with a dash, matches.
- `Table 4.2 Title`, with no separator, and a bare `Table 3` match only when they sit next to a table and do not end with a period.

Some lines that look like captions are not:
- `Table 2.1 lists…` in running text.
- List-of-tables entries (`TOC…` and `Tableof…` styles).
- Code lines.

## Paragraphs

| id | Checks | Fix |
|---|---|---|
| `para-variants` | direct: more than one (alignment, left indent, first-line indent, after, line) signature; styled ⚠️: body paragraphs overriding their style | direct: justified, 1.5 lines, first line 1.27 cm + 6 pt after (`indent`) or no indent + 8 pt after (`block`). A paragraph that keeps a manual break is left-aligned instead, since justify stretches the line before the break. Styled: only with `--clear-direct`. TOC entries keep their format |
| `empty-paras` | paragraphs with nothing in them. A paragraph holding a bookmark (start or end), comment range, symbol, field, footnote or comment reference, tracked change, object, equation, page or section break, or a code blank line is not empty. Neither is the one paragraph Word needs between two tables (else they join into one) or after a table that ends the body | direct: removed (after soft breaks are split and captions moved); styled ⚠️: kept unless `--drop-empty`. A paragraph is added after a table that ends the body |
| `list-indent` | more than one left indent among list items of the same level | direct: 1.27 cm per level, hanging. Fixed with `--para keep` too (indent only) |
| `heading-overrides` | headings with their own spacing/alignment (styled ⚠️: may be deliberate, e.g. centred chapter titles) | direct: removed, headings follow their style |
| `para-after-table` ⚠️ | body text glued to the table above | direct: 12 pt before |
| `fonts` | direct: more than one body font (headings, captions and code fonts excluded); styled ⚠️: runs naming their own font among text that follows its style | direct: odd fonts → the majority body font, headings keep theirs; styled: report (e.g. one pasted paragraph in a CJK font) |

## Pasted-content traces

| id | Checks | Fix |
|---|---|---|
| `soft-breaks` | manual line breaks (`^l`, the ↓ mark) in body paragraphs and table cells. Breaks inside a link, a field result, a list item or a heading are left alone and only reported (⚠️): splitting one would make two links, list items or headings. Lines inside a text box belong to the text box and are not counted | the rest are split into real paragraphs. A section break stays on the last piece, empty pieces are not created, and a space left at either side of a split is dropped |
| `paragraph-shading` | fills on body paragraphs, headings or runs (the white blocks that show in WPS/Word eye-care mode) | removed |
| `highlight` | highlighted runs anywhere, cover included | removed |
| `double-spaces` | runs of spaces between words, also across runs. Deleted text, field codes, tabs, breaks, equations, pictures, symbols and footnote marks separate the spaces on either side | collapsed to one |
| `edge-spaces` ⚠️ | spaces at the start or end of a paragraph (a space before an equation or picture is not at the edge) | reported |
| `connectors` ⚠️ | template connectors (Furthermore, Moreover, In conclusion, …); fails above 5 | reported only: rewriting is the authors' job |

## Safety

- `fix.py` refuses to write over its own input. It writes to a temporary file and renames it at the end, so a damaged source leaves no half-written output.
- A missing file, a file that is not a .docx, or a missing output folder gives a one-line `error:` message.
- Running `fix.py` again on its own output changes nothing.
- `verify.py` exits 1 when the text changed, the XML fails validation, the audit still has a failing check, or rendering fails. It prints the validator's actual error lines. Each render uses its own LibreOffice profile, so several runs at once do not collide.
- Run properties are written in schema order, with tracked formatting changes (`rPrChange`) kept last.
- Missing page size or margins fall back to A4 with 2.54 cm margins.
