# Checks

What each `audit.py` row means, how `fix.py` treats it, and its exceptions. ❌ = fixed automatically; ⚠️ = report to the user.

- **Cover vs body.** The body starts at the first numbered heading (`Heading 1`, `Heading2`, …). A `Title` or `Subtitle` paragraph stays on the cover. Without any numbered heading, the body starts at the first paragraph of 200+ characters. `audit.py` prints where it decided the body starts. Apart from highlights, the cover is left alone.
- **Code.** A paragraph whose visible text is mostly in a code font (Courier New, Consolas, Menlo, …) is R or console output. Its spaces line columns up and its shading marks the block, so every check and fix skips it. Blank lines inside a code block count as code: code font on the paragraph mark, or code on both sides. A body paragraph with one inline code run is still body text.
- **Text check.** `verify.py` compares every paragraph's text, including tracked deletions, field codes and equations, with whitespace collapsed and manual line breaks treated as paragraph breaks. Pictures, symbols and footnote marks count as a character, so a space lost beside one shows up.
- **Styles** are read by name from `styles.xml`, so Word in other languages (Chinese Word writes the id `1` for Heading 1 and `a5` for Caption) is read the same way.
- **Direct or styled.** `audit.py` calls a document styled when most body paragraphs carry a style other than Normal. List items (`ListParagraph`) and captions carry a style in direct documents too, so they do not count.
- **Equations** keep their own font (Cambria Math), and a space next to one is a real space.
- **Out of scope.** Tables in headers, footers and text boxes, fills inside text boxes, and paragraphs inside block content controls are left as written. Fonts inherited from `docDefaults` are not read, so a document whose body text names no font at all is not checked for odd fonts.

Origin: a 31-item list of format problems found while fixing a real group-assignment report (2026-12), merged with a common checklist for formatting left over from pasted text (white backgrounds in eye-care mode, stray spaces, manual line breaks), then hardened against 18 edge-case documents and 50 more written by two independent testers. The page-break, picture and "left for the user" checks (2026-12-23) come from graduate-school error checklists ([Houston](https://ssl.uh.edu/nsm/_docs/nsm/academics/common-formatting-mistakes-thesis-dissertation.pdf), [UT Tyler](https://www.uttyler.edu/academics/colleges-schools/graduate/thesis-dissertation/thesis-students/checklist-of-common-errors/), [UNLV](https://www.unlv.edu/sites/default/files/page_files/27/GradCollege-MostCommonFormattingIssues-2021.pdf), [Indiana](https://graduate.indianapolis.iu.edu/doc/theses-dissertations/common-formatting-errors.pdf), [UESTC](https://gr.uestc.edu.cn/attached/papers/101/202303/%E7%94%B5%E5%AD%90%E7%A7%91%E6%8A%80%E5%A4%A7%E5%AD%A6%E7%A0%94%E7%A9%B6%E7%94%9F%E5%AD%A6%E4%BD%8D%E8%AE%BA%E6%96%87%E6%92%B0%E5%86%99%E8%A7%84%E8%8C%83_20230301_011658541048.pdf)) and Word forum threads ([stranded header row](https://superuser.com/questions/721930/how-to-prevent-orphaned-table-headers-in-microsoft-word), [caption leaving its table](https://superuser.com/questions/1626357/how-do-i-keep-a-table-and-caption-together-on-the-same-page-in-word), [header not repeating](https://learn.microsoft.com/en-us/answers/questions/4856303/repeat-header-row-at-the-top-of-each-page-does-not)).

## Tables

| id | Checks | Fix |
|---|---|---|
| `table-overflow` | table width + left indent > the text width of the table's own section (page width − left − right margin), so a table on a landscape page gets the landscape width. The width is the widest of the grid, the table width (dxa, or pct of the text width) and any row's summed cell widths, since Word lays a table out from those even when the grid is stale. Tables inside a block content control count | shrink columns, each keeping room for its longest word (each CJK character counts on its own, since CJK text breaks anywhere) and for its widest picture. When even the longest words do not fit, cut only the widest columns, down to a common cap, so narrow columns of short words keep their width. Grid, cell and table widths are rewritten to agree. A picture still wider than its cell is scaled down, keeping its shape. Styled: fitted to the text width minus the table's indent |
| `table-shading` | coloured cell fills (white and `auto` are fine) | remove fills. White or near-white text that sat on a removed fill goes back to the default colour |
| `table-cell-align` | more than one explicit alignment in body cells. "Numbers centred, text left" counts as uniform (`mixed`) | per `--cell` (`left` = everything left, `mixed` = header and numbers centred, text left). Styled: alignment only |
| `table-borders` | more than one border colour (`auto` counts as black) | one thin black border set on the table, its own cell borders removed (styled: only when the colours are mixed) |
| `table-font-size` ⚠️ | more than one run size inside tables | direct: 10 pt in the body's main font, header row bold. Italics and the indents of list items in cells are kept. With `--cell keep`: header rows and the other rows each take their own most common size (10 pt when none leads); a header that is larger throughout stays larger, and the row stays ⚠️ |
| `layout-table-borders` | image-only layout tables (figures side by side) with visible borders, on the table or its cells | borders set to none |
| `table-header-repeat` | a header row that will not come back on the next page: not marked as one, or every row marked (Word then repeats none). A first row counts as a header when it holds no numbers and has three or more columns, bold, a fill or the style's first-row look; label/value tables do not | first row marked, plus the rows a header cell is merged down into (up to three). Known limit: a table with three or more columns, no numbers in its first row and no header at all is taken to have one, so its first row repeats when it crosses a page |
| `table-row-split` | rows of wrapped text that a page end may cut in half | kept whole. A row with a cell over 800 characters, a picture or a nested table stays free to break, since it may not fit on one page |
| `table-floating` ⚠️ | tables with text wrapped around them: Word does not repeat their header and the caption can drift | reported (Table Properties → Text wrapping → None) |

Direct mode also centres every top-level table and keeps tables of ≤ 10 rows on one page. A table nested in a cell gets the same treatment, sized to its cell (a pct cell width is read as a share of the text width). Merged cells (`gridSpan`, `gridBefore`) keep the summed width of the columns they span.

## Captions

| id | Checks | Fix |
|---|---|---|
| `caption-position` | table captions on both sides of their tables | move to `--caption`. A caption between two tables belongs below the first when the second has its own caption underneath, or when most other captions sit below their tables. If moving a caption would leave two tables touching, an empty paragraph goes between them (Word joins tables that touch). A caption with no table next to it stays where it is |
| `caption-format` | direct: more than one (alignment, size, bold, slanted) signature, where slanted means the whole caption is italic; styled: more than two caption styles (table + figure) | direct, mixed: the body's main font, 11 pt bold, centred, upright (one italic word stays italic), 12 pt gap on the table or picture side. Captions that already share one look keep it; only the gap is set. A figure caption is above its picture when the picture follows it and none comes before it |
| `caption-split` | a caption that can land on another page than its table or picture | whichever comes first is kept with the next: the caption when it is above, the picture or the table's last row when it is below |

Captions are found either by style (`Caption`, `TableCaption`, …) or by text:
- `Table 3.2:`, `Table 3.2.1:`, `Table 3:` and `Table D.1:` all match, as do `TABLE 3:`, `Tab. 3:` and `表 3：`.
- `Table 4.1. Title`, with a period followed by a space, matches.
- `Table 4.2 – Title`, with a dash, matches.
- `Table 4.2 Title`, with no separator, and a bare `Table 3` match only when they sit next to a table and do not end with a period.

Some lines that look like captions are not:
- `Table 2.1 lists…` in running text.
- List-of-tables entries (`TOC…` and `Tableof…` styles).
- Code lines.

## Pictures

Only pictures in line with the text; a floating picture is left as placed.

| id | Checks | Fix |
|---|---|---|
| `picture-overflow` | wider than the text area of their section | scaled down, keeping their shape |
| `picture-clipped` | a paragraph with an exact line height, its own or its style's, lower than its picture: Word shows a strip | that paragraph gets single line spacing |
| `picture-align` | more than one alignment among pictures on their own line | direct: centred, no indent; styled ⚠️: reported |

## Paragraphs

| id | Checks | Fix |
|---|---|---|
| `para-variants` | direct: more than one (alignment, left indent, first-line indent, after, line) signature; styled ⚠️: body paragraphs overriding their style | direct: justified, 1.5 lines, first line 1.27 cm + 6 pt after (`indent`) or no indent + 8 pt after (`block`). With `--para keep`, which is what `fix.py` picks when every paragraph is indented or none is: the odd ones take the format most paragraphs share (the default look when none leads). Some paragraphs look different on purpose and keep their layout: entries with a hanging indent (references), block quotations (indented on both sides, or 1 cm or more on the left and ending in a citation), centred equations and centred source lines. An indent counted in characters (Chinese text) stays counted in characters. A paragraph that keeps a manual break is left-aligned instead, since justify stretches the line before the break. Styled: only with `--clear-direct`. TOC entries keep their format |
| `reference-indent` | entries under a References heading (also Bibliography, Works Cited, 参考文献) written author-date, as in `Smith, J. (2024). …`, without a hanging indent. Numbered entries (`[1] …`), list items and notes between entries do not count | direct: 1.27 cm hanging (APA), spacing as the body text; when some entries hang already, the others copy them. Styled ⚠️: reported (select the entries → Paragraph → Special → Hanging) |
| `body-size` | body text and list items in more than one size. Superscripts, bold lines standing alone, special layouts and sizes that come from a named style do not count | direct: the size most of the text has; styled ⚠️: reported |
| `empty-paras` | paragraphs with nothing in them. A paragraph holding a bookmark (start or end), comment range, symbol, field, footnote or comment reference, tracked change, object, equation, page or section break, or a code blank line is not empty. Neither is the one paragraph Word needs between two tables (else they join into one) or after a table that ends the body | direct: removed (after soft breaks are split and captions moved); styled ⚠️: kept unless `--drop-empty`. A paragraph is added after a table that ends the body |
| `list-indent` | more than one left indent among list items of the same level | direct: 1.27 cm per level, hanging. Fixed with `--para keep` too (indent only) |
| `heading-overrides` | headings with their own spacing/alignment (styled ⚠️: may be deliberate, e.g. centred chapter titles) | direct: removed, headings follow their style |
| `heading-stranded` | numbered headings that may stand alone at the bottom of a page (neither they nor their style keep with the next paragraph) | kept with the next |
| `widow-lines` | widow control switched off (Google Docs exports do this), so one line can be left alone on a page | direct: switched on; styled ⚠️: reported |
| `para-after-table` ⚠️ | body text glued to the table above | direct: 12 pt before, with `--para keep` too |
| `fonts` | direct: more than one body font (headings, captions and code fonts excluded); styled ⚠️: runs naming their own font among text that follows its style | direct: odd fonts → the majority body font, headings keep theirs; styled: report (e.g. one pasted paragraph in a CJK font) |

## Pasted-content traces

| id | Checks | Fix |
|---|---|---|
| `soft-breaks` | manual line breaks (`^l`, the ↓ mark) in body paragraphs and table cells. Breaks inside a link, a field result, a list item or a heading are left alone and only reported (⚠️): splitting one would make two links, list items or headings. Lines inside a text box belong to the text box and are not counted | the rest are split into real paragraphs. A section break stays on the last piece, empty pieces are not created, and a space left at either side of a split is dropped |
| `paragraph-shading` | fills on body paragraphs, headings or runs (the white blocks that show in WPS/Word eye-care mode) | removed |
| `text-colour` | runs in a dark grey such as `374151`, which chat windows leave behind. Links, headings, captions and code keep their colour. A real colour may be meant, so it is only listed (⚠️) | dark grey back to automatic (black) |
| `highlight` | highlighted runs anywhere, cover included | removed |
| `double-spaces` | runs of spaces between words, also across runs. Deleted text, field codes, tabs, breaks, equations, pictures, symbols and footnote marks separate the spaces on either side | collapsed to one |
| `edge-spaces` ⚠️ | spaces at the start or end of a paragraph (a space before an equation or picture is not at the edge) | reported |
| `connectors` ⚠️ | template connectors (Furthermore, Moreover, In conclusion, …); fails above 5 | reported only: rewriting is the authors' job |

## Left for the user

All ⚠️: the cure changes the text or needs Word itself.

| id | Checks | What the user does |
|---|---|---|
| `fake-headings` | a short all-bold line in body style with ordinary text after it. The table of contents cannot find it | apply Heading 1/2/3 where it is a heading |
| `typed-lists` | two or more neighbouring paragraphs that start with a typed `•`, `-`, `1.` or `a)` | turn them into a Word list |
| `markdown-traces` | `**bold**`, `## heading`, `` `code` ``, `[text](link)`, `|table|` rows, `---`, and chatbot leftovers (`oaicite`, `citeturn0`, `utm_source=chatgpt`) | delete the marks and check the sentence |
| `broken-refs` | "Error! Reference source not found." and its Chinese form; cross-references whose bookmark is gone, which show that error at the next update | insert the cross-reference again (References → Cross-reference) |
| `toc-stale` | headings after the table of contents, down to its depth, that it does not list | right-click the table of contents → Update Field → Update entire table |
| `caption-numbers` | repeated, skipped or out-of-order numbers, per chapter; `Fig.` beside `Figure`. `Table 3-1` and `表3-1` are read as numbers with a chapter | renumber (Ctrl+A, F9 when the numbers are fields) |
| `caption-refs` | tables and figures the text never mentions; numbers the text mentions that no caption has. "Table 3" of another author's paper shows up here too | mention it in the text, or correct the number |
| `page-numbers` | no page number in any header or footer of a report over 5,000 characters | Insert → Page Number |
| `page-setup` | more than one paper size or margin set. A landscape page counts as the same paper | make the sections agree, unless the cover is meant to differ |
| `cjk-punctuation` | English `, ; : ! ? ( ) .` touching a Chinese character in a mostly Chinese paragraph | use the full-width marks |

## Safety

- `fix.py` refuses to write over its own input. It writes to a temporary file and renames it at the end, so a damaged source leaves no half-written output.
- A missing file, a file that is not a .docx, or a missing output folder gives a one-line `error:` message.
- Running `fix.py` again on its own output changes nothing.
- `verify.py` exits 1 when the text changed, the XML fails validation, the audit still has a failing check, or rendering fails. It prints the validator's actual error lines. Each render uses its own LibreOffice profile, so several runs at once do not collide, and a PDF left from an earlier run is never taken for the new one. On a Mac, LibreOffice is pointed at the system fonts (unless `FONTCONFIG_FILE` is set), so Chinese shows and Arial is the real one.
- Run properties are written in schema order, with tracked formatting changes (`rPrChange`) kept last.
- Missing page size or margins fall back to A4 with 2.54 cm margins.
