"""What the page-break, picture and text-colour checks look for. audit.py counts what these find and
fix.py changes exactly the same elements, so the two always agree."""
import re

from docxlib import (NS, NUMERIC, q, text, style, is_section_heading, is_code, is_caption, is_table_caption, is_toc,
                     is_layout_table, has_drawing, caption_target, next_block, effective, is_on, in_text_box,
                     is_heading, is_list, run_size, M)

WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
LONG_CELL = 800  # characters: a row this long may need more than a page, so it must be free to break


def grid_columns(tbl):
    return len(tbl.findall('w:tblGrid/w:gridCol', NS)) or max(
        [len(tr.findall('w:tc', NS)) for tr in tbl.findall('w:tr', NS)] or [0])


def all_bold(el):
    """Every visible run is bold by its own formatting."""
    runs = [r for r in el.iter(q('r')) if ''.join(t.text or '' for t in r.findall('w:t', NS)).strip()]
    return bool(runs) and all(is_on(r.find('w:rPr/w:b', NS)) for r in runs)


def has_header(tbl):
    """The first row names the columns: no numbers in it, and it looks like a header (three or more
    columns, bold, filled, or the table style's first-row formatting is on)."""
    rows = tbl.findall('w:tr', NS)
    if len(rows) < 2 or is_layout_table(tbl):
        return False
    cells = rows[0].findall('w:tc', NS)
    filled = [c for c in cells if text(c)]
    if len(filled) < 2 or any(NUMERIC.fullmatch(text(c)) for c in filled):
        return False
    look = tbl.find('w:tblPr/w:tblLook', NS)
    first_row = look is not None and look.get(q('firstRow')) in ('1', 'true', 'on')
    shaded = any(s.get(q('fill'), 'auto').lower() not in ('auto', 'ffffff') for s in rows[0].iter(q('shd')))
    return grid_columns(tbl) >= 3 or first_row or shaded or all(all_bold(c) for c in filled)


def header_rows(tbl):
    """How many rows the header takes: more than one when a first-row cell is merged downwards."""
    rows = tbl.findall('w:tr', NS)
    n = 1
    while n < len(rows) and any(m.get(q('val')) in (None, 'continue') for m in rows[n].findall('w:tc/w:tcPr/w:vMerge', NS)):
        n += 1
    return n if n <= 3 and n < len(rows) else 1  # a label merged down the whole table is not a header


def marked_header(tr):
    return is_on(tr.find('w:trPr/w:tblHeader', NS))


def header_not_repeating(tbl):
    """The header row will not come back on the next page: not marked, or every row is marked (Word
    then repeats none of them)."""
    rows = tbl.findall('w:tr', NS)
    if len(rows) > 1 and all(marked_header(r) for r in rows):
        return True
    return has_header(tbl) and not marked_header(rows[0])


def splitting_rows(tbl):
    """Rows of wrapped text that Word may cut in half at a page end."""
    out = []
    for tr in tbl.findall('w:tr', NS):
        if is_on(tr.find('w:trPr/w:cantSplit', NS)) or tr.find('w:tc/w:tbl', NS) is not None:
            continue
        cells = tr.findall('w:tc', NS)
        longest = max([len(text(c)) for c in cells] or [0])
        wraps = longest > 40 or any(sum(1 for p in c.findall('w:p', NS) if text(p)) > 1 for c in cells)
        if wraps and longest <= LONG_CELL and not has_drawing(tr):
            out.append(tr)
    return out


def loose_headings(paras):
    """Headings that can end up alone at the bottom of a page."""
    return [p for p in paras if is_section_heading(p) and text(p) and not is_on(effective(p, 'keepNext'))]


def is_picture_paragraph(p):
    return p.tag == q('p') and has_drawing(p) and not text(p)


def split_captions(paras):
    """Paragraphs that must stay with the next one for a caption and its table or picture to share a
    page: the caption when it is above, the picture or the table's last row when it is below."""
    out = []
    for c in paras:
        if not is_caption(c) or is_toc(c):
            continue
        if is_table_caption(c):
            tbl, side = caption_target(c)
            if side == 'above':
                out.append(c)
            elif side == 'below':
                out.extend(p for p in tbl.findall('w:tr', NS)[-1].iter(q('p')))
            continue
        prv, nxt = next_block(c, False), next_block(c)
        if prv is not None and is_picture_paragraph(prv):
            out.append(prv)
        elif prv is not None and prv.tag == q('tbl') and is_layout_table(prv):
            out.extend(prv.findall('w:tr', NS)[-1].iter(q('p')))
        elif nxt is not None and (is_picture_paragraph(nxt) or (nxt.tag == q('tbl') and is_layout_table(nxt))):
            out.append(c)
    return [p for p in out if not in_text_box(p) and not is_on(effective(p, 'keepNext'))]


def no_widow_control(paras):
    """Body text allowed to leave a single line alone on a page (Google Docs exports switch it off)."""
    return [p for p in paras if text(p) and effective(p, 'widowControl') is not None
            and not is_on(effective(p, 'widowControl'))]


def wide_pictures(paras, widths, textw):
    """(extent, width available) for inline pictures wider than the text area of their section."""
    out = []
    for p in paras:
        room = widths.get(p, textw)
        for inline in p.iter('{%s}inline' % WP):
            ext = inline.find('{%s}extent' % WP)
            if ext is not None and not in_text_box(inline) and int(ext.get('cx', 0)) // 635 > room + 5:
                out.append((ext, room))
    return out


def clipped_pictures(paras):
    """Paragraphs whose exact line height is smaller than their inline picture: Word shows a sliver."""
    out = []
    for p in paras:
        heights = [int(e.get('cy', 0)) // 635 for i in p.iter('{%s}inline' % WP) if not in_text_box(i)
                   for e in i.findall('{%s}extent' % WP)]
        if heights and effective(p, 'spacing', 'lineRule') == 'exact' \
                and max(heights) > float(effective(p, 'spacing', 'line') or 0):
            out.append(p)
    return out


def picture_alignments(paras):
    """{alignment: picture paragraphs} for pictures standing on their own line."""
    out = {}
    for p in paras:
        if is_picture_paragraph(p) and p.find('.//{%s}inline' % WP) is not None:
            out.setdefault(effective(p, 'jc', 'val') or 'left', []).append(p)
    return out


def coloured_runs(paras):
    """(dark grey colours, other colours) set on runs of body text. Dark grey is what a chat window
    leaves behind when its text is pasted; a real colour may be meant."""
    grey, other = [], []
    for p in paras:
        if is_code(p) or is_section_heading(p) or (style(p) or '').startswith(('Title', 'Subtitle')):
            continue
        for c in p.iterfind('.//w:r/w:rPr/w:color', NS):
            val, run = c.get(q('val')) or '', c.getparent().getparent()
            if not re.fullmatch(r'[0-9A-Fa-f]{6}', val) or val == '000000' or not text(run) or in_text_box(run):
                continue
            rs = run.find('w:rPr/w:rStyle', NS)
            if any(a.tag == q('hyperlink') for a in run.iterancestors()) or (
                    rs is not None and 'yperlink' in (rs.get(q('val')) or '')):
                continue
            r, g, b = (int(val[i:i + 2], 16) for i in (0, 2, 4))
            dark = 0.299 * r + 0.587 * g + 0.114 * b < 110
            (grey if dark and max(r, g, b) - min(r, g, b) <= 40 else other).append(c)
    return grey, other


REFERENCES = re.compile(r'(?:[\d.]+\s*)?(?:references?|reference list|list of references|bibliography|works cited|参考文献|參考文獻|参考资料)\s*[:：]?', re.I)
# "Smith, J. (2024). …", "Tan, K. (2025, March 3). …", "Campus Press. (n.d.). …"; not "[1] …" or "1. …"
AUTHOR_DATE = re.compile(r'(?![\[(（【\d]).{2,400}?[(（](?:(?:19|20)\d\d[a-z]?(?:[,，]\s?[^()（）]*)?|n\.d\.(?:-[a-z])?|in press)[)）]\s?[.。]')
CITED = re.compile(r'\([^()]*(?:\b(?:19|20)\d\d[a-z]?\b|\bpp?\.\s*\d+)[^()]*\)\s*[.。]?\s*$')
SOURCE_LINE = re.compile(r'(?:Sources?|Notes?)\s*[:.]|(?:来源|來源|资料来源|注)\s*[:：]')


def hangs(p):
    """Its second and later lines are set in further than the first."""
    ind = p.find('w:pPr/w:ind', NS)
    if ind is not None and (ind.get(q('firstLine')) or '0') != '0':
        return False
    return any((effective(p, 'ind', a) or '0') not in ('0', '0.0') for a in ('hanging', 'hangingChars'))


def references(paras):
    """(entries that hang, entries that do not): author-date entries under a References heading."""
    hanging, flat, inside = [], [], False
    for p in paras:
        t = text(p)
        if REFERENCES.fullmatch(t):
            inside = not is_toc(p)
        elif is_heading(p) or is_section_heading(p) or (t and len(t) <= 100 and all_bold(p)):
            inside = False
        elif inside and AUTHOR_DATE.match(t) and not (SOURCE_LINE.match(t) or is_list(p) or is_caption(p) or is_code(p) or is_toc(p)):
            (hanging if hangs(p) else flat).append(p)
    return hanging, flat


def own_layout(paras):
    """Body paragraphs laid out differently on purpose, which one body format would ruin: reference
    entries with a hanging indent, block quotations, centred equations and source lines."""
    def num(p, attr):
        try:
            return float(effective(p, 'ind', attr) or 0)
        except ValueError:
            return 0
    out, flat = set(), set(references(paras)[1])
    for p in paras:
        t = text(p)
        if not t or p in flat or is_heading(p) or is_list(p) or is_caption(p) or is_code(p) or is_toc(p):
            continue
        quotation = num(p, 'left') > 0 and (num(p, 'right') > 0 or (num(p, 'left') >= 567 and CITED.search(t)))
        centred = effective(p, 'jc', 'val') == 'center' and (
            p.find('.//{%s}oMath' % M) is not None or (len(t) <= 80 and '=' in t) or SOURCE_LINE.match(t))
        if hangs(p) or quotation or centred:
            out.add(p)
    return out


def odd_sizes(paras):
    """(main size, [(run, its size)]) for body text and list items: runs in another size than most of
    the text. Bold lines standing alone (typed headings), sizes that come from a named style, raised
    text and special layouts are left out."""
    skip, counts, runs = own_layout(paras), {}, []
    for p in paras:
        t = text(p)
        if not t or p in skip or is_heading(p) or is_caption(p) or is_code(p) or is_toc(p) or (len(t) <= 100 and all_bold(p)):
            continue
        for r in p.iter(q('r')):
            raised = r.find('w:rPr/w:vertAlign', NS)
            if not text(r) or in_text_box(r) or (raised is not None and raised.get(q('val')) != 'baseline'):
                continue
            if style(p) not in (None, 'Normal') and r.find('w:rPr/w:sz', NS) is None:
                continue  # the size of a named style, such as a heading for the appendix, is meant
            size = run_size(r, p)
            counts[size] = counts.get(size, 0) + len(text(r))
            runs.append((r, size))
    main = max(counts, key=counts.get) if counts else None
    return main, [(r, size) for r, size in runs if size != main]
