"""Normalize table, caption and paragraph formatting in a report .docx; the text is untouched.

usage: python3 fix.py in.docx out.docx [--mode direct|styled]
           [--caption above|below|keep] [--para indent|block|keep] [--cell mixed|center|left|keep]
           [--drop-empty | --keep-empty] [--clear-direct]

Left out, --mode is the audit's kind, and each of --caption, --para and --cell follows the file
when it is already uniform, else takes the default (below, indent, left). Pass one only for a
value the user named. The chosen values and their sources are printed.

direct: every paragraph carries its own formatting (Google Docs export); rewrite it.
styled: paragraphs use Word styles; fix tables only, and with --clear-direct strip the
        direct overrides on body paragraphs so they fall back to their style.
out.docx must be a different file from in.docx.
"""
import argparse, collections, copy, os, re, zipfile

from lxml import etree

from docxlib import (NS, M, CODE_FONTS, NUMERIC, BOUNDARIES, q, text, style, is_heading, is_code, is_list,
                     is_caption, is_toc, is_table_caption, is_layout_table, is_empty, section_widths, text_width,
                     body_start, soft_breaks, caption_target, has_drawing, twips, grid_width, table_width,
                     table_indent, block_tables, open_docx, read_styles, fail, is_separator, in_math,
                     min_word_width, visible_borders, next_block)
from audit import audit, ppr_sig, run_sig
import layout

WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline',
             'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText',
             'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange']
TBLPR_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
               'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar',
               'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange']
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def get_or_make(parent, tag, order):
    """Return parent's child <w:tag>, creating it in schema order if missing."""
    el = parent.find('w:' + tag, NS)
    if el is not None:
        return el
    el = etree.Element(q(tag))
    idx = order.index(tag)
    for child in parent:
        name = etree.QName(child).localname
        if name in order and order.index(name) > idx:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


def set_attrs(el, **attrs):
    for k in list(el.attrib):
        del el.attrib[k]
    for k, v in attrs.items():
        el.set(q(k), str(v))


def ppr(p):
    pp = p.find('w:pPr', NS)
    if pp is None:
        pp = etree.Element(q('pPr'))
        p.insert(0, pp)
    return pp


def remove(parent, tag):
    for el in parent.findall('w:' + tag, NS):
        parent.remove(el)


def set_para(p, *, jc, before, after, line, left=0, first=None, hanging=None, keep_next=None):
    pp = ppr(p)
    set_attrs(get_or_make(pp, 'spacing', PPR_ORDER), before=before, after=after, line=line, lineRule='auto')
    if left is not None:  # None keeps the paragraph's own indent (list items in cells)
        ind = dict(left=left, right=0)
        if hanging is not None:
            ind['hanging'] = hanging
        else:
            ind['firstLine'] = first or 0
        set_attrs(get_or_make(pp, 'ind', PPR_ORDER), **ind)
    set_attrs(get_or_make(pp, 'jc', PPR_ORDER), val=jc)
    if keep_next is not None:
        set_attrs(get_or_make(pp, 'keepNext', PPR_ORDER), val=1 if keep_next else 0)


def set_runs(p, *, size, font, bold=None, italic=None):
    for r in p.iter(q('r')):
        rp = r.find('w:rPr', NS)
        if rp is None:
            rp = etree.Element(q('rPr'))
            r.insert(0, rp)
        if font:
            rf = get_or_make(rp, 'rFonts', RPR_ORDER)
            for attr in ('asciiTheme', 'hAnsiTheme', 'cstheme'):  # a theme font would win over the name
                rf.attrib.pop(q(attr), None)
            for attr in ('ascii', 'hAnsi', 'cs'):
                rf.set(q(attr), font)
        if bold is not None:
            for tag in ('b', 'bCs'):
                set_attrs(get_or_make(rp, tag, RPR_ORDER), val=1 if bold else 0)
        if italic is not None:
            for tag in ('i', 'iCs'):
                set_attrs(get_or_make(rp, tag, RPR_ORDER), val=1 if italic else 0)
        for tag in ('sz', 'szCs'):
            set_attrs(get_or_make(rp, tag, RPR_ORDER), val=size)


def grid_cells(tr):
    """(first grid column, columns spanned, cell) for each cell in a row; merged cells span >1."""
    gb = tr.find('w:trPr/w:gridBefore', NS)
    col = int(gb.get(q('val'))) if gb is not None else 0
    for tc in tr.findall('w:tc', NS):
        gs = tc.find('w:tcPr/w:gridSpan', NS)
        span = int(gs.get(q('val'))) if gs is not None else 1
        yield col, span, tc
        col += span


def fit_width(tbl, textw):
    """Shrink columns to the text width, never below the longest word in a column.

    When even the longest words do not fit, only the widest columns are cut, down to a common
    cap, so narrow columns of short words ("Categorical", "Nominal") keep their width.
    """
    tp = tbl.find('w:tblPr', NS)
    cols = tbl.findall('w:tblGrid/w:gridCol', NS)
    if not cols or table_width(tbl, textw) <= textw:
        return
    old = [twips(c) for c in cols]
    # cell widths win over a stale grid: Word lays the table out from tcW / tblW
    for tr in tbl.findall('w:tr', NS):
        for start, span, tc in grid_cells(tr):
            tcw = tc.find('w:tcPr/w:tcW', NS)
            if span == 1 and start < len(cols) and tcw is not None and tcw.get(q('type')) in (None, 'dxa'):
                old[start] = max(old[start], twips(tcw))
    if not any(old):
        old = [textw / len(cols)] * len(cols)
    if sum(old) <= textw:
        old = [o * table_width(tbl, textw) / sum(old) for o in old]
    floor = [0.0] * len(cols)
    for tr in tbl.findall('w:tr', NS):
        for start, span, tc in grid_cells(tr):
            if span == 1 and start < len(cols):
                floor[start] = max(floor[start], min_word_width(text(tc)), picture_width(tc) + 216)
    floor = [min(f, o) for f, o in zip(floor, old)]
    if sum(floor) >= textw:
        # water-fill: the k widest columns share what the others leave, at a common cap
        ws = sorted(old, reverse=True) + [0.0]
        k = 1
        while (textw - sum(ws[k:])) / k < ws[k]:
            k += 1
        cap = (textw - sum(ws[k:])) / k
        new = [min(o, cap) for o in old]
    else:
        spare = textw - sum(floor)
        extra = [o - f for o, f in zip(old, floor)]
        new = [f + e * spare / sum(extra) if sum(extra) else f for f, e in zip(floor, extra)]
    new = [max(1, int(w)) for w in new]
    for c, w in zip(cols, new):
        c.set(q('w'), str(w))
    for tr in tbl.findall('w:tr', NS):
        for start, span, tc in grid_cells(tr):
            tcw = tc.find('w:tcPr/w:tcW', NS)
            if tcw is not None:
                set_attrs(tcw, w=sum(new[start:start + span]), type='dxa')
    set_attrs(get_or_make(tp, 'tblW', TBLPR_ORDER), w=sum(new), type='dxa')
    for tr in tbl.findall('w:tr', NS):  # a picture wider than its shrunk cell is scaled down, not squashed
        for start, span, tc in grid_cells(tr):
            room = sum(new[start:start + span]) - 216
            for ext in tc.iter('{%s}extent' % WP):
                scale_picture(ext, room)


def picture_width(tc):
    """Widest inline picture in a cell, in twips (EMU / 635)."""
    return max([int(e.get('cx', 0)) // 635 for e in tc.iter('{%s}extent' % WP)] or [0])


def scale_picture(ext, room):
    cx, cy = int(ext.get('cx', 0)), int(ext.get('cy', 0))
    if room <= 0 or cx // 635 <= room:
        return
    k = room * 635 / cx
    new = {'cx': str(int(cx * k)), 'cy': str(int(cy * k))}
    ext.attrib.update(new)
    for a_ext in ext.getparent().iter('{%s}ext' % A):  # the picture's own size inside the graphic
        if a_ext.get('cx') == str(cx):
            a_ext.attrib.update(new)


def own_cells(tbl):
    return [tc for tr in tbl.findall('w:tr', NS) for tc in tr.findall('w:tc', NS)]


def fix_table(tbl, textw, cell_mode, mode, nested=False, font=None):
    tp = tbl.find('w:tblPr', NS)
    if tp is None:
        tp = etree.Element(q('tblPr'))
        tbl.insert(0, tp)
    layout_only = is_layout_table(tbl)
    if mode == 'styled':
        fit_width(tbl, textw - table_indent(tbl))
    else:
        fit_width(tbl, textw)
    for shd in list(tbl.iter(q('shd'))):
        if shd.get(q('fill'), 'auto').lower() not in ('auto', 'ffffff'):
            holder = shd.getparent()
            holder.remove(shd)
            scope = holder.getparent() if holder.tag in (q('tcPr'), q('pPr'), q('rPr')) else tbl
            for c in scope.iter(q('color')):  # light text was only readable on the fill
                if is_light(c.get(q('val'))):
                    c.getparent().remove(c)
    if mode == 'styled':
        if mixed_borders(tbl) or (layout_only and visible_borders(tbl)):
            set_borders(tbl, layout_only)
        if cell_mode != 'keep' and not layout_only:
            for ri, tr in enumerate(tbl.findall('w:tr', NS)):
                for tc in tr.findall('w:tc', NS):
                    for p in tc.findall('w:p', NS):
                        if not is_code(p):
                            set_attrs(get_or_make(ppr(p), 'jc', PPR_ORDER), val=cell_jc(cell_mode, ri, tc))
        return
    if not nested:
        set_attrs(get_or_make(tp, 'jc', TBLPR_ORDER), val='center')
        remove(tp, 'tblInd')
    set_borders(tbl, layout_only)
    for tc in own_cells(tbl):  # a table nested in a cell gets the same treatment, sized to the cell
        for inner in tc.findall('w:tbl', NS):
            tcw = tc.find('w:tcPr/w:tcW', NS)
            if tcw is not None and tcw.get(q('type')) == 'pct':
                inner_w = int(twips(tcw) / 5000 * textw) - 216
            else:
                inner_w = int(twips(tcw)) - 216 if tcw is not None and twips(tcw) else textw
            fix_table(inner, inner_w, cell_mode, mode, nested=True, font=font)
    if layout_only or cell_mode == 'keep':
        return
    rows = tbl.findall('w:tr', NS)
    keep_together = len(rows) <= 10 and not nested
    for ri, tr in enumerate(rows):
        for tc in tr.findall('w:tc', NS):
            jc = cell_jc(cell_mode, ri, tc)
            for p in tc.findall('w:p', NS):
                if is_code(p):
                    continue
                set_para(p, jc=jc, before=20, after=20, line=240, left=None if is_list(p) else 0,
                         keep_next=keep_together and ri < len(rows) - 1)
                set_runs(p, size=20, font=font, bold=True if ri == 0 else None)


def cell_jc(cell_mode, ri, tc):
    if cell_mode == 'left':
        return 'left'
    if ri == 0 or cell_mode == 'center' or NUMERIC.fullmatch(text(tc)):
        return 'center'
    return 'left'


def majority(counts):
    """(value,) of the most common entry, or None when two share the lead."""
    top = counts.most_common(2)
    return (top[0][0],) if top and (len(top) == 1 or top[0][1] > top[1][1]) else None


def even_cell_sizes(tables):
    """One text size for header rows and one for the other rows, for tables that keep their own look
    (--cell keep): the most common size of each, or 10 pt when none leads."""
    data = [t for t in tables if not is_layout_table(t)]
    if len({s.get(q('val')) for t in data for s in t.iter(q('sz')) if s.getparent().tag == q('rPr')}) < 2:
        return
    rows = [t.findall('w:tr', NS) for t in data]
    for group in ([r[0] for r in rows if r], [tr for r in rows for tr in r[1:]]):
        paras = [p for tr in group for p in tr.iter(q('p')) if not is_code(p)]
        def size(r):
            s = r.find('w:rPr/w:sz', NS)
            return s.get(q('val')) if s is not None else None
        counts = collections.Counter(size(r) for p in paras for r in p.iter(q('r')) if text(r).strip())
        if len(counts) < 2:
            continue
        size_ = (majority(counts) or ('20',))[0]
        for p in paras:
            if size_ is None:  # most cells follow the style
                for rp in p.iter(q('rPr')):
                    remove(rp, 'sz')
                    remove(rp, 'szCs')
            else:
                set_runs(p, size=size_, font=None)


def copy_layout(src, dst, *tags):
    for tag in tags:
        remove(ppr(dst), tag)
        own = src.find(f'w:pPr/w:{tag}', NS)
        if own is not None:
            set_attrs(get_or_make(ppr(dst), tag, PPR_ORDER), **{etree.QName(k).localname: v for k, v in own.attrib.items()})


def follow_majority(paras):
    """Body paragraphs of a file that indents (or does not indent) all of them, brought to the format
    most of them share. False when no format leads; the caller then uses the default look."""
    paras = [p for p in paras if not any(soft_breaks(p))]
    counts = collections.Counter(map(ppr_sig, paras))
    if len(counts) < 2:
        return True
    top = majority(counts)
    if top is None:
        return False
    like = [p for p in paras if ppr_sig(p) == top[0]]
    model = next((p for p in like if p.getprevious() is None or p.getprevious().tag != q('tbl')), like[0])
    for p in paras:
        if ppr_sig(p) == top[0]:
            continue
        copy_layout(model, p, 'spacing', 'ind', 'jc')
    return True


def is_light(val):
    """White or near-white text colour (needs a dark fill behind it)."""
    if not val or not re.fullmatch(r'[0-9A-Fa-f]{6}', val):
        return False
    r, g, b = (int(val[i:i + 2], 16) for i in (0, 2, 4))
    return 0.299 * r + 0.587 * g + 0.114 * b > 200


def mixed_borders(tbl):
    colours = set()
    for b in tbl.iter():
        if b.getparent() is not None and b.getparent().tag in (q('tcBorders'), q('tblBorders')) \
                and b.get(q('val')) not in ('nil', 'none'):
            c = (b.get(q('color')) or 'auto').upper()
            colours.add('000000' if c == 'AUTO' else c)
    return len(colours) > 1


def set_borders(tbl, layout_only):
    """One thin black border on the table; its own cells' borders removed (nested tables keep theirs)."""
    tp = tbl.find('w:tblPr', NS)
    borders = get_or_make(tp, 'tblBorders', TBLPR_ORDER)
    for child in list(borders):
        borders.remove(child)
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        b = etree.SubElement(borders, q(side))
        if layout_only:
            set_attrs(b, val='nil')
        else:
            set_attrs(b, val='single', sz=4, space=0, color='000000')
    for tc in own_cells(tbl):
        tcpr = tc.find('w:tcPr', NS)
        if tcpr is not None:
            remove(tcpr, 'tcBorders')


def make_run(rpr, children):
    r = etree.Element(q('r'))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    for c in children:
        r.append(c)
    return r


def has_content(nodes):
    """True when a split piece holds anything besides empty runs."""
    return any(n.tag != q('r') or text(n) or has_drawing(n) or len(n) > 1 for n in nodes)


def split_soft_breaks(p):
    """Turn fixable manual line breaks into paragraph breaks.

    Each new paragraph copies the pPr; a section break moves to the last piece only.
    Pieces with nothing in them (a break at the start, at the end or doubled) are not created.
    """
    fixable, _ = soft_breaks(p)
    if not fixable:
        return
    targets = set(fixable)
    pp = p.find('w:pPr', NS)
    groups, cur = [], []
    for child in list(p):
        if child.tag == q('pPr'):
            continue
        p.remove(child)
        if child.tag != q('r') or not any(b in targets for b in child.findall('w:br', NS)):
            cur.append(child)
            continue
        rpr = child.find('w:rPr', NS)
        piece = []
        for c in list(child):
            if c.tag == q('rPr'):
                continue
            if c in targets:
                if piece:
                    cur.append(make_run(rpr, piece))
                groups.append(cur)
                cur, piece = [], []
            else:
                piece.append(c)
        if piece:
            cur.append(make_run(rpr, piece))
    groups.append(cur)
    while len(groups) > 1 and not has_content(groups[0]):  # a break at the very start: no empty first piece
        groups.pop(0)
    for i, g in enumerate(groups):  # no space left hanging at either side of a split
        seq = [e for n in g for e in n.iter(q('t'), '{%s}oMath' % M, *map(q, BOUNDARIES))]
        if seq and i < len(groups) - 1 and seq[-1].tag == q('t'):
            seq[-1].text = (seq[-1].text or '').rstrip(' ')
        if seq and i > 0 and seq[0].tag == q('t'):
            seq[0].text = (seq[0].text or '').lstrip(' ')
    for c in groups[0]:
        p.append(c)
    sect = pp.find('w:sectPr', NS) if pp is not None else None
    anchor = p
    for g in groups[1:]:
        if not has_content(g):
            continue
        newp = etree.Element(q('p'))
        if pp is not None:
            npp = copy.deepcopy(pp)
            remove(npp, 'sectPr')
            newp.append(npp)
        for c in g:
            newp.append(c)
        anchor.addnext(newp)
        anchor = newp
    if sect is not None and anchor is not p:  # the section ends after the last piece
        pp.remove(sect)
        apr = ppr(anchor)
        placeholder = get_or_make(apr, 'sectPr', PPR_ORDER)
        apr.replace(placeholder, sect)


def collapse_spaces(p):
    """Collapse runs of spaces between words to one, also when the run spans several w:t."""
    seq, ts = [], []  # (w:t, index) per character; None at a boundary (tab, break, deleted or field text)
    for el in p.iter(q('t'), '{%s}oMath' % M, *map(q, BOUNDARIES)):
        if el.tag == q('t'):
            ts.append(el)
            seq.extend((el, i) for i in range(len(el.text or '')))
        else:
            seq.append(None)
    chars = [None if s is None else s[0].text[s[1]] for s in seq]
    drop = set()
    i = 0
    while i < len(chars):
        if chars[i] != ' ':
            i += 1
            continue
        j = i
        while j < len(chars) and chars[j] == ' ':
            j += 1
        inner = i > 0 and chars[i - 1] is not None and j < len(chars) and chars[j] is not None
        if inner and j - i >= 2:
            drop.update(seq[k] for k in range(i + 1, j))
        i = j
    if not drop:
        return
    for t in ts:
        kept = ''.join(ch for i, ch in enumerate(t.text or '') if (t, i) not in drop)
        if kept != t.text:
            t.text = kept
            t.set(XML_SPACE, 'preserve')


def clean_runs(p):
    for el in list(p.iter(q('shd'))):
        if el.getparent().tag in (q('rPr'), q('pPr')):
            el.getparent().remove(el)


def tidy(p):
    """Pasted-content traces in one paragraph (code is left exactly as written)."""
    if is_code(p):
        return
    clean_runs(p)
    collapse_spaces(p)
    split_soft_breaks(p)


def is_image_block(el):
    return el is not None and ((el.tag == q('tbl') and is_layout_table(el))
                               or (el.tag == q('p') and has_drawing(el) and not text(el)))


def caption_above(p):
    """Whether a caption sits above what it labels: a table caption by its table (caption_target),
    a figure caption by the picture next to it (a picture right above wins)."""
    if is_table_caption(p):
        return caption_target(p)[1] == 'above'
    if is_image_block(next_block(p, False)):
        return False
    return is_image_block(next_block(p))


def list_depth(p):
    lvl = p.find('w:pPr/w:numPr/w:ilvl', NS)
    return int(lvl.get(q('val'))) if lvl is not None and str(lvl.get(q('val'))).isdigit() else 0


def list_indents(body, cover):
    """Nesting level → left indents found among body list items (as the audit's list-indent check)."""
    out = collections.defaultdict(set)
    for p in body:
        if p.tag == q('p') and p not in cover and is_list(p) and text(p):
            out[list_depth(p)].add(ppr_sig(p)[1])
    return out


def set_row_flag(tr, tag, on=True):
    trpr = tr.find('w:trPr', NS)
    if trpr is None:
        if not on:
            return
        trpr = etree.Element(q('trPr'))
        before = tr.find('w:tblPrEx', NS)
        if before is not None:
            before.addnext(trpr)
        else:
            tr.insert(0, trpr)
    remove(trpr, tag)
    if on:
        trpr.insert(0, etree.Element(q(tag)))


def fix_page_breaks(body, region_tables, cover, mode, had_header):
    """Page-break, picture and text-colour fixes, on the finished layout. They hold in both modes: none
    of them changes how a paragraph looks, only where a page may end and whether a picture shows whole."""
    paras = [k for k in body if k.tag == q('p') and k not in cover]
    widths, textw = section_widths(body), text_width(body)
    for t in region_tables:
        if is_layout_table(t):
            continue
        rows = t.findall('w:tr', NS)
        if t in had_header or layout.header_not_repeating(t):
            n = layout.header_rows(t) if t in had_header or layout.has_header(t) else 0
            for i, tr in enumerate(rows):
                set_row_flag(tr, 'tblHeader', i < n)
        for tr in layout.splitting_rows(t):
            set_row_flag(tr, 'cantSplit')
    for p in layout.loose_headings(paras) + layout.split_captions(paras):
        set_attrs(get_or_make(ppr(p), 'keepNext', PPR_ORDER), val=1)
    for ext, room in layout.wide_pictures(paras, widths, textw):
        scale_picture(ext, room)
    cells = [p for t in region_tables for p in t.iter(q('p'))]
    for p in layout.clipped_pictures(paras + cells):
        sp = get_or_make(ppr(p), 'spacing', PPR_ORDER)
        sp.set(q('line'), '240')
        sp.set(q('lineRule'), 'auto')
    for c in layout.coloured_runs([p for p in paras + cells if not is_caption(p)])[0]:
        set_attrs(c, val='auto')
    if mode != 'direct':
        return
    for p in layout.no_widow_control([p for p in paras if not (
            is_heading(p) or is_caption(p) or is_code(p) or is_list(p) or is_toc(p))]):
        set_attrs(get_or_make(ppr(p), 'widowControl', PPR_ORDER), val=1)
    pictures = layout.picture_alignments(paras)
    if len(pictures) > 1:
        for p in sum(pictures.values(), []):
            set_attrs(get_or_make(ppr(p), 'jc', PPR_ORDER), val='center')
            set_attrs(get_or_make(ppr(p), 'ind', PPR_ORDER), left=0, right=0, firstLine=0)


DEFAULTS = {'caption': 'below', 'para': 'indent', 'cell': 'left'}  # for a file that mixes conventions


def decide(a):
    """Fill in what the caller left out: mode from the audit, each choice from the file when it is
    uniform, else the default. Returns 'name=value (source)' for each, to report to the user."""
    rep = audit(a.src)
    told = [f"mode={a.mode or rep['kind']} ({'given' if a.mode else 'audit'})"]
    a.mode = a.mode or rep['kind']
    for k in ('caption', 'para', 'cell'):
        if getattr(a, k) is not None:
            src = 'given'
        elif k == 'para' and a.mode == 'styled':
            setattr(a, k, 'keep'); src = 'styled: the styles own paragraphs'
        elif rep['choices'][k]['uniform']:
            setattr(a, k, 'keep'); src = 'file uniform'
        else:
            setattr(a, k, DEFAULTS[k]); src = 'file mixed, default'
        told.append(f'{k}={getattr(a, k)} ({src})')
    return told


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src'); ap.add_argument('dst')
    ap.add_argument('--mode', choices=['direct', 'styled'])
    ap.add_argument('--caption', choices=['above', 'below', 'keep'])
    ap.add_argument('--para', choices=['indent', 'block', 'keep'])
    ap.add_argument('--cell', choices=['mixed', 'center', 'left', 'keep'])
    ap.add_argument('--drop-empty', dest='drop_empty', action='store_true', default=None)
    ap.add_argument('--keep-empty', dest='drop_empty', action='store_false')
    ap.add_argument('--clear-direct', action='store_true')
    a = ap.parse_args()
    if os.path.exists(a.dst) and os.path.exists(a.src) and os.path.samefile(a.src, a.dst):
        ap.error('out.docx must be a new file; the original is never overwritten')
    if not os.path.isdir(os.path.dirname(os.path.abspath(a.dst))):
        fail(f'{os.path.dirname(os.path.abspath(a.dst))}: no such folder for out.docx')
    told = decide(a)
    if a.drop_empty is None:
        a.drop_empty = a.mode == 'direct'
    if a.mode == 'styled' and a.para != 'keep':
        ap.error('--para applies to direct mode; use --clear-direct for styled documents')

    zin = open_docx(a.src)
    try:
        doc = etree.fromstring(zin.read('word/document.xml'))
    except (zipfile.BadZipFile, etree.XMLSyntaxError) as e:
        fail(f'{a.src}: word/document.xml cannot be read ({e})')
    read_styles(zin)
    body = doc.find('w:body', NS)
    widths = section_widths(body)
    textw = text_width(body)
    kids = list(body)
    start = body_start(body)
    cover = set(kids[:start])
    region = kids[start:]
    tables = list(block_tables(region))
    font_ps = [k for k in region if k.tag == q('p') and text(k) and not (
        is_heading(k) or is_caption(k) or is_toc(k) or is_code(k))]
    fonts = collections.Counter(f.get(q('ascii')) for p in font_ps for f in p.iter(q('rFonts'))
                                if f.get(q('ascii')) and f.get(q('ascii')) not in CODE_FONTS)
    main_font = fonts.most_common(1)[0][0] if fonts and a.mode == 'direct' else None

    # a coloured first row is the sign of a header, and step 1 removes the colour
    had_header = {t for t in tables if layout.has_header(t) and layout.header_not_repeating(t)}

    # 1. tables, each fitted to its own section (the cover is left alone)
    for t in tables:
        fix_table(t, widths.get(t, textw), a.cell, a.mode, font=main_font)
    if a.mode == 'direct' and a.cell == 'keep':
        even_cell_sizes(tables)

    # 2. pasted-content traces: highlights everywhere; fills, spaces and soft breaks in body and cells
    for hl in list(body.iter(q('highlight'))):
        hl.getparent().remove(hl)
    for k in region:
        if k.tag == q('p') and is_heading(k):  # a heading keeps its breaks, or it would become two headings
            if not is_code(k):
                clean_runs(k)
                collapse_spaces(k)
        elif k.tag == q('p'):
            tidy(k)
    for t in tables:
        for p in list(t.iter(q('p'))):
            tidy(p)

    # 3. direct mode: odd fonts in body text (e.g. Arial Unicode MS) → the majority body font.
    # Headings and captions keep theirs.
    if main_font:
        for p in font_ps:
            for f in p.iter(q('rFonts')):
                if in_math(f):  # equations keep Cambria Math
                    continue
                if f.get(q('ascii')) not in (None, main_font) and f.get(q('ascii')) not in CODE_FONTS:
                    for attr in ('ascii', 'hAnsi', 'cs'):
                        f.set(q(attr), main_font)

    # 4. table captions on the chosen side
    if a.caption != 'keep':
        caps = [k for k in body if k.tag == q('p') and k not in cover and is_table_caption(k)]
        for cap, (tbl, side) in [(c, caption_target(c)) for c in caps]:
            if tbl is None:
                continue
            if side != a.caption:
                prv, nxt = cap.getprevious(), cap.getnext()
                if prv is not None and nxt is not None and prv.tag == nxt.tag == q('tbl'):
                    prv.addnext(etree.Element(q('p')))  # two tables that touch become one in Word
                body.remove(cap)
                if a.caption == 'above':
                    tbl.addprevious(cap)
                else:
                    tbl.addnext(cap)
            if a.caption == 'below':  # the last row stays on the caption's page
                for cell_p in tbl.findall('w:tr', NS)[-1].iter(q('p')):
                    set_attrs(get_or_make(ppr(cell_p), 'keepNext', PPR_ORDER), val=1)

    # 4b. empty spacer paragraphs (after splitting and caption moves, so empty pieces go too). One stays between two
    # tables, or Word joins them into one table.
    if a.drop_empty:
        for k in list(body):
            if k.tag == q('p') and k not in cover and is_empty(k) and not is_separator(k):
                body.remove(k)

    # captions already sharing one look keep it; only their spacing on the table side is set
    caption_ps = [k for k in body if k.tag == q('p') and k not in cover and is_caption(k) and not is_toc(k)]
    restyle_captions = len({(ppr_sig(c)[0],) + run_sig(c) for c in caption_ps}) > 1
    lists_mixed = any(len(v) > 1 for v in list_indents(body, cover).values())
    main_size, first_chars, special, flat = None, None, set(), []
    if a.mode == 'direct':
        paras = [k for k in body if k.tag == q('p') and k not in cover]
        main_size, odd = layout.odd_sizes(paras)
        for r, _ in odd:
            rp = r.find('w:rPr', NS)
            if rp is None:
                rp = etree.Element(q('rPr'))
                r.insert(0, rp)
            for tag in ('sz', 'szCs'):
                set_attrs(get_or_make(rp, tag, RPR_ORDER), val=main_size)
        special = layout.own_layout(paras)
        hanging, flat = layout.references(paras)
        own = [p for p in paras if text(p) and not (is_heading(p) or is_caption(p) or is_code(p) or is_list(p) or is_toc(p))]
        plain = [p for p in own if p not in special and p not in flat]
        indents = [p.find('w:pPr/w:ind', NS) for p in plain if (ppr_sig(p)[2] or '0') != '0']
        chars = collections.Counter(i.get(q('firstLineChars')) for i in indents)
        first_chars = (majority(chars) or (None,))[0]
        if first_chars == '0':
            first_chars = None
        if a.para == 'keep' and plain and not follow_majority(plain):
            a.para = 'indent' if indents else 'block'
        model = next((p for p in plain if not any(soft_breaks(p))), None)
        for p in flat:  # like the entries that hang already, else like the body text, with the APA 1.27 cm
            if hanging:
                like = collections.Counter(map(ppr_sig, hanging)).most_common(1)[0][0]
                copy_layout(next(h for h in hanging if ppr_sig(h) == like), p, 'spacing', 'ind', 'jc')
                if not layout.hangs(p):  # theirs comes from a style this entry does not have
                    set_attrs(get_or_make(ppr(p), 'ind', PPR_ORDER), left=720, right=0, hanging=720)
                special.add(p)
            elif a.para == 'keep':
                if model is not None:
                    copy_layout(model, p, 'spacing', 'jc')
                set_attrs(get_or_make(ppr(p), 'ind', PPR_ORDER), left=720, right=0, hanging=720)
        for p in own if a.para == 'keep' else special:
            sp = p.find('w:pPr/w:spacing', NS)
            if p.getprevious() is not None and p.getprevious().tag == q('tbl') \
                    and (sp is None or sp.get(q('before')) in (None, '0')):
                get_or_make(ppr(p), 'spacing', PPR_ORDER).set(q('before'), '240')

    # 5. paragraph formatting (body only: cover, TOC and code keep theirs)
    for p in list(body):
        if p.tag != q('p') or p in cover or is_toc(p) or is_code(p):
            continue
        t = text(p)
        if a.mode == 'styled':
            if a.clear_direct and t and not (is_heading(p) or is_caption(p) or is_list(p)):
                pp = p.find('w:pPr', NS)
                if pp is not None and style(p) not in (None, 'Normal'):
                    for tag in ('spacing', 'ind', 'jc'):
                        remove(pp, tag)
            continue
        if is_heading(p):
            pp = p.find('w:pPr', NS)
            if pp is not None:
                for tag in ('spacing', 'jc'):
                    remove(pp, tag)
            continue
        if is_caption(p):
            above = caption_above(p)
            if restyle_captions:
                set_para(p, jc='center', before=240 if above else 120, after=120 if above else 240,
                         line=240, keep_next=above)
                set_runs(p, size=22, font=main_font, bold=True, italic=False if run_sig(p)[2] else None)
            else:
                pp = ppr(p)
                sp = get_or_make(pp, 'spacing', PPR_ORDER)
                sp.set(q('before'), '240' if above else '120')
                sp.set(q('after'), '120' if above else '240')
                set_attrs(get_or_make(pp, 'keepNext', PPR_ORDER), val=1 if above else 0)
            continue
        if t and a.para == 'keep' and is_list(p) and lists_mixed:  # an objective fix: indent only
            set_attrs(get_or_make(ppr(p), 'ind', PPR_ORDER), left=720 * (list_depth(p) + 1), hanging=360)
            continue
        if not t or a.para == 'keep' or p in special:
            continue
        prev = p.getprevious()
        before = 240 if prev is not None and prev.tag == q('tbl') else 0
        # justify stretches the line before a manual break, so a paragraph that keeps one is left-aligned
        jc = 'left' if any(soft_breaks(p)) else 'both'
        if is_list(p):
            set_para(p, jc=jc, before=before, after=60, line=360, left=720 * (list_depth(p) + 1), hanging=360)
        elif p in flat:
            set_para(p, jc=jc, before=before, after=120 if a.para == 'indent' else 160, line=360, left=720, hanging=720)
        else:
            set_para(p, jc=jc, before=before, after=120 if a.para == 'indent' else 160, line=360,
                     first=720 if a.para == 'indent' else 0)
            if a.para == 'indent' and first_chars:  # Chinese text: two characters, not a fixed width
                ind = p.find('w:pPr/w:ind', NS)
                ind.set(q('firstLineChars'), first_chars)
                ind.set(q('firstLine'), str(int(first_chars) * int(main_size or 24) // 10))

    # 6. page breaks, pictures and text colour
    fix_page_breaks(body, tables, cover, a.mode, had_header)

    # Word needs a paragraph after a table that ends the body
    last = body[-2] if len(body) > 1 and body[-1].tag == q('sectPr') else (body[-1] if len(body) else None)
    if last is not None and last.tag == q('tbl'):
        last.addnext(etree.Element(q('p')))

    # write to a temp file first: a damaged member in the source leaves no half-written out.docx
    out = etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)
    tmp = a.dst + '.part'
    try:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename.endswith('/'):
                    continue
                zout.writestr(item, out if item.filename == 'word/document.xml' else zin.read(item.filename))
    except (zipfile.BadZipFile, OSError) as e:
        if os.path.exists(tmp):
            os.remove(tmp)
        fail(f'{a.src}: cannot copy the archive ({e}); nothing was written')
    os.replace(tmp, a.dst)
    print('choices: ' + ', '.join(told))


if __name__ == '__main__':
    main()
