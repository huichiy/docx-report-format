"""Normalize table, caption and paragraph formatting in a report .docx; the text is untouched.

usage: python3 fix.py in.docx out.docx --mode direct|styled
           [--caption above|below|keep] [--para indent|block|keep] [--cell mixed|center|left|keep]
           [--drop-empty | --keep-empty] [--clear-direct]

direct: every paragraph carries its own formatting (Google Docs export); rewrite it.
styled: paragraphs use Word styles; fix tables only, and with --clear-direct strip the
        direct overrides on body paragraphs so they fall back to their style.
out.docx must be a different file from in.docx.
"""
import argparse, collections, copy, os, zipfile

from lxml import etree

from docxlib import (NS, CODE_FONTS, NUMERIC, q, text, style, is_heading, is_code, is_list, is_caption,
                     is_toc, is_table_caption, is_layout_table, is_empty, section_widths, text_width,
                     body_start, soft_breaks, caption_target, has_drawing)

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
    ind = dict(left=left, right=0)
    if hanging is not None:
        ind['hanging'] = hanging
    else:
        ind['firstLine'] = first or 0
    set_attrs(get_or_make(pp, 'ind', PPR_ORDER), **ind)
    set_attrs(get_or_make(pp, 'jc', PPR_ORDER), val=jc)
    if keep_next is not None:
        set_attrs(get_or_make(pp, 'keepNext', PPR_ORDER), val=1 if keep_next else 0)


def set_runs(p, *, size, bold=None):
    for r in p.iter(q('r')):
        rp = r.find('w:rPr', NS)
        if rp is None:
            rp = etree.Element(q('rPr'))
            r.insert(0, rp)
        set_attrs(get_or_make(rp, 'rFonts', RPR_ORDER), ascii='Arial', hAnsi='Arial', cs='Arial', eastAsia='Arial')
        if bold is not None:
            for tag in ('b', 'bCs'):
                set_attrs(get_or_make(rp, tag, RPR_ORDER), val=1 if bold else 0)
        for tag in ('i', 'iCs'):
            remove(rp, tag)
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
    old = [float(c.get(q('w'))) for c in cols]
    if not old or sum(old) <= textw:
        return
    floor = [0.0] * len(cols)
    for tr in tbl.findall('w:tr', NS):
        for start, span, tc in grid_cells(tr):
            if span == 1 and start < len(cols):
                words = text(tc).split() or ['']
                floor[start] = max(floor[start], max(len(w) for w in words) * 125 + 260)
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


def own_cells(tbl):
    return [tc for tr in tbl.findall('w:tr', NS) for tc in tr.findall('w:tc', NS)]


def fix_table(tbl, textw, cell_mode, mode, nested=False):
    tp = tbl.find('w:tblPr', NS)
    if tp is None:
        tp = etree.Element(q('tblPr'))
        tbl.insert(0, tp)
    layout_only = is_layout_table(tbl)
    fit_width(tbl, textw)
    for shd in list(tbl.iter(q('shd'))):
        if shd.get(q('fill'), 'auto').lower() not in ('auto', 'ffffff'):
            shd.getparent().remove(shd)
    if mode == 'styled':
        return
    if not nested:
        set_attrs(get_or_make(tp, 'jc', TBLPR_ORDER), val='center')
        remove(tp, 'tblInd')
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
    for tc in own_cells(tbl):  # a table nested in a cell gets the same treatment, sized to the cell
        for inner in tc.findall('w:tbl', NS):
            tcw = tc.find('w:tcPr/w:tcW', NS)
            inner_w = int(float(tcw.get(q('w')))) - 216 if tcw is not None and tcw.get(q('w')) else textw
            fix_table(inner, inner_w, cell_mode, mode, nested=True)
    if layout_only or cell_mode == 'keep':
        return
    rows = tbl.findall('w:tr', NS)
    keep_together = len(rows) <= 10 and not nested
    for ri, tr in enumerate(rows):
        for tc in tr.findall('w:tc', NS):
            if cell_mode == 'left':
                jc = 'left'
            elif ri == 0 or cell_mode == 'center' or NUMERIC.fullmatch(text(tc)):
                jc = 'center'
            else:
                jc = 'left'
            for p in tc.findall('w:p', NS):
                if is_code(p):
                    continue
                set_para(p, jc=jc, before=20, after=20, line=240,
                         keep_next=keep_together and ri < len(rows) - 1)
                set_runs(p, size=20, bold=True if ri == 0 else None)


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
    for el in p.iter(q('t'), q('tab'), q('br'), q('delText'), q('instrText')):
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


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src'); ap.add_argument('dst')
    ap.add_argument('--mode', choices=['direct', 'styled'], required=True)
    ap.add_argument('--caption', choices=['above', 'below', 'keep'], default='keep')
    ap.add_argument('--para', choices=['indent', 'block', 'keep'], default='keep')
    ap.add_argument('--cell', choices=['mixed', 'center', 'left', 'keep'], default='keep')
    ap.add_argument('--drop-empty', dest='drop_empty', action='store_true', default=None)
    ap.add_argument('--keep-empty', dest='drop_empty', action='store_false')
    ap.add_argument('--clear-direct', action='store_true')
    a = ap.parse_args()
    if a.drop_empty is None:
        a.drop_empty = a.mode == 'direct'
    if a.mode == 'styled' and a.para != 'keep':
        ap.error('--para applies to direct mode; use --clear-direct for styled documents')
    if os.path.exists(a.dst) and os.path.samefile(a.src, a.dst):
        ap.error('out.docx must be a new file; the original is never overwritten')

    zin = zipfile.ZipFile(a.src)
    doc = etree.fromstring(zin.read('word/document.xml'))
    body = doc.find('w:body', NS)
    widths = section_widths(body)
    textw = text_width(body)
    kids = list(body)
    start = body_start(body)
    cover = set(kids[:start])
    region = kids[start:]
    tables = [k for k in region if k.tag == q('tbl')]

    # 1. tables, each fitted to its own section (the cover is left alone)
    for t in tables:
        fix_table(t, widths.get(t, textw), a.cell, a.mode)

    # 2. pasted-content traces: highlights everywhere; fills, spaces and soft breaks in body and cells
    for hl in list(body.iter(q('highlight'))):
        hl.getparent().remove(hl)
    for k in region:
        if k.tag == q('p') and not is_heading(k):
            tidy(k)
    for t in tables:
        for p in list(t.iter(q('p'))):
            tidy(p)

    # 3. empty spacer paragraphs (after splitting, so empty pieces go too)
    if a.drop_empty:
        for k in list(body):
            if k.tag == q('p') and k not in cover and is_empty(k):
                body.remove(k)

    # 3b. direct mode: odd fonts in body text (e.g. Arial Unicode MS) → the majority body font
    if a.mode == 'direct':
        body_ps = [k for k in body if k.tag == q('p') and k not in cover and text(k) and not is_code(k)]
        fonts = collections.Counter(f.get(q('ascii')) for p in body_ps for f in p.iter(q('rFonts'))
                                    if f.get(q('ascii')))
        if fonts:
            main_font = fonts.most_common(1)[0][0]
            for p in body_ps:
                for f in p.iter(q('rFonts')):
                    if f.get(q('ascii')) not in (None, main_font) and f.get(q('ascii')) not in CODE_FONTS:
                        for attr in ('ascii', 'hAnsi', 'cs'):
                            f.set(q(attr), main_font)

    # 4. table captions on the chosen side
    if a.caption != 'keep':
        caps = [k for k in body if k.tag == q('p') and k not in cover and is_table_caption(k)]
        for cap, (tbl, side) in [(c, caption_target(c)) for c in caps]:
            if tbl is None or side == a.caption:
                continue
            body.remove(cap)
            if a.caption == 'above':
                tbl.addprevious(cap)
            else:
                tbl.addnext(cap)
                for cell_p in tbl.findall('w:tr', NS)[-1].iter(q('p')):
                    set_attrs(get_or_make(ppr(cell_p), 'keepNext', PPR_ORDER), val=1)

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
            nxt = p.getnext()
            above = t.startswith('Table') and a.caption != 'below' and nxt is not None and nxt.tag == q('tbl')
            set_para(p, jc='center', before=240 if above else 120, after=120 if above else 240,
                     line=240, keep_next=above)
            set_runs(p, size=22, bold=True)
            continue
        if not t or a.para == 'keep':
            continue
        prev = p.getprevious()
        before = 240 if prev is not None and prev.tag == q('tbl') else 0
        if is_list(p):
            set_para(p, jc='both', before=before, after=60, line=360, left=720, hanging=360)
        else:
            set_para(p, jc='both', before=before, after=120 if a.para == 'indent' else 160, line=360,
                     first=720 if a.para == 'indent' else 0)

    out = etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)
    with zipfile.ZipFile(a.dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename.endswith('/'):
                continue
            zout.writestr(item, out if item.filename == 'word/document.xml' else zin.read(item.filename))


if __name__ == '__main__':
    main()
