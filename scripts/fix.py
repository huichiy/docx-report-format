"""Normalize table, caption and paragraph formatting in a report .docx; the text is untouched.

usage: python3 fix.py in.docx out.docx --mode direct|styled
           [--caption above|below|keep] [--para indent|block|keep] [--cell mixed|center|left|keep]
           [--drop-empty | --keep-empty] [--clear-direct]

direct: every paragraph carries its own formatting (Google Docs export); rewrite it.
styled: paragraphs use Word styles; fix tables only, and with --clear-direct strip the
        direct overrides on body paragraphs so they fall back to their style.
"""
import argparse, collections, copy, re, zipfile

from lxml import etree

from docxlib import (NS, CODE_FONTS, NUMERIC, q, text, style, is_heading, is_code, is_list, is_caption,
                     is_table_caption, is_layout_table, is_empty, text_width, body_start)

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline',
             'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText',
             'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']
TBLPR_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
               'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar',
               'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange']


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
    """Shrink columns to the text width, never below the longest word in a column."""
    tp = tbl.find('w:tblPr', NS)
    cols = tbl.findall('w:tblGrid/w:gridCol', NS)
    old = [float(c.get(q('w'))) for c in cols]
    if sum(old) <= textw:
        return
    floor = [0.0] * len(cols)
    for tr in tbl.findall('w:tr', NS):
        for start, span, tc in grid_cells(tr):
            if span == 1 and start < len(cols):
                words = text(tc).split() or ['']
                floor[start] = max(floor[start], max(len(w) for w in words) * 125 + 260)
    floor = [min(f, o) for f, o in zip(floor, old)]
    spare = textw - sum(floor)
    extra = [o - f for o, f in zip(old, floor)]
    new = [int(f + e * spare / sum(extra)) if sum(extra) else int(f) for f, e in zip(floor, extra)]
    for c, w in zip(cols, new):
        c.set(q('w'), str(w))
    for tr in tbl.findall('w:tr', NS):
        for start, span, tc in grid_cells(tr):
            tcw = tc.find('w:tcPr/w:tcW', NS)
            if tcw is not None:
                set_attrs(tcw, w=sum(new[start:start + span]), type='dxa')
    set_attrs(get_or_make(tp, 'tblW', TBLPR_ORDER), w=sum(new), type='dxa')


def fix_table(tbl, textw, cell_mode, mode):
    tp = tbl.find('w:tblPr', NS)
    layout_only = is_layout_table(tbl)
    fit_width(tbl, textw)
    for shd in list(tbl.iter(q('shd'))):
        if shd.get(q('fill'), 'auto').lower() not in ('auto', 'ffffff'):
            shd.getparent().remove(shd)
    for hl in list(tbl.iter(q('highlight'))):
        hl.getparent().remove(hl)
    if mode == 'styled':
        return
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
    for tcb in list(tbl.iter(q('tcBorders'))):
        tcb.getparent().remove(tcb)
    if layout_only or cell_mode == 'keep':
        return
    rows = tbl.findall('w:tr', NS)
    keep_together = len(rows) <= 10
    for ri, tr in enumerate(rows):
        for tc in tr.findall('w:tc', NS):
            if cell_mode == 'left':
                jc = 'left'
            elif ri == 0 or cell_mode == 'center' or NUMERIC.fullmatch(text(tc)):
                jc = 'center'
            else:
                jc = 'left'
            for p in tc.findall('w:p', NS):
                set_para(p, jc=jc, before=20, after=20, line=240,
                         keep_next=keep_together and ri < len(rows) - 1)
                set_runs(p, size=20, bold=True if ri == 0 else None)


def is_soft(br):
    return br.get(q('type')) in (None, 'textWrapping')


def split_soft_breaks(p):
    """Turn manual line breaks into paragraph breaks; each new paragraph keeps the pPr."""
    breaks = [b for b in p.iter(q('br')) if is_soft(b)]
    if not breaks or any(b.getparent().getparent() is not p for b in breaks):
        return  # none, or a break inside a hyperlink / field: leave it alone
    pp = p.find('w:pPr', NS)
    groups, cur = [], []
    for child in list(p):
        if child.tag == q('pPr'):
            continue
        p.remove(child)
        if child.tag != q('r') or child.find('w:br', NS) is None:
            cur.append(child)
            continue
        rpr = child.find('w:rPr', NS)
        piece = []
        for c in list(child):
            if c.tag == q('rPr'):
                continue
            if c.tag == q('br') and is_soft(c):
                if piece:
                    cur.append(make_run(rpr, piece))
                groups.append(cur); cur, piece = [], []
            else:
                piece.append(c)
        if piece:
            cur.append(make_run(rpr, piece))
    groups.append(cur)
    for c in groups[0]:
        p.append(c)
    anchor = p
    for g in groups[1:]:
        newp = etree.Element(q('p'))
        if pp is not None:
            newp.append(copy.deepcopy(pp))
        for c in g:
            newp.append(c)
        anchor.addnext(newp)
        anchor = newp


def make_run(rpr, children):
    r = etree.Element(q('r'))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    for c in children:
        r.append(c)
    return r


def collapse_spaces(p):
    for t in p.iter(q('t')):
        if t.text and '  ' in t.text:
            t.text = re.sub(r'(?<=\S) {2,}(?=\S)', ' ', t.text)


def clean_runs(p):
    for tag in ('highlight', 'shd'):
        for el in list(p.iter(q(tag))):
            if el.getparent().tag in (q('rPr'), q('pPr')):
                el.getparent().remove(el)


def step(el, fwd):
    el = el.getnext() if fwd else el.getprevious()
    while el is not None and el.tag == q('p') and is_empty(el):
        el = el.getnext() if fwd else el.getprevious()
    return el


def caption_target(p):
    """The data table this table caption belongs to, and the side it sits on."""
    nxt, prv = step(p, True), step(p, False)
    nt = nxt is not None and nxt.tag == q('tbl') and not is_layout_table(nxt)
    pt = prv is not None and prv.tag == q('tbl') and not is_layout_table(prv)
    if nt and pt:
        after = step(nxt, True)
        if after is not None and after.tag == q('p') and is_table_caption(after):
            return prv, 'below'
        return nxt, 'above'
    if nt:
        return nxt, 'above'
    if pt:
        return prv, 'below'
    return None, None


def main():
    ap = argparse.ArgumentParser()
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

    zin = zipfile.ZipFile(a.src)
    doc = etree.fromstring(zin.read('word/document.xml'))
    body = doc.find('w:body', NS)
    textw = text_width(body)
    first = list(body)[body_start(body)]
    region = list(body)[body_start(body):]

    # 1. tables (the cover before the first heading is left alone)
    for k in region:
        if k.tag == q('tbl'):
            fix_table(k, textw, a.cell, a.mode)

    # 2. pasted-content traces and empty spacer paragraphs (highlights go everywhere, cover included)
    for hl in list(body.iter(q('highlight'))):
        hl.getparent().remove(hl)
    for k in region:
        if k.tag != q('p'):
            continue
        if a.drop_empty and is_empty(k):
            body.remove(k)
        elif not (is_code(k) or is_heading(k)):
            clean_runs(k)
            collapse_spaces(k)
            split_soft_breaks(k)

    # 2b. direct mode: odd fonts in body text (e.g. Arial Unicode MS) → the majority body font
    if a.mode == 'direct':
        body_ps = [k for k in body if k.tag == q('p') and text(k) and not is_code(k)]
        fonts = collections.Counter(f.get(q('ascii')) for p in body_ps for f in p.iter(q('rFonts'))
                                    if f.get(q('ascii')))
        if fonts:
            main_font = fonts.most_common(1)[0][0]
            for p in body_ps:
                for f in p.iter(q('rFonts')):
                    if f.get(q('ascii')) not in (None, main_font) and f.get(q('ascii')) not in CODE_FONTS:
                        for attr in ('ascii', 'hAnsi', 'cs'):
                            f.set(q(attr), main_font)

    # 3. table captions on the chosen side
    if a.caption != 'keep':
        caps = [k for k in body if k.tag == q('p') and is_table_caption(k)]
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

    # 4. paragraph formatting
    started = False
    for p in list(body):
        if p is first:
            started = True
        if not started or p.tag != q('p'):
            continue
        t = text(p)
        if a.mode == 'styled':
            if a.clear_direct and t and not (is_heading(p) or is_caption(p) or is_code(p) or is_list(p)):
                pp = p.find('w:pPr', NS)
                if pp is not None and style(p) not in (None, 'Normal'):
                    for tag in ('spacing', 'ind', 'jc'):
                        remove(pp, tag)
            continue
        if is_heading(p):
            pp = p.find('w:pPr', NS)
            for tag in ('spacing', 'jc'):
                remove(pp, tag)
            continue
        if is_caption(p):
            nxt = step(p, True)
            above = t.startswith('Table') and nxt is not None and nxt.tag == q('tbl')
            if a.caption == 'below':
                above = False
            set_para(p, jc='center', before=240 if above else 120, after=120 if above else 240,
                     line=240, keep_next=above)
            set_runs(p, size=22, bold=True)
            continue
        if not t or is_code(p) or a.para == 'keep':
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
