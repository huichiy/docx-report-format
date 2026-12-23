"""Checks verify.py cannot see, keyed by case file stem. Each takes (original, fixed) paths and
returns a list of problems. The ids (F1, A6, …) are the bugs the two independent test rounds found."""
import os, re, subprocess, sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'scripts'))
from docxlib import (NS, M, q, load, text, is_code, is_empty, is_separator, table_width, text_width,
                     section_widths)
from audit import audit

WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'


def body(path):
    return load(path)[1].find(q('body'))


def raw_id(p):
    st = p.find('w:pPr/w:pStyle', NS)
    return st.get(q('val')) if st is not None else None


def attr(p, path, name):
    el = p.find(path, NS)
    return el.get(q(name)) if el is not None else None


def fix_with(src, name, *args):
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'out', name + '.docx')
    os.makedirs(os.path.dirname(out), exist_ok=True)
    scripts = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'scripts')
    subprocess.run([sys.executable, os.path.join(scripts, 'fix.py'), src, out, *args], capture_output=True, check=True)
    return out


def objects_and_spaces(path):
    """Text with inline objects marked, to see the spaces on either side of them."""
    s = []
    for el in body(path).iter():
        tag = etree_name(el)
        if tag == 't':
            s.append(el.text or '')
        elif tag in ('footnoteReference', 'drawing', 'sym', 'oMath'):
            s.append('\x00')
    return ''.join(s)


def etree_name(el):
    return el.tag.split('}')[1] if isinstance(el.tag, str) and '}' in el.tag else ''


def tables_fit(orig, fixed):
    b = body(fixed)
    w = section_widths(b)
    return [f'table {round(table_width(t, w.get(t, text_width(b))))} > {w.get(t, text_width(b))}'
            for t in b.iter(q('tbl')) if t.getparent() is b and table_width(t, w.get(t, text_width(b))) > w.get(t, text_width(b)) + 5]


def f1_spaces_beside_objects(orig, fixed):
    a, b = objects_and_spaces(orig), objects_and_spaces(fixed)
    return [] if (a.count(' \x00'), a.count('\x00 ')) == (b.count(' \x00'), b.count('\x00 ')) else ['F1: a space next to an inline object was lost']


def f2_f10_header_and_cells(orig, fixed):
    bad = []
    tr = body(fixed).find('.//w:tbl/w:tr', NS)
    if any((c.get(q('val')) or '').upper() == 'FFFFFF' for c in tr.iter(q('color'))) and not list(tr.iter(q('shd'))):
        bad.append('F2: white header text left on a removed fill')
    left = fix_with(orig, 'c25_cell_left', '--cell', 'left')
    italics = lambda p: len([i for t in body(p).iter(q('tbl')) for i in t.iter(q('i'))])
    if italics(left) < italics(orig):
        bad.append('F10: italics removed from cells')
    inds = lambda p: [attr(x, 'w:pPr/w:ind', 'left') for t in body(p).iter(q('tbl')) for x in t.iter(q('p'))
                      if x.find('w:pPr/w:numPr', NS) is not None]
    if inds(left) != inds(orig):
        bad.append(f'F10: cell list indents changed {inds(orig)} -> {inds(left)}')
    return bad


def f3_adjacent_tables(orig, fixed):
    tags = [etree_name(e) for e in body(fixed)]
    bad = ['F3: two tables became adjacent'] if any(a == b == 'tbl' for a, b in zip(tags, tags[1:])) else []
    return bad + (['F3: the body ends with a table'] if tags[-2:] == ['tbl', 'sectPr'] else [])


def f4_list_levels(orig, fixed):
    lv = {}
    for p in body(fixed).iter(q('p')):
        il = attr(p, 'w:pPr/w:numPr/w:ilvl', 'val')
        if il is not None:
            lv.setdefault(il, set()).add(attr(p, 'w:pPr/w:ind', 'left'))
    return [] if len({tuple(sorted(map(str, v))) for v in lv.values()}) == len(lv) else [f'F4: list levels share an indent {lv}']


def f5_cjk_headings(orig, fixed):
    hs = [p for p in body(fixed).iter(q('p')) if raw_id(p) in ('1', '2', '3')]
    return [f'F5: {text(p)[:20]} got body formatting' for p in hs if attr(p, 'w:pPr/w:ind', 'firstLine') == '720']


def f9_heading_fonts(orig, fixed):
    fonts = lambda path: [attr(p, './/w:rFonts', 'ascii') for p in body(path).iter(q('p')) if (raw_id(p) or '').startswith('Heading')]
    return [] if fonts(orig) == fonts(fixed) else ['F9: heading fonts changed']


def f11_odd_captions(orig, fixed):
    bad = []
    for p in body(fixed).iter(q('p')):
        if re.match(r'(TABLE|Tab\.|Table)\s*\d', text(p)):
            prv = p.getprevious()
            if prv is None or etree_name(prv) != 'tbl':
                bad.append(f'F11: {text(p)[:20]!r} is not below its table')
    return bad


def f15_bookmark_end(orig, fixed):
    n = lambda path: len(list(body(path).iter(q('bookmarkEnd'))))
    return [] if n(orig) == n(fixed) else ['F15: a bookmarkEnd was dropped']


def f16_no_stretched_break(orig, fixed):
    return [f'F16: {text(p)[:20]!r} justified with a kept break' for p in body(fixed).iter(q('p'))
            if p.find('.//w:br', NS) is not None and attr(p, 'w:pPr/w:jc', 'val') == 'both']


def a5_direct_kind(orig, fixed):
    return [] if audit(orig)['kind'] == 'direct' else ['A5: list items made a direct document "styled"']


def a6_pictures(orig, fixed):
    ratio = lambda path: [round(int(e.get('cx')) / int(e.get('cy')), 2) for e in body(path).iter('{%s}extent' % WP)]
    bad = [] if ratio(orig) == ratio(fixed) else [f'A6: picture shapes changed {ratio(orig)} -> {ratio(fixed)}']
    for tc in body(fixed).iter(q('tc')):
        w = attr(tc, 'w:tcPr/w:tcW', 'w')
        for e in tc.iter('{%s}extent' % WP):
            if w and int(e.get('cx')) // 635 > int(float(w)):
                bad.append('A6: a picture is wider than its cell')
    return bad + tables_fit(orig, fixed)


def a7_math_font(orig, fixed):
    f = lambda path: [x.get(q('ascii')) for o in body(path).iter('{%s}oMath' % M) for x in o.iter(q('rFonts'))]
    return [] if f(orig) == f(fixed) else ['A7: equation font changed']


def a8_figure_caption_gap(orig, fixed):
    return [f'A8: {text(p)[:12]!r} gap is on the wrong side' for p in body(fixed).iter(q('p'))
            if text(p).startswith('Figure 1') and (attr(p, 'w:pPr/w:spacing', 'before'), attr(p, 'w:pPr/w:spacing', 'after')) != ('240', '120')]


def a9_uniform_captions(orig, fixed):
    look = lambda path: [(attr(p, 'w:pPr/w:jc', 'val'), attr(p, './/w:rFonts', 'ascii'), p.find('.//w:rPr/w:i', NS) is not None)
                         for p in body(path).iter(q('p')) if text(p).startswith('Table')]
    return [] if look(orig) == look(fixed) else [f'A9: uniform captions restyled {look(orig)} -> {look(fixed)}']


def a11_no_new_empty(orig, fixed):
    n = lambda path: sum(1 for p in body(path) if etree_name(p) == 'p' and is_empty(p) and not is_separator(p))
    return [] if n(fixed) <= n(orig) else ['A11: a new empty paragraph appeared']


def a13_inline_code(orig, fixed):
    n = lambda path: sum(1 for p in body(path).iter(q('p')) if text(p) and is_code(p))
    return [] if n(orig) == n(fixed) else ['A13: paragraphs turned into code']


def a1_verify_exit(orig, fixed):
    scripts = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'scripts')
    r = subprocess.run([sys.executable, os.path.join(scripts, 'verify.py'), orig, orig, '--out-dir',
                        os.path.join(os.path.dirname(fixed), 'self')], capture_output=True, text=True)
    return [] if r.returncode == 1 else ['A1: verify.py passed an unfixed file whose audit fails']


def status(path, *ids):
    got = {c['id']: c['status'] for c in audit(path)['checks']}
    return {i: got[i] for i in ids}


PAGE_IDS = ('table-header-repeat', 'table-row-split', 'caption-split', 'picture-overflow', 'picture-clipped',
            'heading-stranded', 'text-colour')
SIGNAL_IDS = ('caption-numbers', 'caption-refs', 'fake-headings', 'typed-lists', 'markdown-traces', 'broken-refs',
              'toc-stale', 'page-numbers', 'page-setup', 'cjk-punctuation')


def p1_page_breaks(orig, fixed):
    bad = [f'P1: {k} not found in the original' for k, v in status(orig, *PAGE_IDS).items() if v != 'fail']
    b = body(fixed)
    rows = b.find('w:tbl', NS).findall('w:tr', NS)
    marked = [i for i, r in enumerate(rows) if r.find('w:trPr/w:tblHeader', NS) is not None]
    if marked != [0]:
        bad.append(f'P1: rows marked as header {marked}')
    free = [i for i, r in enumerate(rows) if r.find('w:trPr/w:cantSplit', NS) is None]
    if 5 not in free or 1 in free:
        bad.append(f'P1: rows free to break {free}; only a very long row should be')
    colours = [c.get(q('val')) for c in b.iter(q('color'))]
    if 'C00000' not in colours or '374151' in colours or '333333' not in colours:
        bad.append(f'P1: a real colour or a link colour was touched {colours}')
    for p in b.iter(q('p')):
        if p.find('.//w:drawing', NS) is not None and attr(p, 'w:pPr/w:keepNext', 'val') != '1':
            bad.append('P1: a picture can leave its caption behind')
    sizes = lambda path: [round(int(e.get('cx')) / int(e.get('cy')), 2) for e in body(path).iter('{%s}extent' % WP)]
    return bad + ([] if sizes(orig) == sizes(fixed) else ['P1: a picture was squashed'])


def p3_signals(orig, fixed):
    return [f'P3: {k} not reported' for path in (orig, fixed) for k, v in status(path, *SIGNAL_IDS).items() if v != 'warn']


def p4_clean(orig, fixed):
    ids = PAGE_IDS + SIGNAL_IDS + ('picture-align', 'widow-lines', 'table-floating')
    return [f'P4: false alarm {k}' for k, v in status(orig, *ids).items() if v != 'ok']


def p5_headers(orig, fixed):
    got = [sum(1 for r in t.findall('w:tr', NS) if r.find('w:trPr/w:tblHeader', NS) is not None)
           for t in body(fixed).findall('w:tbl', NS)]
    want = [1, 2, 0, 0, 1]  # all rows marked, two-row header, label/value pairs, numbers only, floating
    return [] if got == want else [f'P5: header rows {got}, expected {want}']


def p6_majority(orig, fixed):
    """A file whose choices are uniform keeps its look; the odd paragraph, cell or caption follows the rest."""
    bad = [f'P6: {k} not found in the original' for k, v in
           status(orig, 'para-variants', 'para-after-table', 'caption-format').items() if v == 'ok']
    bad += [f'P6: {k} left {v}' for k, v in
            status(fixed, 'para-variants', 'para-after-table', 'caption-format').items() if v != 'ok']
    b = body(fixed)
    looks = {(attr(p, 'w:pPr/w:jc', 'val'), attr(p, 'w:pPr/w:spacing', 'line')) for p in b.findall('w:p', NS)
             if text(p).startswith(('The survey', 'ChatGPT', 'Most'))}
    if looks != {('left', '300')}:
        bad.append(f'P6: body paragraphs do not follow the majority {looks}')
    sizes = [({s.get(q('val')) for s in rows[0].iter(q('sz'))}, {s.get(q('val')) for r in rows[1:] for s in r.iter(q('sz'))})
             for rows in (t.findall('w:tr', NS) for t in b.findall('w:tbl', NS))]
    if any(s != ({'22'}, {'20'}) for s in sizes):
        bad.append(f'P6: header and body cell sizes {sizes}')
    slanted = [''.join(t.text for t in r.iter(q('t'))) for p in b.findall('w:p', NS) if text(p).startswith('Table')
               for r in p.iter(q('r')) if r.find('w:rPr/w:i', NS) is not None and r.find('w:rPr/w:i', NS).get(q('val')) != '0']
    return bad + ([] if slanted == ['Allegro'] else [f'P6: italic caption text {slanted}'])


def layout_of(path, *starts):
    out = {}
    for p in body(path).iter(q('p')):
        if text(p).startswith(starts):
            pp = p.find('w:pPr', NS)
            out[text(p)[:20]] = [sorted((etree_name(e), k.split('}')[1], v) for k, v in e.attrib.items() if v != '0')
                                 for e in pp if etree_name(e) in ('ind', 'jc', 'spacing')]
    return out


def p7_own_layout(orig, fixed):
    """References, quotations, equations and source lines are laid out differently on purpose."""
    starts = ('Smith', 'Tan', 'Students said', 'The tool', 'y =', 'Source')
    a, b = layout_of(orig, *starts), layout_of(fixed, *starts)
    bad = [f'P7: {k!r} {a[k]} -> {b.get(k)}' for k in a if a[k] != b.get(k)] + ([] if len(a) == 6 else ['P7: probes missing'])
    body_looks = {str(v) for v in layout_of(fixed, 'The survey', 'ChatGPT', 'Most').values()}
    return bad + ([] if len(body_looks) == 1 else [f'P7: body text not even {body_looks}'])


def p9_body_sizes(orig, fixed):
    bad = [f'P9: body-size is {v}, expected {w}' for path, w in ((orig, 'fail'), (fixed, 'ok'))
           for v in status(path, 'body-size').values() if v != w] or ([] if status(orig, 'body-size') else ['P9: no body-size check'])
    got = {t[:6]: s for t, s in ((text(r), attr(r, 'w:rPr/w:sz', 'val')) for r in body(fixed).iter(q('r')))}
    want = {'The su': '24', 'ChatGP': '24', 'Most s': '24', '2': '16', 'Main p': '32'}
    return bad + [f'P9: {k!r} is {got.get(k)}, expected {v}' for k, v in want.items() if got.get(k) != v]


def p10_cjk(orig, fixed):
    bad = [f'P10: false alarm {k}' for path in (orig, fixed)
           for k, v in status(path, 'caption-numbers', 'caption-refs').items() if v != 'ok']
    inds = [attr(p, 'w:pPr/w:ind', 'firstLineChars') for p in body(fixed).iter(q('p')) if text(p).startswith(('本次', '多数', '只有'))]
    return bad + ([] if inds == ['200'] * 3 else [f'P10: two-character indents {inds}'])


def hangs(path, *starts):
    return {text(p)[:5]: (attr(p, 'w:pPr/w:ind', 'left') or '0', attr(p, 'w:pPr/w:ind', 'hanging') or '0', attr(p, 'w:pPr/w:spacing', 'line'))
            for p in body(path).iter(q('p')) if text(p).startswith(starts)}


def p11_references(orig, fixed):
    """Author-date entries under References get the APA hanging indent; the note between them does not."""
    bad = [f'P11: reference-indent is {v}, expected {w}' for path, w in ((orig, 'fail'), (fixed, 'ok'))
           for v in [status(path, 'reference-indent').get('reference-indent')] if v != w]
    got = hangs(fixed, 'Smith', 'Tan', 'Campus', '林', 'This', 'The survey')
    want = {k: ('720', '720', '360') if k[:4] in ('Smit', 'Tan,', 'Camp', '林小明（') else ('0', '0', '360') for k in got}
    return bad + ([] if got == want and len(got) == 6 else [f'P11: {got}'])


def p12_references(orig, fixed):
    """Entries that hang already show how the rest should look."""
    got = hangs(fixed, 'Smith', 'Tan', 'Campus')
    return [] if set(got.values()) == {('567', '567', '240')} and len(got) == 3 else [f'P12: {got}']


def p13_references(orig, fixed):
    got = hangs(fixed, '[1]', '[2]')
    return ([] if {v[1] for v in got.values()} == {'0'} else [f'P13: numbered entries got a hanging indent {got}']) + \
        [f'P13: false alarm {v}' for v in status(orig, 'reference-indent').values() if v != 'ok']


def p14_between_tables(orig, fixed):
    """A caption between two tables belongs to the side the other captions use, and two tables never touch
    (Word would join them)."""
    def order(path):
        return ['T' if e.tag == q('tbl') else text(e)[:7] or '-' for e in body(path) if e.tag in (q('tbl'), q('p'))]
    bad = [] if order(fixed) == order(orig) else [f'P14: order {order(orig)} -> {order(fixed)}']
    for side in ('above', 'below'):  # Table 2 forced away from between the tables
        two = fix_with(orig, 'p14_' + side, '--caption', side)
        seq = order(two)
        if any(x == y == 'T' for x, y in zip(seq, seq[1:])):
            bad.append(f'P14: two tables touch {seq}')
        t = seq.index('Table 2')
        if side == 'above' and seq[t - 1:t + 4] != ['ChatGPT', 'Table 2', 'T', '-', 'T']:
            bad.append(f'P14: Table 2 went to the wrong table {seq}')
    return bad


EXPECT = {
    'p14_caption_between_tables': p14_between_tables,
    'p11_references_flat': p11_references,
    'p12_references_partly': p12_references,
    'p13_references_numbered': p13_references,
    'p07_own_layout_uniform': p7_own_layout,
    'p08_own_layout_mixed': p7_own_layout,
    'p09_body_sizes': p9_body_sizes,
    'p10_cjk_numbers_indent': p10_cjk,
    'p06_follow_the_majority': p6_majority,
    'p01_page_breaks_direct': p1_page_breaks,
    'p02_page_breaks_styled': p1_page_breaks,
    'p03_signals': p3_signals,
    'p04_clean': p4_clean,
    'p05_table_headers': p5_headers,
    'c24_inline_objects_spaces': f1_spaces_beside_objects,
    'c09_equations': f1_spaces_beside_objects,
    'c25_white_header_cell_lists': f2_f10_header_and_cells,
    'c16_adjacent_tables': f3_adjacent_tables,
    'c04_multilevel_lists': f4_list_levels,
    '17_direct_multilevel_rtl_cjk': f4_list_levels,
    'c06_cjk_chinese': f5_cjk_headings,
    'c21_stale_grid_widths': tables_fit,
    'c03_notes_comments_sdt': tables_fit,
    'c01_vmerge_pct': tables_fit,
    '01_vmerge_pct_auto_table': tables_fit,
    'c17_heading_fonts': f9_heading_fonts,
    'c11_captions_odd': f11_odd_captions,
    'c28_bookmark_end_empty_para': f15_bookmark_end,
    '18_bookmark_end_empty_para': f15_bookmark_end,
    'c14_no_tables_traces': f16_no_stretched_break,
    '04_multilevel_list_rtl_cjk': a5_direct_kind,
    '06_inline_image_in_table': a6_pictures,
    '07_equations_omath': a7_math_font,
    '09_odd_captions_seq': a8_figure_caption_gap,
    '10_uniform_convention': a9_uniform_captions,
    '14_styled_mode_mixed_tables': a11_no_new_empty,
    '13_heading_traces_and_inline_code': a13_inline_code,
    '19_heading_traces_clean': a1_verify_exit,
}
