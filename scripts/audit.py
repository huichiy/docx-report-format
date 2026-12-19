"""Read-only format audit of a report .docx.

usage: python3 audit.py report.docx [--json]
Prints one row per check in checks.md (id, status, detail) and the document's current
choices (caption side, paragraph indent, cell alignment) with whether each is uniform.
"""
import argparse, collections, json, re, sys

from docxlib import (NS, NUMERIC, q, load, text, style, is_heading, is_code, is_list, is_caption,
                     is_table_caption, is_layout_table, is_empty, text_width, body_start,
                     table_width, doc_kind, has_drawing)

CONNECTORS = ['Furthermore', 'Moreover', 'In addition', 'Additionally', 'Overall', 'In conclusion',
              'It is worth noting', 'Notably', 'Firstly', 'Secondly', 'Lastly', 'However']


def ppr_sig(p):
    pp = p.find('w:pPr', NS)
    def g(path, attr):
        el = pp.find(path, NS) if pp is not None else None
        v = el.get(q(attr)) if el is not None else None
        return str(round(float(v))) if v not in (None, '') and re.fullmatch(r'-?[\d.]+', v) else v
    return (g('w:jc', 'val'), g('w:ind', 'left'), g('w:ind', 'firstLine'), g('w:spacing', 'after'),
            g('w:spacing', 'line'))


def run_sig(p):
    sizes, bold = set(), set()
    for r in p.findall('.//w:r', NS):
        rp = r.find('w:rPr', NS)
        s = rp.find('w:sz', NS) if rp is not None else None
        b = rp.find('w:b', NS) if rp is not None else None
        sizes.add(s.get(q('val')) if s is not None else None)
        bold.add(b is not None and b.get(q('val')) not in ('0', 'false'))
    return tuple(sorted(map(str, sizes))), tuple(sorted(bold))


def caption_side(cap):
    def neighbour(step):
        el = cap.getnext() if step > 0 else cap.getprevious()
        while el is not None and el.tag == q('p') and is_empty(el):
            el = el.getnext() if step > 0 else el.getprevious()
        return el
    nxt, prv = neighbour(1), neighbour(-1)
    next_is_tbl = nxt is not None and nxt.tag == q('tbl') and not is_layout_table(nxt)
    prev_is_tbl = prv is not None and prv.tag == q('tbl') and not is_layout_table(prv)
    if next_is_tbl and prev_is_tbl:
        # caption between two tables: it belongs below the first one when the second
        # table carries its own caption underneath
        after = nxt.getnext()
        while after is not None and after.tag == q('p') and is_empty(after):
            after = after.getnext()
        if after is not None and after.tag == q('p') and is_table_caption(after):
            return 'below', prv
        return 'above', nxt
    if next_is_tbl:
        return 'above', nxt
    if prev_is_tbl:
        return 'below', prv
    return 'none', None


def audit(path):
    z, doc = load(path)
    body = doc.find('w:body', NS)
    kind = doc_kind(body)
    textw = text_width(body)
    kids = list(body)
    region = kids[body_start(body):]
    tables = [k for k in region if k.tag == q('tbl')]
    data_tables = [t for t in tables if not is_layout_table(t)]
    paras = [k for k in region if k.tag == q('p')]
    body_paras = [p for p in paras if text(p) and not is_heading(p) and not is_caption(p)
                  and not is_code(p) and not is_list(p)]
    rows = []

    def add(cid, bad, detail, warn=False):
        rows.append({'id': cid, 'status': ('warn' if warn else 'fail') if bad else 'ok', 'detail': detail})

    # tables
    over = [f'{round(table_width(t))}>{textw}' for t in tables if table_width(t) > textw + 5]
    add('table-overflow', over, f'{len(over)}/{len(tables)} tables wider than text width {textw} twips' + (f': {over[:5]}' if over else ''))
    shaded = sum(1 for t in data_tables if any(s.get(q('fill'), 'auto').lower() not in ('auto', 'ffffff')
                                               for s in t.iter(q('shd'))))
    add('table-shading', shaded, f'{shaded} tables with coloured fills')
    cell_jc = collections.Counter()
    follows_mixed = True  # numbers centred, text left: the 'mixed' rule
    for t in data_tables:
        for tr in t.findall('w:tr', NS)[1:]:
            for tc in tr.findall('w:tc', NS):
                want = 'center' if NUMERIC.fullmatch(text(tc)) else 'left'
                for p in tc.findall('w:p', NS):
                    j = p.find('w:pPr/w:jc', NS)
                    got = j.get(q('val')) if j is not None else 'inherit'
                    cell_jc[got] += 1
                    follows_mixed &= got == want
    explicit = {k: v for k, v in cell_jc.items() if k != 'inherit'}
    is_mixed_rule = len(explicit) > 1 and follows_mixed
    add('table-cell-align', len(explicit) > 1 and not is_mixed_rule,
        f'body-cell alignment counts {dict(cell_jc)}' + (' (follows the mixed rule)' if is_mixed_rule else ''))
    colours = {b.get(q('color'), 'auto') for t in data_tables for b in t.iter()
               if b.getparent() is not None and b.getparent().tag in (q('tcBorders'), q('tblBorders'))
               and b.get(q('val')) not in ('nil', 'none')}
    add('table-borders', len(colours) > 1, f'border colours {sorted(colours)}')
    sizes = collections.Counter(s.get(q('val')) for t in data_tables for s in t.iter(q('sz'))
                                if s.getparent().tag == q('rPr'))
    add('table-font-size', len(sizes) > 1, f'table run sizes (half-points) {dict(sizes)}', warn=True)
    framed = sum(1 for t in tables if is_layout_table(t) and any(
        b.get(q('val')) not in ('nil', 'none') for b in t.iter() if b.getparent() is not None
        and b.getparent().tag == q('tblBorders')))
    add('layout-table-borders', framed, f'{framed} image-layout tables with visible borders')

    # captions
    caps = [p for p in paras if is_table_caption(p)]
    sides = collections.Counter(caption_side(c)[0] for c in caps)
    add('caption-position', len([s for s in sides if s != 'none']) > 1,
        f'table captions {dict(sides)}')
    all_caps = [p for p in paras if is_caption(p)]
    if kind == 'styled':
        sigs = collections.Counter(style(p) for p in all_caps)
    else:
        sigs = collections.Counter((ppr_sig(p)[0],) + run_sig(p) for p in all_caps)
    add('caption-format', len(sigs) > (2 if kind == 'styled' else 1), f'{len(sigs)} caption formats {dict(sigs) if kind == "styled" else ""}')

    # paragraphs
    if kind == 'styled':
        overrides = sum(1 for p in body_paras if p.find('w:pPr/w:ind', NS) is not None
                        or p.find('w:pPr/w:spacing', NS) is not None or p.find('w:pPr/w:jc', NS) is not None)
        add('para-variants', overrides, f'{overrides}/{len(body_paras)} body paragraphs override their style', warn=True)
    else:
        variants = collections.Counter(ppr_sig(p) for p in body_paras)
        add('para-variants', len(variants) > 1, f'{len(variants)} body formats (jc, left, firstLine, after, line): {variants.most_common(4)}')
    empties = sum(1 for p in paras if is_empty(p))
    add('empty-paras', empties, f'{empties} empty paragraphs after the first heading', warn=kind == 'styled')
    lists = collections.Counter(ppr_sig(p)[1] for p in paras if is_list(p) and text(p))
    add('list-indent', kind == 'direct' and len(lists) > 1, f'list left indents {dict(lists)}')
    heads = sum(1 for p in paras if is_heading(p) and (p.find('w:pPr/w:spacing', NS) is not None
                                                      or p.find('w:pPr/w:jc', NS) is not None))
    add('heading-overrides', heads, f'{heads} headings with direct spacing/alignment', warn=kind == 'styled')
    tight = sum(1 for p in body_paras if p.getprevious() is not None and p.getprevious().tag == q('tbl')
                and (ppr_sig(p)[3] is not None) and (p.find('w:pPr/w:spacing', NS) is None
                or p.find('w:pPr/w:spacing', NS).get(q('before')) in (None, '0')))
    add('para-after-table', kind == 'direct' and tight, f'{tight} paragraphs sit directly under a table with no space', warn=True)
    fonts = collections.Counter(f.get(q('ascii')) for p in body_paras for f in p.iter(q('rFonts')) if f.get(q('ascii')))
    add('fonts', len(fonts) > 1, f'body fonts {dict(fonts)}')

    # pasted-content traces
    soft = [text(p)[:50] for p in region for p in ([p] if p.tag == q('p') else p.iter(q('p')))
            if any(b.get(q('type')) in (None, 'textWrapping') for b in p.iter(q('br'))) and not is_code(p)]
    add('soft-breaks', soft, f'{len(soft)} paragraphs with manual line breaks' + (f': {soft[:3]}' if soft else ''))
    fills = sum(1 for p in paras for s in p.iter(q('shd')) if s.get(q('fill'), 'auto').lower() not in ('auto',))
    add('paragraph-shading', fills, f'{fills} paragraph/run fills outside tables (white background shows in eye-care mode)')
    hl = sum(1 for _ in body.iter(q('highlight')))
    add('highlight', hl, f'{hl} highlighted runs (whole document, cover included)')
    doubles = [text(p)[:50] for p in body_paras + [p for p in paras if is_list(p)] if re.search(r'\S {2,}\S', ''.join(p.itertext()))]
    add('double-spaces', doubles, f'{len(doubles)} body paragraphs with runs of spaces' + (f': {doubles[:3]}' if doubles else ''))
    edges = sum(1 for p in body_paras if ''.join(p.itertext()) != ''.join(p.itertext()).strip())
    add('edge-spaces', edges, f'{edges} body paragraphs with leading/trailing spaces', warn=True)

    # writing signals: report only
    words = ' '.join(text(p) for p in body_paras)
    conn = {c: len(re.findall(r'\b' + c + r'\b', words)) for c in CONNECTORS}
    conn = {k: v for k, v in conn.items() if v}
    add('connectors', sum(conn.values()) > 5, f'template connectors {conn or "none"} (report only)', warn=True)

    # choices
    cell_major = max(explicit, key=explicit.get) if explicit else 'inherit'
    indents = collections.Counter('indent' if (ppr_sig(p)[2] or '0') not in ('0', None) else 'block' for p in body_paras)
    choices = {
        'caption': {'counts': {k: v for k, v in sides.items() if k != 'none'},
                    'uniform': len([s for s in sides if s != 'none']) == 1},
        'para': {'counts': dict(indents), 'uniform': len(indents) == 1},
        'cell': {'counts': explicit, 'uniform': len(explicit) <= 1 or is_mixed_rule,
                 'majority': 'mixed' if is_mixed_rule else cell_major},
    }
    return {'file': path, 'kind': kind, 'text_width': textw, 'tables': len(tables),
            'checks': rows, 'choices': choices}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx'); ap.add_argument('--json', action='store_true')
    a = ap.parse_args()
    r = audit(a.docx)
    if a.json:
        json.dump(r, sys.stdout, ensure_ascii=False, indent=1); print(); return
    mark = {'ok': '✅', 'fail': '❌', 'warn': '⚠️'}
    print(f"{r['file']}\nkind={r['kind']}  text width={r['text_width']} twips  tables={r['tables']}\n")
    for i, c in enumerate(r['checks'], 1):
        print(f"{i:2d} {mark[c['status']]} {c['id']:20s} {c['detail']}")
    print('\nchoices (uniform → follow the file):')
    for k, v in r['choices'].items():
        print(f"  {k:8s} uniform={v['uniform']!s:5s} {v['counts']}")


if __name__ == '__main__':
    main()
