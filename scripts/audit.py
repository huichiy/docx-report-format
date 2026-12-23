"""Read-only format audit of a report .docx.

usage: python3 audit.py report.docx [--json]
Prints one row per check in checks.md (id, status, detail) and the document's current
choices (caption side, paragraph indent, cell alignment) with whether each is uniform.
"""
import argparse, collections, json, re, sys

from docxlib import (NS, M, INLINE_OBJECTS, CODE_FONTS, NUMERIC, q, load, text, style, is_heading, is_code, is_list, is_caption,
                     is_table_caption, is_layout_table, is_empty, is_toc, section_widths, text_width,
                     body_start, table_width, table_indent, block_tables, doc_kind, soft_breaks, caption_target,
                     text_segments, is_separator, in_text_box, visible_borders)

import layout, signals

CONNECTORS = ['Furthermore', 'Moreover', 'In addition', 'Additionally', 'Overall', 'In conclusion',
              'It is worth noting', 'Notably', 'Firstly', 'Secondly', 'Lastly', 'However']


def ppr_sig(p):
    pp = p.find('w:pPr', NS)
    def g(path, attr):
        el = pp.find(path, NS) if pp is not None else None
        v = el.get(q(attr)) if el is not None else None
        return str(round(float(v))) if v not in (None, '') and re.fullmatch(r'-?[\d.]+', v) else v
    chars = g('w:ind', 'firstLineChars')  # an indent counted in characters wins over one in twips
    first = f'{int(chars) / 100:g} characters' if chars and chars.isdigit() and chars != '0' else g('w:ind', 'firstLine')
    return (g('w:jc', 'val'), g('w:ind', 'left'), first, g('w:spacing', 'after'),
            g('w:spacing', 'line'))


def run_sig(p):
    """(sizes, bold, slanted) of a paragraph's runs. Slanted means all of the text is italic: one
    italic word is emphasis, not a look."""
    sizes, bold, italic = set(), set(), set()
    for r in p.findall('.//w:r', NS):
        rp = r.find('w:rPr', NS)
        s = rp.find('w:sz', NS) if rp is not None else None
        b = rp.find('w:b', NS) if rp is not None else None
        sizes.add(s.get(q('val')) if s is not None else None)
        bold.add(b is not None and b.get(q('val')) not in ('0', 'false'))
        i = rp.find('w:i', NS) if rp is not None else None
        if text(r).strip():
            italic.add(i is not None and i.get(q('val')) not in ('0', 'false'))
    return tuple(sorted(map(str, sizes))), tuple(sorted(bold)), italic == {True}


def border_colour(b):
    c = (b.get(q('color')) or 'auto').upper()
    return '000000' if c == 'AUTO' else c  # 'auto' renders black


def audit(path):
    z, doc = load(path)
    body = doc.find('w:body', NS)
    kind = doc_kind(body)
    textw = text_width(body)
    widths = section_widths(body)
    kids = list(body)
    start = body_start(body)
    region = kids[start:]
    tables = list(block_tables(region))
    data_tables = [t for t in tables if not is_layout_table(t)]
    paras = [k for k in region if k.tag == q('p')]
    all_paras = [p for p in body.iter(q('p'))]
    body_paras = [p for p in paras if text(p) and not is_heading(p) and not is_caption(p)
                  and not is_code(p) and not is_list(p) and not is_toc(p)]
    rows = []

    def add(cid, bad, detail, warn=False):
        rows.append({'id': cid, 'status': ('warn' if warn else 'fail') if bad else 'ok', 'detail': detail})

    # tables (each against the text width of its own section)
    def right_edge(t):
        return table_width(t, widths.get(t, textw)) + table_indent(t)
    over = [f'{round(right_edge(t))}>{widths.get(t, textw)}' for t in tables if right_edge(t) > widths.get(t, textw) + 5]
    add('table-overflow', over, f'{len(over)}/{len(tables)} tables wider than their section text width' + (f': {over[:5]}' if over else ''))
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
    colours = {border_colour(b) for t in data_tables for b in t.iter()
               if b.getparent() is not None and b.getparent().tag in (q('tcBorders'), q('tblBorders'))
               and b.get(q('val')) not in ('nil', 'none')}
    add('table-borders', len(colours) > 1, f'border colours {sorted(colours)} (auto = 000000)')
    sizes = collections.Counter(s.get(q('val')) for t in data_tables for s in t.iter(q('sz'))
                                if s.getparent().tag == q('rPr'))
    add('table-font-size', len(sizes) > 1, f'table run sizes (half-points) {dict(sizes)}', warn=True)
    framed = sum(1 for t in tables if is_layout_table(t) and visible_borders(t))
    add('layout-table-borders', framed, f'{framed} image-layout tables with visible borders')

    broken_headers = sum(1 for t in data_tables if layout.header_not_repeating(t))
    add('table-header-repeat', broken_headers, f'{broken_headers} tables whose header row does not repeat on the next page')
    splitting = sum(len(layout.splitting_rows(t)) for t in data_tables)
    add('table-row-split', splitting, f'{splitting} table rows can be cut in half by a page end')
    floating = sum(1 for t in tables if t.find('w:tblPr/w:tblpPr', NS) is not None)
    add('table-floating', floating, f'{floating} tables with text wrapped around them (their header cannot repeat and the caption can drift away)', warn=True)

    # captions
    caps = [p for p in paras if is_table_caption(p)]
    sides = collections.Counter(caption_target(c)[1] for c in caps)
    add('caption-position', len([s for s in sides if s != 'none']) > 1, f'table captions {dict(sides)}')
    all_caps = [p for p in paras if is_caption(p)]
    if kind == 'styled':
        sigs = collections.Counter(style(p) for p in all_caps)
    else:
        sigs = collections.Counter((ppr_sig(p)[0],) + run_sig(p) for p in all_caps)
    add('caption-format', len(sigs) > (2 if kind == 'styled' else 1),
        f'{len(sigs)} caption formats {dict(sigs) if kind == "styled" else ""}')

    cut = layout.split_captions(paras)
    add('caption-split', cut, f'{len(cut)} places where a caption can land on another page than its table or picture')
    numbers = signals.numbering_problems(all_caps)
    add('caption-numbers', numbers, f'{len(numbers)} caption numbering problems' + (f': {numbers[:4]}' if numbers else ''), warn=True)
    silent, unknown = signals.reference_problems(all_caps, body_paras + [p for p in paras if is_list(p)])
    add('caption-refs', silent or unknown, f'never mentioned in the text: {silent[:8] or "none"}; mentioned but no such caption: {unknown[:8] or "none"}', warn=True)

    # pictures
    wide = layout.wide_pictures(paras, widths, textw)
    add('picture-overflow', wide, f'{len(wide)} pictures wider than the text area')
    table_paras = [p for t in tables for p in t.iter(q('p'))]
    clipped = layout.clipped_pictures(paras + table_paras)
    add('picture-clipped', clipped, f'{len(clipped)} pictures cut to a strip by an exact line height')
    aligned = {k: len(v) for k, v in layout.picture_alignments(paras).items()}
    add('picture-align', len(aligned) > 1, f'alignment of pictures on their own line {aligned}', warn=kind == 'styled')

    # paragraphs
    special, flat = layout.own_layout(paras), layout.references(paras)[1]
    add('reference-indent', flat, f'{len(flat)} reference entries without a hanging indent' + (f': {[text(p)[:30] for p in flat[:3]]}' if flat else ''), warn=kind == 'styled')
    special |= set(flat)
    if kind == 'styled':
        overrides = sum(1 for p in body_paras if p.find('w:pPr/w:ind', NS) is not None
                        or p.find('w:pPr/w:spacing', NS) is not None or p.find('w:pPr/w:jc', NS) is not None)
        add('para-variants', overrides, f'{overrides}/{len(body_paras)} body paragraphs override their style', warn=True)
    else:  # a paragraph that keeps a manual break is left-aligned on purpose (see fix.py)
        variants = collections.Counter(ppr_sig(p) for p in body_paras if p not in special and not any(soft_breaks(p)))
        add('para-variants', len(variants) > 1, f'{len(variants)} body formats (jc, left, firstLine, after, line): {variants.most_common(4)}'
            + (f'; {len(special)} references, quotations, equations or source lines keep their own' if special else ''))
    main, odd = layout.odd_sizes(paras)
    add('body-size', odd, f'{len(odd)} runs of body text in another size than the main one ({int(main or 20) / 2:g} pt): '
        f'{sorted({int(s) / 2 for _, s in odd})}', warn=kind == 'styled')
    empties = sum(1 for p in paras if is_empty(p) and not is_separator(p))
    add('empty-paras', empties, f'{empties} empty paragraphs in the body', warn=kind == 'styled')
    def level(p):
        lv = p.find('w:pPr/w:numPr/w:ilvl', NS)
        return lv.get(q('val')) if lv is not None else '0'
    lists = collections.defaultdict(collections.Counter)  # nesting level → left indents
    for p in paras:
        if is_list(p) and text(p):
            lists[level(p)][ppr_sig(p)[1]] += 1
    add('list-indent', kind == 'direct' and any(len(c) > 1 for c in lists.values()),
        f'list left indents per level {({k: dict(v) for k, v in sorted(lists.items())})}')
    heads = sum(1 for p in paras if is_heading(p) and (p.find('w:pPr/w:spacing', NS) is not None
                                                      or p.find('w:pPr/w:jc', NS) is not None))
    add('heading-overrides', heads, f'{heads} headings with direct spacing/alignment', warn=kind == 'styled')
    loose = [text(p)[:50] for p in layout.loose_headings(paras)]
    add('heading-stranded', loose, f'{len(loose)} headings can be left alone at the bottom of a page' + (f': {loose[:3]}' if loose else ''))
    widows = len(layout.no_widow_control(body_paras))
    add('widow-lines', widows, f'{widows} body paragraphs can leave a single line on a page', warn=kind == 'styled')
    fake = signals.fake_headings(body_paras)
    add('fake-headings', fake, f'{len(fake)} bold lines that look like headings but carry no heading style' + (f': {fake[:3]}' if fake else ''), warn=True)
    typed = signals.typed_lists(body_paras)
    add('typed-lists', typed, f'{len(typed)} list items with the bullet or number typed as text' + (f': {[t[:30] for t in typed[:3]]}' if typed else ''), warn=True)
    tight = sum(1 for p in body_paras if p.getprevious() is not None and p.getprevious().tag == q('tbl')
                and (p.find('w:pPr/w:spacing', NS) is None
                     or p.find('w:pPr/w:spacing', NS).get(q('before')) in (None, '0')))
    add('para-after-table', kind == 'direct' and tight, f'{tight} paragraphs sit directly under a table with no space', warn=True)
    font_ps = [p for p in paras if text(p) and not (is_heading(p) or is_caption(p) or is_toc(p) or is_code(p))]
    fonts = collections.Counter()
    for p in font_ps:
        for r in p.iter(q('r')):
            if not ''.join(t.text or '' for t in r.findall('w:t', NS)).strip():
                continue
            f = r.find('w:rPr/w:rFonts', NS)
            name = f.get(q('ascii')) if f is not None else None
            if name in CODE_FONTS:
                continue
            fonts[name or 'style'] += 1
    if kind == 'styled':  # text follows its style; a run naming its own font is pasted in
        odd = {k: v for k, v in fonts.items() if k != 'style'}
        add('fonts', odd, f'runs with their own font {odd} among {fonts.get("style", 0)} following the style', warn=True)
    else:
        named = {k: v for k, v in fonts.items() if k != 'style'}
        add('fonts', len(named) > 1, f'body fonts {named}')

    # pasted-content traces (body paragraphs and table cells; code is left as written)
    region_set, table_set = set(region) | {t for t in tables}, set(tables)
    scope = [p for p in all_paras if p in region_set or any(a in table_set for a in p.iterancestors(q('tbl')))]
    scope = [p for p in scope if not is_code(p)]
    fixable = [text(p)[:50] for p in scope if soft_breaks(p)[0]]
    kept = [text(p)[:50] for p in scope if soft_breaks(p)[1] and not soft_breaks(p)[0]]
    add('soft-breaks', fixable or kept, f'{len(fixable)} paragraphs with manual line breaks' + (f': {fixable[:3]}' if fixable else '')
        + (f'; {len(kept)} left in links, fields or list items' if kept else ''), warn=not fixable)
    fills = sum(1 for p in paras if not is_code(p) for s in p.iter(q('shd'))
                if s.get(q('fill'), 'auto').lower() != 'auto' and not in_text_box(s))  # text boxes: out of scope
    add('paragraph-shading', fills, f'{fills} paragraph/run fills outside tables and code (white background shows in eye-care mode)')
    hl = sum(1 for _ in body.iter(q('highlight')))
    add('highlight', hl, f'{hl} highlighted runs (whole document, cover included)')
    doubles = [text(p)[:50] for p in body_paras + [p for p in paras if is_list(p)]
               if any(re.search(r'\S {2,}\S', s) for s in text_segments(p))]
    add('double-spaces', doubles, f'{len(doubles)} body paragraphs with runs of spaces' + (f': {doubles[:3]}' if doubles else ''))
    def raw(p):  # equations and inline objects count, so a space before one is not at the edge
        return ''.join(e.text or '' if e.tag == q('t') else '\ufffc'
                       for e in p.iter(q('t'), '{%s}oMath' % M, *map(q, INLINE_OBJECTS)))
    edges = sum(1 for p in body_paras if raw(p) != raw(p).strip())
    add('edge-spaces', edges, f'{edges} body paragraphs with leading/trailing spaces', warn=True)

    grey, coloured = layout.coloured_runs([p for p in scope if not is_caption(p)])
    seen = sorted({c.get(q('val')).upper() for c in grey + coloured})
    add('text-colour', grey or coloured, f'{len(grey)} runs in dark grey instead of black, {len(coloured)} in another colour {seen[:6]}', warn=not grey)
    marks = signals.markdown_traces(scope)
    add('markdown-traces', marks, f'{len(marks)} paragraphs with Markdown or chatbot marks left in the text' + (f': {[m[:40] for m in marks[:3]]}' if marks else ''), warn=True)

    # document-wide: report only
    shown, dangling = signals.broken_references(body)
    add('broken-refs', shown or dangling, f'{len(shown)} error messages printed in the text, {len(dangling)} cross-references to a missing bookmark'
        + (f': {(shown + dangling)[:4]}' if shown or dangling else ''), warn=True)
    absent = signals.missing_from_toc(body)
    add('toc-stale', absent, 'no table of contents' if absent is None else f'{len(absent)} headings missing from the table of contents'
        + (f': {[a[:40] for a in absent[:3]]}' if absent else ''), warn=True)
    long_doc = sum(len(text(p)) for p in body_paras) > 5000
    numbered = signals.has_page_numbers(z)
    add('page-numbers', long_doc and not numbered, 'page number field ' + ('found' if numbered else 'not found in any header or footer'), warn=True)
    papers, margins = signals.page_setups(body)
    add('page-setup', len(papers) > 1 or len(margins) > 1, f'{len(papers)} paper sizes and {len(margins)} margin sets (points)'
        + (f': {sorted(papers)} {sorted(margins)}' if len(papers) > 1 or len(margins) > 1 else ''), warn=True)
    half = signals.half_width_punctuation(body_paras)
    add('cjk-punctuation', half, f'{len(half)} English punctuation marks in Chinese text' + (f': {half[:5]}' if half else ''), warn=True)

    # writing signals: report only
    words = ' '.join(text(p) for p in body_paras)
    conn = {c: len(re.findall(r'\b' + c + r'\b', words)) for c in CONNECTORS}
    conn = {k: v for k, v in conn.items() if v}
    add('connectors', sum(conn.values()) > 5, f'template connectors {conn or "none"} (report only)', warn=True)

    # choices
    cell_major = max(explicit, key=explicit.get) if explicit else 'inherit'
    indents = collections.Counter('indent' if (ppr_sig(p)[2] or '0') not in ('0', None) else 'block' for p in body_paras if p not in special)
    choices = {
        'caption': {'counts': {k: v for k, v in sides.items() if k != 'none'},
                    'uniform': len([s for s in sides if s != 'none']) == 1},
        'para': {'counts': dict(indents), 'uniform': len(indents) <= 1},
        'cell': {'counts': explicit, 'uniform': len(explicit) <= 1 or is_mixed_rule,
                 'majority': 'mixed' if is_mixed_rule else cell_major},
    }
    first = kids[start] if kids else None
    return {'file': path, 'kind': kind, 'text_width': textw, 'tables': len(tables),
            'body_starts_at': (text(first)[:60] if first is not None else '') or '(element %d)' % start,
            'checks': rows, 'choices': choices}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx'); ap.add_argument('--json', action='store_true')
    a = ap.parse_args()
    r = audit(a.docx)
    if a.json:
        json.dump(r, sys.stdout, ensure_ascii=False, indent=1); print(); return
    mark = {'ok': '✅', 'fail': '❌', 'warn': '⚠️'}
    print(f"{r['file']}\nkind={r['kind']}  text width={r['text_width']} twips  tables={r['tables']}"
          f"\nbody starts at: {r['body_starts_at']!r} (everything above is treated as the cover)\n")
    for i, c in enumerate(r['checks'], 1):
        print(f"{i:2d} {mark[c['status']]} {c['id']:20s} {c['detail']}")
    print('\nchoices (uniform → follow the file):')
    for k, v in r['choices'].items():
        print(f"  {k:8s} uniform={v['uniform']!s:5s} {v['counts']}")


if __name__ == '__main__':
    main()
