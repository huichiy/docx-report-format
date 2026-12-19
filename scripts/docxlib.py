"""Shared helpers for the docx-report-format scripts (lxml on word/document.xml)."""
import re
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W}
CODE_FONTS = {'Courier New', 'Courier', 'Consolas', 'Menlo', 'Monaco', 'Source Code Pro', 'Fira Code'}
# "Table 3.2: …", "Table 3.2.1 – …", "Figure D.1. …". A period counts only when a space follows and
# the number is read whole, so "Table 2.1 lists …" in running text is not a caption.
_NUM = r'\s+(?:[A-Z]|\d+)(?:\.\d+)*(?![.\d]*\d)'
_SEP = r'\s*(?::|\.(?=\s)|[–—-])\s*\S'
CAPTION_TEXT = re.compile(r'(?:Table|Figure)' + _NUM + _SEP)
TABLE_CAPTION_TEXT = re.compile(r'Table' + _NUM + _SEP)
# "Table 4.2 Summary statistics" (no separator): only trusted next to a table, see is_table_caption
LOOSE_TABLE_CAPTION = re.compile(r'Table' + _NUM + r'\s+[A-Z(]')
NUMERIC = re.compile(r'[\d\s.,%()+\-–—=<>≤≥/:±]*\d[\d\s.,%()+\-–—=<>≤≥/:±]*|[—–-]?')
DEFAULT_PAGE = (11906, 1440, 1440)  # A4 width, left and right margin, when a section leaves them out
NOT_EMPTY = ('drawing', 'pict', 'object', 'sym', 'bookmarkStart', 'footnoteReference', 'endnoteReference',
             'commentReference', 'fldSimple', 'fldChar', 'sdt', 'sectPr', 'ins', 'del', 'moveFrom', 'moveTo')


def q(tag):
    return '{%s}%s' % (W, tag)


def load(path):
    z = zipfile.ZipFile(path)
    return z, etree.fromstring(z.read('word/document.xml'))


def text(el):
    """Visible text: w:t only (field codes, deleted text and math are not part of it)."""
    return ''.join(t.text or '' for t in el.iter(q('t'))).strip()


def style(p):
    st = p.find('w:pPr/w:pStyle', NS)
    return st.get(q('val')) if st is not None else None


def is_heading(p):
    """Any heading-like paragraph that formatting should leave to its style (Title included)."""
    st = style(p)
    return bool(st) and re.match(r'(Heading|Title|Subtitle)', st) is not None


def is_section_heading(p):
    """A numbered-section heading (Heading1, Heading 2, …): where the report body begins."""
    st = style(p) or ''
    return re.match(r'Heading\s?\d', st) is not None


def is_toc(p):
    st = (style(p) or '').lower()
    return st.startswith('toc') or st.startswith('tableof')


def run_font(r):
    f = r.find('w:rPr/w:rFonts', NS)
    return f.get(q('ascii')) if f is not None else None


def is_code(p):
    """Code / console output: most of the visible text is in a monospace font."""
    total = code = 0
    for r in p.iter(q('r')):
        n = sum(len(t.text or '') for t in r.findall('w:t', NS))
        total += n
        if run_font(r) in CODE_FONTS:
            code += n or 1
    if total == 0:  # blank line inside a code block: code font on the runs or the paragraph mark,
        mark = p.find('w:pPr/w:rPr/w:rFonts', NS)  # or code on both sides
        if code > 0 or (mark is not None and mark.get(q('ascii')) in CODE_FONTS):
            return True
        prv, nxt = p.getprevious(), p.getnext()
        return all(n is not None and n.tag == q('p') and text(n) and is_code(n) for n in (prv, nxt))
    return code * 2 >= total


def is_list(p):
    return p.find('w:pPr/w:numPr', NS) is not None or (style(p) or '').startswith('List')


def is_caption(p):
    if is_toc(p) or is_code(p):
        return False
    st = (style(p) or '').lower()
    return 'caption' in st or CAPTION_TEXT.match(text(p)) is not None


def next_block(el, fwd=True):
    """Nearest sibling that is not an empty paragraph."""
    el = el.getnext() if fwd else el.getprevious()
    while el is not None and el.tag == q('p') and is_empty(el):
        el = el.getnext() if fwd else el.getprevious()
    return el


def is_table_caption(p):
    if is_toc(p) or is_code(p):
        return False
    t = text(p)
    st = (style(p) or '').lower()
    if 'caption' in st and ('table' in st or t.startswith('Table')):
        return True
    if TABLE_CAPTION_TEXT.match(t):
        return True
    if LOOSE_TABLE_CAPTION.match(t) and len(t) < 120 and not t.endswith('.'):
        return any(n is not None and n.tag == q('tbl') for n in (next_block(p), next_block(p, False)))
    return False


def caption_target(p):
    """(data table this table caption belongs to, 'above' | 'below'), or (None, 'none').

    A caption between two tables belongs below the first one when the second table
    carries its own caption underneath.
    """
    nxt, prv = next_block(p), next_block(p, False)
    nt = nxt is not None and nxt.tag == q('tbl') and not is_layout_table(nxt)
    pt = prv is not None and prv.tag == q('tbl') and not is_layout_table(prv)
    if nt and pt:
        after = next_block(nxt)
        if after is not None and after.tag == q('p') and is_table_caption(after):
            return prv, 'below'
        return nxt, 'above'
    if nt:
        return nxt, 'above'
    if pt:
        return prv, 'below'
    return None, 'none'


def has_drawing(el):
    return el.find('.//w:drawing', NS) is not None or el.find('.//w:pict', NS) is not None


def is_layout_table(tbl):
    """A table used only to place images side by side."""
    return has_drawing(tbl) and not text(tbl)


def is_empty(p):
    """Nothing visible and nothing structural: safe to delete."""
    if text(p) or is_code(p):
        return False
    if any(p.find('.//w:' + tag, NS) is not None for tag in NOT_EMPTY):
        return False
    if p.find('.//w:br[@w:type="page"]', NS) is not None or p.find('.//{%s}oMath' % M) is not None:
        return False
    pb = p.find('w:pPr/w:pageBreakBefore', NS)
    return pb is None or pb.get(q('val')) in ('0', 'false')


def sect_text_width(sect):
    pg = sect.find('w:pgSz', NS) if sect is not None else None
    mar = sect.find('w:pgMar', NS) if sect is not None else None
    w = float(pg.get(q('w'))) if pg is not None and pg.get(q('w')) else DEFAULT_PAGE[0]
    left = float(mar.get(q('left'), DEFAULT_PAGE[1])) if mar is not None else DEFAULT_PAGE[1]
    right = float(mar.get(q('right'), DEFAULT_PAGE[2])) if mar is not None else DEFAULT_PAGE[2]
    return round(w - left - right)


def section_widths(body):
    """{element: text width of the section it sits in}. A paragraph holding a sectPr ends its section."""
    widths, pending = {}, []
    for el in body:
        if el.tag == q('sectPr'):
            continue
        pending.append(el)
        sect = el.find('w:pPr/w:sectPr', NS) if el.tag == q('p') else None
        if sect is not None:
            w = sect_text_width(sect)
            widths.update((e, w) for e in pending)
            pending = []
    w = sect_text_width(body.find('w:sectPr', NS))
    widths.update((e, w) for e in pending)
    return widths


def text_width(body):
    """Text width of the final section (the usual portrait body)."""
    return sect_text_width(body.find('w:sectPr', NS))


def body_start(body):
    """Index where the report body begins; the cover above it is left alone.

    First numbered heading; without headings, the first long paragraph; else 0.
    """
    kids = list(body)
    for i, k in enumerate(kids):
        if k.tag == q('p') and is_section_heading(k):
            return i
    for i, k in enumerate(kids):
        if k.tag == q('p') and len(text(k)) >= 200:
            return i
    return 0


def table_width(tbl):
    return sum(float(c.get(q('w'))) for c in tbl.findall('w:tblGrid/w:gridCol', NS))


def doc_kind(body):
    """'styled' when most body paragraphs carry a real paragraph style, else 'direct'."""
    kids = list(body)[body_start(body):]
    paras = [p for p in kids if p.tag == q('p') and text(p) and not is_heading(p)]
    if not paras:
        return 'direct'
    styled = sum(1 for p in paras if style(p) not in (None, 'Normal'))
    return 'styled' if styled / len(paras) >= 0.5 else 'direct'


def is_soft(br):
    return br.get(q('type')) in (None, 'textWrapping')


def soft_breaks(p):
    """(fixable, left) soft breaks. Fixable = in a plain run of a non-list paragraph, outside any field."""
    fixable, left, depth = [], [], 0
    listy = is_list(p)
    for child in p:
        for fc in child.iter(q('fldChar')):
            kind = fc.get(q('fldCharType'))
            depth += 1 if kind == 'begin' else -1 if kind == 'end' else 0
        brs = [b for b in child.iter(q('br')) if is_soft(b)]
        if not brs:
            continue
        plain = child.tag == q('r') and depth == 0 and not listy
        (fixable if plain else left).extend(brs)
    return fixable, left


def text_segments(p):
    """Visible text cut at tabs, breaks, deleted text and field codes (where spaces do not touch)."""
    segs, cur = [], []
    for el in p.iter(q('t'), q('tab'), q('br'), q('delText'), q('instrText')):
        if el.tag == q('t'):
            cur.append(el.text or '')
        else:
            segs.append(''.join(cur)); cur = []
    segs.append(''.join(cur))
    return segs


def visible_texts(p):
    """Paragraph text split at manual line breaks, whitespace collapsed, for the text-unchanged check.

    Deleted text, field codes and math are included so a lost tracked change or field shows up.
    """
    parts, cur = [], []
    for el in p.iter(q('t'), q('delText'), q('instrText'), q('br'), q('tab'), '{%s}t' % M):
        if el.tag == q('br'):
            if is_soft(el):
                parts.append(''.join(cur)); cur = []
        elif el.tag == q('tab'):
            cur.append(' ')
        else:
            cur.append(el.text or '')
    parts.append(''.join(cur))
    return [re.sub(r'\s+', ' ', s).strip() for s in parts if s.strip()]
