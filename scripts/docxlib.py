"""Shared helpers for the docx-report-format scripts (lxml on word/document.xml)."""
import re
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}
CODE_FONTS = {'Courier New', 'Courier', 'Consolas', 'Menlo', 'Monaco', 'Source Code Pro', 'Fira Code'}
CAPTION_TEXT = re.compile(r'(Table|Figure) ([A-Z]|\d+)(\.\d+)?:')
TABLE_CAPTION_TEXT = re.compile(r'Table ([A-Z]|\d+)(\.\d+)?:')
NUMERIC = re.compile(r'[\d\s.,%()+\-–—=<>≤≥/:±]*\d[\d\s.,%()+\-–—=<>≤≥/:±]*|[—–-]?')
BODY_STYLES = {None, 'Normal', 'BodyText', 'BodyText1', 'BodyText2', 'BodyTextIndent', 'NormalWeb'}


def q(tag):
    return '{%s}%s' % (W, tag)


def load(path):
    z = zipfile.ZipFile(path)
    return z, etree.fromstring(z.read('word/document.xml'))


def text(el):
    return ''.join(el.itertext()).strip()


def style(p):
    st = p.find('w:pPr/w:pStyle', NS)
    return st.get(q('val')) if st is not None else None


def is_heading(p):
    st = style(p)
    return bool(st) and re.match(r'(Heading|Title|Subtitle)', st) is not None


def is_code(p):
    return any(f.get(q('ascii')) in CODE_FONTS for f in p.iter(q('rFonts')))


def is_list(p):
    return p.find('w:pPr/w:numPr', NS) is not None or (style(p) or '').startswith('List')


def is_toc(p):
    st = (style(p) or '').lower()
    return st.startswith('toc') or st.startswith('tableof')


def is_caption(p):
    if is_toc(p):
        return False
    st = (style(p) or '').lower()
    return 'caption' in st or CAPTION_TEXT.match(text(p)) is not None


def is_table_caption(p):
    if is_toc(p):
        return False
    st = (style(p) or '').lower()
    if 'caption' in st and 'table' in st:
        return True
    if 'caption' in st and text(p).startswith('Table'):
        return True
    return TABLE_CAPTION_TEXT.match(text(p)) is not None


def has_drawing(el):
    return el.find('.//w:drawing', NS) is not None or el.find('.//w:pict', NS) is not None


def is_layout_table(tbl):
    """A table used only to place images side by side."""
    return has_drawing(tbl) and not text(tbl)


def is_empty(p):
    if text(p) or has_drawing(p):
        return False
    if p.find('.//w:sectPr', NS) is not None or p.find('.//w:br[@w:type="page"]', NS) is not None:
        return False
    if p.find('.//w:fldSimple', NS) is not None or p.find('.//w:fldChar', NS) is not None:
        return False
    pb = p.find('w:pPr/w:pageBreakBefore', NS)
    return pb is None or pb.get(q('val')) in ('0', 'false')


def text_width(body):
    sect = body.find('w:sectPr', NS)
    pg, mar = sect.find('w:pgSz', NS), sect.find('w:pgMar', NS)
    return round(float(pg.get(q('w'))) - float(mar.get(q('left'))) - float(mar.get(q('right'))))


def body_start(body):
    """Index of the first heading; the cover before it is left alone."""
    for i, k in enumerate(body):
        if k.tag == q('p') and is_heading(k):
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


def soft_break_texts(p):
    """Paragraph text split at manual line breaks, whitespace collapsed."""
    parts, cur = [], []
    for el in p.iter(q('t'), q('br'), q('tab')):
        if el.tag == q('t'):
            cur.append(el.text or '')
        elif el.tag == q('tab'):
            cur.append(' ')
        elif el.get(q('type')) in (None, 'textWrapping'):
            parts.append(''.join(cur)); cur = []
    parts.append(''.join(cur))
    return [re.sub(r'\s+', ' ', s).strip() for s in parts if s.strip()]
