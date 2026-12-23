"""Shared helpers for the docx-report-format scripts (lxml on word/document.xml)."""
import os
import re
import sys
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W}
CODE_FONTS = {'Courier New', 'Courier', 'Consolas', 'Menlo', 'Monaco', 'Source Code Pro', 'Fira Code'}
# "Table 3.2: …", "TABLE 3.2.1 – …", "Tab. 2: …", "Figure D.1. …", "表 1：…". A period counts only when a
# space follows and the number is read whole, so "Table 2.1 lists …" in running text is not a caption.
_TABLE = r'(?:Table|TABLE)\s+|Tab\.\s*|表\s*'
_FIGURE = r'(?:Figure|FIGURE)\s+|Fig\.\s*|[图圖]\s*'
_NUM = r'(?:[A-Z]|\d+)(?:[.-]\d+)*(?![.\d]*\d)'
_SEP = r'\s*(?::|：|\.(?=\s)|[–—-])\s*\S'
CAPTION_TEXT = re.compile(f'(?:{_TABLE}|{_FIGURE}){_NUM}{_SEP}')
TABLE_CAPTION_TEXT = re.compile(f'(?:{_TABLE}){_NUM}{_SEP}')
# "Table 4.2 Summary statistics" (no separator) or a bare "Table 3": only trusted next to a table
LOOSE_TABLE_CAPTION = re.compile(f'(?:{_TABLE}){_NUM}' + r'(?:\s+[A-Z(]|\s*$)')
NUMERIC = re.compile(r'[\d\s.,%()+\-–—=<>≤≥/:±]*\d[\d\s.,%()+\-–—=<>≤≥/:±]*|[—–-]?')
DEFAULT_PAGE = (11906, 1440, 1440)  # A4 width, left and right margin, when a section leaves them out
NOT_EMPTY = ('drawing', 'pict', 'object', 'sym', 'bookmarkStart', 'bookmarkEnd', 'footnoteReference',
             'endnoteReference', 'commentReference', 'commentRangeStart', 'commentRangeEnd', 'fldSimple',
             'fldChar', 'sdt', 'sectPr', 'ins', 'del', 'moveFrom', 'moveTo')
# Inline objects sit between words: spaces on either side of one are separate spaces, not a run of them.
INLINE_OBJECTS = ('drawing', 'pict', 'object', 'sym', 'footnoteReference', 'endnoteReference', 'ptab')
_STYLE_NAMES = {}  # styleId → canonical style name, filled by load() / read_styles()
_STYLE_RPR = {}  # styleId → rPr or None, with the same keys and parents as _STYLE_PPR
_STYLE_PPR = {}  # styleId → (parent styleId, pPr or None); None = the default paragraph style, '' = docDefaults


MAC_FONTS = '''<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">
<fontconfig>
  <dir>/System/Library/Fonts</dir>
  <dir>/Library/Fonts</dir>
  <dir>~/Library/Fonts</dir>
  <dir>/System/Library/AssetsV2/com_apple_MobileAsset_Font8</dir>
  <dir>/Applications/LibreOffice.app/Contents/Resources/fonts/truetype</dir>
  <cachedir prefix="xdg">fontconfig</cachedir>
</fontconfig>
'''


def soffice_pdf(src, outdir):
    """Convert one file, or a list of files, to PDF with a private LibreOffice profile, so runs side by
    side do not collide."""
    import pathlib, shutil, subprocess, tempfile
    profile = tempfile.mkdtemp(prefix='lo-profile-')
    env = dict(os.environ)
    if sys.platform == 'darwin' and not env.get('FONTCONFIG_FILE'):
        # without this LibreOffice on a Mac may see only its own fonts: Chinese comes out blank and
        # Arial is replaced, so lines and pages break elsewhere
        env['FONTCONFIG_FILE'] = os.path.join(profile, 'fonts.conf')
        with open(env['FONTCONFIG_FILE'], 'w') as f:
            f.write(MAC_FONTS)
    try:  # as_uri: file:///private/… on macOS, file:///C:/Users/… on Windows
        return subprocess.run(['soffice', f'-env:UserInstallation={pathlib.Path(profile).as_uri()}', '--headless',
                               '--convert-to', 'pdf', '--outdir', outdir,
                               *([src] if isinstance(src, str) else src)], capture_output=True, text=True, env=env)
    finally:
        shutil.rmtree(profile, ignore_errors=True)


def q(tag):
    return '{%s}%s' % (W, tag)


def fail(msg):
    sys.exit(f'error: {msg}')


def open_docx(path):
    """The .docx as a ZipFile, or a one-line error (missing file, not a zip, no word/document.xml)."""
    if not os.path.isfile(path):
        fail(f'{path}: no such file')
    try:
        z = zipfile.ZipFile(path)
        z.getinfo('word/document.xml')
    except zipfile.BadZipFile:
        fail(f'{path}: not a .docx (not a zip archive, or the archive is damaged)')
    except KeyError:
        fail(f'{path}: not a .docx (no word/document.xml inside)')
    return z


def read_styles(z):
    """Map styleIds to style names. Word in Chinese and other languages writes ids such as "1" for
    Heading 1 and "a5" for Caption; the name ("heading 1", "caption") is the same in every language."""
    _STYLE_NAMES.clear()
    _STYLE_PPR.clear()
    _STYLE_RPR.clear()
    try:
        st = etree.fromstring(z.read('word/styles.xml'))
    except (KeyError, etree.XMLSyntaxError):
        return
    _STYLE_PPR[''] = (None, st.find('w:docDefaults/w:pPrDefault/w:pPr', NS))
    _STYLE_RPR[''] = st.find('w:docDefaults/w:rPrDefault/w:rPr', NS)
    for s in st.findall('w:style', NS):
        based = s.find('w:basedOn', NS)
        _STYLE_PPR[s.get(q('styleId'))] = (based.get(q('val')) if based is not None else '', s.find('w:pPr', NS))
        _STYLE_RPR[s.get(q('styleId'))] = s.find('w:rPr', NS)
        if s.get(q('type')) == 'paragraph' and s.get(q('default')) in ('1', 'true', 'on'):
            _STYLE_PPR[None] = (s.get(q('styleId')), None)
        name = s.find('w:name', NS)
        if s.get(q('styleId')) and name is not None and name.get(q('val')):
            _STYLE_NAMES[s.get(q('styleId'))] = ''.join(w[:1].upper() + w[1:] for w in name.get(q('val')).split())


def load(path):
    z = open_docx(path)
    try:
        doc = etree.fromstring(z.read('word/document.xml'))
    except (zipfile.BadZipFile, etree.XMLSyntaxError, RuntimeError) as e:  # RuntimeError: encrypted
        fail(f'{path}: word/document.xml cannot be read ({e})')
    read_styles(z)
    return z, doc


def text(el):
    """Visible text: w:t only (field codes, deleted text and math are not part of it)."""
    return ''.join(t.text or '' for t in el.iter(q('t'))).strip()


def style(p):
    """The paragraph's style name, without spaces ("Heading1", "Caption", "ListParagraph")."""
    st = p.find('w:pPr/w:pStyle', NS)
    if st is None:
        return None
    sid = st.get(q('val'))
    return _STYLE_NAMES.get(sid, sid)


def is_on(el):
    """An on/off property such as w:b or w:keepNext: present and not switched off."""
    return el is not None and el.get(q('val')) not in ('0', 'false', 'off')


def style_chain(p):
    """The ids of p's style, its parent styles and '' (the document defaults), nearest first."""
    st = p.find('w:pPr/w:pStyle', NS)
    sid, seen = st.get(q('val')) if st is not None else None, []
    while sid not in seen:  # a style that names itself as its parent would loop
        seen.append(sid)
        if sid == '':
            break
        sid = _STYLE_PPR.get(sid, ('', None))[0]
    return seen


def run_size(r, p):
    """The text size of a run in half-points: its own, else its paragraph's style's, else the default."""
    for props in [r.find('w:rPr', NS)] + [_STYLE_RPR.get(sid) for sid in style_chain(p)]:
        sz = props.find('w:sz', NS) if props is not None else None
        if sz is not None and sz.get(q('val')):
            return sz.get(q('val'))
    return '20'


def effective(p, tag, attr=None):
    """The paragraph property that applies to p: its own, else its style's, else the parent style's,
    else the document default. With attr, that attribute's value (each attribute inherits by itself)."""
    for props in [p.find('w:pPr', NS)] + [_STYLE_PPR.get(sid, ('', None))[1] for sid in style_chain(p)]:
        el = props.find('w:' + tag, NS) if props is not None else None
        if el is not None and (attr is None or el.get(q(attr)) is not None):
            return el if attr is None else el.get(q(attr))
    return None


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
    return 'caption' in st or CAPTION_TEXT.match(text(p)) is not None or is_table_caption(p)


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
    if 'caption' in st and ('table' in st or re.match(_TABLE, t)):
        return True
    if TABLE_CAPTION_TEXT.match(t):
        return True
    if LOOSE_TABLE_CAPTION.match(t) and len(t) < 120 and not t.endswith('.'):
        return any(n is not None and n.tag == q('tbl') for n in (next_block(p), next_block(p, False)))
    return False


def caption_target(p):
    """(data table this table caption belongs to, 'above' | 'below'), or (None, 'none').

    A caption between two tables belongs below the first one when the second table
    carries its own caption underneath, or when the document's other captions sit below their tables.
    """
    def neighbours(c):
        return [n if n is not None and n.tag == q('tbl') and not is_layout_table(n) else None
                for n in (next_block(c), next_block(c, False))]
    nxt, prv = neighbours(p)
    nt, pt = nxt is not None, prv is not None
    if nt and pt:
        after = next_block(nxt)
        if after is not None and after.tag == q('p') and is_table_caption(after):
            return prv, 'below'
        before = next_block(prv, False)
        if before is not None and before.tag == q('p') and is_table_caption(before):
            return nxt, 'above'  # the first table has its caption already
        votes = 0
        for c in p.getparent().iterchildren(q('p')):
            if c is not p and is_table_caption(c):
                n, v = neighbours(c)
                votes += (n is None and v is not None) - (n is not None and v is None)
        return (prv, 'below') if votes > 0 else (nxt, 'above')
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


def in_text_box(el):
    return any(a.tag == q('txbxContent') for a in el.iterancestors())


def in_math(el):
    return any(etree.QName(a).namespace == M for a in el.iterancestors())


_CJK = '\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef'


def min_word_width(s):
    """Twips a cell needs for its longest unbreakable piece at 10 pt. CJK text breaks between any
    two characters, so each CJK character is its own piece."""
    pieces = re.findall(f'[^\\s{_CJK}]+|[{_CJK}]', s) or ['']
    return max(len(w) * 125 if not re.match(f'[{_CJK}]', w) else 210 for w in pieces) + 260


def visible_borders(tbl):
    """Borders that draw a line, on the table or on its own cells."""
    own = [b for b in tbl.findall('w:tblPr/w:tblBorders/*', NS)]
    for tr in tbl.findall('w:tr', NS):
        for tc in tr.findall('w:tc', NS):
            own.extend(tc.findall('w:tcPr/w:tcBorders/*', NS))
    return [b for b in own if b.get(q('val')) not in ('nil', 'none')]


def is_separator(p):
    """An empty paragraph Word needs: between two tables (else they join) or after a table that ends the body."""
    prv, nxt = p.getprevious(), p.getnext()
    return prv is not None and prv.tag == q('tbl') and (nxt is None or nxt.tag in (q('tbl'), q('sectPr')))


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
        if el.tag == q('sdt'):
            pending.extend(el.findall('w:sdtContent/*', NS))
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


def twips(el, attr='w'):
    try:
        return float(el.get(q(attr)))
    except (TypeError, ValueError):
        return 0.0


def grid_width(tbl):
    return sum(twips(c) for c in tbl.findall('w:tblGrid/w:gridCol', NS))


def table_width(tbl, textw=None):
    """Width Word lays the table out at: the widest of the grid, the table width (dxa, or pct of
    the text width) and any row's summed cell widths."""
    ws = [grid_width(tbl)]
    tw = tbl.find('w:tblPr/w:tblW', NS)
    if tw is not None:
        kind = tw.get(q('type'))
        if kind == 'dxa':
            ws.append(twips(tw))
        elif kind == 'pct' and textw and not str(tw.get(q('w'), '')).endswith('%'):
            ws.append(twips(tw) / 5000 * textw)
    for tr in tbl.findall('w:tr', NS):
        ws.append(sum(twips(w) for w in tr.findall('w:tc/w:tcPr/w:tcW', NS) if w.get(q('type')) in (None, 'dxa')))
    return max(ws)


def table_indent(tbl):
    """Left indent that pushes a left-aligned table right (a centred table ignores it)."""
    jc = tbl.find('w:tblPr/w:jc', NS)
    if jc is not None and jc.get(q('val')) == 'center':
        return 0.0
    ind = tbl.find('w:tblPr/w:tblInd', NS)
    return max(twips(ind), 0.0) if ind is not None and ind.get(q('type')) in (None, 'dxa') else 0.0


def block_tables(elements):
    """Top-level tables among body elements, including tables wrapped in a block content control."""
    for el in elements:
        if el.tag == q('tbl'):
            yield el
        elif el.tag == q('sdt'):
            yield from el.findall('w:sdtContent/w:tbl', NS)


def doc_kind(body):
    """'styled' when most body paragraphs carry a real paragraph style, else 'direct'."""
    kids = list(body)[body_start(body):]
    # list items (ListParagraph) and captions carry a style in direct documents too
    paras = [p for p in kids if p.tag == q('p') and text(p) and not (is_heading(p) or is_list(p) or is_caption(p))]
    if not paras:
        return 'direct'
    styled = sum(1 for p in paras if style(p) not in (None, 'Normal'))
    return 'styled' if styled / len(paras) >= 0.5 else 'direct'


def is_soft(br):
    return br.get(q('type')) in (None, 'textWrapping')


def soft_breaks(p):
    """(fixable, left) soft breaks. Fixable = in a plain run of a body paragraph (not a list item or
    heading), outside any field."""
    fixable, left, depth = [], [], 0
    listy = is_list(p) or is_heading(p)  # splitting would make two list items or two headings
    for child in p:
        for fc in child.iter(q('fldChar')):
            kind = fc.get(q('fldCharType'))
            depth += 1 if kind == 'begin' else -1 if kind == 'end' else 0
        own = child.findall('w:br', NS) if child.tag == q('r') else [
            b for b in child.iter(q('br')) if not any(a.tag == q('txbxContent') for a in b.iterancestors())]
        brs = [b for b in own if is_soft(b)]
        if not brs:
            continue
        plain = child.tag == q('r') and depth == 0 and not listy
        (fixable if plain else left).extend(brs)
    return fixable, left


BOUNDARIES = ('tab', 'br', 'delText', 'instrText') + INLINE_OBJECTS


def text_segments(p):
    """Visible text cut at tabs, breaks, deleted text, field codes, equations and inline objects
    (where spaces on either side do not touch)."""
    segs, cur = [], []
    for el in p.iter(q('t'), '{%s}oMath' % M, *map(q, BOUNDARIES)):
        if el.tag == q('t'):
            cur.append(el.text or '')
        else:
            segs.append(''.join(cur)); cur = []
    segs.append(''.join(cur))
    return segs


def visible_texts(p):
    """Paragraph text split at manual line breaks, whitespace collapsed, for the text-unchanged check.

    Deleted text, field codes and math are included so a lost tracked change or field shows up.
    Inline objects count as a character, so a space lost beside a picture or footnote mark shows up.
    """
    parts, cur = [], []
    for el in p.iter(q('t'), q('delText'), q('instrText'), q('br'), q('tab'), '{%s}t' % M, *map(q, INLINE_OBJECTS)):
        if el.tag == q('br'):
            if is_soft(el):
                parts.append(''.join(cur)); cur = []
        elif el.tag == q('tab'):
            cur.append(' ')
        elif el.tag in tuple(map(q, INLINE_OBJECTS)):
            cur.append('\ufffc')
        else:
            cur.append(el.text or '')
    parts.append(''.join(cur))
    return [re.sub(r'\s+', ' ', s).strip() for s in parts if s.strip()]
