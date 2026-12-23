"""Problems fix.py must not touch because the cure changes text or needs Word: audit.py reports them (⚠️)."""
import collections, re

from docxlib import NS, q, text, style, is_code, is_section_heading, _TABLE, _FIGURE
from layout import all_bold

MARKDOWN = re.compile(r'\*\*[^*\s](?:[^*]*[^*\s])?\*\*|^#{1,6}\s+\S|^```|^\|.+\|$|^(?:-{3,}|\*{3,}|_{3,})$|`[^`]+`'
                      r'|\[[^\]]+\]\(https?://|oaicite|contentReference|citeturn\d|utm_source=(?:chatgpt|openai)')
TYPED_ITEM = re.compile(r'(?:[•●▪◦·‣*–-]|\(?\d{1,2}[.)]|\(?[a-z][.)])\s+\S')
BROKEN = re.compile(r'Error! (?:Reference source not found|Bookmark not defined|No text of specified style'
                    r'|No sequence specified|Not a valid)|错误[!！]\s*(?:未找到引用源|未定义书签|文档中没有指定样式)')
_NUMBER = r'[A-Z]?[.-]?\d+(?:[.–-]\d+)*|[A-Z\d]'
CAPTION_PARTS = re.compile(f'(?P<table>{_TABLE})(?P<tn>{_NUMBER})|(?P<figure>{_FIGURE})(?P<fn>{_NUMBER})')


def mention_pattern(dashed):
    """Mentions of tables and figures. "Tables 1-3" is a range, unless the captions themselves are
    numbered with a dash ("Table 3-1")."""
    n = r'\d+(?:[.-]\d+)*' if dashed else r'\d+(?:\.\d+)*'
    en = rf'(?:[A-Z]\.)?{n}'
    return re.compile(rf'\b(Tables?|Tab\.|Figures?|Figs?\.?)\s+({en})((?:\s*(?:,|and|&|to|[–-])\s*{en})*)'
                      rf'|([表图圖])\s*({n})((?:\s*(?:[、和与與及至到~～–-])\s*[表图圖]?\s*{n})*)', re.I)


CJK = '\u4e00-\u9fff'
HALF_WIDTH = re.compile(f'[{CJK}][,;:!?()]|[,;:!?()][{CJK}]|[{CJK}]\\.(?=\\s|$|[{CJK}])')


def fake_headings(body_paras):
    """Short all-bold lines in body style: they look like headings but no table of contents finds them."""
    out = []
    for p in body_paras:
        t, nxt = text(p), p.getnext()
        if len(t) <= 100 and not re.search(r'[.:;,。：；，]$', t) and all_bold(p) \
                and nxt is not None and nxt.tag in (q('p'), q('tbl')) and not (nxt.tag == q('p') and all_bold(nxt)):
            out.append(t)
    return out


def typed_lists(body_paras):
    """Runs of two or more neighbouring paragraphs whose bullet or number is typed as text."""
    items = {p for p in body_paras if TYPED_ITEM.match(text(p))}
    return [text(p) for p in body_paras if p in items and (p.getprevious() in items or p.getnext() in items)]


def markdown_traces(paras):
    return [text(p) for p in paras if not is_code(p) and MARKDOWN.search(text(p))]


def field_codes(body):
    """The field codes of the document, each joined from the runs Word cut it into."""
    out = [f.get(q('instr')) or '' for f in body.iter(q('fldSimple'))]
    cur = []
    for el in body.iter(q('instrText'), q('fldChar')):
        if el.tag == q('instrText'):
            cur.append(el.text or '')
        elif cur:
            out.append(''.join(cur)); cur = []
    return out + ([''.join(cur)] if cur else [])


def broken_references(body):
    """Error text already on the page, and cross-references whose bookmark is gone (the next field
    update turns those into the same error)."""
    shown = [m.group(0) for p in body.iter(q('p')) for m in BROKEN.finditer(text(p))]
    marks = {(b.get(q('name')) or '').lower() for b in body.iter(q('bookmarkStart'))}
    targets = [m.group(1) for code in field_codes(body)
               for m in [re.match(r'\s*(?:REF|PAGEREF|NOTEREF)\s+"?([^\s"\\]+)', code)] if m]
    return shown, sorted({t for t in targets if t.lower() not in marks})


def missing_from_toc(body):
    """Headings the table of contents does not list, or None when the document has none."""
    toc = [p for p in body.iter(q('p')) if (style(p) or '').lower().startswith('toc') and text(p)
           and (style(p) or '').lower() not in ('tocheading',)]
    if not toc:
        return None
    norm = lambda s: re.sub(r'[\W_]+', '', s).lower()
    listed = [norm(text(p)) for p in toc]
    asked = [re.search(r'\bTOC\b.*\\o\s+"\d-(\d)"', c) for c in field_codes(body)]
    levels = [int(m.group(1)) for m in asked if m] or \
        [int(m.group()) for m in (re.search(r'\d', style(p) or '') for p in toc) if m] or [3]
    depth = max(levels)
    seen_toc, out = False, []
    for p in body.iter(q('p')):
        if p in toc:
            seen_toc = True
        elif seen_toc and is_section_heading(p) and text(p) and int(re.search(r'\d', style(p)).group()) <= depth:
            # an entry is "1.4.1 Goals 4": the heading, then at most its page number
            end = re.compile(re.escape(norm(re.sub(r'^[\d.]+\s*', '', text(p)))) + r'(?:\d+|[ivxlc]+)?$')
            if not any(end.search(entry) for entry in listed):
                out.append(text(p))
    return out


def caption_numbers(captions):
    """[(kind, label word, number)] read from caption paragraphs."""
    out = []
    for c in captions:
        m = CAPTION_PARTS.match(text(c))
        if m:
            kind = 'table' if m.group('table') else 'figure'
            out.append((kind, m.group(kind).strip(), (m.group('tn') or m.group('fn')).replace('–', '-')))
    return out


def numbering_problems(captions):
    """Repeated, skipped or out-of-order caption numbers, and labels written two ways."""
    out, series, words = [], collections.defaultdict(list), collections.defaultdict(set)
    for kind, word, num in caption_numbers(captions):
        words[kind].add(word)
        head, sep, last = re.fullmatch(r'(?:(.*)([.-]))?(.*)', num).groups()
        if last.isdigit():
            series[kind, (head or '') + (sep or '')].append(int(last))
    for (kind, head), nums in series.items():
        want = list(range(1, len(nums) + 1))
        if nums != want:
            out.append(f'{kind} {head}x: {nums}')
    return out + [f'{k} labels written as {sorted(w)}' for k, w in words.items() if len(w) > 1]


def reference_problems(captions, prose):
    """(captions the text never mentions, numbers the text mentions that no caption has)."""
    have = {(k, n) for k, _, n in caption_numbers(captions)}
    said, also = set(), set()  # also: later numbers of a Chinese list, which may count something else
    dashed = any('-' in n for _, n in have)
    pattern = mention_pattern(dashed)
    for p in prose:
        t = text(p).replace('‑', '-')
        if dashed:  # "Table 3–1" typed with a long dash
            t = re.sub(r'(?<![\d–-])(\d+)–(\d+)(?![\d–-])', r'\1-\2', t)
        for m in pattern.finditer(t):
            chinese = m.group(4) is not None
            first, rest = (m.group(5), m.group(6)) if chinese else (m.group(2), m.group(3))
            kind = ('table' if m.group(4) == '表' else 'figure') if chinese else \
                'table' if m.group(1).lower().startswith('tab') else 'figure'
            joints = re.findall(r'(to|至|到|[~～–-]|,|and|&|[、和与與及])\s*[表图圖]?\s*((?:[A-Z]\.)?\d+(?:[.-]\d+)*)', rest or '', re.I)
            said.add((kind, first))
            last = first
            for joint, n in joints:
                (also if chinese else said).add((kind, n))
                if joint.lower() in ('to', '至', '到', '~', '～', '–', '-'):  # "Tables 3.1 to 3.4"
                    (h, a), (h2, b) = (re.fullmatch(r'(.*?)(\d+)', x).groups() for x in (last, n))
                    if h == h2:
                        also.update((kind, f'{h}{i}') for i in range(int(a), min(int(b), int(a) + 50)))
                last = n
    name = lambda s: [f'{k.title()} {n}' for k, n in sorted(s)]
    return name(have - said - also), name(said - have) if have else []


def half_width_punctuation(paras):
    """Mostly Chinese paragraphs with English punctuation touching a Chinese character."""
    return [m.group(0) for p in paras for t in [text(p)]
            if len(re.findall(f'[{CJK}]', t)) > len(re.findall('[A-Za-z]', t)) for m in HALF_WIDTH.finditer(t)]


def has_page_numbers(z):
    parts = [n for n in z.namelist() if re.fullmatch(r'word/(?:header|footer)\d*\.xml', n)]
    return any(re.search(rb'(?:instr="|<w:instrText[^>]*>)\s*PAGE\b(?!REF)|<w:pgNum\b', z.read(n)) for n in parts)


def page_setups(body):
    """Distinct (paper size, margins) over the sections, a landscape page counted as its portrait twin."""
    sizes, margins = set(), set()
    for s in body.iter(q('sectPr')):
        pg, mar = s.find('w:pgSz', NS), s.find('w:pgMar', NS)
        num = lambda e, a: round(float(e.get(q(a)) or 0) / 20)
        if pg is not None and pg.get(q('w')) and pg.get(q('h')):
            sizes.add(tuple(sorted((num(pg, 'w'), num(pg, 'h')))))
        if mar is not None:
            margins.add(tuple(sorted(num(mar, a) for a in ('top', 'bottom', 'left', 'right'))))
    return sizes, margins
