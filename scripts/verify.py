"""Check a fixed .docx against its original: same text, valid XML, clean audit, rendered pages.

usage: python3 verify.py original.docx fixed.docx [--out-dir DIR] [--pdf RENDERED.pdf]
Writes fixed.pdf next to fixed.docx and a page contact sheet (pages.png) into DIR
(default: a new temp dir). --pdf names a PDF already rendered from fixed.docx, to skip that step
(the test suite renders many files in one go). Exit 1 when the text changed, validation failed, the audit still has
failing checks, or rendering failed.
"""
import argparse, collections, glob, os, shutil, subprocess, sys, tempfile

from docxlib import q, load, visible_texts, soffice_pdf
from audit import audit


def paragraphs(path):
    _, doc = load(path)
    out = collections.Counter()
    for p in doc.iter(q('p')):
        for s in visible_texts(p):
            out[s] += 1
    return out


def render_pages(pdf, prefix, pages):
    """One small PNG per page; a long report is cut into up to four page ranges rendered side by side."""
    parts = min(4, max(1, pages // 20))
    step = -(-pages // parts) if pages else 0
    ranges = [['-f', str(i * step + 1), '-l', str(min(pages, (i + 1) * step))] for i in range(parts)] if pages else [[]]
    jobs = [subprocess.Popen(['pdftoppm', '-png', '-r', '40', *r, pdf, prefix]) for r in ranges]
    if any([j.wait() for j in jobs]):
        sys.exit('render   ❌ pdftoppm failed')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('original'); ap.add_argument('fixed'); ap.add_argument('--out-dir')
    ap.add_argument('--pdf')
    a = ap.parse_args()
    ok = True

    before, after = paragraphs(a.original), paragraphs(a.fixed)
    if before == after:
        print(f'text     ✅ {sum(after.values())} paragraphs, same text incl. tracked deletions and field codes (whitespace collapsed, line breaks split)')
    else:
        ok = False
        print('text     ❌ changed')
        for s in list((before - after).elements())[:5]:
            print('   missing:', s[:90])
        for s in list((after - before).elements())[:5]:
            print('   added:  ', s[:90])

    # optional: the validator that ships with Anthropic's docx skill, wherever it is installed
    patterns = ['~/.claude/skills/docx/scripts/office/validate.py',
                '~/.claude/skills/*/docx/scripts/office/validate.py',
                '~/.claude/skills/*/*/docx/scripts/office/validate.py',
                '~/.claude/plugins/cache/*/*/*/skills/docx/scripts/office/validate.py']
    validators = sorted(v for p in patterns for v in glob.glob(os.path.expanduser(p)))
    if validators:
        r = subprocess.run([sys.executable, validators[0], a.fixed, '--original', a.original],
                           capture_output=True, text=True)
        passed = r.returncode == 0 and 'PASSED' in r.stdout
        ok &= passed
        lines = (r.stdout + r.stderr).strip().splitlines() or ['(no output)']
        print(f"validate {'✅' if passed else '❌'} {lines[-1]}")
        if not passed:
            errors = [l for l in lines if any(w in l for w in ('rror', 'not expected', 'not a valid', 'FAIL', 'Element'))]
            for l in (errors or lines)[:8]:
                print('   ', l.strip()[:160])
    else:
        print('validate ⚠️ skipped: docx skill validate.py not found')

    rep = audit(a.fixed)
    bad = [c for c in rep['checks'] if c['status'] == 'fail']
    ok &= not bad
    print(f"audit    {'✅' if not bad else '❌'} {len(bad)} failing checks" + ''.join(f"\n   {c['id']}: {c['detail']}" for c in bad))
    print(f"choices  {({k: v['counts'] for k, v in rep['choices'].items()})}")

    out_dir = a.out_dir or tempfile.mkdtemp(prefix='docx-verify-')
    os.makedirs(out_dir, exist_ok=True)
    pdf_dir = os.path.dirname(os.path.abspath(a.fixed))
    name = os.path.splitext(os.path.basename(a.fixed))[0] + '.pdf'
    pdf, conv = a.pdf or os.path.join(pdf_dir, name), None
    fresh = bool(a.pdf) and os.path.exists(a.pdf)
    if not a.pdf:  # rendered elsewhere first, so a PDF left from an earlier run cannot pass for this one
        with tempfile.TemporaryDirectory(prefix='docx-pdf-') as tmp:
            conv = soffice_pdf(a.fixed, tmp)
            fresh = os.path.exists(os.path.join(tmp, name))
            if fresh:
                shutil.move(os.path.join(tmp, name), pdf)
    if fresh:
        pages = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout
        n = next((l.split()[-1] for l in pages.splitlines() if l.startswith('Pages')), '?')
        prefix = os.path.join(out_dir, 'th')
        render_pages(pdf, prefix, int(n) if n.isdigit() else 0)
        thumbs = sorted(glob.glob(prefix + '-*.png'), key=lambda f: int(f.rsplit('-', 1)[1][:-4]))
        sheet = os.path.join(out_dir, 'pages.png')
        subprocess.run(['magick', 'montage', *thumbs, '-tile', f'{min(9, len(thumbs))}x', '-geometry', '+4+4',
                        '-background', '#ddd', sheet], check=True)
        for t in thumbs:
            os.remove(t)
        print(f'render   ✅ {n} pages → {pdf}\n         contact sheet → {sheet} (read it, then open single pages at -r 70 where something looks off)')
    else:
        ok = False
        print('render   ❌ soffice produced no PDF', (conv.stderr or '').strip()[-200:] if conv else a.pdf)
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
