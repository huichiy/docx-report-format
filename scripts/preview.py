"""Render one page as 'current / A / B' side by side so the user can pick a format option.

usage: python3 preview.py in.docx --find "3.3 Data Cleaning" --out compare.png \
           --variant "A：标题在上=--mode direct --caption above" \
           --variant "B：标题在下=--mode direct --caption below"
Each variant is "label=fix.py arguments". The page shown is the first page whose text
contains --find, located separately in every rendering. Point --find at a heading or
sentence just before the area, not at a caption: a caption a variant moves would
land on a different page.
"""
import argparse, os, shlex, shutil, subprocess, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
FONTS = ['/System/Library/Fonts/Hiragino Sans GB.ttc', '/System/Library/Fonts/PingFang.ttc',
         '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc', 'C:/Windows/Fonts/msyh.ttc']
FONT = next((f for f in FONTS if os.path.exists(f)), None)  # a CJK-capable font for labels


def page_with(pdf, needle):
    n = int(next(l.split()[-1] for l in subprocess.run(['pdfinfo', pdf], capture_output=True, text=True)
                 .stdout.splitlines() if l.startswith('Pages')))
    for i in range(1, n + 1):
        t = subprocess.run(['pdftotext', '-f', str(i), '-l', str(i), pdf, '-'], capture_output=True, text=True).stdout
        if needle in t:
            return i
    sys.exit(f'"{needle}" not found in {pdf}')


def panel(pdf, needle, label, work, name):
    png = os.path.join(work, name)
    subprocess.run(['pdftoppm', '-png', '-r', '90', '-f', str(page_with(pdf, needle)), '-l',
                    str(page_with(pdf, needle)), '-singlefile', pdf, png[:-4]], check=True)
    out = png[:-4] + '_l.png'
    font = ['-font', FONT] if FONT else []
    subprocess.run(['magick', png, '-bordercolor', '#999', '-border', '1', '-background', 'white',
                    *font, '-pointsize', '26', '-fill', '#222', f'label:{label}', '+swap',
                    '-gravity', 'center', '-append', '-bordercolor', 'white', '-border', '14', out], check=True)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('docx'); ap.add_argument('--find', required=True); ap.add_argument('--out', required=True)
    ap.add_argument('--variant', action='append', default=[])
    ap.add_argument('--current-label', default='Current')
    a = ap.parse_args()
    work = tempfile.mkdtemp(prefix='docx-preview-')
    docs = [(a.current_label, os.path.abspath(a.docx))]
    for i, v in enumerate(a.variant):
        label, args = v.split('=', 1)
        dst = os.path.join(work, f'v{i}.docx')
        subprocess.run([sys.executable, os.path.join(HERE, 'fix.py'), a.docx, dst, *shlex.split(args)], check=True)
        docs.append((label, dst))
    panels = []
    for i, (label, d) in enumerate(docs):
        subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', work, d], capture_output=True)
        pdf = os.path.join(work, os.path.splitext(os.path.basename(d))[0] + '.pdf')
        panels.append(panel(pdf, a.find, label, work, f'p{i}.png'))
    subprocess.run(['magick', *panels, '+append', a.out], check=True)
    shutil.rmtree(work, ignore_errors=True)
    print(a.out)


if __name__ == '__main__':
    main()
