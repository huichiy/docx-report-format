"""Run every test document through fix → verify and check the invariants.

usage: python3 tests/run.py [-j WORKERS] [-k NAME-SUBSTRING] [--shard I/N]
Shards write to their own folders, so 1/3, 2/3 and 3/3 can run at the same time; together they are the full run.
Cases are tests/cases/*/*.docx, plus tests/private/*/*.docx when that folder exists (it holds
real reports and stays out of git). Each case must fix and verify cleanly (text, validate, audit,
render), leave the original's bytes unchanged, and give the same document.xml when fixed a second
time. tests/expect.py (and tests/private/expect.py) add checks verify cannot see, and their ARGS
give a case the values a user named (fix.py decides the rest). Bad inputs must
give a one-line error and leave no output. Exit 1 on any failure.
"""
import argparse, glob, hashlib, importlib.util, os, shutil, subprocess, sys, zipfile
from concurrent.futures import ThreadPoolExecutor

TESTS = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(os.path.dirname(TESTS), 'scripts')
OUT = os.path.join(TESTS, 'out')
PY = sys.executable
sys.path.insert(0, SCRIPTS)
from docxlib import soffice_pdf


def script(name, *args):
    return subprocess.run([PY, os.path.join(SCRIPTS, name), *args], capture_output=True, text=True)


def sha(path):
    return hashlib.sha256(open(path, 'rb').read()).hexdigest()


def load_expect(path):
    """(checks, user-named fix.py arguments) keyed by case stem."""
    if not os.path.exists(path):
        return {}, {}
    spec = importlib.util.spec_from_file_location(os.path.basename(os.path.dirname(path)) + '_expect', path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.EXPECT, getattr(mod, 'ARGS', {})


def paths(src):
    """(case name, its stem, work folder, fixed.docx, rendered PDF)"""
    name = os.path.relpath(src, TESTS).replace(os.sep, '/')
    work = os.path.join(OUT, os.path.splitext(name)[0])
    flat = os.path.splitext(name)[0].replace('/', '__')
    return name, os.path.splitext(os.path.basename(src))[0], work, os.path.join(work, flat + '.docx'), \
        os.path.join(OUT, 'pdf', flat + '.pdf')


def fix_case(src, args):
    """Fix one case; returns (hash of the original beforehand, fix.py's result)."""
    _, stem, work, fixed, _ = paths(src)
    os.makedirs(work, exist_ok=True)
    before = sha(src)
    return before, script('fix.py', src, fixed, *args.get(stem, []))


def render(batch):
    """Render a batch in one LibreOffice start. A file it leaves out is rendered by verify.py itself."""
    files = [f for f in (paths(src)[3] for src in batch) if os.path.exists(f)]
    if files:
        soffice_pdf(files, os.path.join(OUT, 'pdf'))


def check_case(src, before, r, expect, args):
    name, stem, work, fixed, pdf = paths(src)
    again, bad = os.path.join(work, 'again.docx'), []
    if r.returncode:
        return name, [f'fix.py failed: {(r.stderr or r.stdout).strip().splitlines()[-1:]}']
    # p04 goes through verify.py's own rendering, as a user's file does
    ready = ['--pdf', pdf] if os.path.exists(pdf) and stem != 'p04_clean' else []
    v = script('verify.py', src, fixed, '--out-dir', work, *ready)
    if v.returncode:
        bad.append('verify: ' + ' | '.join(l.strip() for l in v.stdout.splitlines() if '❌' in l or l.startswith('   '))[:400])
    r = script('fix.py', fixed, again, *args.get(stem, []))
    if r.returncode or zipfile.ZipFile(fixed).read('word/document.xml') != zipfile.ZipFile(again).read('word/document.xml'):
        bad.append('a second fix changed the document')
    if sha(src) != before:
        bad.append('the original changed')
    if stem in expect:
        try:
            bad += expect[stem](src, fixed)
        except Exception as e:  # an expectation that crashes is a failure, not a pass
            bad.append(f'expect crashed: {e!r}')
    return name, bad


def misuse():
    """Bad inputs: a one-line error, no traceback, no output file left behind."""
    m = os.path.join(OUT, 'misuse')
    os.makedirs(m, exist_ok=True)
    good = sorted(glob.glob(os.path.join(TESTS, 'cases', '*', '*.docx')))[0]
    open(os.path.join(m, 'text.docx'), 'w').write('not a zip')
    with zipfile.ZipFile(os.path.join(m, 'nodoc.docx'), 'w') as z:
        z.writestr('hello.txt', 'no word/document.xml here')
    open(os.path.join(m, 'trunc.docx'), 'wb').write(open(good, 'rb').read()[:2500])
    probes = {
        'missing file': ('audit.py', os.path.join(m, 'nope.docx')),
        'not a zip': ('fix.py', os.path.join(m, 'text.docx'), os.path.join(m, 'o1.docx')),
        'no document.xml': ('audit.py', os.path.join(m, 'nodoc.docx')),
        'truncated zip': ('fix.py', os.path.join(m, 'trunc.docx'), os.path.join(m, 'o2.docx')),
        'missing out folder': ('fix.py', good, os.path.join(m, 'no-such-dir', 'o3.docx')),
        'out == in': ('fix.py', good, good),
        'damaged member': ('fix.py', os.path.join(TESTS, 'misuse', 'badcrc.docx'), os.path.join(m, 'o4.docx')),
        'verify, missing fixed file': ('verify.py', good, os.path.join(m, 'nope.docx')),
    }
    bad = []
    for label, (name, *args) in probes.items():
        r = script(name, *args)
        if r.returncode == 0 or 'Traceback' in r.stderr:
            bad.append(f'{label}: rc={r.returncode}' + (' with a traceback' if 'Traceback' in r.stderr else ''))
    # a PDF left from an earlier run must not pass for this one when LibreOffice fails
    shutil.copy(good, os.path.join(m, 'stale.docx'))
    open(os.path.join(m, 'stale.pdf'), 'wb').write(open(sorted(glob.glob(os.path.join(TESTS, 'cases', '*', '*.pdf')))[0], 'rb').read())
    broken = os.path.join(m, 'bin')
    os.makedirs(broken, exist_ok=True)
    open(os.path.join(broken, 'soffice'), 'w').write('#!/bin/sh\nexit 1\n')
    os.chmod(os.path.join(broken, 'soffice'), 0o755)
    if os.name != 'nt':
        env = dict(os.environ, PATH=broken + os.pathsep + os.environ['PATH'])
        r = subprocess.run([sys.executable, os.path.join(SCRIPTS, 'verify.py'), good, os.path.join(m, 'stale.docx')],
                           capture_output=True, text=True, env=env)
        if 'render   ❌' not in r.stdout:
            bad.append('verify took an old PDF for a new one')
    left = [f for f in ('o1.docx', 'o2.docx', 'o4.docx') if os.path.exists(os.path.join(m, f))]
    if left:
        bad.append(f'output left behind: {left}')
    return 'misuse', bad


def main():
    global OUT
    ap = argparse.ArgumentParser()
    ap.add_argument('-j', type=int, default=4, help='cases run side by side')
    ap.add_argument('-k', help='only cases whose path contains this')
    ap.add_argument('--shard', default='1/1', help='run part I of N, e.g. 2/3')
    a = ap.parse_args()
    part, parts = map(int, a.shard.split('/'))
    if parts > 1:
        OUT = os.path.join(OUT, f'shard-{part}')
    shutil.rmtree(OUT, ignore_errors=True)
    os.makedirs(os.path.join(OUT, 'pdf'))
    expect, args = load_expect(os.path.join(TESTS, 'expect.py'))
    more, more_args = load_expect(os.path.join(TESTS, 'private', 'expect.py'))
    expect.update(more)
    args.update(more_args)
    cases = sorted(glob.glob(os.path.join(TESTS, 'cases', '*', '*.docx'))
                   + glob.glob(os.path.join(TESTS, 'private', '*', '*.docx')))
    if a.k:
        cases = [c for c in cases if a.k in c]
    cases = cases[part - 1::parts]
    with ThreadPoolExecutor(a.j) as pool:
        done = list(pool.map(lambda c: fix_case(c, args), cases))
        list(pool.map(render, [cases[i::a.j] for i in range(a.j)]))
        results = list(pool.map(lambda c: check_case(c[0], *c[1], expect, args), zip(cases, done)))
    if not a.k and part == 1:
        results.append(misuse())
    failed = [(n, b) for n, b in results if b]
    for name, bad in failed:
        print(f'❌ {name}')
        for b in bad:
            print(f'   {b}')
    print(f'{len(results) - len(failed)}/{len(results)} passed'
          + (' (private cases included)' if os.path.isdir(os.path.join(TESTS, 'private')) else ''))
    sys.exit(1 if failed else 0)


if __name__ == '__main__':
    main()
