"""Run every test document through fix → verify and check the invariants.

usage: python3 tests/run.py [-j WORKERS] [-k NAME-SUBSTRING]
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


def run_case(src, expect, args):
    name = os.path.relpath(src, TESTS).replace(os.sep, '/')
    stem = os.path.splitext(os.path.basename(src))[0]
    work = os.path.join(OUT, os.path.splitext(name)[0])
    os.makedirs(work, exist_ok=True)
    fixed, again = os.path.join(work, 'fixed.docx'), os.path.join(work, 'again.docx')
    before, bad = sha(src), []
    r = script('fix.py', src, fixed, *args.get(stem, []))
    if r.returncode:
        return name, [f'fix.py failed: {(r.stderr or r.stdout).strip().splitlines()[-1:]}']
    v = script('verify.py', src, fixed, '--out-dir', work)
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
    left = [f for f in ('o1.docx', 'o2.docx', 'o4.docx') if os.path.exists(os.path.join(m, f))]
    if left:
        bad.append(f'output left behind: {left}')
    return 'misuse', bad


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('-j', type=int, default=4, help='cases run side by side')
    ap.add_argument('-k', help='only cases whose path contains this')
    a = ap.parse_args()
    shutil.rmtree(OUT, ignore_errors=True)
    os.makedirs(OUT)
    expect, args = load_expect(os.path.join(TESTS, 'expect.py'))
    more, more_args = load_expect(os.path.join(TESTS, 'private', 'expect.py'))
    expect.update(more)
    args.update(more_args)
    cases = sorted(glob.glob(os.path.join(TESTS, 'cases', '*', '*.docx'))
                   + glob.glob(os.path.join(TESTS, 'private', '*', '*.docx')))
    if a.k:
        cases = [c for c in cases if a.k in c]
    with ThreadPoolExecutor(a.j) as pool:
        results = list(pool.map(lambda c: run_case(c, expect, args), cases))
    if not a.k:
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
