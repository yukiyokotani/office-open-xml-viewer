"""Attribute every changed page to first-parent merges by recursive bisection.
   attribute.py REPO WORKTREE FMT STEMS|- OUT.json [--port N]
Renders only the stems that differ inside an interval; caches the parser WASM by its source tree hashes."""
import subprocess, sys, json, os, shutil, re, hashlib
repo, wt, fmt, stems, outp = sys.argv[1:6]
port = sys.argv[sys.argv.index('--port')+1] if '--port' in sys.argv else '5401'
here = os.path.dirname(os.path.abspath(__file__)); new = os.environ['INPUTS']; base = os.environ['BASE']; head = os.environ['HEAD_REV']
cache = os.path.join(os.path.dirname(here), 'wasmcache'); os.makedirs(cache, exist_ok=True)
sh = lambda *c, **k: subprocess.run(c, check=True, capture_output=True, text=True, **k).stdout
paths = [f'packages/{fmt}/src', f'packages/{fmt}/parser', f'packages/{fmt}/model', 'packages/core/src', 'packages/ooxml-common', 'src', 'Cargo.lock']
commits = sh('git', '-C', repo, 'log', '--first-parent', '--reverse', '-m', '--format=%H', f'{base}..{head}', '--', *paths).split()
commits = [base] + list(dict.fromkeys(commits))
print(len(commits), 'commits touch', fmt, flush=True)
def subject(c): 
    s = sh('git', '-C', repo, 'log', '-1', '--format=%s', c); m = re.search(r'#(\d+) from \S+?/(\S+)', s); return f'#{m[1]} {m[2]}' if m else s.strip()
def prepare(c):
    subprocess.run(['git', '-C', wt, 'checkout', '-q', '-f', c], check=True)
    key = hashlib.sha256(''.join(sh('git', '-C', repo, 'rev-parse', f'{c}:{p}') if subprocess.run(['git','-C',repo,'cat-file','-e',f'{c}:{p}'],capture_output=True).returncode==0 else '-' for p in [f'packages/{fmt}/parser', f'packages/{fmt}/model', 'packages/ooxml-common', 'Cargo.lock', 'Cargo.toml']).encode()).hexdigest()[:16]
    dst, src = f'{wt}/packages/{fmt}/src/wasm', f'{cache}/{fmt}-{key}'
    if not os.path.isdir(src):
        shutil.rmtree(dst, ignore_errors=True)
        r = subprocess.run(f'wasm-pack build --target web --no-opt --out-dir ../src/wasm && node ../../../scripts/append-wasm-reinit.mjs ../src/wasm/{fmt}_parser.js', shell=True, cwd=f'{wt}/packages/{fmt}/parser', capture_output=True, text=True)
        if r.returncode: raise RuntimeError(r.stderr[-2000:] + r.stdout[-500:])
        shutil.copytree(dst, src, dirs_exist_ok=True)
    shutil.rmtree(dst, ignore_errors=True); shutil.copytree(src, dst)
    d = f'{wt}/packages/{fmt}/public/corpus'
    for f in os.listdir(f'{new}/packages/{fmt}/public/corpus'):
        if f.endswith('.' + fmt): shutil.copy(f'{new}/packages/{fmt}/public/corpus/{f}', d)
    sh('node', f'{here}/mkbatch.mjs', wt)
state = {}
def run(i, want):
    have = state.setdefault(i, {})
    todo = [s for s in want if s not in have]
    if todo:
        prepare(commits[i])
        out = f'{os.path.dirname(here)}/bis-{fmt}/{commits[i][:9]}'
        shutil.rmtree(out, ignore_errors=True)
        subprocess.run(['node', f'{here}/render.mjs', '--root', wt, '--inputs', new, '--out', out, '--formats', fmt, '--stems', ','.join(todo), '--workers', os.environ.get('WORKERS', '4'), '--port', port], check=True, capture_output=True)
        have.update({k.split('/')[1]: v for k, v in json.load(open(out + '/index.json')).items()})
    return {s: have[s] for s in want}
log = {}
def norm(v): return v if isinstance(v, list) else 'ERR'
def solve(lo, hi, want):
    a, b = run(lo, want), run(hi, want)
    diff = [s for s in want if norm(a[s]) != norm(b[s])]
    if not diff: return
    if hi - lo == 1:
        pr = subject(commits[hi])
        for s in diff:
            x, y = norm(a[s]), norm(b[s])
            pg = 'error/ok' if 'ERR' in (x, y) else ','.join(str(i + 1) for i in range(max(len(x), len(y))) if i >= min(len(x), len(y)) or x[i] != y[i])
            log.setdefault(s, []).append([commits[hi][:9], pr, pg])
        print(pr, '->', ' '.join(d[:8] for d in diff), flush=True)
        json.dump(log, open(outp, 'w'), indent=1); return
    m = (lo + hi) // 2
    solve(lo, m, diff); solve(m, hi, diff)
ALL = sorted(f[:-5] for f in os.listdir(f'{new}/packages/{fmt}/public/corpus') if f.endswith('.' + fmt))
want = ALL if stems == '-' else [s for s in ALL if s[:8] in stems.split(',')]
solve(0, len(commits) - 1, want)
print('done', flush=True)
