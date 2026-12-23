"""MI Manager browser startup test. No reports, company URLs, credentials or profile reuse."""
import argparse
from concurrent.futures import ThreadPoolExecutor
from importlib import metadata, util
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time

HERE = Path(__file__).resolve().parent

def runtime():
    if (sys.platform == 'win32' and sys.version_info[:2] == (3, 12) and sys.maxsize > 2**32
            and not util.find_spec('playwright') and (HERE/'runtime_py312').is_dir()):
        node = shutil.which('node.exe')
        if node:
            os.environ.setdefault('PLAYWRIGHT_NODEJS_PATH', node)
            sys.path.append(str(HERE/'runtime_py312'))

def attempt(style, channel, headless):
    # All browser objects are created, used and closed in the same thread.
    def step(name):
        print('STAGE', name, flush=True)

    def open_blank(p):
        step('launch')
        browser = p.chromium.launch(channel=channel, headless=headless, timeout=30000)
        try:
            step('context')
            context = browser.new_context(offline=True)
            step('page')
            page = context.new_page()
            page.set_content('<title>Local test</title><h2>Local browser check OK</h2>'
                             '<p>No sign-in or upload. This window closes automatically.</p>', timeout=8000)
            if page.title() != 'Local test':
                raise RuntimeError('Unexpected blank page')
            step('ready')
            if not headless:
                page.wait_for_timeout(1400)
            step('close')
            context.close()
        finally:
            browser.close()

    step('import')
    from playwright.sync_api import sync_playwright
    step('driver')
    if style == 'direct':
        with sync_playwright() as p:
            open_blank(p)
    else:
        p = sync_playwright().start()
        try:
            open_blank(p)
        finally:
            p.stop()
    step('done')

def child(args):
    runtime()
    try:
        if args.child == 'thread':
            with ThreadPoolExecutor(max_workers=1, thread_name_prefix='suite') as pool:
                pool.submit(attempt, args.child, args.channel, args.headless).result()
        else:
            attempt(args.child, args.channel, args.headless)
    except Exception as exc:
        print('ERROR', type(exc).__name__, flush=True)
        print(str(exc), file=sys.stderr, flush=True)
        return 1
    return 0

def classify(code, out, err):
    steps = [s.split(' ', 1)[1] for s in out.splitlines() if s.startswith('STAGE ')]
    phase = steps[-1] if steps else 'python'
    log = err.lower()
    if code == 0 and phase == 'done':
        return 'PASS'
    if 'executable doesn' in log or 'distribution' in log and 'not found' in log:
        why = 'browser_not_found'
    elif 'access is denied' in log or 'permission denied' in log or 'eperm' in log or 'winerror 5]' in log:
        why = 'access_denied'
    elif 'disabled by policy' in log or 'disallowed by policy' in log or 'blocked by group policy' in log:
        why = 'policy_message'
    elif code == 124 or 'timeout' in log or 'TimeoutError' in out:
        why = 'timeout'
    elif 'closed' in log or 'process did exit' in log:
        why = 'closed'
    else:
        why = next((s.split(' ',1)[1] for s in out.splitlines() if s.startswith('ERROR ')), 'failed')
    detail = ' process_started=yes' if '<launched> pid=' in log else ''
    return f'FAIL stage={phase} reason={why}{detail}'

def run_one(channel, style, headless):
    cmd = [sys.executable, '-B', '-u', str(Path(__file__).resolve()), '--channel', channel, '--child', style]
    if headless:
        cmd.append('--headless')
    start = time.monotonic()
    env = dict(os.environ, DEBUG='pw:browser', PYTHONUTF8='1')
    try:
        res = subprocess.run(cmd, capture_output=True, timeout=48, env=env)
        code, out, err = res.returncode, res.stdout, res.stderr
    except subprocess.TimeoutExpired as exc:
        code, out, err = 124, exc.stdout or b'', exc.stderr or b''
    except OSError as exc:
        return 'FAIL stage=python reason=' + type(exc).__name__
    # Never print the command line, browser profile path or raw browser logs.
    summary = classify(code, out.decode('utf-8','replace'), err.decode('utf-8','replace'))
    return f'{summary} ({time.monotonic()-start:.1f}s)'

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--channel', choices=['chrome','msedge','both'], default='chrome')
    parser.add_argument('--child', choices=['direct','thread'], help=argparse.SUPPRESS)
    parser.add_argument('--headless', action='store_true', help='Optional non-visible comparison only')
    args = parser.parse_args()
    if args.child:
        return child(args)
    runtime()
    print('Python path (local reference only):',sys.executable)
    try:
        version = metadata.version('playwright')
    except metadata.PackageNotFoundError:
        version = 'unknown'
    print('Python', sys.version.split()[0], '| Playwright',version,'|', 'headless' if args.headless else 'visible')
    if not util.find_spec('playwright'):
        print('FAIL stage=import reason=playwright_not_found')
        return 1
    print('Local blank page only. No report data, no website and no login.')
    print('Each browser launch has a 30-second limit. Please let windows close automatically.')
    channels = ('chrome','msedge') if args.channel == 'both' else (args.channel,)
    ok = True
    for channel in channels:
        for style in ('direct','thread'):
            print(f'{channel:7} {style:6}',end='  ',flush=True)
            result = run_one(channel, style, args.headless)
            print(result,flush=True)
            ok = ok and result.startswith('PASS')
    print('direct = standalone style | thread = Manager style | not an SSO or network test')
    return 0 if ok else 1

if __name__ == '__main__':
    sys.exit(main())
