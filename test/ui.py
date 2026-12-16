# 端到端測試（只用 Chromium）：python test/ui.py 輸出夾 委託.txt 檔1 [檔2 …]；會記錄所有對外連線
import sys, json, re, http.server, threading, functools, os
from playwright.sync_api import sync_playwright
out, reqf, *files = sys.argv[1:]; root = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'docs')
base = os.environ.get('BASE')
if not base:
    H = functools.partial(http.server.SimpleHTTPRequestHandler, directory=root); H.log_message = lambda *a: None
    class Q(http.server.SimpleHTTPRequestHandler):
        def __init__(s, *a, **k): super().__init__(*a, directory=root, **k)
        def log_message(s, *a): pass
    srv = http.server.ThreadingHTTPServer(('127.0.0.1', 0), Q); threading.Thread(target=srv.serve_forever, daemon=True).start(); base = f'http://127.0.0.1:{srv.server_port}/'
net, errs = [], []
with sync_playwright() as p:
    b = p.chromium.launch()
    for name, vw in (('m', dict(viewport={'width': 390, 'height': 844}, device_scale_factor=2, is_mobile=True, has_touch=True)), ('d', dict(viewport={'width': 1440, 'height': 900}))):
        cx = b.new_context(service_workers='block', accept_downloads=True, **vw); pg = cx.new_page()
        cx.on('request', lambda r: net.append((r.method, r.url, len(r.post_data or '')))); pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('console', lambda m: errs.append('console ' + m.text) if m.type == 'error' else None)
        sh = lambda n: pg.screenshot(path=f'{out}/{name}_{n}.png')
        pg.goto(base); pg.wait_for_timeout(600); sh('0home')
        pg.set_input_files('#file', files); pg.wait_for_function('()=>!document.querySelector("#busy").classList.contains("on")', timeout=240000); pg.wait_for_timeout(300)
        if reqf != 'none': pg.fill('#req', open(reqf, encoding='utf8').read())
        pg.locator('.sd button').nth(int(os.environ.get('SIDE', 0))).click(); pg.wait_for_timeout(200); sh('1intake'); print(name, pg.locator('.fr').all_inner_texts())
        pg.click('[data-act="go"]'); pg.wait_for_timeout(500); sh('2sum'); pg.screenshot(path=f'{out}/{name}_2sum_full.png', full_page=True)
        if name == 'm': print(pg.inner_text('#tab')[:6000])
        over = pg.evaluate('document.documentElement.scrollWidth-innerWidth'); print('overflow', over)
        for t in ('risk', 'cmp', 'more', 'rev'):
            if pg.locator(f'.seg [data-tab="{t}"]').count(): pg.locator(f'.seg [data-tab="{t}"]').first.click(); pg.wait_for_timeout(400); sh('3' + t); print(t, 'overflow', pg.evaluate('document.documentElement.scrollWidth-innerWidth'))
        if pg.locator('[data-mkgo="1"]:visible').count():
            pg.locator('[data-mkgo="1"]:visible').last.click(); pg.wait_for_timeout(900); sh('4mark'); [pg.evaluate("document.querySelector('#sheet [data-mkgo=\"1\"],#rpane [data-mkgo=\"1\"]').click()") or pg.wait_for_timeout(700) for _ in range(6)]; sh('4mark7')
            pg.evaluate('closeSheet()'); pg.wait_for_timeout(400)
            for m in ('new', 'old'): pg.click(f'[data-mkm="{m}"]'); pg.wait_for_timeout(200); sh('4' + m)
            pg.click('[data-mkoff]'); pg.wait_for_timeout(300); sh('4tool')
        nx = pg.locator('[data-act="next"]:visible').first if name == 'm' else pg.locator('#rpane .rk2').first
        if nx.count(): nx.click(); pg.wait_for_timeout(1300); sh('5card')
        if name == 'm' and pg.locator('#sheet.on [data-act="snext"]').count() == 0 and pg.locator('[data-act="opencur"]').count(): pg.click('[data-act="opencur"]'); pg.wait_for_timeout(600); sh('5cardopen')
        pg.evaluate('closeSheet()'); pg.wait_for_timeout(400)
        pg.click('[data-act="export"]'); pg.wait_for_timeout(500); sh('6export')
        for x in ('track', 'memo'):
            if pg.locator(f'[data-xp="{x}"]').count():
                with pg.expect_download() as dl: pg.click(f'[data-xp="{x}"]')
                dl.value.save_as(f'{out}/{name}_{x}.docx'); pg.wait_for_timeout(500); pg.click('[data-act="export"]'); pg.wait_for_timeout(300)
        pg.evaluate('closeSheet()'); pg.wait_for_timeout(300); pg.click('.back'); pg.wait_for_timeout(500); sh('7recent')
        if pg.locator('[data-case]').count(): pg.locator('[data-case]').first.click(); pg.wait_for_timeout(500); print('reopen', pg.locator('.seg button').all_inner_texts())
        cx.close()
    b.close()
hosts = {}
for m, u, n in net: h = re.sub(r'^(\w+:(?://[^/]+)?).*', r'\1', u)[:60]; hosts.setdefault((m, h), [0, 0]); hosts[(m, h)][0] += 1; hosts[(m, h)][1] += n
print('NET', hosts); json.dump(net, open(out + '/net.json', 'w')); print('ERR', [e for e in errs if 'unlock.js' not in e and '404' not in e][:10])
