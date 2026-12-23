# 審約台 v4 端到端測試（Chromium；只用公開測試檔）：
#   python test/desk_ui.py 輸出夾 測試檔.docx [更多測試檔…]
#   BASE=https://elainechi-art.github.io/contract/ python test/desk_ui.py …   ← 測線上版
# 桌機（1440×900、1280×800）與 iPhone 13（390×844）各跑一次：上傳 → 審約台 → 接受／改寫／略過 → 匯出 Word；
# 檢查：追蹤修訂（w:ins/w:del）與批註存在、沒有 JS 錯誤、所有網路請求都不含契約文字。
import sys, os, re, json, zipfile, http.server, threading
from playwright.sync_api import sync_playwright

out, *files = sys.argv[1:]
os.makedirs(out, exist_ok=True)
root = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'docs')
base = os.environ.get('BASE')
if not base:
    class Q(http.server.SimpleHTTPRequestHandler):
        def __init__(s, *a, **k): super().__init__(*a, directory=root, **k)
        def log_message(s, *a): pass
    srv = http.server.ThreadingHTTPServer(('127.0.0.1', 0), Q); threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f'http://127.0.0.1:{srv.server_port}/'


def doc_text(f):
    if not f.endswith('.docx'): return [l.strip() for l in open(f, encoding='utf8') if l.strip()]
    z = zipfile.ZipFile(f); x = z.read('word/document.xml').decode('utf8')
    return [re.sub(r'<[^>]+>', '', p) for p in re.findall(r'<w:p[ >].*?</w:p>', x)]


fails, report = [], []
with sync_playwright() as p:
    b = p.chromium.launch()
    for f in files:
        name = 'private' if os.environ.get('NOSHOT') else os.path.splitext(os.path.basename(f))[0]
        probes = [t for t in doc_text(f) if len(t) > 40][:40]   # 隱私檢查用：契約裡的句子
        probes = [t[5:35] for t in probes]
        for dev, vw in (('d', dict(viewport={'width': 1440, 'height': 900})), ('l', dict(viewport={'width': 1280, 'height': 800})), ('m', dict(viewport={'width': 390, 'height': 844}, device_scale_factor=3, is_mobile=True, has_touch=True))):
            net, errs = [], []
            cx = b.new_context(service_workers='block', accept_downloads=True, **vw); pg = cx.new_page()
            cx.on('request', lambda r: net.append((r.method, r.url, r.post_data or '')))
            pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('console', lambda m: errs.append('console ' + m.text) if m.type == 'error' and not ('404' in m.text and not os.environ.get('BASE')) else None)
            pg.on('response', lambda r: errs.append(f'HTTP {r.status} {r.url}') if r.status >= 400 and not r.url.endswith('/apps/unlock.js?v=2') else None)
            NOSHOT = bool(os.environ.get('NOSHOT'))  # 機密契約：不截圖、不存匯出檔
            shot = (lambda n: None) if NOSHOT else (lambda n: pg.screenshot(path=f'{out}/{name}_{dev}_{n}.png'))
            pg.goto(base); pg.wait_for_selector('[data-act="open"]')
            pg.set_input_files('#file', f); pg.wait_for_selector('[data-act="go"]:not([disabled])')
            import time; t0 = time.time()
            pg.click('[data-act="go"]'); pg.wait_for_selector('[data-tab]', state='attached', timeout=20000)
            if not pg.locator('.dk').count(): pg.click('[data-tab="desk"]:visible')
            pg.wait_for_selector('.dk', timeout=20000); t_ready = time.time() - t0
            pg.wait_for_timeout(400); shot('1_desk')
            if dev == 'm': pg.click('[data-dkv="ov"]'); pg.wait_for_timeout(250); shot('1b_overview'); pg.click('[data-dkv="cards"]'); pg.wait_for_timeout(200)
            n_cards = pg.locator('.kc').count()
            report.append(f'{name}/{dev}: 問題卡 {n_cards} 張｜開始審閱到審閱台可用 {t_ready:.1f} 秒')
            # 第一張卡：接受
            pg.locator('.kc .kh').first.click(); pg.wait_for_selector('.kc.open'); pg.wait_for_timeout(300); shot('2_open')
            pg.locator('.kc.open [data-dkd="acc"]').click(); pg.wait_for_timeout(300)
            # 找一張有建議修改的卡：接受；再找一張改寫
            acc = rw = 0
            for k in range(min(n_cards, 40)):
                op = pg.locator('.kc.open')
                if not op.count(): break
                has_red = op.locator('.rdl').count() > 0
                if has_red and acc < 3:
                    op.locator('[data-dkd="acc"]').click(); acc += 1
                elif not rw and op.locator('[data-dkd="rw"]').count():
                    op.locator('[data-dkd="rw"]').click(); pg.wait_for_selector('#rwt')
                    shot('3_rewrite')
                    t = pg.locator('#rwt').input_value()
                    pg.fill('#rwt', (t + ' [審閱者改寫]') if t else '[審閱者改寫]'); pg.click('[data-dkrw="save"]'); rw += 1
                elif k % 4 == 3:
                    op.locator('[data-dkd="skip"]').click()
                else:
                    cur = pg.evaluate("(document.querySelector('.kc.open')||{}).id")
                    pg.keyboard.press('j'); pg.wait_for_timeout(120)
                    if pg.evaluate("(document.querySelector('.kc.open')||{}).id") == cur: break
                pg.wait_for_timeout(150)
            if dev == 'm':
                pg.click('[data-dkv="doc"]'); pg.wait_for_timeout(300); shot('4_doc')
                pg.click('[data-dkv="cards"]')
            else:
                pg.evaluate('scrollTo(0,0)'); shot('4_after')
            # 依據展開
            sm = pg.locator('.kc.open details.dt3 > summary', has_text='依據')
            if sm.count():
                sm.first.click(); pg.wait_for_timeout(200); shot('5_basis')
            pg.click('[data-act="menu"]'); pg.click('[data-dk="export"]'); pg.wait_for_selector('[data-dk="xpgo"]'); shot('6_export')
            with pg.expect_download() as dl: pg.click('[data-dk="xpgo"]')
            if NOSHOT: o = dl.value.path()
            else: o = f'{out}/{name}_{dev}_審閱版.docx'; dl.value.save_as(o)
            z = zipfile.ZipFile(o); x = z.read('word/document.xml').decode('utf8'); cm = z.read('word/comments.xml').decode('utf8') if 'word/comments.xml' in z.namelist() else ''
            n_ins, n_del, n_c = len(re.findall(r'<w:ins ', x)), len(re.findall(r'<w:del ', x)), len(re.findall(r'<w:comment ', cm))
            rels = z.read('word/_rels/document.xml.rels').decode('utf8')
            report.append(f'  接受 {acc+1} 改寫 {rw}｜Word：w:ins {n_ins}、w:del {n_del}、批註 {n_c}、批註關聯 {"comments.xml" in rels}')
            if not (n_ins and n_c and 'comments.xml' in rels): fails.append(f'{name}/{dev} 匯出缺修訂或批註')
            if rw and '[審閱者改寫]' not in re.sub(r'<[^>]+>', '', x): fails.append(f'{name}/{dev} 改寫文字沒寫進 Word')
            if dev != 'm':  # 抽屜：契約類型、逐項結果、我方、審閱紀錄
                for k, sel in (('type', '[data-dk="type"]'), ('twrows', '[data-dk="twrows"]'), ('me', '[data-dk="me"]'), ('log', '[data-dk="log"]')):
                    if k == 'log': pg.click('[data-act="menu"]')
                    if pg.locator(sel).count():
                        pg.locator(sel).first.click(); pg.wait_for_selector('.sheet.on'); pg.wait_for_timeout(350); shot('7_' + k); pg.click('.sheet [data-close]'); pg.wait_for_timeout(300)
            # 隱私：任何請求的網址或內容都不可含契約文字
            leak = [(m, u) for (m, u, d) in net for pr in probes if pr and (pr in u or pr in d)]
            ext = sorted(set(re.sub(r'^(https?://[^/]+).*', r'\1', u) for (_, u, _) in net if not u.startswith(base)))
            posts = [(m, u) for (m, u, d) in net if m != 'GET']
            report.append(f'  網路請求 {len(net)} 筆（外部網域：{", ".join(ext) or "無"}；非 GET {len(posts)} 筆）｜含契約文字 {len(leak)} 筆｜JS 錯誤 {len(errs)}')
            if leak: fails.append(f'{name}/{dev} 有請求含契約文字')
            if errs: fails.append(f'{name}/{dev} JS 錯誤：{errs[:3]}')
            cx.close()
    b.close()
print('\n'.join(report))
print('失敗：' + '；'.join(fails) if fails else '全部通過')
sys.exit(1 if fails else 0)
