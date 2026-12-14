"""把課程條款庫＋清單＋範本契約練習檔打包加密成 docs/lib.enc（課程內容有版權，只放加密版）。
鑰匙專屬本 App：~/Library/Kaoshi/contract-key.txt；網址 #k=<key> 開一次即記住。
客戶契約（_in/ 底下）絕不打包。"""
import base64, gzip, json, os, re
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
lib = json.load(open(os.path.join(ROOT, 'lib', 'clauses.json'), encoding='utf-8'))
SAMPLES = ['1 - ABC - MSA Bilingual', '3 - ABC - NDA - English - Bilateral - Version B', '6 - ABC - MOU - English - Binding',
           '7 - ABC - MOU - English - Non Binding', '17 - Employment Offer Letter - English', '18 - Employment - Mutual Termination Agreement - English']
NAMES = {'1': '主服務協議 MSA（雙語）', '3': '保密協議 NDA（英文，雙務）', '6': '備忘錄 MOU（有拘束力）', '7': '備忘錄 MOU（無拘束力）', '17': '聘僱函 Offer Letter', '18': '兩願終止聘僱協議'}
samples = []
for s in SAMPLES:
    t = open(os.path.join(ROOT, '_in', 'txt', s + '.txt'), encoding='utf-8').read()
    t = re.sub(r'=== p\d+ ===', '\n', t)
    samples.append({'id': s.split(' ')[0], 'name': NAMES[s.split(' ')[0]], 'doc': s, 'text': t})
out = {'topics': lib['topics'], 'checklists': lib['checklists'], 'samples': samples}
k = open(os.path.expanduser('~/Library/Kaoshi/contract-key.txt')).read().strip()
key = base64.urlsafe_b64decode(k + '=' * (-len(k) % 4))
raw = gzip.compress(json.dumps(out, ensure_ascii=False, separators=(',', ':')).encode(), 9, mtime=0)
iv = os.urandom(12)
open(os.path.join(ROOT, 'docs', 'lib.enc'), 'wb').write(iv + AESGCM(key).encrypt(iv, raw, b'contract'))
print('lib.enc', len(raw), 'bytes gz；主題', len(out['topics']), '清單', len(out['checklists']), '範本', len(samples))
