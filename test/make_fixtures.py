#!/usr/bin/env python3
"""從 contract-kb 正式庫（公開資料）做測試檔，不用任何客戶契約。
用法：python3 test/make_fixtures.py 輸出夾 [kb.sqlite]
產生：
  en_distributor.docx   CUAD 公開經銷契約（CC BY 4.0，The Atticus Project）
  zh_lease.docx         行政院公告「住宅租賃契約書範本」
  zh_lease_bad.docx     同一範本，另外加入三句違反「不得記載事項」的文字、審閱期改成一日（測試用）
  tpl.json / cuad.json  比對器與找條款的評估資料
"""
import json, os, re, sqlite3, sys
from docx import Document
from docx.shared import Pt

out = sys.argv[1]
kb = sys.argv[2] if len(sys.argv) > 2 else os.path.expanduser('~/Projects/contract-kb/data/build/kb.sqlite')
os.makedirs(out, exist_ok=True)
db = sqlite3.connect(f'file:{kb}?mode=ro', uri=True)
text = lambda did: db.execute('select text_clean from document_text where document_id=?', (did,)).fetchone()[0]


def save(paras, fn, font='Times New Roman'):
    d = Document()
    st = d.styles['Normal']; st.font.name = font; st.font.size = Pt(11)
    for p in paras:
        par = d.add_paragraph()
        r = par.add_run(p)
        if re.match(r'^(第[一二三四五六七八九十百]+條|[A-Z][A-Z \-]{8,}$)', p):
            r.bold = True
    d.save(os.path.join(out, fn))


# 英文：CUAD 經銷契約，空行分段
en = [re.sub(r'\s+', ' ', x).strip() for x in re.split(r'\n\s*\n', text('cuad:66c342bba9a7969a'))]
save([x for x in en if x], 'en_distributor.docx')

# 中文：住宅租賃契約書範本，逐行
zh = [x.strip() for x in text('ey:20a5b639aa6a').split('\n') if x.strip()]
save(zh, 'zh_lease.docx', '標楷體')
bad = []
for x in zh:
    if '契約審閱期間' in x:
        x = re.sub(r'審閱__日', '審閱一日', x)
    bad.append(x)
    if x.startswith('第七條'):
        bad.append('承租人不得遷入戶籍。')
    if x.startswith('第十條'):
        bad.append('出租人所提供之廣告僅供參考。')
    if x.startswith('第二十條') or x.startswith('第二十一條'):
        pass
bad.insert(next(i for i, x in enumerate(bad) if x.startswith('第一條')), '承租人同意拋棄審閱期間。')
save(bad, 'zh_lease_bad.docx', '標楷體')

rows = db.execute("""select d.id, d.contract_type_id, d.title, t.text_clean from document d join document_text t on t.document_id=d.id
                     where d.kind='template' and d.contract_type_id glob 'tw:*' and d.extract_status='ok'""").fetchall()
json.dump([dict(id=a, type=b, title=c, text=e) for a, b, c, e in rows], open(os.path.join(out, 'tpl.json'), 'w'), ensure_ascii=False)
docs = db.execute("select d.id, d.contract_type_id, t.text_raw from document d join document_text t on t.document_id=d.id where d.kind='real_contract'").fetchall()
ann = {}
for did, c, a, b in db.execute('select document_id, clause_type_id, char_start, char_end from annotation'):
    ann.setdefault(did, []).append([c, a, b])
json.dump([dict(id=i, ct=c, text=t, ann=ann.get(i, [])) for i, c, t in docs], open(os.path.join(out, 'cuad.json'), 'w'))
print('ok', out)
