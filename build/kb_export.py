#!/usr/bin/env python3
"""從 contract-kb 正式庫（公開資料）抽出審約台需要的規則、依據與統計，寫成 docs/kb/*.json。

用法：python3 build/kb_export.py [kb.sqlite 路徑]
- 只讀正式庫（唯讀開啟），不改 contract-kb。
- 所有文字逐字取自資料庫欄位（rule.title_zh、rule_basis.quote、law_article.text …），不改寫。
- 每段引文用 quote_sha256 再驗一次，對不上就中止。
"""
import hashlib, json, os, sqlite3, sys

KB = sys.argv[1] if len(sys.argv) > 1 else os.path.expanduser('~/Projects/contract-kb/data/build/kb.sqlite')
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'docs', 'kb')
os.makedirs(os.path.join(OUT, 'tw'), exist_ok=True)
db = sqlite3.connect(f'file:{KB}?mode=ro', uri=True)
db.row_factory = sqlite3.Row
q = lambda s, *a: db.execute(s, a).fetchall()
sha = lambda t: hashlib.sha256(t.encode('utf-8')).hexdigest()

meta = {r['key']: r['value'] for r in q('select key, value from kb_meta')}
law_names = {r['id']: r['name'] for r in q('select id, name from law')}


def law_ref(aid):
    a = q('select law_id, article_no, text from law_article where id=?', aid)[0]
    return {'id': aid, 'law': law_names[a['law_id']], 'no': a['article_no'], 'full': a['text']}


def basis(rule_id):
    out = []
    for b in q('''select b.role, b.law_article_id, b.section_id, b.stat_contract_type_id, b.stat_clause_type_id, b.quote, b.quote_sha256
                  from rule_basis b where b.rule_id=? order by b.id''', rule_id):
        if sha(b['quote']) != b['quote_sha256']:
            raise SystemExit(f'引文雜湊不符：{rule_id}')
        x = {'role': b['role'], 'quote': b['quote']}
        if b['law_article_id']:
            lr = law_ref(b['law_article_id'])
            if b['quote'] not in lr['full']:
                raise SystemExit(f'法條引文不在條文全文中：{rule_id} {b["law_article_id"]}')
            x.update(kind='law', **lr)
        elif b['section_id']:
            s = q('''select s.number_raw, s.title, d.title dt, d.url, d.published_on from section s join document d on d.id=s.document_id
                     where s.id=?''', b['section_id'])[0]
            x.update(kind='section', doc=s['dt'], url=s['url'], date=s['published_on'])
        else:
            x.update(kind='stat', ct=b['stat_contract_type_id'], clause=b['stat_clause_type_id'])
        out.append(x)
    return out


# ---------- 中文定型化契約：應記載／不得記載 ----------
tw_index = []
law_dedupe = {}
for t in q('''select t.id, t.label_zh, d.id did, d.title, d.url, d.published_on from contract_type t
              join document d on d.contract_type_id=t.id and d.kind='mandatory_items'
              where t.id glob 'tw:*' order by t.id'''):
    rules = q('''select r.id, r.title_zh, r.severity, r.status, r.review_note, r.pos_preferred, r.pos_unacceptable, r.escalate_when from rule r join rule_scope s on s.rule_id=r.id
                 where s.contract_type_id=? and r.id glob 'EY-*' order by r.id''', t['id'])
    items = []
    for r in rules:
        bs = basis(r['id'])
        sec = [b for b in bs if b['kind'] == 'section']
        laws = []
        for b in bs:
            if b['kind'] == 'law':
                law_dedupe[b['id']] = {k: b[k] for k in ('law', 'no', 'full')}
                laws.append({'id': b['id'], 'quote': b['quote']})
        kind = 'M' if '-M' in r['id'] else 'N'
        items.append({'id': r['id'], 'k': kind, 'title': r['title_zh'], 'text': sec[0]['quote'] if sec else '',
                      'sev': r['severity'], 'status': r['status'], 'laws': laws, 'pref': r['pos_preferred'], 'no': r['pos_unacceptable'], 'esc': r['escalate_when'],
                      'ask': [x['question'] for x in q('select question from confirm_question where rule_id=?', r['id'])]})
    if not items:
        continue
    tpl = q("select title, url from document where contract_type_id=? and kind='template' and extract_status='ok'", t['id'])
    fn = 'tw/' + t['did'].split(':')[-1] + '.json'
    doc = {'type': t['id'], 'label': t['label_zh'], 'src': {'title': t['title'], 'url': t['url'], 'date': t['published_on']}, 'items': items}
    with open(os.path.join(OUT, fn), 'w', encoding='utf-8') as f:
        json.dump(doc, f, ensure_ascii=False, separators=(',', ':'))
    tw_index.append({'type': t['id'], 'label': t['label_zh'], 'file': fn, 'm': sum(i['k'] == 'M' for i in items), 'n': sum(i['k'] == 'N' for i in items),
                     'src': doc['src'], 'tpl': [{'title': x['title'], 'url': x['url']} for x in tpl]})

# ---------- CUAD 條款類型與市場出現率 ----------
clauses = {r['id']: {'en': r['label_en'], 'zh': r['label_zh']} for r in q("select id, label_en, label_zh from clause_type where source_id='cuad'")}
stats = {}
for r in q('''select s.contract_type_id ct, t.label_en, t.label_zh, s.clause_type_id c, s.n_docs n, s.k_with_clause k
              from clause_stat s join contract_type t on t.id=s.contract_type_id'''):
    e = stats.setdefault(r['ct'], {'en': r['label_en'], 'zh': r['label_zh'], 'n': r['n'], 'k': {}})
    e['k'][r['c']] = r['k']

# ---------- 經銷／代理 Playbook（草稿，待律師確認） ----------
playbook = []
for r in q("select * from rule where origin='playbook' order by id"):
    sc = q('select contract_type_id ct, party_role role, jurisdiction j from rule_scope where rule_id=?', r['id'])
    bs = basis(r['id'])
    for b in bs:
        if b['kind'] == 'law':
            law_dedupe[b['id']] = {k: b[k] for k in ('law', 'no', 'full')}
            for k in ('law', 'no', 'full'):
                b.pop(k)
    playbook.append({'id': r['id'], 'title': r['title_zh'], 'clause': r['clause_type_id'], 'sev': r['severity'], 'status': r['status'],
                     'pref': r['pos_preferred'], 'fallback': r['pos_fallback'], 'no': r['pos_unacceptable'], 'escalate': r['escalate_when'],
                     'note': r['review_note'], 'scope': [dict(x) for x in sc], 'basis': bs,
                     'ask': [x['question'] for x in q('select question from confirm_question where rule_id=?', r['id'])]})

# ---------- 標準條款參考：Common Paper（CC BY 4.0）逐字 ----------
# 審閱主題（engine.js 的 fix 主題）→ SALI 條款類型；同一類型取 CSA（雲端服務標準條款）優先。
# 只收能獨立使用的條款（不引用範本其他條號、不限於特定產品，例如 DPA 的稽核、BAA 的終止就不收）
STD = {'governing_law': 'sali:RCinm0jvGGkzcHth7AnasRI', 'assignment': 'sali:RBBtDifX6Pckw5d02IiBWFF', 'change_of_control': 'sali:RBBtDifX6Pckw5d02IiBWFF',
       'third_party': 'sali:RDsQrw7ploG6C5BFKKNiJc', 'liability_cap': 'sali:RD0R9lAU0GYr2Rm3CDcMWQn', 
       'indemnity': 'sali:R9oz08cWJcI23x0nYU1h0it', 'notices': 'sali:R9sy70TmYoM9eLAjF7rfva2', 'force_majeure': 'sali:R7mT3oM7UJnGCUIq15FYip5',
       'entire_agreement': 'sali:R906atF1FPFvNXecNuVymyC',  'anti_corruption': 'sali:RVKj4pw4RpRSJCBRSnPlqc',
        'relationship': 'sali:RmGWxkvj4y9mflPYYkZgFo', 'headings': 'sali:RZZlfanLu9Ki7pZMh7RB49',
        'confidentiality_definition': 'sali:RDOq8HJJl8YdcwBdCZmjlOW', 
       'insurance': 'cuad:Insurance'}
src_cp = q("select homepage_url, license from source where id='commonpaper'")[0]
std = {}
for topic, ct in STD.items():
    rows = q('''select s.text, s.title, s.number_raw, d.title dt, d.id did from section s join document d on d.id=s.document_id
                where d.source_id='commonpaper' and s.clause_type_id=? and length(s.text) < 1600
                order by (d.id='cp:CSA__CSA') desc, length(s.text) limit 1''', ct)
    if rows:
        r = rows[0]
        std[topic] = {'title': r['title'], 'text': r['text'], 'doc': r['dt'], 'sec': r['number_raw'], 'license': src_cp['license'], 'url': src_cp['homepage_url'], 'ct': ct}

index = {'std': std, 'kb_version': meta.get('kb_version'), 'built_at': meta.get('built_at'), 'content_digest': meta.get('content_digest'),
         'source': 'https://github.com/ElaineChi-art/contract-kb', 'tw': tw_index, 'clauses': clauses, 'stats': stats,
         'playbook': playbook, 'laws': law_dedupe}
with open(os.path.join(OUT, 'index.json'), 'w', encoding='utf-8') as f:
    json.dump(index, f, ensure_ascii=False, separators=(',', ':'))
print('kb', meta.get('kb_version'), '｜定型化契約類型', len(tw_index), '｜規則', sum(t['m'] + t['n'] for t in tw_index),
      '｜Playbook', len(playbook), '｜CUAD 契約類型', len(stats), '｜法條', len(law_dedupe), '｜標準條款', len(std))
