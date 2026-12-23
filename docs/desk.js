/* 審約台 v4：左邊契約原文（保留條號、問題處標記），右邊逐條問題卡（問題 → 建議改法 → 依據），
   每張卡「接受／改寫／略過」並留審閱紀錄；底部匯出 Word 追蹤修訂（w:ins/w:del）＋批註。
   規則與依據：engine.js／more.js（經銷代理等）＋ docs/kb（行政院應記載／不得記載事項、CUAD 出現率、Playbook、Common Paper 標準條款，皆逐字）。
   找條款：finder.js（可插拔；現在是關鍵字規則）。
   全部在這台裝置執行：契約文字不會送到任何伺服器（只下載本站的規則檔）。 */
(function () {
'use strict';
const SEVO = { '高': 0, '中': 1, '低': 2, '提示': 3 };
const SEVK = ['k0', 'k1', 'k2', 'k3'];
const sk = x => x.good ? 'kg' : SEVK[SEVO[x.sev] ?? 3];
const CT = { dist: 'sali:RxvDJ1zl0ikIMMjfefcuyp', agency: 'sali:RBRk57HnoeUG7VzVl0wovTe', license: 'sali:RKKRGOkIme6pnG2BSePt1Z', service: 'sali:RZ2ygZBRYA0HT25x0f50Du', jv: 'sali:RDQxFX5gW03WCTdtQbAvABt' };
const RULE2CUAD = { cap_indemnity: 'Cap On Liability', cap_oneside: 'Cap On Liability', renewal: 'Renewal Term', territory: 'Exclusivity', existing_channels: 'Exclusivity',
  trademark: 'License Grant', sub: 'Anti-Assignment', tw_choice: 'Governing Law', tw_19: 'Price Restrictions', tw_20: 'Non-Compete', warranty_excl: 'Warranty Duration', supply: 'Minimum Commitment' };
const CUAD2STD = { 'cuad:Governing Law': 'governing_law', 'cuad:Anti-Assignment': 'assignment', 'cuad:Cap On Liability': 'liability_cap', 'cuad:Insurance': 'insurance', 'cuad:Third Party Beneficiary': 'third_party', 'cuad:Change Of Control': 'change_of_control' };
const META = new Set(['cuad:Document Name', 'cuad:Parties', 'cuad:Agreement Date', 'cuad:Effective Date']);
const MISSING = new Set(['tw_must', 'cuad_missing', 'tw_type', 'ck_missing', 'boiler']);

/* ---------- 問題分類：依「問題是什麼」分組（取代高／中／低）。只用規則本身的性質與引擎已知的資料 ---------- */
const CATS = [
  ['law', '違反法規／不得記載'], ['missing', '缺漏條款／應記載事項'], ['position', '偏離我方立場'], ['conflict', '內部不一致／交叉引用'],
  ['vague', '用語不明確'], ['form', '格式與完稿'], ['lawnote', '法規適用提示'], ['other', '其他注意事項']];
const CATI = Object.fromEntries(CATS.map(([k], n) => [k, n]));
const R_LAW = new Set(['tw_mustnot', 'tw_num', 'tw_19', 'tw_222', 'disease_name']);
const R_MISS = new Set(['tw_must', 'ck_missing', 'boiler', 'compliance', 'conf_exceptions', 'reg_comply', 'late_payment', 'no_title', 'no_comp', 'buyback', 'fm_payment', 'non_reliance',
  'warranty_excl', 'recall', 'term_initial', 'po_form', 'arbitration', 'tw_arb', 'trademark', 'existing_channels', 'territory', 'sub', 'tw_pdpa', 'conf_term', 'cuad_missing', 'lang_id', 'cisg']);
const R_POS = new Set(['cap_oneside', 'unilateral', 'any_breach', 'merger_term', 'cap_zero', 'supply']);
const R_CONF = new Set(['xref', 'period_term', 'period_notice', 'consistency', 'term_conflict', 'start_mismatch', 'defcase', 'price_blank', 'terr_foreign']);
const R_VAGUE = new Set(['subjective', 'slash', 'date_anchor', 'incoterm', 'undefined', 'cap_indemnity', 'importer', 'tw_252']);
const R_FORM = new Set(['numgap', 'placeholder', 'eff_past', 'boiler_embedded', 'excl_in_fm']);
const R_NOTE = new Set(['tw_cpa', 'tw_choice', 'tw_20', 'tw_tsa', 'reg_fact', 'renewal', 'tw_type']);
function catOf(x) {
  if (x.good) return 'good';
  const r = x.rule, me = typeof DOC !== 'undefined' && DOC ? DOC.me : null;
  if (r === 'tw_9_1') return x.sev === '高' ? 'law' : 'lawnote';
  if (R_LAW.has(r)) return 'law';
  if (r === 'title') return x.sev === '低' ? 'missing' : 'conflict';
  if (r === 'mou_binding') return x.sev === '高' ? 'missing' : 'lawnote';
  if (r === 'party') return x.sev === '低' ? 'missing' : 'form';
  if (R_MISS.has(r)) return 'missing';
  // 選了我方之後：引擎標明「對另一方有利」的條款歸入「偏離我方立場」
  if (me && x.sug && x.sug.fav && x.sug.fav !== me) return 'position';
  if (R_POS.has(r)) return 'position';
  if (R_CONF.has(r)) return 'conflict';
  if (R_VAGUE.has(r)) return 'vague';
  if (R_FORM.has(r)) return 'form';
  if (R_NOTE.has(r)) return 'lawnote';
  return 'other';
}
const catName = k => k === 'good' ? '對我方有利' : k === 'position' && !(typeof DOC !== 'undefined' && DOC && DOC.me) ? '條款偏向一方' : (CATS.find(c => c[0] === k) || CATS[7])[1];
const ICO = {
  law: '<circle cx="6" cy="6" r="4.6"/><path d="M2.8 9.2l6.4-6.4"/>',
  missing: '<rect x="1.6" y="1.6" width="8.8" height="8.8" rx="1.5" stroke-dasharray="2 1.6"/>',
  position: '<path d="M6 1.5v9M2.5 10.5h7M1.5 4.5h9M3 4.5L1.5 8h3zM9 4.5L7.5 8h3z"/>',
  conflict: '<path d="M2 4.5h8M2 7.5h8M8.5 1.8L3.5 10.2"/>',
  vague: '<circle cx="6" cy="6" r="4.6"/><path d="M4.6 4.7a1.5 1.5 0 112.1 1.4c-.5.2-.7.5-.7 1v.3"/><circle cx="6" cy="8.9" r=".35" fill="currentColor"/>',
  form: '<path d="M7 10.5V1.5M9 10.5V1.5M9.5 1.5H5.2a2.3 2.3 0 000 4.6H7"/>',
  lawnote: '<circle cx="6" cy="6" r="4.6"/><path d="M6 5.4v3.2"/><circle cx="6" cy="3.7" r=".35" fill="currentColor"/>',
  other: '<circle cx="6" cy="6" r="2"/>', good: '<path d="M2 6.4l2.6 2.5L10 3.4"/>' };
const icon = k => `<svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICO[k] || ICO.other}</svg>`;
const catBadge = x => { const k = catOf(x); return `<span class="cat c-${k}">${icon(k)}${esc(catName(k))}</span>`; };
const PRI = { '高': ['p0', '高'], '中': ['p1', '中'], '低': ['p2', '低'], '提示': ['p3', '參考'] };
const prio = (x, full) => { const p = PRI[x.sev] || PRI['提示']; return `<span class="prio ${p[0]}" title="需處理優先度：${p[1]}"><span class="bars" aria-hidden="true"><i></i><i></i><i></i></span>${full ? '需處理優先度 ' + p[1] : `<span class="vh">需處理優先度 ${p[1]}</span>`}</span>`; };
// 乾淨的問題標題：去掉開頭重複的條號（條號改用標籤顯示一次），長清單移到內文
const TT = {
  reg_comply: () => '未約定法規遵循責任（受管制商品）', compliance: () => '未約定守法／反貪腐條款', non_reliance: () => '完整協議條款欠缺不信賴聲明',
  fm_payment: () => '不可抗力未排除付款義務', late_payment: () => '未約定遲延付款效果', warranty_excl: () => '未排除默示保證',
  recall: () => '召回條款欠缺批號追溯與配合義務', territory: () => '未限制授權區域外銷售', sub: () => '未規定可否委任下游代理／分包',
  no_comp: () => '未約定終止或不續約時的補償', tw_pdpa: () => '個人資料未寫明特定目的', tw_arb: () => '仲裁條款未指定仲裁機構',
  tw_222: () => '免責條款未排除故意、重大過失', mou_binding: t => x => x.sev === '高' ? '未寫明備忘錄是否具法律拘束力' : t };
function cleanT(x) {
  let t = String(x.title || '').replace(/^(?:第\s*[\d一二三四五六七八九十百]+\s*條|Article\s+\d+|[A-Z]?\d+(?:\.\d+)*(?:\([a-z0-9ivx]+\))*)\s*[：:]\s*/i, ''), items = '', m;
  const r = x.rule;
  if (r === 'party') return { t: x.sev === '低' ? '當事人未載明登記編號' : '當事人設立地誤寫為地址', items };
  if (TT[r]) { const f = TT[r](t); return { t: typeof f === 'function' ? f(x) : f, items }; }
  if (r === 'tw_mustnot') return { t: `約定「${t.replace(/^含不得記載事項：/, '')}」`, items };
  if (r === 'tw_must') return { t: `未記載「${t.replace(/^可能漏寫應記載事項：/, '')}」`, items };
  if (r === 'ck_missing' && (m = t.match(/^缺少「(.+)」$/))) return { t: '未約定' + m[1], items };
  if (r === 'tw_num') return { t: t.replace(/：/, ''), items };
  if (r === 'tw_252' && (m = t.match(/^違約金（[^）]*）：(.*)$/))) return { t: '違約金' + m[1].replace(/^沒有/, '未'), items };
  if (r === 'numgap' && (m = t.match(/從 \((.+?)\) 開始，看不到 \((.+?)\)/))) return { t: `款次編號不連續（缺 (${m[2]})）`, items };
  if ((m = t.match(/^(商標使用授權|仲裁條款)沒寫\s*(.+)$/))) return { t: m[1] === '仲裁條款' ? '仲裁條款欠缺必要要素' : '商標使用授權未設限制', items: m[2] };
  if ((m = t.match(/^保密條款缺少例外：(.+)$/))) return { t: '保密條款未設例外', items: m[1] };
  if ((m = t.match(/^([^：]{4,24})：(.{6,})$/)) && /、/.test(m[2])) return { t: m[1], items: m[2] };
  return { t, items };
}
const grpKey = x => catOf(x) + '|' + x.rule + '|' + cleanT(x).t;

/* ---------- 知識庫（公開資料，從本站下載） ---------- */
const KB = { idx: null, tw: {}, ev: null,
  async index() { if (!this.idx) { const r = await fetch('kb/index.json'); if (!r.ok) throw new Error('規則庫下載失敗'); this.idx = await r.json(); } return this.idx; },
  async twDoc(file) { if (!this.tw[file]) { const r = await fetch('kb/' + file); if (!r.ok) throw new Error('規則檔下載失敗'); this.tw[file] = await r.json(); } return this.tw[file]; },
  async evalInfo() { if (!this.ev) { try { const r = await fetch('kb/finder_eval.json'); this.ev = r.ok ? await r.json() : {}; } catch (e) { this.ev = {}; } } return this.ev; } };

const ST = { open: null, view: 'cards', filt: 'all', rw: null, showGood: false, grp: new Set(), center: 'ov', lbl: true };
const decKey = () => 'dec:' + DOC.id, logKey = () => 'log:' + DOC.id;
const decs = () => LS.get(decKey(), {});
function setDec(id, v) {
  const d = decs(); const x = DOC.v4.issues.find(y => y.id === id);
  if (v) d[id] = Object.assign({ at: Date.now() }, v); else delete d[id];
  LS.set(decKey(), d); LS.set('sv:' + DOC.id, Date.now()); if (window.saveCase) saveCase();
  const log = LS.get(logKey(), []); log.push({ at: Date.now(), id, title: x ? x.title : id, s: v ? v.s : 'undo', t: v && v.t ? v.t.slice(0, 400) : '' }); LS.set(logKey(), log.slice(-500));
}
const D_LABEL = { acc: '已接受', rw: '已改寫', skip: '已略過' };

/* ---------- 準備：類型、找條款、知識庫比對 ---------- */
function ctOf(r) {
  const t = (r.title || '') + ' ' + r.blocks.slice(0, 6).map(b => b.text).join(' ');
  if (r.kind === 'distribution') return /agen(?:cy|t)\b|代理|代辦/i.test(r.title || '') && !/distribut|經銷/i.test(r.title || '') ? CT.agency : CT.dist;
  if (/licen[cs]e agreement|授權(?:契約|合約|協議)/i.test(t)) return CT.license;
  if (r.kind === 'service') return CT.service; if (r.kind === 'jv') return CT.jv;
  return null;
}
function roleOf(ct, me, pinfo) {
  const p = (pinfo || []).find(x => x.term === me); if (!p || !p.role) return null;
  if (ct === CT.agency) return p.role === 'seller' ? 'principal' : 'agent';
  return p.role === 'seller' ? 'supplier' : 'distributor';
}
const lawLabel = (no) => '第' + no + '條';
async function prepare(doc) {
  const idx = await KB.index(), ev = await KB.evalInfo(), r = doc.r, text = r.blocks.map(b => b.text).join('\n');
  const v = { ready: true, idx, ev, ct: ctOf(r), tw: null, det: KBM.detect(idx, r.title, text), zh: KBM.cjkShare(text) >= 0.5 };
  const pick = LS.get('tw:' + doc.id, null);
  const entry = pick === 'none' ? null : pick ? idx.tw.find(t => t.type === pick) : (v.det[0] && v.det[0].score >= 1 ? idx.tw.find(t => t.type === v.det[0].type) : null);
  if (entry) { const tw = await KB.twDoc(entry.file); v.tw = { entry, res: KBM.check(tw, r.blocks, { kbVersion: idx.kb_version }), auto: !pick }; }
  const P = await FINDER.classify(r.blocks.map(b => b.text));
  v.P = P; v.types = P.map(p => FINDER.top(p)); v.strong = P.map(p => FINDER.top(p, 0.9));
  v.finder = { id: FINDER.impl.id, label: FINDER.impl.label, note: FINDER.note };
  doc.v4 = v; assemble(doc);
}
// 每次立場改變都重組問題清單（引擎問題＋知識庫問題＋缺漏條款）
function assemble(doc) {
  const v = doc.v4, r = doc.r, idx = v.idx;
  v.role = roleOf(v.ct, doc.me, r.pinfo);
  const list = r.issues.map(x => x);
  if (v.tw) for (const x of v.tw.res.issues) { x.id = 'kb_' + (x.kb.rule || x.rule) + (x.rule === 'tw_num' ? '_n' : ''); list.push(x); }
  // 市場上常見、本契約沒找到的條款（只用在可靠度夠的類型）
  const st = v.ct && idx.stats[v.ct];
  if (st && !v.zh) {
    const found = new Set(v.types.flat()), last = [...r.blocks].reverse().find(b => b.kind === 'para');
    const have = new Set(list.map(x => cuadOf(x, v)).filter(Boolean));
    for (const [c, k] of Object.entries(st.k)) {
      const e = (v.ev.types || {})[c] || {};
      if (META.has(c) || k / st.n < 0.5 || (e.dr || 0) < 0.8 || found.has(c) || have.has(c)) continue;
      const lab = idx.clauses[c], std = idx.std[CUAD2STD[c]];
      list.push({ id: 'cuad_' + c.slice(5).replace(/\W+/g, '_'), rule: 'cuad_missing', sev: '提示', title: `沒找到「${lab.zh}」條款`, cuad: c, where: [last.i], hits: [], anchor: null,
        detail: `CUAD 公開合約中，${st.zh}樣本 ${st.n} 份有 ${k} 份（${Math.round(100 * k / st.n)}%）有這類條款；本契約用「${v.finder.label}」沒有找到。這個方法在 CUAD 上找這類條款的文件層級召回率是 ${Math.round(100 * e.dr)}%，可能漏抓，請人工確認。`,
        src: 'CUAD（The Atticus Project，CC BY 4.0）律師標註統計，經 contract-kb 整理', fix: [], sug: std ? { edits: [{ i: last.i, after: true, ins: std.text.replace(/^\d+\.\s+/, '') }], zh: '可參考 Common Paper 標準條款補上（大寫詞是該範本封面頁的定義，套用時改成具體內容）。', src: 'Common Paper 標準條款' } : { edits: [] } });
    }
  }
  // 排序：先依問題類別（違反法規 → 缺漏 → 立場 → 不一致 → 用語 → 格式 → 法規提示），再依需處理優先度、條文位置；
  // 同類別、同規則、同標題的問題排在一起（畫面上合併成一組，每一則仍可單獨決定）
  const pos = x => x.anchor && !MISSING.has(x.rule) ? x.anchor.i * 1e4 + x.anchor.a : 1e9;
  const bad = list.filter(x => !x.good).sort((a, b) => CATI[catOf(a)] - CATI[catOf(b)] || SEVO[a.sev] - SEVO[b.sev] || pos(a) - pos(b));
  const grp = new Map(); for (const x of bad) { const k = grpKey(x); if (!grp.has(k)) grp.set(k, []); grp.get(k).push(x); }
  v.groups = [...grp.entries()].map(([k, xs]) => ({ k, xs, cat: catOf(xs[0]) }));
  v.issues = v.groups.flatMap(g => g.xs);
  v.good = list.filter(x => x.good);
  v.num = {}; v.issues.forEach((x, k) => v.num[x.id] = k + 1); v.good.forEach((x, k) => v.num[x.id] = '有利' + (k + 1));
  v.anchorBy = {}; for (const x of v.issues.concat(v.good)) if (x.anchor && !MISSING.has(x.rule)) (v.anchorBy[x.anchor.i] = v.anchorBy[x.anchor.i] || []).push(x);
}
function cuadOf(x, v) {
  if (x.cuad) return x.cuad;
  if (RULE2CUAD[x.rule]) return 'cuad:' + RULE2CUAD[x.rule];
  const t = x.anchor && v.types[x.anchor.i]; return t && t.length ? t[0] : null;
}

/* ---------- 依據：全部逐字（法條、公告原文、統計數字、Playbook 立場） ---------- */
function evid(x) {
  const v = DOC.v4, idx = v.idx, E = { laws: [], tw: null, stat: null, pb: [], std: null };
  for (const k of x.laws || []) { const l = window.LAWS && window.LAWS[k]; if (l) E.laws.push({ name: l.law + ' ' + l.art, text: l.text, url: l.url }); }
  if (x.kb && x.kb.kind === 'tw') { E.tw = x.kb; for (const l of x.kb.laws || []) { const L = idx.laws[l.id]; if (L) E.laws.push({ name: L.law + ' ' + lawLabel(L.no), text: l.quote, full: L.full }); } }
  const c = cuadOf(x, v), st = v.ct && idx.stats[v.ct];
  if (c && st && st.k[c] != null) E.stat = { c, zh: idx.clauses[c].zh, en: idx.clauses[c].en, k: st.k[c], n: st.n, ct: st.zh };
  if (c) E.pb = idx.playbook.filter(p => p.clause === c && p.scope.some(s => s.ct === v.ct && (!s.role || s.role === v.role)) && (!/-[SDPA]$/.test(p.id) || p.scope.some(s => s.role === v.role)));
  for (const t of x.fix || []) if (idx.std[t]) { E.std = idx.std[t]; break; }
  if (!E.std && c && idx.std[CUAD2STD[c]]) E.std = idx.std[CUAD2STD[c]];
  return E;
}
function evidLines(x) { // 寫進 Word 批註的依據（逐字）
  const E = evid(x), o = [];
  for (const l of E.laws) o.push(`法條：${l.name}「${l.text}」`);
  if (E.tw) o.push(`公告原文（${E.tw.src.title}）：「${E.tw.item.trim()}」`);
  if (E.stat) o.push(`市場出現率：CUAD ${E.stat.ct}樣本 ${E.stat.n} 份中 ${E.stat.k} 份有「${E.stat.en}」條款`);
  for (const p of E.pb) o.push(`Playbook（草稿，待確認）${p.id}：偏好「${p.pref || '—'}」；退讓底線「${p.fallback || '—'}」；不可接受「${p.no || '—'}」`);
  return o;
}

/* ---------- 建議改法：接受用原建議；改寫用律師的文字 ---------- */
function rwTarget(x) {
  const ed = (x.sug && x.sug.edits) || [];
  if (ed.length && ed.every(e => e.after)) return { mode: 'after', i: ed[0].i, text: ed.map(e => e.ins).join('\n') };
  const A = x.anchor; if (!A) return null;
  const b = DOC.r.blocks[A.i], orig = b.text.slice(A.a, A.z); let t = orig;
  for (const e of ed.filter(e => !e.after && e.i === A.i && e.a >= A.a && e.z <= A.z).sort((p, q) => q.a - p.a)) t = t.slice(0, e.a - A.a) + e.ins + t.slice(e.z - A.a);
  return { mode: 'sent', i: A.i, a: A.a, z: A.z, orig, text: t };
}
function rwEdits(tg, txt) {
  if (tg.mode === 'after') return txt.trim() ? [{ i: tg.i, after: true, ins: txt.trim() }] : [];
  const o = tg.orig; let p = 0; while (p < o.length && p < txt.length && o[p] === txt[p]) p++;
  let s = 0; while (s < o.length - p && s < txt.length - p && o[o.length - 1 - s] === txt[txt.length - 1 - s]) s++;
  return [{ i: tg.i, a: tg.a + p, z: tg.z - s, ins: txt.slice(p, txt.length - s) }];
}
function editsOf(x, d) { if (!d || d.s === 'skip') return []; if (d.s === 'rw') return d.edits || []; return (x.sug && x.sug.edits) || []; }

/* ---------- 畫面：上方摘要列＋左條款目錄＋中間原文（紙張）＋右問題面板 ---------- */
// 條號標籤：中文「第 8 條」、英文「§8」；沒有條號＝前言；不指向特定條文＝全文
function tagOf(b) { const f = b ? b.ref || '' : ''; if (!b) return '全文'; if (!f) return '前言'; if (DOC.v4 && DOC.v4.zh) { const m = f.match(/^(\d+)(.*)$/); return m ? `第 ${m[1]} 條${m[2]}` : f; } return /^\d/.test(f) ? '§' + f : f; }
const refOf = tagOf;
const xTag = x => { const b = x.anchor ? DOC.r.blocks[x.anchor.i] : null; return b && !/^(?:tw_must|tw_type|cuad_missing|ck_missing|boiler)$/.test(x.rule) ? tagOf(b) : '全文'; };
const CHK = '<svg width="11" height="11" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 6.4l2.6 2.5L10 3.4"/></svg>';
const CHEV2 = '<svg class="cv" width="10" height="10" viewBox="0 0 10 10" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><path d="M3.5 2l3 3-3 3"/></svg>';
function lawOf(v) {
  const glaw = (() => { for (const b of DOC.r.blocks) if ((v.types[b.i] || []).includes('cuad:Governing Law')) { const m = b.text.match(/laws? of (?:the )?((?:State|Commonwealth|Province|Republic) of )?([A-Z][A-Za-z]+(?: [A-Z][A-Za-z]+){0,3})/); if (m) return (m[1] || '') + m[2] + '（' + tagOf(b) + '）'; } return ''; })();
  return DOC.r.facts && DOC.r.facts.law ? (DOC.r.facts.law === 'Singapore' ? '新加坡法' : DOC.r.facts.law === '中華民國' ? '中華民國法' : DOC.r.facts.law) : glaw || (v.zh && v.tw ? '未寫明（定型化契約）' : '未寫明');
}
function status() { if (!DOC || !DOC.v4 || !DOC.v4.ready) return null; const d = decs(), xs = DOC.v4.issues; return { total: xs.length, done: xs.filter(x => d[x.id]).length }; }
// 條款目錄：用引擎已有的條號與條文標題
function outline() {
  const r = DOC.r, v = DOC.v4, o = [], seen = new Set();
  for (const b of r.blocks) {
    if (!b.text || !b.text.trim()) continue;
    if (b.kind === 'head' && b.art != null) { if (seen.has('a' + b.art)) continue; seen.add('a' + b.art); o.push({ i: b.i, tag: v.zh ? `第 ${b.art} 條` : '§' + b.art, t: b.title || b.text, key: String(b.art) }); }
    else if (b.kind === 'para' && /^\d+$/.test(b.ref || '') && !seen.has('a' + b.ref) && !r.blocks.some(h => h.kind === 'head' && String(h.art) === b.ref)) {
      seen.add('a' + b.ref); const m = b.text.match(/^\s*([A-Z][A-Za-z'’&,\/ -]{2,48}?)[.:]\s/); o.push({ i: b.i, tag: tagOf(b), t: m ? m[1] : b.text.split(/\s+/).slice(0, 5).join(' ') + '…', key: b.ref });
    }
  }
  if (o.length < 3) return null;
  const first = r.blocks.find(b => b.text && b.text.trim());
  if (first && o[0].i > first.i) o.unshift({ i: first.i, tag: '前言', t: v.zh ? '標題與當事人' : 'Preamble', key: '' });
  return o;
}
const secOf = (o, i) => { let k = 0; for (let n = 0; n < o.length; n++) if (o[n].i <= i) k = n; return k; };

function T_desk() {
  if (!DOC.v4 || !DOC.v4.ready) {
    if (!DOC._v4p) DOC._v4p = prepare(DOC).then(() => { if (TAB === 'desk') render(); }).catch(e => { console.error(e); DOC._v4err = e.message || String(e); if (TAB === 'desk') render(); });
    return DOC._v4err ? `<div class="empty">審閱台載入失敗：${esc(DOC._v4err)}<br>可以先用「結論」「契約」分頁。</div>` : `<div class="dk-load" role="status"><span class="spin" aria-hidden="true"></span>正在逐條比對規則…</div>`;
  }
  assemble(DOC);
  const v = DOC.v4, d = decs(), xs = v.issues, done = xs.filter(x => d[x.id]).length;
  if (ST.open && !xs.concat(v.good).some(x => x.id === ST.open)) ST.open = null;
  const me = DOC.me ? (DOC.r.pinfo.find(p => p.term === DOC.me) || {}) : null;
  const typeName = v.tw ? `${v.tw.entry.label}（定型化契約）` : DOC.r.kindName;
  const ol = innerWidth >= 1200 ? outline() : null, cv = wide() ? ST.center : ST.view === 'ov' ? 'ov' : 'doc';
  return `<div class="dk ${ol ? 'has-ol' : ''}">
  <div class="dks" aria-label="契約摘要">
    <span class="kv"><small>契約類型</small><b>${esc(typeName)}</b><button class="lnk3" data-dk="type" aria-label="變更契約類型">變更</button></span>
    <span class="kv"><small>準據法</small><b>${esc(lawOf(v))}</b></span>
    <span class="kv"><small>我方立場</small><b>${me ? esc(me.term + (me.name ? '｜' + me.name : '')) : '中立（未選）'}</b><button class="lnk3" data-dk="me" aria-label="變更我方立場">變更</button></span>
    ${v.tw ? `<span class="kv kv-tw"><small>比對規則</small><b title="${esc(v.tw.entry.src.title)}">行政院公告：應記載 ${v.tw.entry.m} 項・不得記載 ${v.tw.entry.n} 項${v.tw.auto ? '（依標題判斷）' : ''}</b><button class="lnk3" data-dk="twrows">逐項結果</button></span>` : v.zh && v.det.length ? `<span class="kv kv-tw"><small>比對規則</small><b>可能是「${esc(v.det[0].label)}」定型化契約</b><button class="lnk3" data-dk="type">套用公告規則</button></span>` : ''}
    <span class="kv kv-sv" role="status" title="審閱決定、改寫與紀錄存在這台裝置的瀏覽器（IndexedDB／localStorage），不會上傳">${icon('good')}${LS.get('sv:' + DOC.id, 0) ? '已自動儲存・' + new Date(LS.get('sv:' + DOC.id, 0)).toLocaleTimeString('zh-TW', { hour: '2-digit', minute: '2-digit' }) : '自動儲存於本機'}</span>
    <span class="kv kv-n"><small>待處理</small><b>${xs.length - done}<span class="of">／共 ${xs.length}</span></b></span>
  </div>
  <div class="dkseg" role="tablist" aria-label="切換檢視">${[['ov', '總覽', ''], ['cards', '問題', xs.length], ['doc', '原文', '']].map(([k, t, n]) => `<button role="tab" aria-selected="${ST.view === k}" class="${ST.view === k ? 'on' : ''}" data-dkv="${k}">${t}${n !== '' ? ` <span class="n">${n}</span>` : ''}</button>`).join('')}<span class="dkseg-p">已處理 ${done}／${xs.length}</span></div>
  <div class="dkg v-${ST.view}">
    ${ol ? olHTML(ol) : ''}
    <section class="dkdoc c-${cv}" aria-label="${cv === 'ov' ? '合約總覽' : '契約原文'}">
      <div class="dkt"><div class="dkt-t" role="tablist" aria-label="中間區域">${[['ov', '總覽'], ['doc', '原文與條款標註']].map(([k, t]) => `<button role="tab" aria-selected="${ST.center === k}" class="${ST.center === k ? 'on' : ''}" data-dkc="${k}">${t}</button>`).join('')}</div>
        ${cv === 'doc' ? `<label class="tgl"><input type="checkbox" data-dklbl ${ST.lbl ? 'checked' : ''}><span>條款類型標註</span></label>` : ''}<span class="fnd" title="${esc(v.finder.note || '')}">${icon('lawnote')}找條款：${esc(v.finder.label)}<span class="mono">${esc(v.finder.id)}</span></span></div>
      ${cv === 'ov' ? `<div class="ovw">${overviewHTML(xs, d)}</div>` : `<article class="paper ${ST.lbl ? 'lbl' : ''}">${docHTML()}</article>`}
    </section>
    <aside class="dkc" aria-label="問題清單">${panelHTML(xs, d, done)}</aside>
  </div></div>`;
}
/* ---------- 總覽：契約基本資料＋審閱發現＋條款地圖（找條款逐段判斷） ---------- */
// 信心：找條款回傳 0–1；關鍵字規則只有 0.5（弱命中）／0.9（強命中），換成模型後就是模型機率，畫面不用改
const conf = p => p >= 0.85 ? ['p0', '高'] : p >= 0.65 ? ['p1', '中'] : ['p2', '低'];
const confHTML = (p, full) => { const c = conf(p); return `<span class="prio cf ${c[0]}" title="找條款信心 ${Math.round(p * 100)}%（${esc(DOC.v4.finder.id)}）"><span class="bars" aria-hidden="true"><i></i><i></i><i></i></span>${full ? `信心${c[1]}` : `<span class="vh">信心${c[1]}</span>`}</span>`; };
function clauseMap() {
  const v = DOC.v4, idx = v.idx, r = DOC.r, st = v.ct && idx.stats[v.ct], at = {};
  v.P.forEach((p, i) => { for (const [c, q] of Object.entries(p || {})) if (q >= 0.5 && !META.has(c)) (at[c] = at[c] || []).push([i, q]); });
  const keys = new Set(Object.keys(at)); if (st && !v.zh) for (const [c, k] of Object.entries(st.k)) if (!META.has(c) && k / st.n >= 0.3) keys.add(c);
  const rows = [...keys].filter(c => idx.clauses[c]).map(c => { const h = (at[c] || []).filter(([i]) => r.blocks[i]); const best = h.reduce((a, [, q]) => Math.max(a, q), 0);
    return { c, zh: idx.clauses[c].zh, en: idx.clauses[c].en, h, best, mk: st && st.k[c] != null ? [st.k[c], st.n] : null, dr: ((v.ev.types || {})[c] || {}).dr }; });
  rows.sort((a, b) => (!!b.h.length - !!a.h.length) || (a.h.length ? a.h[0][0] - b.h[0][0] : (b.mk ? b.mk[0] / b.mk[1] : 0) - (a.mk ? a.mk[0] / a.mk[1] : 0)));
  return { rows, st };
}
function overviewHTML(xs, d) {
  const v = DOC.v4, r = DOC.r, f = r.facts || {}, ps = (r.pinfo || []).length ? r.pinfo : (r.parties || []).map(t => ({ term: t }));
  const firstOf = c => { const k = v.P.findIndex(p => (p || {})[c] >= 0.5); return k >= 0 ? k : null; };
  const go = (i, t) => i != null && r.blocks[i] ? `<button class="tag tag-b" data-dkgo="${i}">${esc(t || tagOf(r.blocks[i]))}</button>` : '';
  const partyI = firstOf('cuad:Parties'), effI = firstOf('cuad:Effective Date') ?? firstOf('cuad:Agreement Date'), expI = firstOf('cuad:Expiration Date'), lawI = firstOf('cuad:Governing Law');
  const facts = [
    ['契約類型', esc(v.tw ? v.tw.entry.label + '（定型化契約）' : r.kindName), ''],
    ['當事人', ps.length ? ps.map(p => `<span class="pty">${esc(p.term)}${p.name ? `<small>${esc(p.name)}</small>` : ''}${p.role ? `<small>${p.role === 'seller' ? '供應／出租／授權方' : '買方／經銷／承租方'}</small>` : ''}</span>`).join('') : '<span class="mu">未能自動辨識</span>', go(partyI)],
    ['簽約／生效日', f.start && f.start.raw ? esc(f.start.raw) : '<span class="mu">未能自動擷取</span>', go(effI)],
    ['期間', f.years ? esc(f.years + ' 年') : '<span class="mu">未能自動擷取</span>', go(f.termAt != null ? f.termAt : expI)],
    ['準據法', esc(lawOf(v)), go(lawI)],
    ['爭議解決', f.forum ? esc(f.forum) : '<span class="mu">未能自動擷取</span>', go(f.forumAt)],
    ['我方立場', DOC.me ? esc(DOC.me) : '中立（未選）', '<button class="lnk3" data-dk="me">變更</button>']];
  const cnt = {}; for (const g of v.groups) cnt[g.cat] = (cnt[g.cat] || 0) + g.xs.length;
  const top = k => v.issues.filter(x => catOf(x) === k).reduce((a, x) => Math.min(a, SEVO[x.sev] ?? 3), 3);
  const max = Math.max(1, ...Object.values(cnt));
  const cats = CATS.filter(([k]) => cnt[k]).map(([k]) => { const td = v.issues.filter(x => catOf(x) === k && !d[x.id]).length; return `<button class="ovc" data-dkcat="${k}"><span class="cat c-${k}">${icon(k)}${esc(catName(k))}</span><span class="ovb" aria-hidden="true"><i style="width:${Math.round(100 * cnt[k] / max)}%"></i></span><span class="num">${cnt[k]}</span><span class="ovt">${td ? `待處理 ${td}` : '已處理'}</span>${prio({ sev: Object.keys(SEVO)[top(k)] })}</button>`; }).join('');
  const { rows, st } = clauseMap(), found = rows.filter(x => x.h.length).length;
  const cm = rows.map(x => `<tr class="${x.h.length ? '' : 'miss'}"><th scope="row"><b>${esc(x.zh)}</b><small>${esc(x.en)}</small></th>
    <td>${x.h.length ? `<span class="st st-ok">${icon('good')}已找到</span>` : `<span class="st st-no">${icon('missing')}未找到</span>${x.dr != null && x.dr < 0.8 ? `<small class="mu" title="此方法在 CUAD 律師標註上的文件層級召回率">可能漏抓（召回 ${Math.round(100 * x.dr)}%）</small>` : ''}`}</td>
    <td>${x.h.slice(0, 3).map(([i]) => go(i)).join('')}${x.h.length > 3 ? `<span class="mu">＋${x.h.length - 3}</span>` : ''}</td>
    <td>${x.h.length ? confHTML(x.best, true) : ''}</td>
    <td class="num">${x.mk ? `${Math.round(100 * x.mk[0] / x.mk[1])}%` : '—'}</td></tr>`).join('');
  const tw = v.tw ? v.tw.res.rows.filter(x => x.k === 'M') : null, twL = { ok: ['已記載', 'st-ok', 'good'], weak: ['可能已記載', 'st-w', 'vague'], missing: ['可能漏寫', 'st-no', 'missing'] };
  return `<header class="ov-h"><div class="eyb">合約總覽</div><h1>${esc(r.title || DOC.name)}</h1><p class="mu">${esc(DOC.name)}・${r.blocks.filter(b => b.text && b.text.trim()).length} 段・${esc(v.zh ? '中文' : '英文')}契約</p></header>
  <section class="ovs"><h2>基本資料</h2><dl class="facts">${facts.map(([k, val, src]) => `<div><dt>${k}</dt><dd><span class="fv">${val}</span>${src ? `<span class="fs">${src}</span>` : ''}</dd></div>`).join('')}</dl>
    <p class="note2">由引擎規則從原文擷取；「未能自動擷取」代表規則沒有抓到，不代表契約沒有寫。點條號可跳到原文。</p></section>
  <section class="ovs"><h2>審閱發現<span class="h2n">${xs.length} 則・依問題性質分類</span></h2><div class="ovcs">${cats || '<p class="mu">沒有找到問題。</p>'}</div></section>
  ${tw ? `<section class="ovs"><h2>行政院公告應記載事項<span class="h2n">${tw.filter(x => x.st === 'ok').length}／${tw.length} 項已記載</span></h2><p class="note2">${esc(v.tw.entry.src.title)}：逐項以文字相似度比對，需人工確認。<button class="lnk3" data-dk="twrows">看完整逐項結果</button></p>
    <table class="cmap"><thead><tr><th scope="col">應記載事項</th><th scope="col">比對結果</th><th scope="col">位置</th></tr></thead><tbody>${tw.map(x => { const L = twL[x.st] || ['需人工判斷', 'st-w', 'vague']; return `<tr class="${x.st === 'missing' ? 'miss' : ''}"><th scope="row"><b>${esc(x.title)}</b></th><td><span class="st ${L[1]}">${icon(L[2])}${L[0]}</span></td><td>${x.at != null ? go(x.at) : ''}</td></tr>`; }).join('')}</tbody></table></section>` : ''}
  <section class="ovs"><h2>條款地圖<span class="h2n">${found}／${rows.length} 類已找到</span></h2>
    <p class="note2">「找條款」逐段判斷每段屬於哪種條款（CUAD 41 類）。目前使用：${esc(v.finder.label)}（${esc(v.finder.id)}）${v.finder.note ? '・' + esc(v.finder.note) : ''}。${st && !v.zh ? `市場出現率＝CUAD 公開合約中${esc(st.zh)}樣本 ${st.n} 份有這類條款的比例。` : ''}信心是找條款的判斷強度，不是法律結論。</p>
    ${rows.length ? `<table class="cmap"><thead><tr><th scope="col">條款類型</th><th scope="col">本契約</th><th scope="col">位置</th><th scope="col">信心</th><th scope="col" class="num">市場出現率</th></tr></thead><tbody>${cm}</tbody></table>` : '<p class="mu">找條款沒有判斷出任何條款類型。</p>'}</section>
  <p class="src">${esc(srcLine())}</p>`;
}
function olHTML(o) {
  const v = DOC.v4, cnt = o.map(() => 0); for (const x of v.issues) if (x.anchor && !MISSING.has(x.rule)) cnt[secOf(o, x.anchor.i)]++;
  const cur = ST.open && (v.issues.concat(v.good).find(x => x.id === ST.open) || {}).anchor; const ck = cur ? secOf(o, cur.i) : -1;
  return `<nav class="dko" aria-label="條款目錄"><div class="dko-h">條款目錄</div>${o.map((s, k) => `<button class="oi ${k === ck ? 'on' : ''}" data-dkgo="${s.i}"><span class="or">${esc(s.tag)}</span><span class="ot">${esc(s.t)}</span>${cnt[k] ? `<span class="oc" aria-label="${cnt[k]} 則問題">${cnt[k]}</span>` : ''}</button>`).join('')}</nav>`;
}
function panelHTML(xs, d, done) {
  const v = DOC.v4, show = x => ST.filt === 'all' || (ST.filt === 'todo' ? !d[x.id] : !!d[x.id]);
  const byCat = new Map(); for (const g of v.groups) { const ys = g.xs.filter(show); if (!ys.length) continue; if (!byCat.has(g.cat)) byCat.set(g.cat, []); byCat.get(g.cat).push({ g, ys }); }
  const secs = [...byCat.entries()].map(([k, gs]) => `<section class="cs" data-cat="${k}" aria-label="${esc(catName(k))}"><h3 class="csh"><span class="cat c-${k}">${icon(k)}${esc(catName(k))}</span><span class="n">${gs.reduce((a, e) => a + e.ys.length, 0)}</span></h3>${gs.map(({ g, ys }) => ys.length > 1 ? groupHTML(g, ys, d) : cardHTML(ys[0], ST.open === ys[0].id)).join('')}</section>`).join('');
  const pct = xs.length ? Math.round(100 * done / xs.length) : 0;
  return `<div class="ph"><div class="ph-t"><h2>問題</h2><span>${xs.length - done ? `待處理 ${xs.length - done}` : '已全部處理'}・共 ${xs.length}</span></div>
    <div class="ph-f" role="tablist" aria-label="篩選">${[['all', '全部', xs.length], ['todo', '待處理', xs.length - done], ['done', '已處理', done]].map(([k, t, n]) => `<button role="tab" aria-selected="${ST.filt === k}" class="${ST.filt === k ? 'on' : ''}" data-dkf="${k}">${t}<span>${n}</span></button>`).join('')}</div></div>
  <div class="pl">${secs || `<div class="empty">${ST.filt === 'done' ? '還沒有處理任何問題' : ST.filt === 'todo' ? '全部處理完了，可以匯出 Word' : '沒有找到問題'}</div>`}
    ${v.good.length ? `<section class="cs cs-good"><button class="csh csh-b" data-dk="good" aria-expanded="${ST.showGood}"><span class="cat c-good">${icon('good')}對我方有利，保留即可</span><span class="n">${v.good.length}</span>${CHEV2}</button>${ST.showGood ? v.good.map(x => cardHTML(x, ST.open === x.id)).join('') : ''}</section>` : ''}
    <div class="src">${esc(srcLine())}</div></div>
  <div class="pf"><div class="pgb" role="progressbar" aria-valuemin="0" aria-valuemax="${xs.length}" aria-valuenow="${done}" aria-label="審閱進度"><i style="width:${pct}%"></i></div><span>已處理 ${done}／${xs.length}</span><button class="b3" data-dk="log">審閱紀錄</button></div>`;
}
function groupHTML(g, ys, d) {
  const open = ST.grp.has(g.k) || ys.some(x => x.id === ST.open), x0 = ys[0], nd = ys.filter(x => d[x.id]).length;
  const tags = [...new Set(ys.map(xTag))].filter(t => t !== '全文');
  return `<div class="kgp ${open ? 'open' : ''}"><button class="kgh" data-dkg="${esc(g.k)}" aria-expanded="${open}"><span class="dn dn-g" aria-hidden="true">${ys.length}</span><span class="kt"><b>${esc(cleanT(x0).t)}</b><span class="km"><span class="cnt">${ys.length} 處</span>${tags.slice(0, 4).map(t => `<span class="tag">${esc(t)}</span>`).join('')}${tags.length > 4 ? `<span class="cnt">等</span>` : ''}${nd ? `<span class="dst">${CHK}已處理 ${nd}</span>` : ''}</span></span>${prio(x0)}${CHEV2}</button>
    ${open ? `<div class="kgc">${ys.map(x => cardHTML(x, ST.open === x.id, true)).join('')}</div>` : ''}</div>`;
}
function srcLine() { const v = DOC.v4; return `規則庫 ${v.idx.kb_version}（contract-kb）・找條款：${v.finder.label}（${v.finder.id}）${v.finder.note ? '・' + v.finder.note : ''}・引擎規則比對原文，沒有使用生成式 AI；可能漏抓或誤報，法律判斷由你作成。`; }

function paint(t, L, ins) {
  const cuts = new Set([0, t.length]); for (const l of L) { cuts.add(Math.max(0, Math.min(t.length, l.a))); cuts.add(Math.max(0, Math.min(t.length, l.z))); } for (const n of ins) cuts.add(n.at);
  const cs = [...cuts].sort((p, q) => p - q); let o = '';
  const insAt = p => ins.filter(n => n.at === p && !n.done).map(n => { n.done = 1; return `<ins class="xi">${esc(n.t)}</ins>`; }).join('');
  for (let k = 0; k < cs.length - 1; k++) { const p = cs[k], q = cs[k + 1]; o += insAt(p);
    const act = L.filter(l => l.a <= p && l.z >= q && l.z > l.a), an = act.filter(l => l.k === 'an').sort((u, w) => SEVO[u.x.sev] - SEVO[w.x.sev]), del = act.some(l => l.k === 'del');
    const ms = L.filter(l => l.k === 'an' && l.a === p);
    const mark = ms.length ? `<sup class="dn ${ms.some(l => l.x.id === ST.open) ? 'hot' : ''}" data-dko="${ms[0].x.id}" role="button" tabindex="0" aria-label="問題 ${esc(String(DOC.v4.num[ms[0].x.id]))}：${esc(cleanT(ms[0].x).t)}">${esc(String(DOC.v4.num[ms[0].x.id]))}</sup>` : '';
    const cls = [an.length ? 'mk c-' + catOf(an[0].x) + (an.some(l => l.x.id === ST.open) ? ' hot' : '') : '', del ? 'xd' : ''].filter(Boolean).join(' ');
    o += mark + (cls ? `<span class="${cls}"${an.length ? ` data-dko="${an[0].x.id}"` : ''}>${esc(t.slice(p, q))}</span>` : esc(t.slice(p, q)));
  }
  return o + insAt(t.length);
}
function docHTML() {
  const v = DOC.v4, r = DOC.r, d = decs(), Lby = {}, Iby = {}, Aby = {};
  for (const [i, xs] of Object.entries(v.anchorBy)) for (const x of xs) (Lby[i] = Lby[i] || []).push({ a: x.anchor.a, z: x.anchor.z, k: 'an', x });
  for (const x of v.issues.concat(v.good)) for (const e of editsOf(x, d[x.id])) {
    if (e.after) (Aby[e.i] = Aby[e.i] || []).push(e.ins);
    else { if (e.z > e.a) (Lby[e.i] = Lby[e.i] || []).push({ a: e.a, z: e.z, k: 'del' }); if (e.ins) (Iby[e.i] = Iby[e.i] || []).push({ at: e.z, t: e.ins }); }
  }
  const CN = v.idx.clauses;
  return r.blocks.map(b => { if (!b.text || !b.text.trim()) return '';
    const ty = Object.entries(v.P[b.i] || {}).filter(([c, q]) => q >= 0.5 && !META.has(c) && CN[c]).sort((p, q) => q[1] - p[1]).slice(0, 3);
    const body = paint(b.text, Lby[b.i] || [], Iby[b.i] || []);
    const add = (Aby[b.i] || []).map(t => `<div class="dp add"><span class="lb">新增</span><div class="tx"><ins class="xi">${esc(t)}</ins></div></div>`).join('');
    return `<div class="dp ${b.kind === 'head' ? 'hd' : ''}" id="dp${b.i}"><span class="lb">${esc(b.kind === 'head' ? '' : b.label || '')}</span><div class="tx">${ty.length ? `<div class="cls" aria-label="找條款判斷的條款類型">${ty.map(([c, q]) => `<span class="cl">${esc(CN[c].zh)}${confHTML(q)}</span>`).join('')}</div>` : ''}${body}</div></div>${add}`;
  }).join('');
}
function redHTML(x, edits) {
  const r = DOC.r; return edits.map(e => { const b = r.blocks[e.i];
    if (e.after) return `<div class="rdl"><span class="rf">新增條文</span>${e.ins.split('\n').map(l => `<ins>${esc(l)}</ins>`).join('<br>')}</div>`;
    const t = b.text, zh = /[一-鿿]/.test(t), a0 = zh ? Math.max(0, e.a - 30) : Math.max(0, t.lastIndexOf(' ', Math.max(0, e.a - 40))), z0 = Math.min(t.length, e.z + (zh ? 20 : 40));
    return `<div class="rdl"><span class="rf">${esc(tagOf(b))}</span>${a0 > 0 ? '…' : ''}${esc(t.slice(a0, e.a))}${e.z > e.a ? `<del>${esc(t.slice(e.a, e.z))}</del>` : ''}${e.ins ? `<ins>${esc(e.ins)}</ins>` : ''}${esc(t.slice(e.z, z0))}${z0 < t.length ? '…' : ''}</div>`; }).join('');
}
const SUGSRC = x => (x.sug && x.sug.src) || (x.rule && /^tw_/.test(x.rule) ? '本工具規則（台灣法）' : '本工具規則的固定範本（[__] 請自行填入）');
const snip = x => { const q = x.anchor ? x.anchor.text || '' : ''; return q.length > 90 ? q.slice(0, 90) + '…' : q; };
function cardHTML(x, open, child) {
  const v = DOC.v4, d = decs()[x.id], n = v.num[x.id], r = DOC.r, b = x.anchor ? r.blocks[x.anchor.i] : null, ref = xTag(x), ct = cleanT(x);
  const st = d ? `<span class="dst">${CHK}${D_LABEL[d.s]}</span>` : '';
  const head = child
    ? `<button class="kh" data-dko="${x.id}" aria-expanded="${!!open}"><span class="dn">${esc(String(n))}</span><span class="kt"><span class="km km-c"><span class="tag">${esc(ref)}</span>${st}</span><span class="sn">${esc(snip(x) || ct.t)}</span></span>${CHEV2}</button>`
    : `<button class="kh" data-dko="${x.id}" aria-expanded="${!!open}"><span class="dn">${esc(String(n))}</span><span class="kt"><b>${esc(ct.t)}</b>${ref !== '全文' || st ? `<span class="km">${ref !== '全文' ? `<span class="tag">${esc(ref)}</span>` : ''}${st}</span>` : ''}</span>${x.good ? '' : prio(x)}${CHEV2}</button>`;
  if (!open) return `<div class="kc ${child ? 'kc-c' : ''} ${d ? 'dec ' + d.s : ''}" id="kc-${x.id}">${head}</div>`;
  const s = x.sug || {}, ed = s.edits || [], E = evid(x);
  const q = x.anchor ? x.anchor.text : '';
  const rw = ST.rw === x.id ? rwTarget(x) : null;
  const cur = d && d.s === 'rw' ? d.edits : ed;
  const fav = s.fav ? (DOC.me ? (s.fav === DOC.me ? `目前條文對我方（${DOC.me}）有利` : `目前條文對 ${s.fav} 有利`) : `目前條文對 ${s.fav} 有利`) : '';
  const rel = [...new Set((x.where || []).filter(i => i !== (x.anchor || {}).i && r.blocks[i]))].slice(0, 6);
  const nEv = E.laws.length + (E.tw ? 1 : 0) + (E.stat ? 1 : 0) + E.pb.length;
  return `<div class="kc open ${child ? 'kc-c' : ''} ${d ? 'dec ' + d.s : ''}" id="kc-${x.id}">${head}
    <div class="kb">
      ${child ? `<div class="kt2">${esc(ct.t)}</div>` : ''}
      <div class="kmeta">${catBadge(x)}${x.good ? '' : prio(x, true)}${fav ? `<span class="fav">${esc(fav)}</span>` : ''}</div>
      <h5>問題</h5><p>${esc(x.detail + (x.cross || ''))}</p>
      ${ct.items ? `<ul class="kli">${ct.items.split(/、|，/).map(i => `<li>${esc(i.trim())}</li>`).join('')}</ul>` : ''}
      ${q ? `<blockquote class="kq"><span class="kq-r">${esc(ref)} 原文</span>${esc(q.length > 400 ? q.slice(0, 400) + '…' : q)}${b && b.text.length > q.length ? `<button class="lnk3" data-dkfull="${x.id}">看整段</button>` : ''}</blockquote>` : ''}
      ${b || rel.length ? `<div class="krel">${b ? `<button class="lnk3 mob" data-dkgo="${x.anchor.i}">到原文位置</button>` : ''}${rel.length ? `<span class="krel-l">相關條文</span>${rel.map(i => `<button class="tag tag-b" data-dkgo="${i}">${esc(tagOf(r.blocks[i]))}</button>`).join('')}` : ''}</div>` : ''}
      <h5>建議改法</h5>
      ${cur && cur.length ? `${redHTML(x, cur)}<div class="sm">${d && d.s === 'rw' ? '你的改寫' : '來源：' + esc(SUGSRC(x))}</div>` : `<p class="mu">${x.good ? '目前對我方有利，保留即可。' : '沒有固定改寫文字；接受＝在 Word 加批註提醒。'}</p>`}
      ${s.zh ? `<p class="mu">${esc(s.zh)}</p>` : ''}${(s.alt || []).map(a => `<p class="mu">替代方案：${esc(a)}</p>`).join('')}
      ${E.std ? `<details class="dt3"><summary>標準條款參考：Common Paper ${esc(E.std.doc.split(' / ')[0])} §${esc(E.std.sec)} ${esc(E.std.title)}</summary><div class="std">${esc(E.std.text)}</div><div class="sm">${esc(E.std.license)}・<a href="${esc(E.std.url)}" target="_blank" rel="noopener">${esc(E.std.url)}</a>・逐字引用；大寫詞為該範本封面頁定義。</div>${b || ed.length ? `<button class="lnk3" data-dkstd="${x.id}">用這段改寫</button>` : ''}</details>` : ''}
      ${rw ? `<div class="rwb"><label class="vh" for="rwt">改寫文字</label><textarea id="rwt">${esc(ST.rwText != null ? ST.rwText : rw.text)}</textarea><div class="sm">${rw.mode === 'after' ? '新增一段條文' : '改寫這一句（' + esc(ref) + '）'}；匯出時以追蹤修訂呈現。</div><div class="ka"><button class="b1" data-dkrw="save">儲存改寫</button><button class="b2" data-dkrw="cancel">取消</button></div></div>` : ''}
      <details class="dt3 ev3"><summary>依據${nEv ? `<span class="n">${nEv}</span>` : ''}</summary>
        ${E.laws.map(l => `<div class="ev"><b>${esc(l.name)}</b><div class="lq">${esc(l.text)}</div>${l.full && l.full !== l.text ? `<details class="dt4"><summary>條文全文</summary><div class="lq">${esc(l.full)}</div></details>` : ''}${l.url ? `<a href="${esc(l.url)}" target="_blank" rel="noopener">全國法規資料庫</a>` : ''}</div>`).join('')}
        ${E.tw ? `<div class="ev"><b>行政院公告原文：${esc(E.tw.title)}</b><div class="lq">${esc(E.tw.item.trim())}</div><div class="sm">${esc(E.tw.src.title)}${E.tw.src.date ? '・' + esc(E.tw.src.date) : ''}・<a href="${esc(E.tw.src.url)}" target="_blank" rel="noopener">行政院公告頁</a>${E.tw.status === 'needs_recheck' ? '・<b>這條規則待重看</b>' : ''}</div>${E.tw.esc ? `<div class="sm">規則說明（contract-kb）：${esc(x.rule === 'tw_must' ? E.tw.esc : E.tw.no || E.tw.esc)}</div>` : ''}${E.tw.ask && E.tw.ask.length ? `<div class="sm">套用前先確認：${E.tw.ask.map(esc).join('；')}</div>` : ''}</div>` : ''}
        ${E.stat ? `<div class="ev"><b>市場出現率（CUAD）</b><div>${esc(E.stat.ct)}樣本 ${E.stat.n} 份中，${E.stat.k} 份有「${esc(E.stat.zh)}（${esc(E.stat.en)}）」條款（${Math.round(100 * E.stat.k / E.stat.n)}%）。</div><div class="sm">CUAD 律師標註（CC BY 4.0），contract-kb 統計。</div></div>` : ''}
        ${E.pb.map(p => `<div class="ev"><b>Playbook ${esc(p.id)}：${esc(p.title)}</b><span class="tag tag-w">草稿・待律師確認</span><div class="pbr"><span>偏好</span>${esc(p.pref || '—')}</div><div class="pbr"><span>退讓底線</span>${esc(p.fallback || '—')}</div><div class="pbr"><span>不可接受</span>${esc(p.no || '—')}</div>${p.escalate ? `<div class="pbr"><span>需升級</span>${esc(p.escalate)}</div>` : ''}${p.basis.filter(z => z.kind === 'law').map(z => `<div class="lq">${esc((v.idx.laws[z.id] || {}).law || '')} ${esc(lawLabel((v.idx.laws[z.id] || {}).no || ''))}：${esc(z.quote)}</div>`).join('')}</div>`).join('')}
        <div class="sm">判斷來源：${esc(x.src || '')}</div>
      </details>
      <div class="ka">${x.good ? '' : `<button class="b1 ${d && d.s === 'acc' ? 'on' : ''}" data-dkd="acc" aria-pressed="${!!(d && d.s === 'acc')}">${d && d.s === 'acc' ? CHK + '已接受' : '接受'}</button><button class="b2 ${d && d.s === 'rw' ? 'on' : ''}" data-dkd="rw" aria-pressed="${!!(d && d.s === 'rw')}">${d && d.s === 'rw' ? CHK + '已改寫' : '改寫'}</button><button class="b2 ${d && d.s === 'skip' ? 'on' : ''}" data-dkd="skip" aria-pressed="${!!(d && d.s === 'skip')}">${d && d.s === 'skip' ? CHK + '已略過' : '略過'}</button>`}${d ? '<button class="b3" data-dkd="undo">復原</button>' : ''}<span class="kbd" aria-hidden="true">${x.good ? '' : 'A 接受・S 略過・J／K 上下則'}</span></div>
    </div></div>`;
}

/* ---------- 動作 ---------- */
const wide = () => innerWidth >= 1000;
function rerender(keepScroll) {
  const q = s => document.querySelector(s), pl = q('.dkc .pl'), dd = q('.dkdoc'), ol = q('.dko'), y = scrollY, a = pl ? pl.scrollTop : 0, b = dd ? dd.scrollTop : 0, c = ol ? ol.scrollTop : 0;
  render();
  if (keepScroll) { scrollTo(0, y); const p2 = q('.dkc .pl'), d2 = q('.dkdoc'), o2 = q('.dko'); if (p2) p2.scrollTop = a; if (d2) d2.scrollTop = b; if (o2) o2.scrollTop = c; }
}
function focusCard(id, fromDoc) {
  ST.open = id; ST.rw = null; ST.rwText = null; if (wide()) ST.center = 'doc';
  if (!wide() && fromDoc) ST.view = 'cards';
  rerender(true);
  const c = document.getElementById('kc-' + id), x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === id);
  if (c) {
    const pl = c.closest('.pl');
    if (wide() && pl) { const top = c.getBoundingClientRect().top - pl.getBoundingClientRect().top + pl.scrollTop - 44; pl.scrollTo({ top: Math.max(0, top), behavior: 'smooth' }); }
    else { const f = document.querySelector('.dkseg'), off = (f ? f.getBoundingClientRect().bottom : 140) + 8; scrollTo({ top: c.getBoundingClientRect().top + scrollY - off, behavior: fromDoc ? 'auto' : 'smooth' }); }
  }
  if (x && x.anchor && wide() && !fromDoc) { const p = document.getElementById('dp' + x.anchor.i); if (p) p.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
}
function nextTodo(after) { const d = decs(), xs = DOC.v4.issues, k = xs.findIndex(x => x.id === after); return xs.slice(k + 1).concat(xs.slice(0, k)).find(x => !d[x.id]); }
function decide(id, s) {
  const x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === id); if (!x) return;
  if (s === 'undo') { if (!decs()[id]) return; setDec(id, null); toast('已復原：這則回到待處理'); rerender(true); return; }
  if (s === 'rw') { const tg = rwTarget(x); if (!tg) { toast('這則沒有可改寫的位置，可以用「接受」加批註'); return; } ST.rw = id; ST.rwText = null; rerender(true); const t = document.getElementById('rwt'); if (t) { t.focus(); t.style.height = Math.min(320, t.scrollHeight + 4) + 'px'; } return; }
  setDec(id, { s }); toastU(s === 'acc' ? ((x.sug && x.sug.edits || []).length ? '已接受：匯出時寫成追蹤修訂' : '已接受：匯出時加批註') : '已略過：不寫進 Word', id);
  const nx = nextTodo(id); ST.open = nx ? nx.id : null; ST.rw = null; rerender(true); if (nx) focusCard(nx.id);
}
function saveRw() {
  const x = DOC.v4.issues.find(y => y.id === ST.rw), tg = rwTarget(x), t = (document.getElementById('rwt') || {}).value || '';
  if (!t.trim()) { toast('改寫文字是空的'); return; }
  setDec(x.id, { s: 'rw', t, edits: rwEdits(tg, t) }); ST.rw = null; ST.rwText = null; toastU('已儲存改寫：匯出時寫成追蹤修訂', x.id); const nx = nextTodo(x.id); ST.open = nx ? nx.id : x.id; rerender(true); if (nx) focusCard(nx.id);
}
function typeSheet() {
  const v = DOC.v4, cur = v.tw ? v.tw.entry.type : 'none', det = new Set(v.det.map(t => t.type));
  const opts = v.idx.tw.slice().sort((a, b) => (det.has(b.type) - det.has(a.type)) || a.label.localeCompare(b.label, 'zh-Hant'));
  sheet(`<h3>契約類型</h3><div class="sp">引擎判斷：${esc(DOC.r.kindName)}。中文消費者定型化契約可以套用行政院公告的「應記載及不得記載事項」（${v.idx.tw.length} 類，contract-kb ${esc(v.idx.kb_version)}）。</div>
  <div class="card"><button class="vrow" data-dktw="none"><span><b>不套用公告規則</b><small>商業契約（經銷、代理、授權…）選這個</small></span><i class="rd ${cur === 'none' ? 'on' : ''}"></i></button>${opts.map(t => `<button class="vrow" data-dktw="${esc(t.type)}"><span><b>${esc(t.label)}${det.has(t.type) ? '（標題相符）' : ''}</b><small>應記載 ${t.m} 項・不得記載 ${t.n} 項</small></span><i class="rd ${cur === t.type ? 'on' : ''}"></i></button>`).join('')}</div>`);
}
function meSheet() {
  const ps = DOC.r.pinfo || [];
  sheet(`<h3>我方立場</h3><div class="sp">選了之後，對我方有利的條款會移到「有利」區，Playbook 依立場顯示。</div><div class="card"><button class="vrow" data-dkme=""><span><b>中立（不選）</b></span><i class="rd ${!DOC.me ? 'on' : ''}"></i></button>${ps.map(p => `<button class="vrow" data-dkme="${esc(p.term)}"><span><b>${esc(p.term)}</b><small>${esc(p.name || '')}${p.role ? '・' + (p.role === 'seller' ? '供應／出租／授權方' : '買方／經銷／承租方') : ''}</small></span><i class="rd ${DOC.me === p.term ? 'on' : ''}"></i></button>`).join('')}</div>`);
}
function twRowsSheet() {
  const v = DOC.v4, R = v.tw.res.rows, L = { ok: ['已記載', 'okc'], weak: ['可能已記載', 'wnc'], missing: ['可能漏寫', 'msc'], clear: ['沒發現', 'okc'], hit: ['可能違反', 'msc'], maybe: ['需確認', 'wnc'], manual: ['需人工判斷', ''] };
  const row = x => `<div class="ckr"><div class="ckb"><b>${esc(x.title)}</b><small><span class="${L[x.st][1]}">${L[x.st][0]}</span>${x.at != null ? `・<button class="lnk" data-dkgo="${x.at}">${esc(refOf(DOC.r.blocks[x.at]))}</button>` : ''}${x.num ? '・<span class="msc">數字低於公告標準</span>' : ''}${x.status === 'needs_recheck' ? '・規則待重看' : ''}</small></div></div>`;
  sheet(`<h3>${esc(v.tw.entry.src.title)}</h3><div class="sp">逐項比對結果（文字相似度＋數字門檻，需人工確認）。規則與引文逐字取自行政院公告，經 contract-kb 整理（${esc(v.idx.kb_version)}）。</div>
  <div class="lb2">應記載事項</div><div class="card ck2">${R.filter(x => x.k === 'M').map(row).join('')}</div><div class="lb2">不得記載事項</div><div class="card ck2">${R.filter(x => x.k === 'N').map(row).join('')}</div>`);
}
function logSheet() {
  const L = LS.get(logKey(), []), v = DOC.v4, d = decs();
  sheet(`<h3>審閱紀錄</h3><div class="sp">每一次接受、改寫、略過都記在這台裝置（${L.length} 筆）。規則庫 ${esc(v.idx.kb_version)}・找條款 ${esc(v.finder.id)}・引擎 engine.js。</div>
  <div class="card ck2">${L.slice().reverse().map(e => `<div class="ckr"><div class="ckb"><b>${esc(e.title)}</b><small>${new Date(e.at).toLocaleString('zh-TW')}・${esc({ acc: '接受', rw: '改寫', skip: '略過', undo: '復原', export: '匯出' }[e.s] || e.s)}${e.t ? '：' + esc(e.t.slice(0, 80)) : ''}</small></div></div>`).join('') || '<div class="empty">還沒有紀錄</div>'}</div>
  ${L.length ? '<button class="btn sec2" data-dk="logclear">清除這份契約的決定與紀錄</button>' : ''}`);
}
function exportSheet() {
  const v = DOC.v4, d = decs(), xs = v.issues, n = k => xs.filter(x => (d[x.id] || {}).s === k).length, todo = xs.filter(x => !d[x.id]).length;
  sheet(`<h3>匯出 Word</h3><div class="sp">原檔不會變，另存新檔。${DOC.kind === 'docx' ? '' : '這份不是 Word 檔，會先轉成 Word 再加修訂。'}</div>
  <div class="card ck2"><div class="ckr"><div class="ckb"><b>接受 ${n('acc')} 則・改寫 ${n('rw')} 則</b><small>寫成追蹤修訂（w:ins／w:del）＋批註，Word「校閱」可逐筆接受或拒絕</small></div></div>
  <div class="ckr"><div class="ckb"><b>待決定 ${todo} 則</b><small><label><input type="checkbox" id="xptodo" checked> 只加批註（不改原文）</label></small></div></div>
  <div class="ckr"><div class="ckb"><b>略過 ${n('skip')} 則</b><small>不寫進 Word</small></div></div></div>
  <button class="btn" data-dk="xpgo">下載修訂版 Word</button><button class="btn sec2" data-xp="memo">審閱意見 Word（回答＋風險清單）</button>`);
}
function makeDocx(paras) { // 文字檔 → Word（每段一個段落，條號照原文）
  const XP = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  const body = paras.map(p => `<w:p><w:pPr><w:spacing w:after="120" w:line="320" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="PMingLiU"/>${/^(?:第\s*[一二三四五六七八九十百\d]+\s*條|Article\s+\d+|ARTICLE\s+\d+)/.test(p.text) && p.text.length < 80 ? '<w:b/>' : ''}<w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${XP(p.text)}</w:t></w:r></w:p>`).join('');
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  return z.generateAsync({ type: 'arraybuffer' });
}
async function exportV4() {
  const v = DOC.v4, d = decs(), todo = !!(document.getElementById('xptodo') || { checked: true }).checked;
  const L = { acc: '審閱決定：接受建議修改', rw: '審閱決定：改寫（審閱者自行修改）' };
  const items = [];
  for (const x of v.issues.concat(v.good)) {
    const dc = d[x.id];
    if (dc && dc.s === 'skip') continue;
    if (!dc && (x.good || !todo)) continue;
    const y = Object.assign({}, x, { sug: Object.assign({}, x.sug || {}), basisLines: evidLines(x) });
    if (!y.anchor) { const head = DOC.r.blocks.find(b => b.pi != null && b.text.trim()); if (!head) continue; y.anchor = { i: head.i, a: 0, z: head.text.length, text: head.text }; }
    if (dc && dc.s === 'rw') { y.sug.edits = dc.edits || []; y.decision = L.rw; }
    else if (dc) y.decision = L.acc;
    else { y.noTrack = true; y.decision = '審閱決定：待決定（只加批註，未改原文）'; }
    items.push(y);
  }
  const ids = {}; items.forEach(y => { if (ids[y.id]) y.id += '_' + Object.keys(ids).length; ids[y.id] = 1; });
  busy(true);
  try {
    const buf = DOC.kind === 'docx' && DOC.buf ? DOC.buf.slice(0) : await makeDocx(DOC.paras);
    const o = await CR.exportReview(buf, { blocks: DOC.r.blocks, issues: items }, { author: '契約審閱台', track: true, me: DOC.me, skip: {} }, JSZip);
    closeSheet(); download(o.blob, DOC.name.replace(/\.\w+$/, '') + '_審閱版.docx');
    toast(`已匯出：${o.changes} 處追蹤修訂、${o.comments} 則批註`);
    LS.set(logKey(), LS.get(logKey(), []).concat([{ at: Date.now(), id: '_export', title: '匯出 Word', s: 'export', t: `${o.changes} 處修訂、${o.comments} 則批註` }]));
  } catch (e) { console.error(e); toast('匯出失敗：' + e.message); }
  busy(false);
}

document.addEventListener('click', e => {
  const t = e.target.closest('[data-dk],[data-dko],[data-dkd],[data-dkf],[data-dkv],[data-dktw],[data-dkme],[data-dkrw],[data-dkstd],[data-dkgo],[data-dkfull],[data-dkg],[data-dkc],[data-dkcat],[data-dkkeys]'); if (!t || !DOC || !DOC.v4) return; const d = t.dataset;
  if (d.dko) { e.preventDefault(); const fromDoc = !!t.closest('.dkdoc'); if (ST.open === d.dko && !fromDoc) { ST.open = null; ST.rw = null; rerender(true); } else focusCard(d.dko, fromDoc); }
  else if (d.dkd) { const id = t.closest('.kc').id.slice(3); decide(id, d.dkd); }
  else if (d.dkf) { ST.filt = d.dkf; rerender(true); }
  else if (d.dkv) { ST.view = d.dkv; rerender(); scrollTo(0, 0); }
  else if (d.dkrw === 'save') saveRw();
  else if (d.dkrw === 'cancel') { ST.rw = null; ST.rwText = null; rerender(true); }
  else if (d.dkstd) { const x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === d.dkstd), E = evid(x); ST.rw = x.id; ST.rwText = E.std.text.replace(/^\d+\.\s+/, ''); rerender(true); }
  else if (d.dkgo != null) { closeSheet(); const i = +d.dkgo; if (!wide() && ST.view !== 'doc') { ST.view = 'doc'; rerender(); } else if (wide() && ST.center !== 'doc') { ST.center = 'doc'; rerender(true); } const p = document.getElementById('dp' + i); if (p) { p.scrollIntoView({ behavior: 'smooth', block: 'center' }); p.classList.remove('flash'); void p.offsetWidth; p.classList.add('flash'); } }
  else if (d.dkfull) { const x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === d.dkfull), b = DOC.r.blocks[x.anchor.i]; sheet(`<h3>${esc(b.ref || b.label || '原文')}</h3><div class="lawt">${paint(b.text, [{ a: x.anchor.a, z: x.anchor.z, k: 'an', x }], [])}</div>`); }
  else if (d.dktw) { LS.set('tw:' + DOC.id, d.dktw); closeSheet(); DOC.v4 = null; DOC._v4p = null; ST.open = null; render(); }
  else if (d.dkme != null) { DOC.me = d.dkme || null; CRX.side(DOC.r, DOC.me); if (window.saveCase) saveCase(); closeSheet(); assemble(DOC); window.RV && RV.reset(); render(); }
  else if (d.dkkeys) keysSheet();
  else if (d.dk === 'type') typeSheet();
  else if (d.dk === 'me') meSheet();
  else if (d.dk === 'twrows') twRowsSheet();
  else if (d.dkc) { ST.center = d.dkc; rerender(true); }
  else if (d.dkcat) { ST.filt = 'all'; if (!wide()) ST.view = 'cards'; rerender(true); const h = document.querySelector(`.cs[data-cat="${d.dkcat}"]`); if (h) { const pl = h.closest('.pl'); if (wide() && pl) pl.scrollTo({ top: h.offsetTop - 4, behavior: 'smooth' }); else h.scrollIntoView({ behavior: 'smooth', block: 'start' }); } }
  else if (d.dkg) { const open = ST.grp.has(d.dkg) || [...document.querySelectorAll('.kgp.open [data-dkg]')].some(el => el.dataset.dkg === d.dkg); if (open) { ST.grp.delete(d.dkg); const g = DOC.v4.groups.find(g => g.k === d.dkg); if (g && g.xs.some(x => x.id === ST.open)) ST.open = null; } else ST.grp.add(d.dkg); rerender(true); }
  else if (d.dk === 'good') { ST.showGood = !ST.showGood; rerender(true); }
  else if (d.dk === 'log') logSheet();
  else if (d.dk === 'logclear') { if (confirm('清除這份契約的審閱決定與紀錄？')) { LS.del(decKey()); LS.del(logKey()); closeSheet(); rerender(true); } }
  else if (d.dk === 'export') exportSheet();
  else if (d.dk === 'xpgo') exportV4();
});
document.addEventListener('input', e => { if (e.target.id === 'rwt') ST.rwText = e.target.value; });
document.addEventListener('change', e => { if (e.target.matches && e.target.matches('[data-dklbl]')) { ST.lbl = e.target.checked; rerender(true); } });
addEventListener('keydown', e => { if (TAB !== 'desk' || !DOC || !DOC.v4 || e.metaKey || e.ctrlKey || /^(?:TEXTAREA|INPUT|SELECT)$/.test(document.activeElement.tagName)) return; const xs = DOC.v4.issues, k = xs.findIndex(x => x.id === ST.open);
  if (document.getElementById('sheet').classList.contains('on')) { if (e.key === 'Escape') closeSheet(); return; }
  if (e.key === 'j' || e.key === 'ArrowDown' && e.altKey) { const n = xs[Math.min(xs.length - 1, k + 1)]; if (n) focusCard(n.id); }
  else if (e.key === 'k' || e.key === 'ArrowUp' && e.altKey) { const n = xs[Math.max(0, k - 1)]; if (n) focusCard(n.id); }
  else if (ST.open && (e.key === 'a' || e.key === 's' || e.key === 'r')) { e.preventDefault(); decide(ST.open, { a: 'acc', s: 'skip', r: 'rw' }[e.key]); }
  else if (ST.open && (e.key === 'u' || e.key === 'z')) decide(ST.open, 'undo');
  else if (e.key === 'Escape' && ST.open) { ST.open = null; ST.rw = null; rerender(true); }
  else if (e.key === '?') keysSheet(); });
function keysSheet() { const K = [['J', '下一則問題'], ['K', '上一則問題'], ['A', '接受建議修改'], ['R', '改寫'], ['S', '略過'], ['U', '復原這一則的決定'], ['Esc', '收起問題卡／關閉視窗'], ['?', '顯示這個說明']];
  sheet(`<h3>鍵盤快速鍵</h3><div class="sp">在審閱台按下即可（輸入文字時不作用）。</div><div class="card ck2">${K.map(([k, t]) => `<div class="ckr"><kbd class="key">${k}</kbd><div class="ckb"><b>${t}</b></div></div>`).join('')}</div>`); }
function toastU(msg, id) { const e = document.getElementById('toast'); e.innerHTML = `<span>${esc(msg)}</span>${id ? `<button class="tu" data-dkundo="${esc(id)}">復原</button>` : ''}`; e.classList.add('on', 'tu-on'); clearTimeout(e._t); e._t = setTimeout(() => e.classList.remove('on', 'tu-on'), 4200); }
document.addEventListener('click', e => { const b = e.target.closest('[data-dkundo]'); if (!b) return; const id = b.dataset.dkundo; setDec(id, null); ST.open = id; const t = document.getElementById('toast'); t.classList.remove('on', 'tu-on'); rerender(true); focusCard(id); toast('已復原'); });
document.addEventListener('keydown', e => { const t = e.target; if ((e.key === 'Enter' || e.key === ' ') && t.matches && t.matches('sup[data-dko]')) { e.preventDefault(); t.click(); } });
window.DESK = { status, cat: catOf, catName, catBadge, cleanT, prio, icon, T: T_desk, exportSheet, prepare, assemble, rwTarget, rwEdits, editsOf, makeDocx, ST, KB, reset() { ST.open = null; ST.rw = null; ST.view = 'cards'; ST.filt = 'all'; ST.showGood = false; ST.grp = new Set(); ST.center = 'ov'; } };
})();
