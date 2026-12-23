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

/* ---------- 知識庫（公開資料，從本站下載） ---------- */
const KB = { idx: null, tw: {}, ev: null,
  async index() { if (!this.idx) { const r = await fetch('kb/index.json'); if (!r.ok) throw new Error('規則庫下載失敗'); this.idx = await r.json(); } return this.idx; },
  async twDoc(file) { if (!this.tw[file]) { const r = await fetch('kb/' + file); if (!r.ok) throw new Error('規則檔下載失敗'); this.tw[file] = await r.json(); } return this.tw[file]; },
  async evalInfo() { if (!this.ev) { try { const r = await fetch('kb/finder_eval.json'); this.ev = r.ok ? await r.json() : {}; } catch (e) { this.ev = {}; } } return this.ev; } };

const ST = { open: null, view: 'cards', filt: 'all', rw: null, showGood: false };
const decKey = () => 'dec:' + DOC.id, logKey = () => 'log:' + DOC.id;
const decs = () => LS.get(decKey(), {});
function setDec(id, v) {
  const d = decs(); const x = DOC.v4.issues.find(y => y.id === id);
  if (v) d[id] = Object.assign({ at: Date.now() }, v); else delete d[id];
  LS.set(decKey(), d);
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
  v.types = P.map(p => FINDER.top(p)); v.strong = P.map(p => FINDER.top(p, 0.9));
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
  const pos = x => x.anchor ? x.anchor.i * 1e4 + x.anchor.a : 1e9;
  const miss = x => MISSING.has(x.rule) || !x.anchor;
  v.issues = list.filter(x => !x.good && !miss(x)).sort((a, b) => pos(a) - pos(b) || SEVO[a.sev] - SEVO[b.sev])
    .concat(list.filter(x => !x.good && miss(x)).sort((a, b) => SEVO[a.sev] - SEVO[b.sev]));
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

/* ---------- 畫面 ---------- */
const refOf = b => { const f = b.ref || b.label || ''; if (!f) return '前言'; return /^\d+$/.test(f) && DOC.v4 && DOC.v4.zh ? '第' + f + '條' : f; };
function T_desk() {
  if (!DOC.v4 || !DOC.v4.ready) {
    if (!DOC._v4p) DOC._v4p = prepare(DOC).then(() => { if (TAB === 'desk') render(); }).catch(e => { console.error(e); DOC._v4err = e.message || String(e); if (TAB === 'desk') render(); });
    return DOC._v4err ? `<div class="empty">審約台載入失敗：${esc(DOC._v4err)}<br>可以先用「結論」「契約」分頁。</div>` : `<div class="empty">整理問題卡…</div>`;
  }
  assemble(DOC);
  const v = DOC.v4, d = decs(), xs = v.issues, done = xs.filter(x => d[x.id]).length;
  if (ST.open && !xs.concat(v.good).some(x => x.id === ST.open)) ST.open = null;
  const vis = xs.filter(x => ST.filt === 'all' || (ST.filt === 'todo' ? !d[x.id] : !!d[x.id]));
  const cnt = s => xs.filter(x => x.sev === s).length;
  const glaw = (() => { for (const b of DOC.r.blocks) if ((v.types[b.i] || []).includes('cuad:Governing Law')) { const m = b.text.match(/laws? of (?:the )?((?:State|Commonwealth|Province|Republic) of )?([A-Z][A-Za-z]+(?: [A-Z][A-Za-z]+){0,3})/); if (m) return (m[1] || '') + m[2] + '（' + (b.ref || b.label || '') + '）'; } return ''; })();
  const law = DOC.r.facts && DOC.r.facts.law ? (DOC.r.facts.law === 'Singapore' ? '新加坡法' : DOC.r.facts.law === '中華民國' ? '中華民國法' : DOC.r.facts.law) : glaw || (v.zh && v.tw ? '未寫明（定型化契約）' : '未寫明');
  const me = DOC.me ? (DOC.r.pinfo.find(p => p.term === DOC.me) || {}) : null;
  const typeName = v.tw ? `${v.tw.entry.label}（定型化契約）` : DOC.r.kindName;
  const miss1 = xs.findIndex(x => MISSING.has(x.rule) || !x.anchor);
  return `<div class="dk">
  <div class="dkh">
    <button class="mi" data-dk="type"><small>契約類型</small><b>${esc(typeName)}</b><i>變更</i></button>
    <div class="mi"><small>準據法</small><b>${esc(law)}</b></div>
    <button class="mi" data-dk="me"><small>我方立場</small><b>${me ? esc(me.term + (me.name ? '｜' + me.name : '')) : '中立（未選）'}</b><i>變更</i></button>
    <div class="mi sum"><small>問題</small><b>${xs.length} 則</b><span>${['高', '中', '低', '提示'].map(s => cnt(s) ? `<em class="${SEVK[SEVO[s]]}">${s} ${cnt(s)}</em>` : '').join('')}</span></div>
  </div>
  ${v.tw ? `<div class="dknote">已套用行政院公告「${esc(v.tw.entry.src.title)}」：應記載 ${v.tw.entry.m} 項、不得記載 ${v.tw.entry.n} 項逐項比對${v.tw.auto ? '（依契約標題自動判斷）' : ''}。<button data-dk="twrows">看逐項結果</button></div>` : v.zh && v.det.length ? `<div class="dknote">可能是「${esc(v.det[0].label)}」定型化契約。<button data-dk="type">套用公告規則</button></div>` : ''}
  <div class="dkseg"><button class="${ST.view === 'cards' ? 'on' : ''}" data-dkv="cards">問題 ${xs.length}</button><button class="${ST.view === 'doc' ? 'on' : ''}" data-dkv="doc">原文</button></div>
  <div class="dkg v-${ST.view}">
    <section class="dkdoc" aria-label="契約原文">${docHTML()}</section>
    <aside class="dkc" aria-label="問題卡">
      <div class="dkf2">${[['all', '全部', xs.length], ['todo', '待決定', xs.length - done], ['done', '已決定', done]].map(([k, t, n]) => `<button class="${ST.filt === k ? 'on' : ''}" data-dkf="${k}">${t} ${n}</button>`).join('')}</div>
      ${vis.map(x => (miss1 >= 0 && x === xs[miss1] && ST.filt === 'all' ? '<div class="dksub">契約沒寫到的事項</div>' : '') + cardHTML(x, ST.open === x.id)).join('') || '<div class="empty">這個分類沒有問題卡</div>'}
      ${v.good.length ? `<button class="dkmore" data-dk="good">${ST.showGood ? '收起' : '另有'} ${v.good.length} 則對我方有利的條款${ST.showGood ? '' : '（保留即可，不列入決定）'}</button>${ST.showGood ? v.good.map(x => cardHTML(x, ST.open === x.id)).join('') : ''}` : ''}
      <div class="src">${esc(srcLine())}</div>
    </aside>
  </div>
  <div class="dkbar"><div class="pg"><i style="width:${xs.length ? Math.round(100 * done / xs.length) : 0}%"></i></div><span>已決定 ${done}/${xs.length}</span><button data-dk="log">審閱紀錄</button><button class="pri" data-dk="export">匯出 Word</button></div>
  </div>`;
}
function srcLine() { const v = DOC.v4; return `規則庫 ${v.idx.kb_version}（contract-kb）・找條款：${v.finder.label}（${v.finder.id}）${v.finder.note ? '・' + v.finder.note : ''}・引擎規則比對原文，沒有使用生成式 AI；可能漏抓或誤報，法律判斷由你作成。`; }

function paint(t, L, ins) {
  const cuts = new Set([0, t.length]); for (const l of L) { cuts.add(Math.max(0, Math.min(t.length, l.a))); cuts.add(Math.max(0, Math.min(t.length, l.z))); } for (const n of ins) cuts.add(n.at);
  const cs = [...cuts].sort((p, q) => p - q); let o = '';
  const insAt = p => ins.filter(n => n.at === p && !n.done).map(n => { n.done = 1; return `<ins class="xi">${esc(n.t)}</ins>`; }).join('');
  for (let k = 0; k < cs.length - 1; k++) { const p = cs[k], q = cs[k + 1]; o += insAt(p);
    const act = L.filter(l => l.a <= p && l.z >= q && l.z > l.a), an = act.filter(l => l.k === 'an').sort((u, w) => SEVO[u.x.sev] - SEVO[w.x.sev]), del = act.some(l => l.k === 'del');
    const ms = L.filter(l => l.k === 'an' && l.a === p);
    const mark = ms.length ? `<sup class="dn ${sk(ms[0].x)} ${ms.some(l => l.x.id === ST.open) ? 'hot' : ''}" data-dko="${ms[0].x.id}">${esc(String(DOC.v4.num[ms[0].x.id]))}</sup>` : '';
    const cls = [an.length ? 'mk ' + sk(an[0].x) + (an.some(l => l.x.id === ST.open) ? ' hot' : '') : '', del ? 'xd' : ''].filter(Boolean).join(' ');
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
    const ty = (v.strong[b.i] || []).filter(c => !META.has(c)).slice(0, 2).map(c => CN[c] ? CN[c].zh : '').filter(Boolean);
    const body = paint(b.text, Lby[b.i] || [], Iby[b.i] || []);
    const add = (Aby[b.i] || []).map(t => `<div class="dp add"><span class="lb">新增</span><div class="tx"><ins class="xi">${esc(t)}</ins></div></div>`).join('');
    return `<div class="dp ${b.kind === 'head' ? 'hd' : ''}" id="dp${b.i}"><span class="lb">${esc(b.kind === 'head' ? '' : b.label || '')}</span><div class="tx">${body}${ty.length ? `<span class="ct">${ty.map(esc).join('・')}</span>` : ''}</div></div>${add}`;
  }).join('');
}
function redHTML(x, edits) {
  const r = DOC.r; return edits.map(e => { const b = r.blocks[e.i];
    if (e.after) return `<div class="rdl"><span class="rf">新增條文</span>${e.ins.split('\n').map(l => `<ins>${esc(l)}</ins>`).join('<br>')}</div>`;
    const t = b.text, zh = /[一-鿿]/.test(t), a0 = zh ? Math.max(0, e.a - 30) : Math.max(0, t.lastIndexOf(' ', Math.max(0, e.a - 40))), z0 = Math.min(t.length, e.z + (zh ? 20 : 40));
    return `<div class="rdl"><span class="rf">${esc(b.ref || '')}</span>${a0 > 0 ? '…' : ''}${esc(t.slice(a0, e.a))}${e.z > e.a ? `<del>${esc(t.slice(e.a, e.z))}</del>` : ''}${e.ins ? `<ins>${esc(e.ins)}</ins>` : ''}${esc(t.slice(e.z, z0))}${z0 < t.length ? '…' : ''}</div>`; }).join('');
}
const SUGSRC = x => (x.sug && x.sug.src) || (x.rule && /^tw_\d|^tw_/.test(x.rule) ? '本工具規則（台灣法）' : '本工具規則的固定範本（[__] 請自行填入）');
function cardHTML(x, open) {
  const v = DOC.v4, d = decs()[x.id], n = v.num[x.id], r = DOC.r, b = x.anchor ? r.blocks[x.anchor.i] : null;
  const ref = b && !/^(?:tw_must|tw_type|cuad_missing)$/.test(x.rule) ? refOf(b) : '全文';
  const head = `<button class="kh" data-dko="${x.id}"><span class="dn ${sk(x)}">${esc(String(n))}</span><span class="kt"><b>${esc(x.title)}</b><small>${esc(ref)}${d ? '・' + D_LABEL[d.s] : ''}</small></span><span class="sv ${sk(x)}">${x.good ? '有利' : x.sev}</span></button>`;
  if (!open) return `<div class="kc ${d ? 'dec ' + d.s : ''}" id="kc-${x.id}">${head}</div>`;
  const s = x.sug || {}, ed = s.edits || [], E = evid(x);
  const q = x.anchor ? x.anchor.text : '';
  const rw = ST.rw === x.id ? rwTarget(x) : null;
  const cur = d && d.s === 'rw' ? d.edits : ed;
  return `<div class="kc open ${d ? 'dec ' + d.s : ''}" id="kc-${x.id}">${head}
    <div class="kb">
      <h5>問題</h5><p>${esc(x.detail + (x.cross || ''))}</p>
      ${q ? `<blockquote class="kq">${esc(q.length > 400 ? q.slice(0, 400) + '…' : q)}${b && b.text.length > q.length ? `<button data-dkfull="${x.id}">看整段</button>` : ''}</blockquote>` : ''}
      ${b ? `<button class="lnk2 mob" data-dkgo="${x.anchor.i}">到原文位置</button>` : ''}
      <h5>建議改法</h5>
      ${cur && cur.length ? `${redHTML(x, cur)}<div class="sm">${d && d.s === 'rw' ? '你的改寫' : '來源：' + esc(SUGSRC(x))}</div>` : `<p class="mu">${x.good ? '目前對我方有利，保留即可。' : '沒有固定改寫文字；接受＝在 Word 加批註提醒。'}</p>`}
      ${s.zh ? `<p class="mu">${esc(s.zh)}</p>` : ''}${(s.alt || []).map(a => `<p class="mu">替代方案：${esc(a)}</p>`).join('')}
      ${E.std ? `<details class="dt3"><summary>標準條款參考：Common Paper ${esc(E.std.doc.split(' / ')[0])} §${esc(E.std.sec)} ${esc(E.std.title)}</summary><div class="std">${esc(E.std.text)}</div><div class="sm">${esc(E.std.license)}・<a href="${esc(E.std.url)}" target="_blank" rel="noopener">${esc(E.std.url)}</a>・逐字引用；大寫詞為該範本封面頁定義。</div>${b || ed.length ? `<button class="lnk2" data-dkstd="${x.id}">用這段改寫</button>` : ''}</details>` : ''}
      ${rw ? `<div class="rwb"><textarea id="rwt" aria-label="改寫文字">${esc(ST.rwText != null ? ST.rwText : rw.text)}</textarea><div class="sm">${rw.mode === 'after' ? '新增一段條文' : '改寫這一句（' + esc(ref) + '）'}；匯出時以追蹤修訂呈現。</div><div class="ka"><button class="pri" data-dkrw="save">儲存改寫</button><button data-dkrw="cancel">取消</button></div></div>` : ''}
      <details class="dt3"><summary>依據${E.laws.length + (E.tw ? 1 : 0) + (E.stat ? 1 : 0) + E.pb.length ? `（${E.laws.length + (E.tw ? 1 : 0) + (E.stat ? 1 : 0) + E.pb.length}）` : ''}</summary>
        ${E.laws.map(l => `<div class="ev"><b>${esc(l.name)}</b><div class="lq">${esc(l.text)}</div>${l.full && l.full !== l.text ? `<details class="dt4"><summary>條文全文</summary><div class="lq">${esc(l.full)}</div></details>` : ''}${l.url ? `<a href="${esc(l.url)}" target="_blank" rel="noopener">全國法規資料庫</a>` : ''}</div>`).join('')}
        ${E.tw ? `<div class="ev"><b>行政院公告原文：${esc(E.tw.title)}</b><div class="lq">${esc(E.tw.item.trim())}</div><div class="sm">${esc(E.tw.src.title)}${E.tw.src.date ? '・' + esc(E.tw.src.date) : ''}・<a href="${esc(E.tw.src.url)}" target="_blank" rel="noopener">行政院公告頁</a>${E.tw.status === 'needs_recheck' ? '・<b>這條規則待重看</b>' : ''}</div>${E.tw.esc ? `<div class="sm">規則說明（contract-kb）：${esc(x.rule === 'tw_must' ? E.tw.esc : E.tw.no || E.tw.esc)}</div>` : ''}${E.tw.ask && E.tw.ask.length ? `<div class="sm">套用前先確認：${E.tw.ask.map(esc).join('；')}</div>` : ''}</div>` : ''}
        ${E.stat ? `<div class="ev"><b>市場出現率（CUAD）</b><div>${esc(E.stat.ct)}樣本 ${E.stat.n} 份中，${E.stat.k} 份有「${esc(E.stat.zh)}（${esc(E.stat.en)}）」條款（${Math.round(100 * E.stat.k / E.stat.n)}%）。</div><div class="sm">CUAD 律師標註（CC BY 4.0），contract-kb 統計。</div></div>` : ''}
        ${E.pb.map(p => `<div class="ev"><b>Playbook ${esc(p.id)}：${esc(p.title)}</b><span class="tag">草稿・待律師確認</span><div class="pbr"><span>偏好</span>${esc(p.pref || '—')}</div><div class="pbr"><span>退讓底線</span>${esc(p.fallback || '—')}</div><div class="pbr"><span>不可接受</span>${esc(p.no || '—')}</div>${p.escalate ? `<div class="pbr"><span>需升級</span>${esc(p.escalate)}</div>` : ''}${p.basis.filter(z => z.kind === 'law').map(z => `<div class="lq">${esc((v.idx.laws[z.id] || {}).law || '')} ${esc(lawLabel((v.idx.laws[z.id] || {}).no || ''))}：${esc(z.quote)}</div>`).join('')}</div>`).join('')}
        <div class="sm">判斷來源：${esc(x.src || '')}</div>
      </details>
      <div class="ka">${x.good ? '' : `<button class="pri ${d && d.s === 'acc' ? 'on' : ''}" data-dkd="acc">${d && d.s === 'acc' ? '✓ 已接受' : '接受'}</button><button class="${d && d.s === 'rw' ? 'on' : ''}" data-dkd="rw">${d && d.s === 'rw' ? '✓ 已改寫' : '改寫'}</button><button class="${d && d.s === 'skip' ? 'on' : ''}" data-dkd="skip">${d && d.s === 'skip' ? '✓ 已略過' : '略過'}</button>`}${d ? '<button class="ghost" data-dkd="undo">復原</button>' : ''}</div>
    </div></div>`;
}

/* ---------- 動作 ---------- */
function rerender(keepScroll) { const a = document.querySelector('.dkc'), y = scrollY, ay = a ? a.scrollTop : 0; render(); if (keepScroll) { scrollTo(0, y); const b = document.querySelector('.dkc'); if (b) b.scrollTop = ay; } }
function focusCard(id, fromDoc) {
  ST.open = id; ST.rw = null; ST.rwText = null; rerender(true);
  const c = document.getElementById('kc-' + id), x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === id);
  if (c) { const a = c.closest('.dkc');
    if (innerWidth >= 1000 && a) a.scrollTo({ top: c.offsetTop - a.offsetTop - 52, behavior: 'smooth' });
    else { if (fromDoc) { ST.view = 'cards'; rerender(); } const c2 = document.getElementById('kc-' + id), f = document.querySelector('.dkf2'); if (c2) scrollTo({ top: c2.getBoundingClientRect().top + scrollY - (f ? f.getBoundingClientRect().height : 48) - 110, behavior: fromDoc ? 'auto' : 'smooth' }); } }
  if (x && x.anchor && innerWidth >= 1000 && !fromDoc) { const p = document.getElementById('dp' + x.anchor.i); if (p) p.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
}
function nextTodo(after) { const d = decs(), xs = DOC.v4.issues, k = xs.findIndex(x => x.id === after); return xs.slice(k + 1).concat(xs.slice(0, k)).find(x => !d[x.id]); }
function decide(id, s) {
  const x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === id); if (!x) return;
  if (s === 'undo') { setDec(id, null); rerender(true); return; }
  if (s === 'rw') { const tg = rwTarget(x); if (!tg) { toast('這則沒有可改寫的位置，可以用「接受」加批註'); return; } ST.rw = id; ST.rwText = null; rerender(true); const t = document.getElementById('rwt'); if (t) { t.focus(); t.style.height = Math.min(320, t.scrollHeight + 4) + 'px'; } return; }
  setDec(id, { s }); toast(s === 'acc' ? ((x.sug && x.sug.edits || []).length ? '已接受：匯出時寫成追蹤修訂' : '已接受：匯出時加批註') : '已略過：不寫進 Word');
  const nx = nextTodo(id); ST.open = nx ? nx.id : null; ST.rw = null; rerender(true); if (nx) focusCard(nx.id);
}
function saveRw() {
  const x = DOC.v4.issues.find(y => y.id === ST.rw), tg = rwTarget(x), t = (document.getElementById('rwt') || {}).value || '';
  if (!t.trim()) { toast('改寫文字是空的'); return; }
  setDec(x.id, { s: 'rw', t, edits: rwEdits(tg, t) }); ST.rw = null; ST.rwText = null; toast('已儲存改寫'); const nx = nextTodo(x.id); ST.open = nx ? nx.id : x.id; rerender(true); if (nx) focusCard(nx.id);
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
  const t = e.target.closest('[data-dk],[data-dko],[data-dkd],[data-dkf],[data-dkv],[data-dktw],[data-dkme],[data-dkrw],[data-dkstd],[data-dkgo],[data-dkfull]'); if (!t || !DOC || !DOC.v4) return; const d = t.dataset;
  if (d.dko) { e.preventDefault(); const fromDoc = !!t.closest('.dkdoc'); if (ST.open === d.dko && !fromDoc) { ST.open = null; ST.rw = null; rerender(true); } else focusCard(d.dko, fromDoc); }
  else if (d.dkd) { const id = t.closest('.kc').id.slice(3); decide(id, d.dkd); }
  else if (d.dkf) { ST.filt = d.dkf; rerender(true); }
  else if (d.dkv) { ST.view = d.dkv; rerender(); scrollTo(0, 0); }
  else if (d.dkrw === 'save') saveRw();
  else if (d.dkrw === 'cancel') { ST.rw = null; ST.rwText = null; rerender(true); }
  else if (d.dkstd) { const x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === d.dkstd), E = evid(x); ST.rw = x.id; ST.rwText = E.std.text.replace(/^\d+\.\s+/, ''); rerender(true); }
  else if (d.dkgo != null) { closeSheet(); const i = +d.dkgo; if (innerWidth < 1000) { ST.view = 'doc'; rerender(); } const p = document.getElementById('dp' + i); if (p) { p.scrollIntoView({ behavior: 'smooth', block: 'center' }); p.classList.remove('flash'); void p.offsetWidth; p.classList.add('flash'); } }
  else if (d.dkfull) { const x = DOC.v4.issues.concat(DOC.v4.good).find(y => y.id === d.dkfull), b = DOC.r.blocks[x.anchor.i]; sheet(`<h3>${esc(b.ref || b.label || '原文')}</h3><div class="lawt">${paint(b.text, [{ a: x.anchor.a, z: x.anchor.z, k: 'an', x }], [])}</div>`); }
  else if (d.dktw) { LS.set('tw:' + DOC.id, d.dktw); closeSheet(); DOC.v4 = null; DOC._v4p = null; ST.open = null; render(); }
  else if (d.dkme != null) { DOC.me = d.dkme || null; CRX.side(DOC.r, DOC.me); if (window.saveCase) saveCase(); closeSheet(); assemble(DOC); window.RV && RV.reset(); render(); }
  else if (d.dk === 'type') typeSheet();
  else if (d.dk === 'me') meSheet();
  else if (d.dk === 'twrows') twRowsSheet();
  else if (d.dk === 'good') { ST.showGood = !ST.showGood; rerender(true); }
  else if (d.dk === 'log') logSheet();
  else if (d.dk === 'logclear') { if (confirm('清除這份契約的審閱決定與紀錄？')) { LS.del(decKey()); LS.del(logKey()); closeSheet(); rerender(true); } }
  else if (d.dk === 'export') exportSheet();
  else if (d.dk === 'xpgo') exportV4();
});
document.addEventListener('input', e => { if (e.target.id === 'rwt') ST.rwText = e.target.value; });
addEventListener('keydown', e => { if (TAB !== 'desk' || !DOC || !DOC.v4 || /^(?:TEXTAREA|INPUT|SELECT)$/.test(document.activeElement.tagName)) return; const xs = DOC.v4.issues, k = xs.findIndex(x => x.id === ST.open);
  if (e.key === 'j' || e.key === 'ArrowDown' && e.altKey) { const n = xs[Math.min(xs.length - 1, k + 1)]; if (n) focusCard(n.id); }
  else if (e.key === 'k' || e.key === 'ArrowUp' && e.altKey) { const n = xs[Math.max(0, k - 1)]; if (n) focusCard(n.id); }
  else if (ST.open && (e.key === 'a' || e.key === 's')) decide(ST.open, e.key === 'a' ? 'acc' : 'skip'); });

window.DESK = { T: T_desk, exportSheet, prepare, assemble, rwTarget, rwEdits, editsOf, makeDocx, ST, KB, reset() { ST.open = null; ST.rw = null; ST.view = 'cards'; ST.filt = 'all'; ST.showGood = false; } };
})();
