/* 中文定型化契約 × 行政院「應記載及不得記載事項」比對（瀏覽器與 node 都能跑；契約不離開這台裝置）。
   規則與引文來自 docs/kb/（build/kb_export.py 從 contract-kb 正式庫逐字抽出）。
   比對方法：文字相似度（字元二元組）＋條目標題涵蓋率＋公告數字門檻。不是語意判斷，結果需人工確認。 */
(function (G) {
'use strict';
const norm = s => String(s || '').replace(/[\s_＿○□■☐…‧·．\.,，、。；;：:「」『』（）()【】\[\]〔〕"'“”‘’\-－—~～!！?？\/]/g, '');
const grams = s => { const t = norm(s), o = []; for (let k = 0; k + 1 < t.length; k++) o.push(t.slice(k, k + 2)); return o; };
const bag = s => { const m = new Map(); for (const g of grams(s)) m.set(g, (m.get(g) || 0) + 1); return m; };
const ZHN = s => { if (/^\d+$/.test(s)) return +s; const d = '〇一二三四五六七八九'; let n = 0, cur = 0; for (const ch of s) { if (ch === '十') { n += (cur || 1) * 10; cur = 0; } else if (ch === '百') { n += (cur || 1) * 100; cur = 0; } else if (ch === '兩') cur = 2; else cur = Math.max(0, d.indexOf(ch)); } return n + cur; };
const cjkShare = t => { const s = String(t).slice(0, 4000); const c = (s.match(/[\u4e00-\u9fff]/g) || []).length, a = (s.match(/[A-Za-z]/g) || []).length; return c / Math.max(1, c + a); };

/* ---------- 契約類型：標題對公告類型名稱 ---------- */
function detect(index, title, text) {
  if (!index || cjkShare(text) < 0.5) return [];
  const head = norm((title || '') + ' ' + String(text).slice(0, 300));
  const out = [];
  for (const t of index.tw) {
    const lab = norm(t.label.replace(/[（(][^）)]*[）)]/g, ''));
    if (!lab) continue;
    let sc = 0;
    if (head.includes(lab)) sc = 1 + lab.length / 100;
    else { const g = grams(lab), hs = new Set(grams(head)); const c = g.filter(x => hs.has(x)).length / Math.max(1, g.length); if (c >= 0.75 && g.length >= 2) sc = c; }
    if (sc) out.push({ type: t.type, label: t.label, file: t.file, score: +sc.toFixed(3) });
  }
  return out.sort((a, b) => b.score - a.score).slice(0, 5);
}

/* ---------- 契約切成「條」：同一條的段落合併比對 ---------- */
function units(blocks) {
  const out = []; let cur = null;
  for (const b of blocks) {
    if (!b.text || !b.text.trim()) continue;
    const key = b.art != null ? 'a' + b.art : null;
    if (key && cur && cur.key === key) { cur.is.push(b.i); cur.text += '\n' + b.text; continue; }
    cur = { key, is: [b.i], text: b.text, head: b.kind === 'head' ? b.text : (b.artTitle || b.text.slice(0, 30)) };
    out.push(cur);
  }
  return out;
}
const titleOf = it => it.title.replace(/^(?:應記載|不得記載)[:：]\s*/, '');
// 條目本文：去掉開頭的「一、標題」
const bodyOf = it => it.text.replace(/^\s*[一二三四五六七八九十百]+、[^\n]*\n?/, '');

function cover(needle, hay) { const g = grams(needle); if (!g.length) return 0; const h = new Set(grams(hay)); return g.filter(x => h.has(x)).length / g.length; }

function cosine(a, b, idf) { let ab = 0, aa = 0, bb = 0; for (const [g, v] of a) { const w = v * (idf.get(g) || 1); aa += w * w; const u = b.get(g); if (u) ab += w * u * (idf.get(g) || 1); } for (const [g, v] of b) { const w = v * (idf.get(g) || 1); bb += w * w; } return aa && bb ? ab / Math.sqrt(aa * bb) : 0; }

/* ---------- 數字門檻：「至少三日」「最高不得超過二個月」 ---------- */
const NUM = '[〇一二三四五六七八九十百兩\\d]+';
const UNIT = '(日|天|個月|月|年|小時)';
const UD = { '日': 1, '天': 1, '個月': 30, '月': 30, '年': 365, '小時': 1 / 24 };
function limits(t) {
  const o = [];
  for (const m of t.matchAll(new RegExp(`([\\u4e00-\\u9fff]{2,8}?)(?:期間|期限)?[^。\\n]{0,6}?(?:至少|不得少於|不少於)(${NUM})${UNIT}(?:以上)?`, 'g'))) o.push({ op: 'min', ctx: m[1], n: ZHN(m[2]), u: m[3], raw: m[0], pos: m.index });
  for (const m of t.matchAll(new RegExp(`([\\u4e00-\\u9fff]{2,8}?)[^。\\n]{0,12}?(?:最高不得超過|不得超過|不得逾|最多)(${NUM})${UNIT}`, 'g'))) o.push({ op: 'max', ctx: m[1], n: ZHN(m[2]), u: m[3], raw: m[0], pos: m.index });
  return o;
}
function numCheck(it, unitText) {
  const out = [];
  for (const L of limits(it.text)) {
    // 契約中同一句、帶同樣單位的數字；句中要有條目數字前的關鍵詞（例：「審閱」）
    // 關鍵詞：公告裡要填數字的空格前兩個字（「攜回審閱__日」→「審閱」）；沒有空格就用門檻前的詞
    const blanks = [...it.text.slice(0, L.pos + 4).matchAll(new RegExp(`([\\u4e00-\\u9fff]{2})[\\s_＿○]+${L.u === '月' || L.u === '個月' ? '(?:個)?月' : L.u}`, 'g'))];
    const key = blanks.length ? blanks[blanks.length - 1][1] : norm(L.ctx).replace(/(?:期間|期限)$/, '').slice(-2);
    const LIMW = /至少|不得少於|不少於|最高不得超過|不得超過|不得逾|不得多於|不多於/;
    for (let s of unitText.split(/[。；\n]/)) {
      if (!key || !norm(s).includes(key)) continue;
      s = s.replace(/[（(][^）)]*[）)]/g, m => LIMW.test(m) ? '' : m); // 括號裡照抄的公告說明（契約審閱期間至少三日）不是約定值
      if (LIMW.test(s)) continue;
      const ki = s.indexOf(key.slice(0, 1)) >= 0 ? s.search(new RegExp(key.split('').join('\\s*'))) : -1;
      for (const m of s.matchAll(new RegExp(`(?<![年月\\d〇一二三四五六七八九十]\\s{0,2})(${NUM})\\s*${UNIT}(?!\\s*[〇一二三四五六七八九十\\d]+\\s*[月日])`, 'g'))) {
        if (ki < 0 || m.index < ki || m.index - ki > 20) continue; // 數字要緊接在關鍵詞後面（「攜回審閱一日」）
        const fam = u => ({ '天': '日', '個月': '月' })[u] || u; if (fam(m[2]) !== fam(L.u)) continue; // 只比同單位（日比日、月比月）
        const v = ZHN(m[1]) * UD[m[2]], lim = L.n * UD[L.u];
        if (!v) continue;
        if (L.op === 'min' && v < lim || L.op === 'max' && v > lim) out.push({ lim: L, got: m[0], sent: s.trim() });
      }
    }
  }
  return out;
}

/* ---------- 不得記載：條目核心詞是否出現在同一句 ---------- */
const GENERIC = /違反(?:強制|禁止|法令)|顯失公平|誠信|公序良俗|其他|相關法令|不利於消費者之約定/;
function coreOf(it) { return titleOf(it).replace(/不得(?:記載|約定)(?:有|為)?/g, '').replace(/^不得/, '').replace(/之約定$|條款$/, ''); }
// 句子把核心內容否定掉（「不得排除…」「但不排除…」「不得計入…」）→ 不是違反，是在禁止
const NEG = /不得|不可|不應|禁止|非經|不/g;
function negated(core, s) { const cg = new Set(grams(core)), cn = norm(core); const t = norm(s); for (const m of t.matchAll(NEG)) { const nx = t.slice(m.index + m[0].length, m.index + m[0].length + 2); if (nx.length === 2 && cg.has(nx) && !cn.includes(m[0] + nx)) return true; } return false; }

/* ---------- 主流程 ---------- */
// tw：docs/kb/tw/*.json；blocks：引擎切好的段落；回傳 {rows, issues}
function check(tw, blocks, opt = {}) {
  const U = units(blocks), items = tw.items, P = blocks.filter(b => b.kind === 'para' && b.text.trim());
  const df = new Map(), docs = [...U.map(u => u.text), ...items.map(i => i.text)];
  for (const d of docs) for (const g of new Set(grams(d))) df.set(g, (df.get(g) || 0) + 1);
  const idf = new Map([...df].map(([g, n]) => [g, Math.log(1 + docs.length / n)]));
  const UB = U.map(u => bag(u.text));
  const rows = [], issues = [];
  const law17 = q => (it.laws || []);
  const srcName = `${tw.src.title}（行政院公告${tw.src.date ? '，' + tw.src.date : ''}）`;
  const lastPara = P[P.length - 1];
  let it;
  // 契約自己列出的「下列條款無效：」清單，不算違反
  const skipN = new Set(); { const first = P[0] && P[0].i; if (first != null) skipN.add(first);
    for (const u of U) { let on = false; for (const i of u.is) { const t = blocks[i].text; if (on && /^\s*[（(]?[一二三四五六七八九十\d]+[）)、.]/.test(t)) skipN.add(i); else on = false; if (/(?:無效|不得記載|不得約定|不得為下列)[^。]{0,20}[:：]\s*$/.test(t) || /(?:無效|不得記載|不得約定)[^。]{0,20}[:：]/.test(t)) { on = true; if (/[:：]\s*[（(]?[一二三四五六七八九十\d]+[）)、]/.test(t)) skipN.add(i); } } } }
  const mItems = items.filter(x => x.k === 'M'), nItems = items.filter(x => x.k === 'N');
  for (it of mItems) {
    const ttl = titleOf(it), ib = bag(bodyOf(it) || it.text);
    let best = null;
    U.forEach((u, k) => { const th = cover(ttl, u.head), tb = cover(ttl, u.text.slice(0, 600)), cs = cosine(ib, UB[k], idf); const sc = 0.45 * th + 0.25 * tb + cs; if (!best || sc > best.sc) best = { k, sc, th, cs }; });
    const st = !best ? 'missing' : best.sc >= 0.55 ? 'ok' : best.sc >= 0.38 ? 'weak' : 'missing';
    const at = best && st !== 'missing' ? U[best.k].is[0] : null;
    const row = { id: it.id, k: 'M', title: ttl, st, at, score: best ? +best.sc.toFixed(3) : 0, status: it.status };
    if (at != null) { const nc = numCheck(it, U[best.k].text); if (nc.length) row.num = nc; }
    rows.push(row);
  }
  for (it of nItems) {
    const core = coreOf(it), row = { id: it.id, k: 'N', title: titleOf(it), st: 'clear', at: null, status: it.status };
    if (GENERIC.test(core) || grams(core).length < 5) { row.st = 'manual'; rows.push(row); continue; }
    let best = null;
    for (const b of P) { if (skipN.has(b.i)) continue; for (const s of b.text.split(/(?<=[。；！？])/)) { if (/不得(?:記載|約定)|範本/.test(s) || norm(s).length > Math.max(80, 4 * norm(core).length)) continue; const c = cover(core, s); if (c >= 0.65 && negated(core, s)) continue; if (!best || c > best.c) best = { c, i: b.i, s }; } }
    if (best && best.c >= 0.8) { row.st = 'hit'; row.at = best.i; row.sent = best.s; row.score = +best.c.toFixed(3); }
    else if (best && best.c >= 0.65) { row.st = 'maybe'; row.at = best.i; row.sent = best.s; row.score = +best.c.toFixed(3); }
    rows.push(row);
  }
  // 類型可能不對：應記載事項多數找不到
  const miss = rows.filter(r => r.k === 'M' && r.st === 'missing').length, mN = rows.filter(r => r.k === 'M').length;
  const wrongType = mN >= 4 && miss / mN > 0.6;
  const byId = Object.fromEntries(items.map(x => [x.id, x]));
  const anchorOf = (i, sent) => { const t = blocks[i].text; const a = sent ? Math.max(0, t.indexOf(sent.trim())) : 0; const z = sent && t.indexOf(sent.trim()) >= 0 ? a + sent.trim().length : t.length; return { i, a, z, text: t.slice(a, z) }; };
  const head = blocks.find(b => b.text && b.text.trim()) || blocks[0];
  const basisOf = x => ({ kind: 'tw', rule: x.id, item: x.text, title: x.title, src: tw.src, laws: x.laws || [], pref: x.pref, no: x.no, esc: x.esc, ask: x.ask || [], status: x.status });
  if (wrongType) {
    issues.push({ rule: 'tw_type', sev: '提示', title: `這份可能不是「${tw.label}」契約`, where: [head.i], hits: [], anchor: anchorOf(head.i), quote: head.text.slice(0, 120),
      detail: `「${tw.src.title}」的 ${mN} 項應記載事項中，有 ${miss} 項在本契約找不到相近條文。請確認契約類型；若選錯，可在上方「契約類型」改選。`, src: srcName, fix: [], sug: { edits: [] }, kb: { kind: 'twtype' } });
  } else {
    for (const r of rows) {
      const x = byId[r.id];
      if (r.k === 'M' && r.st === 'missing') {
        issues.push({ rule: 'tw_must', sev: '中', title: `可能漏寫應記載事項：${r.title}`, where: [lastPara.i], hits: [], anchor: anchorOf(head.i),
          quote: '', detail: `公告要求契約記載「${r.title}」；本契約用文字比對沒有找到對應條文（比對分數 ${r.score}，需人工確認）。`,
          src: srcName, fix: [], kb: basisOf(x),
          sug: { edits: [{ i: lastPara.i, after: true, ins: x.text.trim() }], zh: '建議依公告原文補上這一項（空白處依交易填寫）。', src: '行政院公告原文' } });
      } else if (r.k === 'M' && r.num) {
        const n = r.num[0];
        issues.push({ rule: 'tw_num', sev: '高', title: `${r.title}：低於公告標準`, where: [r.at], hits: [n.got], anchor: anchorOf(r.at, n.sent), quote: n.sent,
          detail: `公告要求「${n.lim.raw}」，本契約寫「${n.got}」。`, src: srcName, fix: [], kb: basisOf(x),
          sug: { edits: [], zh: `依公告標準調整約定的數字（公告原文：「${n.lim.raw}」）。`, src: '行政院公告原文' } });
      } else if (r.k === 'N' && (r.st === 'hit' || r.st === 'maybe')) {
        const an = anchorOf(r.at, r.sent);
        issues.push({ rule: 'tw_mustnot', sev: r.st === 'hit' ? '高' : '中', title: `${r.st === 'hit' ? '' : '可能'}含不得記載事項：${coreOf(x)}`, where: [r.at], hits: [], anchor: an, quote: an.text,
          detail: `公告禁止記載「${coreOf(x)}」；本契約這一句與公告條目文字相近（涵蓋率 ${Math.round(r.score * 100)}%，需人工確認）。`, src: srcName, fix: [], kb: basisOf(x),
          sug: { edits: [{ i: r.at, a: an.a, z: an.z, ins: '' }], zh: '建議刪除這一句。', src: '行政院公告原文' } });
      }
    }
  }
  return { type: tw.type, label: tw.label, src: tw.src, rows, issues, wrongType, kbVersion: opt.kbVersion || '' };
}

const API = { detect, check, units, norm, grams, cover, limits, numCheck, cjkShare };
if (typeof module !== 'undefined' && module.exports) module.exports = API; else G.KBM = API;
})(typeof window !== 'undefined' ? window : globalThis);
