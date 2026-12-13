/* 契約審閱引擎：全部在本機（瀏覽器或 node）執行，檔案不上傳。
   原則：每一則問題都是程式從原文偵測到的事實，附條號與原句；判斷不了的標「需人工判斷」。 */
(function (G) {
'use strict';

// ---------- 1. 讀檔 ----------
const XE = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

function parseNumbering(xml) {
  const abs = {}, nums = {};
  if (!xml) return { abs, nums };
  for (const m of xml.matchAll(/<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
    const lv = {};
    for (const l of m[2].matchAll(/<w:lvl\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) {
      const g = (re, d) => { const x = l[2].match(re); return x ? x[1] : d; };
      lv[+l[1]] = { start: +g(/<w:start w:val="(-?\d+)"/, 1), fmt: g(/<w:numFmt w:val="(\w+)"/, 'decimal'), text: XE(g(/<w:lvlText w:val="([^"]*)"/, '')) };
    }
    abs[m[1]] = lv;
  }
  for (const m of xml.matchAll(/<w:num\b[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const a = (m[2].match(/<w:abstractNumId w:val="(\d+)"/) || [])[1];
    const ov = {};
    for (const o of m[2].matchAll(/<w:lvlOverride w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvlOverride>/g)) {
      const s = o[2].match(/<w:startOverride w:val="(-?\d+)"/); if (s) ov[+o[1]] = +s[1];
    }
    nums[m[1]] = { a, ov };
  }
  return { abs, nums };
}

const ROMAN = n => { const v = [[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']]; let r = ''; for (const [a, b] of v) while (n >= a) { r += b; n -= a; } return r; };
const ZH = n => { const d = '〇一二三四五六七八九'; if (n < 10) return d[n]; if (n < 20) return '十' + (n % 10 ? d[n % 10] : ''); if (n < 100) return d[Math.floor(n / 10)] + '十' + (n % 10 ? d[n % 10] : ''); return String(n); };
function fmtNum(n, f) {
  switch (f) {
    case 'lowerLetter': return String.fromCharCode(96 + ((n - 1) % 26) + 1);
    case 'upperLetter': return String.fromCharCode(64 + ((n - 1) % 26) + 1);
    case 'lowerRoman': return ROMAN(n);
    case 'upperRoman': return ROMAN(n).toUpperCase();
    case 'bullet': case 'none': return '';
    case 'ideographTraditional': case 'taiwaneseCountingThousand': case 'chineseCounting': case 'chineseCountingThousand': case 'taiwaneseCounting': return ZH(n);
    default: return String(n);
  }
}

const PARA_RE = /<w:p(?:\s[^>]*?)?(?<!\/)>([\s\S]*?)<\/w:p>|<w:p\b[^>]*\/>/g;
function paraText(p) {
  let s = p.replace(/<w:delText\b[^>]*>[\s\S]*?<\/w:delText>/g, '')
    .replace(/<w:tab\/>/g, ' ').replace(/<w:br\/>/g, ' ')
    .replace(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g, '\u0001$1\u0002');
  let out = ''; for (const m of s.matchAll(/\u0001([\s\S]*?)\u0002/g)) out += m[1];
  return XE(out).replace(/\s+/g, ' ').trim();
}

/** docx 的 XML 字串 → 段落 [{text,label,style}] ；label 依 Word 自動編號規則模擬 */
function docxParas(docXml, numXml, stylesXml) {
  const N = parseNumbering(numXml);
  const styleNum = {};
  if (stylesXml) for (const m of stylesXml.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g)) {
    const id = m[2].match(/<w:numId w:val="(\d+)"/), il = m[2].match(/<w:ilvl w:val="(\d+)"/);
    const nm = (m[2].match(/<w:name w:val="([^"]+)"/) || [])[1] || '';
    styleNum[m[1]] = { numId: id && id[1], ilvl: il ? +il[1] : 0, name: nm };
  }
  const cnt = {}; // key -> [counters]
  const body = docXml.replace(/<w:footnoteReference[^>]*\/>/g, '');
  const paras = []; let pi = -1;
  for (const m of body.matchAll(PARA_RE)) { pi++;
    const p = m[1] || '';
    const text = paraText(p);
    const st = (p.match(/<w:pStyle w:val="([^"]+)"/) || [])[1] || '';
    let numId = (p.match(/<w:numId w:val="(\d+)"/) || [])[1];
    let ilvl = +((p.match(/<w:ilvl w:val="(\d+)"/) || [])[1] || 0);
    if (!numId && st && styleNum[st] && styleNum[st].numId) { numId = styleNum[st].numId; ilvl = styleNum[st].ilvl; }
    let label = '';
    if (numId && numId !== '0' && N.nums[numId] && text) {
      const nm = N.nums[numId], lv = N.abs[nm.a] || {};
      const key = Object.keys(nm.ov).length ? 'n' + numId : 'a' + nm.a;
      const c = cnt[key] || (cnt[key] = []);
      const startOf = k => (nm.ov[k] != null ? nm.ov[k] : (lv[k] ? lv[k].start : 1));
      c[ilvl] = (c[ilvl] == null ? startOf(ilvl) - 1 : c[ilvl]) + 1;
      c.length = ilvl + 1;
      const L = lv[ilvl];
      if (L && L.fmt !== 'bullet') label = L.text.replace(/%(\d)/g, (_, k) => { k = +k - 1; const v = c[k] != null ? c[k] : startOf(k); return fmtNum(v, (lv[k] || {}).fmt); }).trim();
    }
    const sname = (styleNum[st] || {}).name || st;
    paras.push({ text, label, style: sname, pi });
  }
  return paras.filter(p => p.text || p.label);
}

async function readDocx(buf, JSZip) {
  const z = await JSZip.loadAsync(buf);
  const f = async n => (z.file(n) ? z.file(n).async('string') : '');
  return docxParas(await f('word/document.xml'), await f('word/numbering.xml'), await f('word/styles.xml'));
}

/** 純文字（PDF 抽出或貼上）→ 段落；條號就在文字開頭 */
function textParas(t) {
  const lines = t.replace(/\r/g, '').split('\n'); const cnt = {};
  lines.forEach(l => { const k = l.trim(); if (k && k.length < 90) cnt[k] = (cnt[k] || 0) + 1; });
  const pageNo = /^(?:page\s*\d+(?:\s*of\s*\d+)?|\d+\s*(?:of|\/)\s*\d+|-\s*\d+\s*-|第\s*\d+\s*頁(?:，?共\s*\d+\s*頁)?)$/i;
  const seen = {};
  t = lines.filter(l => { const k = l.trim(); const dup = seen[k]; seen[k] = 1; return !(k && ((cnt[k] >= 2 && dup && !/^\(?[a-z0-9]{1,3}[.)]/i.test(k)) || pageNo.test(k) || /\bPAGE\s*\d+\s*$/.test(k))); }).join('\n');
  const raw = t.replace(/\r/g, '').split(/\n\s*\n|\n(?=\s*(?:Article|ARTICLE|Section|SECTION|Clause|\d{1,2}(?:\.\d{1,2})+\.?\s|\d{1,2}\.\s+[A-Z]|\([a-z]{1,4}\)\s|\([ivx]+\)\s|第[一二三四五六七八九十百〇\d]+條|[一二三四五六七八九十]+、))/)
    .map(s => s.replace(/\s+/g, ' ').trim()).filter(Boolean);
  const out = [];
  for (const s of raw) { const prev = out[out.length - 1];
    if (prev && !/[.;:。；：!?」)]$/.test(prev) && !INLINE_LABEL.test(s) && !HEAD_RE.test(s) && prev.length > 40) out[out.length - 1] = prev + ' ' + s; else out.push(s); }
  return out.map(s => ({ text: s, label: '', style: '' }));
}

// ---------- 2. 結構 ----------
const HEAD_RE = /^(?:(?:Article|ARTICLE|Section|SECTION|Clause|CLAUSE)\s+(\d+)\b\.?|第\s*([一二三四五六七八九十百〇\d]+)\s*條)\s*(.*)$/;
const ZHNUM = s => { if (/^\d+$/.test(s)) return +s; const d = '〇一二三四五六七八九'; let n = 0, cur = 0; for (const ch of s) { if (ch === '十') { n += (cur || 1) * 10; cur = 0; } else if (ch === '百') { n += (cur || 1) * 100; cur = 0; } else cur = d.indexOf(ch); } return n + cur; };
const INLINE_LABEL = /^((?:\d{1,2}\.)+\d{1,2}\.?|\d{1,2}\.(?=\s)|\([a-z]{1,2}\)|\([ivx]{1,5}\)|\(\d{1,2}\)|[一二三四五六七八九十]+、)\s*/;

function structure(paras) {
  const blocks = []; let art = null, artTitle = '', lastNum = '', title = '';
  for (const p of paras) {
    let text = p.text, label = p.label;
    const h = text.match(HEAD_RE);
    const isAppendix = /^(APPENDIX|Appendix|ANNEX|Annex|SCHEDULE|Schedule|EXHIBIT|Exhibit|附件|附錄)\s*[A-Z0-9一二三四五]*\b/.test(text) && text.length < 80;
    if (h && text.length < 120 && !label) {
      art = h[1] ? +h[1] : ZHNUM(h[2]); artTitle = (h[3] || '').trim(); lastNum = String(art);
      blocks.push({ kind: 'head', art, ref: String(art), text, title: artTitle, pi: p.pi }); continue;
    }
    if (isAppendix) { art = null; artTitle = text; lastNum = ''; blocks.push({ kind: 'head', art: null, ref: text.replace(/\s+/g, ' ').slice(0, 20), text, title: text, appendix: true }); continue; }
    if (!label) { const m = text.match(INLINE_LABEL); if (m && text.length - m[0].length >= 25 && !/^\s*(?:g|kg|mg|ml|cm|mm|%)\b/.test(text.slice(m[0].length))) { label = m[1]; text = text.slice(m[0].length); } }
    let ref = '';
    if (label) {
      const L = label.replace(/\.$/, '');
      if (/^\d+(\.\d+)+$/.test(L)) { ref = L; lastNum = L; }
      else if (/^\d+$/.test(L)) { ref = art != null && /^\(/.test(label) ? lastNum + '(' + L + ')' : (art != null && L !== String(art) ? String(art) + '.' + L : L); if (!/^\(/.test(label)) lastNum = ref; }
      else ref = (lastNum || '') + (label.startsWith('(') ? label : '(' + label.replace(/[、.]/g, '') + ')');
    }
    if (!ref && art != null) ref = lastNum || String(art);
    if (!title && blocks.length < 3 && text.length < 100 && /[A-Z]{4}|協議|契約|合約|AGREEMENT|Agreement/.test(text)) title = text;
    blocks.push({ kind: 'para', art, artTitle, label, ref, text, pi: p.pi });
  }
  blocks.forEach((b, i) => b.i = i);
  return { blocks, title };
}

// ---------- 3. 定義詞 ----------
function definitions(blocks) {
  const defs = {};
  const add = (t, i, how) => { if (/^\s|\s$/.test(t)) return; t = t.trim(); if (t.length < 2 || t.length > 40 || /^(?:or|and|the|a|an)$/i.test(t)) return; if (!defs[t]) defs[t] = { term: t, at: i, how }; };
  for (const b of blocks) {
    const s = b.text;
    for (const m of s.matchAll(/[“"「]([^”"」]{2,40})[”"」]\s*(?:shall mean|means|shall have the meaning|has the meaning|refers to|shall refer to|shall encompass|under this AGREEMENT shall|係指|指)/gi)) add(m[1], b.i, 'def');
    for (const m of s.matchAll(/\((?:hereinafter|herein|collectively|each|individually|together)?[^()]{0,40}?(?:referred to as|called|the)\s*(?:the\s*)?[“"「]([^”"」]{2,40})[”"」]\s*\)/gi)) add(m[1], b.i, 'paren');
    for (const m of s.matchAll(/\(\s*(?:the\s+)?[“"「]([^”"」]{2,40})[”"」]\s*\)/g)) add(m[1], b.i, 'paren');
    for (const m of s.matchAll(/（以下(?:簡稱|稱)[「“]?([^」”）]{1,20})[」”]?）/g)) add(m[1], b.i, 'zh');
  }
  return defs;
}

// ---------- 4. 條款分類 ----------
const TYPES = [
  ['definition', '定義', /shall mean|\bmeans\b|係指/i],
  ['term', '期間／續約', /\b(term of this|shall (become|remain) (effective|in (full )?force)|automatic(ally)? renew|renewal)|有效期間|續約/i],
  ['termination', '終止', /terminat|終止|解除/i],
  ['payment', '價金／付款', /\b(price|payment|invoice|pay)\b|價金|付款|貨款/i],
  ['delivery', '交貨／風險', /deliver|risk of (loss|damage)|shipment|ship\b|incoterms|交貨|運送|風險/i],
  ['warranty', '保證', /warrant|guarantee|瑕疵|保證/i],
  ['cap', '責任上限', /total (cumulative |aggregate )?liability|shall (in no event|not) exceed|limitation of liability|責任上限|賠償總額/i],
  ['exclusion', '責任排除', /(indirect|consequential|special|incidental) (loss|damage)|loss of profit|間接損害|所失利益/i],
  ['indemnity', '補償', /indemnif|hold harmless|補償/i],
  ['confidentiality', '保密', /confidential|保密/i],
  ['ip', '智慧財產／商標', /trademark|trade name|brand|intellectual property|patent|copyright|商標|智慧財產|著作|專利/i],
  ['noncompete', '競業', /compet(e|ing|itive) product|non-?compete|競業|競爭/i],
  ['exclusivity', '獨家／區域', /exclusiv|territory|獨家|區域/i],
  ['fm', '不可抗力', /force majeure|不可抗力/i],
  ['law', '準據法', /governed by|governing law|laws of|準據法/i],
  ['dispute', '爭議解決', /arbitrat|court|jurisdiction|仲裁|管轄|法院/i],
  ['notice', '通知', /\bnotices?\b|通知/i],
  ['assignment', '轉讓', /\bassign|轉讓/i],
  ['boiler', '雜項', /entire agreement|severab|waive|counterpart|surviv|amend|完整協議|可分|棄權|副本|存續/i],
];
function classify(b) { const s = b.text + ' ' + (b.artTitle || ''); return TYPES.filter(t => t[2].test(s)).map(t => t[0]); }
const TYPE_NAME = Object.fromEntries(TYPES.map(t => [t[0], t[1]]));

// ---------- 5. 期間 ----------
const NUMW = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, fourteen: 14, fifteen: 15, thirty: 30, sixty: 60, ninety: 90, twelve: 12 };
const PERIOD_RE = /(?:\b(?:[a-z-]+\s)?\((\d+)\)|\b(\d+)|\b(one|two|three|four|five|six|seven|eight|nine|ten|twelve|fourteen|fifteen|thirty|sixty|ninety))[\s-]*(calendar\s|business\s|working\s)?(days?|months?|years?|weeks?)\b|\b(forthwith|immediately)\b|(\d+|[一二三四五六七八九十百]+)\s*(日|天|個月|月|年|週)(?=內|前|後|以|之|起|，|。|為|$)/gi;
function periods(blocks) {
  const out = [];
  for (const b of blocks) {
    if (b.kind !== 'para') continue;
    for (const m of b.text.matchAll(PERIOD_RE)) {
      let n, unit;
      if (m[6]) { n = 0; unit = 'now'; }
      else if (m[7]) { n = ZHNUM(m[7]); unit = { '日': 'day', '天': 'day', '個月': 'month', '月': 'month', '年': 'year', '週': 'week' }[m[8]]; }
      else { n = +(m[1] || m[2] || NUMW[(m[3] || '').toLowerCase()]); unit = m[5].toLowerCase().replace(/s$/, ''); }
      const a = Math.max(0, m.index - 70), ctx = b.text.slice(a, m.index + m[0].length + 50);
      out.push({ i: b.i, ref: b.ref, n, unit, raw: m[0], ctx: (a ? '…' : '') + ctx + '…', biz: !!m[4] });
    }
  }
  return out;
}

// ---------- 6. 規則 ----------
function docKind(title, all) {
  const t = (title || '') + ' ' + all.slice(0, 600);
  if (/non-?disclosure|confidentiality agreement|\bNDA\b|保密協議|保密合約/i.test(t)) return 'nda';
  if (/distribut|dealer|reseller|經銷|代理商/i.test(t)) return 'distribution';
  if (/service|服務/i.test(title || '')) return 'service';
  if (/share purchase|stock purchase|equity transfer|股權(?:買賣|轉讓)/i.test(t)) return 'spa';
  if (/joint venture|合資/i.test(t)) return 'jv';
  if (/employment|offer letter|僱傭|聘僱|勞動/i.test(t)) return 'employment';
  if (/lease|tenancy|租賃/i.test(t)) return 'lease';
  if (/memorandum of understanding|\bMOU\b|term sheet|備忘錄/i.test(t)) return 'mou';
  return 'generic';
}
const KIND_NAME = { nda: '保密協議', distribution: '經銷／代理', service: '服務協議', spa: '股權買賣', jv: '合資', employment: '勞動／聘僱', lease: '租賃', mou: '備忘錄／條件書', generic: '一般契約' };

const SRC = {
  notes1: '課程講義 Notes 1 第一課「合約基本結構與條款」',
  nda: '課程講義 Notes 1 第二課「保密協議」審閱要點',
  msa: '課程講義 Notes 3 第五課「服務協議主要條款」',
  sourcing: '課程講義 Notes 3 第五課「採購協議」',
  draft: '課程講義 Notes 1 第一課「草擬原則：清晰直接、邏輯縝密、用詞一致」',
  case942: '課程案例：最高法院94年度台上字第942號（經銷契約性質）',
};
function snippet(t, idx, len) { const a = Math.max(0, idx - 60); return (a ? '…' : '') + t.slice(a, idx + len + 80) + (idx + len + 80 < t.length ? '…' : ''); }

function review(paras, opt = {}) {
  const { blocks, title } = structure(paras);
  const P = blocks.filter(b => b.kind === 'para');
  P.forEach(b => b.types = classify(b));
  const defs = definitions(P);
  const per = periods(P);
  const all = P.map(b => b.text).join('\n');
  const issues = [];
  const add = o => issues.push(Object.assign({ where: [], hits: [] }, o));
  const R = b => b.ref || ('第' + (b.i + 1) + '段');
  const refs = new Set(blocks.filter(b => b.ref).map(b => b.ref));
  blocks.filter(b => b.kind === 'head' && b.art != null).forEach(b => refs.add(String(b.art)));
  const has = re => re.test(all);

  // R1 交叉引用不存在
  for (const b of P) for (const m of b.text.matchAll(/\b(?:Articles?|Sections?|Clauses?|Paragraphs?)\s+(\d{1,2}(?:\.\d{1,2})*)((?:\s*\([a-z0-9]{1,4}\))*)/gi)) {
    const base = m[1], sub = (m[2] || '').replace(/\s/g, ''); const full = base + sub;
    if (refs.has(full)) continue;
    if (!refs.has(base) && !refs.has(base.split('.')[0])) continue; // 引用外部文件，不判斷
    if (!refs.has(base) || (sub && !refs.has(full))) add({ rule: 'xref', sev: '高', title: `引用的「${m[0].trim()}」在本契約找不到`, where: [b.i], hits: [m[0]], quote: snippet(b.text, m.index, m[0].length),
      detail: !refs.has(base) ? `本契約沒有編號 ${base} 的條款。` : `第 ${base} 條存在，但底下沒有 ${sub}（目前 ${base} 底下的款次：${[...refs].filter(r => r.startsWith(base + '(')).join('、') || '無'}）。`,
      src: SRC.draft, fix: [] });
  }
  for (const b of P) for (const m of b.text.matchAll(/\b(Appendix|Annex|Schedule|Exhibit)\s+([A-Z0-9]{1,2})\b/g)) {
    const re = new RegExp('^' + m[1] + '\\s+' + m[2] + '\\b', 'i');
    if (!blocks.some(x => re.test(x.text.trim()))) { if (!issues.some(x => x.rule === 'xref' && x.hits[0] === m[0])) add({ rule: 'xref', sev: '中', title: `引用的「${m[0]}」沒有附在契約裡`, where: [b.i], hits: [m[0]], quote: snippet(b.text, m.index, m[0].length), detail: '找不到同名的附件標題。若附件另行提供，請確認版本一致。', src: SRC.draft, fix: [] }); }
  }

  // R2 終止條款通知期間不一致
  const termPer = per.filter(x => { const b = blocks[x.i]; return b.types.includes('termination') && /notice|通知/i.test(x.ctx); });
  const kinds = new Set(termPer.map(x => x.unit === 'now' ? 'now' : x.n + x.unit));
  if (kinds.size > 1) add({ rule: 'period_term', sev: '中', title: '終止條款的通知期間不一致', where: [...new Set(termPer.map(x => x.i))], hits: termPer.map(x => x.raw),
    detail: termPer.map(x => `${R(blocks[x.i])}：「${x.raw}」`).join('；') + '。不同終止事由可以有不同期間，但要確認是刻意區分；否則一方想終止時，另一方可主張適用較長的期間。',
    quote: '', src: SRC.draft, fix: ['termination_breach', 'termination_convenience'] });
  // 其他通知期間（提示）
  const notePer = per.filter(x => !blocks[x.i].types.includes('termination') && /notice|notif|通知/i.test(x.ctx) && x.unit !== 'now');
  const nk = new Set(notePer.map(x => x.n + x.unit));
  if (nk.size > 1) add({ rule: 'period_notice', sev: '提示', title: `各條的事前通知期間有 ${nk.size} 種`, where: [...new Set(notePer.map(x => x.i))], hits: notePer.map(x => x.raw),
    detail: notePer.map(x => `${R(blocks[x.i])}：${x.raw}`).join('；') + '。請確認天數差異是刻意的（不同事項可以不同）。', quote: '', src: SRC.draft, fix: [] });

  // R3 主觀／待議標準
  const SUBJ = [
    ['高', '由一方主觀決定', /to the (?:sole |reasonable |complete |absolute )?satisfaction of(?: the)? [\w ]{2,30}|in the (?:honest |sole |reasonable |absolute )?(?:opinion|judge?ment|discretion) of(?: the)? [A-Za-z]+|at (?:its|their|the [A-Z]+'?s?) (?:sole|absolute|own) discretion|at the direction of(?: the)? [A-Za-z]+|as (?:determined|decided|specified) (?:solely )?by(?: the)? [A-Z]{3,}|\bunilaterally\b|由[甲乙]方(?:單方)?(?:決定|認定)|[甲乙]方認為/g],
    ['中', '留待日後協議', /(?:as|on such terms and conditions as) (?:the parties |both parties )?(?:shall|may|will)? ?(?:mutually )?agree(?:d)?(?: upon)?(?: in writing)?(?: from time to time)?|to be (?:mutually )?agreed|(?:subject to|by) mutual (?:written )?(?:agreement|consent)|subject to (?:further|separate) (?:agreement|negotiation)|另行協議|另議|雙方(?:另行)?協商/gi],
    ['低', '努力程度標準不明確', /\b(?:best|all reasonable|every reasonable|commercially reasonable) efforts?\b|盡力|盡最大努力/gi],
  ];
  for (const b of P) for (const [sev, name, re] of SUBJ) {
    const hs = [...b.text.matchAll(re)]; if (!hs.length) continue;
    if (sev === '中' && /amendment|expansion of the TERRITORY|modif/i.test(b.text) && hs.every(h => /mutual written agreement/i.test(h[0]))) continue;
    add({ rule: 'subjective', sev, title: `${R(b)}：${name}`, where: [b.i], hits: hs.map(h => h[0]), quote: snippet(b.text, hs[0].index, hs[0][0].length),
      detail: sev === '高' ? `用語「${hs.map(h => h[0]).join('」「')}」讓結果取決於一方的判斷，發生爭議時難以客觀認定。可考慮改成客觀標準（例如具體天數、可驗證的條件）。` :
        sev === '中' ? `「${hs[0][0]}」把內容留到以後再談；若談不攏，這部分可能無法執行。` : `「${hs[0][0]}」的努力程度沒有客觀標準，若要對方負供貨或推廣義務，可考慮寫具體數量或期限。`,
      src: SRC.draft, fix: [] });
  }

  // R4 責任上限與補償
  const capB = P.filter(b => b.types.includes('cap') && /exceed|cumulative|aggregate|上限|總額/i.test(b.text));
  const indB = P.filter(b => b.types.includes('indemnity') && !b.types.includes('cap'));
  for (const c of capB) {
    if (indB.length && !/indemn|補償/i.test(c.text)) add({ rule: 'cap_indemnity', sev: '高', title: `責任上限（${R(c)}）沒有說明是否包含補償義務`, where: [c.i, ...indB.map(b => b.i)], hits: [],
      quote: c.text.slice(0, 220) + '…', detail: `契約另有補償條款（${indB.map(R).join('、')}），但上限條款沒有提到 indemnity。${/notwithstanding/i.test(c.text) ? '上限條款以「Notwithstanding anything to the contrary」開頭，可能被解釋為補償也受上限限制。' : ''}應寫明補償是否計入上限。`,
      src: SRC.msa + '（責任排除、責任上限；賠償）', fix: ['liability_cap', 'indemnity'] });
    const who = [...c.text.matchAll(/\bthe ([A-Z]{3,})['’]s (?:total|aggregate|cumulative|entire)/g)].map(m => m[1]);
    if (who.length && !/\b(either|each|neither|any) party\b|雙方/i.test(c.text)) add({ rule: 'cap_oneside', sev: '中', title: `責任上限只保護 ${who[0]}`, where: [c.i], hits: [who[0]], quote: c.text.slice(0, 200) + '…',
      detail: `上限只寫「the ${who[0]}'s total … liability」，另一方的責任沒有上限。若代表另一方，可要求雙方對等。`, src: SRC.msa, fix: ['liability_cap'] });
  }

  // R5 雜項條款缺漏
  const BOIL = [
    ['notices', '通知方式與送達', /notices?\b[^.]{0,120}(?:shall be (?:given|sent|delivered|made|in writing)|sufficiently (?:made|given)|addressed|deemed (?:given|received|delivered))|通知.{0,20}(?:送達|地址)/i],
    ['assignment', '轉讓限制', /(?:\bassign|transfer)[^.]{0,120}(?:prior written consent|without the (?:prior )?(?:written )?consent)|(?:may|shall) not be assigned|non-?assignab|personal to the part|不得(?:將本(?:契約|協議))?.{0,10}轉讓/i],
    ['change_of_control', '控制權變更／併購', /change (?:of|in) (?:control|ownership)|控制權變更/i],
    ['relationship', '當事人關係（非代理／合夥）', /independent contractor|nothing[^.]{0,120}(?:partnership|joint venture|agency|employment)|relationship of the parties|不構成.{0,10}(?:代理|合夥|僱傭)/i],
    ['third_party', '排除第三人權利', /third part(?:y|ies)[^.]{0,40}(?:rights|beneficiar)|rights of third parties|第三人.{0,10}(?:權利|主張)/i],
    ['data_protection', '個人資料保護', /personal data|data protection|privacy|個人資料|個資/i],
    ['survival', '終止後存續條款', /surviv|存續/i],
    ['entire_agreement', '完整協議', /entire agreement|whole agreement|supersedes? all prior|完整協議|全部合意/i],
    ['amendment', '修改須書面', /(?:amend|modif|vari)\w*[^.]{0,80}(?:in writing|written)|修改.{0,10}書面/i],
    ['severability', '可分割（部分無效）', /severab|invalid[^.]{0,100}(?:remaining|remainder|other provisions)|無效.{0,20}其餘/i],
    ['waiver', '不棄權', /no (?:failure|delay)[^.]{0,80}waiver|waiver[^.]{0,120}(?:in writing|written)|failure[^.]{0,80}(?:to enforce|to exercise)[^.]{0,80}(?:not|no)[^.]{0,30}waive|shall not (?:operate|constitute|be (?:deemed|construed))[^.]{0,20}waiver|non-?waiver|不視為.{0,6}拋棄/i],
    ['language', '語言版本效力', /(?:prevail|govern|control)[^.]{0,40}(?:version|language|text)|(?:English|Chinese) (?:version|language|text)[^.]{0,40}prevail|以.{0,6}文.{0,4}為準/i],
    ['headings', '標題僅供參考', /headings?[^.]{0,80}(?:convenience|not affect|reference only|interpretation)|標題.{0,20}(?:便利|參考)/i],
    ['governing_law', '準據法', /governed by|governing law|準據法/i],
    ['arbitration', '爭議解決', /arbitrat|jurisdiction of|courts? of|仲裁|管轄法院/i],
    ['force_majeure', '不可抗力', /force majeure|不可抗力/i],
  ];
  const KIND = docKind(title, all);
  const EXPECT_BOIL = { nda: ['notices', 'assignment', 'governing_law', 'arbitration', 'language', 'entire_agreement', 'amendment'],
    generic: ['notices', 'assignment', 'entire_agreement', 'amendment', 'severability', 'waiver', 'survival', 'language', 'governing_law', 'arbitration', 'force_majeure'] };
  EXPECT_BOIL.mou = ['governing_law', 'entire_agreement'];
  EXPECT_BOIL.employment = ['governing_law', 'entire_agreement', 'amendment'];
  const want = KIND === 'distribution' ? BOIL.map(x => x[0]) : (EXPECT_BOIL[KIND] || EXPECT_BOIL.generic);
  const miss = BOIL.filter(x => want.includes(x[0]) && !x[2].test(all));
  if (miss.length) add({ rule: 'boiler', sev: '中', title: `缺少 ${miss.length} 項常見雜項條款`, where: [], hits: [],
    detail: miss.map(x => x[1]).join('、') + '。（程式以關鍵字判斷：若其實寫在別處、用了不同說法，請以人工確認為準。）', quote: '',
    src: KIND === 'nda' ? SRC.nda + '第15、17–20點（受讓人、通知、準據法、爭議解決、語言）' : SRC.notes1 + '：雜項條款 amendment, non-assignment, non-waiver, entire agreement, survival, severability, notice, prevailing language；不可抗力；準據法；爭議解決' + (KIND === 'generic' ? '' : '；課程範本 MSA 第12條（當事人地位、第三人受益、不棄權、完整協議等）'), fix: miss.map(x => x[0]) });
  // 雜項被塞進別的條款
  for (const b of P) if (b.types.includes('dispute') && /arbitrat|仲裁/i.test(b.text)) {
    const inn = [['完整協議', /entire agreement|supersedes? all prior/i], ['修改須書面', /(?:amend|modif)\w*[^.]{0,80}(?:in writing|written)/i]].filter(x => x[1].test(b.text)).map(x => x[0]);
    if (inn.length) add({ rule: 'boiler_embedded', sev: '低', title: `${R(b)}：${inn.join('、')}被放在仲裁條款裡`, where: [b.i], hits: [], quote: '', detail: `仲裁條款內同時寫了${inn.join('、')}。這些是適用於整份契約的條款，獨立成條較清楚，也避免被解釋為只適用於爭議解決。`, src: SRC.notes1, fix: ['entire_agreement', 'amendment'] });
  }

  // R6 保密例外
  const confB = P.filter(b => /confidential information|保密資訊|機密資訊/i.test(b.text));
  if (confB.length) {
    const ct = all;
    const EX = [['已公開的資訊', /public domain|publicly (?:available|known)|generally (?:available|known) to the public|已公開/i], ['接收方原已知悉的資訊', /(?:already|previously) (?:known|in (?:its|the receiving party['’]s) possession)|possession prior to|prior to (?:the )?(?:disclosure|receipt)|原已知悉/i],
      ['獨立開發的資訊', /independently developed|developed[^.;]{0,40}independently|獨立開發/i], ['依法律或主管機關要求揭露', /(?:required|compelled|requested) by (?:any )?(?:applicable )?(?:law|court|regulat|governmental|competent|stock exchange)|requirement or request of a government|court order|order of (?:a|any) court|subpoena|依法.{0,10}(?:要求|揭露)|法院.{0,6}(?:命令|要求)/i], ['自第三人合法取得的資訊', /(?:lawfully|rightfully) (?:obtained|received)[^.;]{0,40}from a third party|第三人合法/i]];
    const mm = EX.filter(x => !x[1].test(ct));
    if (mm.length) add({ rule: 'conf_exceptions', sev: '中', title: `保密條款缺少例外：${mm.map(x => x[0]).join('、')}`, where: confB.map(b => b.i), hits: [], quote: '',
      detail: '沒有例外時，接收方連已公開或依法必須提供的資料都可能被認為違約。', src: SRC.nda + '第4–7點（定義保密訊息、列示例外）', fix: ['confidentiality_exceptions', 'confidentiality_definition'] });
    const yrs = per.filter(x => confB.some(b => b.i === x.i) && x.unit === 'year');
    if (yrs.length && !/trade secret[^.]{0,120}(?:so long as|for as long as|remain|indefinite)|營業秘密.{0,20}(?:持續|不受)/i.test(ct)) add({ rule: 'conf_term', sev: '低', title: `保密義務只有 ${yrs[0].raw}，營業秘密沒有另外處理`, where: [yrs[0].i], hits: [yrs[0].raw], quote: yrs[0].ctx,
      detail: '固定年限屆滿後，營業秘密也不再受契約保護。常見做法是營業秘密的保密義務持續到它不再構成營業秘密為止。', src: SRC.nda + '第16點（生效日、失效日）', fix: ['confidentiality_term'] });
  }

  // R7 不可抗力未排除付款
  const fmB = P.filter(b => /force majeure|不可抗力/i.test(b.artTitle || '') || (/force majeure|不可抗力/i.test(b.text) && !b.types.includes('termination')));
  const fmArts = [...new Set(fmB.map(b => b.art))];
  for (const a of fmArts) { const bs = fmB.filter(b => b.art === a); const b = bs[0]; if (bs.some(x => /payment|pay\b|付款|給付金錢/i.test(x.text))) continue;
    add({ rule: 'fm_payment', sev: '中', title: `${R(b)}：不可抗力沒有排除付款義務`, where: bs.map(x => x.i), hits: [], quote: b.text.slice(0, 160) + '…',
    detail: '條文沒有寫明「付款義務不因不可抗力而免除」，付款方可能主張以不可抗力遲延付款。', src: SRC.msa + '第6點（不可抗力）', fix: ['force_majeure'] }); }

  // R8 仲裁條款要素
  const ARB = /(?:settled|resolved|determined|referred|submitted)[^.]{0,40}(?:by|to) (?:binding |final |final and binding )?arbitration|arbitration (?:shall|will) be (?:conducted|administered|held)|(?:提付|交付|依).{0,10}仲裁|仲裁.{0,6}(?:解決|為之)/i;
  const arbB = P.find(b => ARB.test(b.text));
  if (arbB) { const b = arbB; const artText = P.filter(x => x.art != null && x.art === b.art).map(x => x.text).join(' ') || b.text;
    const need = [['仲裁人人數', /(?:one|single|sole|three|1|3|一|三)\s*(?:\(\d\)\s*)?arbitrators?|獨任仲裁人|仲裁人[一三]/i], ['仲裁地', /(?:seat|place|venue) of (?:the )?arbitration|arbitration shall (?:be held|take place) in|仲裁地/i],
      ['仲裁語言', /language of (?:the )?arbitration|(?:in|conducted in) (?:the )?English(?: language)?|仲裁.{0,6}語言/i], ['仲裁協議的準據法', /law (?:governing|of) (?:this|the) arbitration (?:agreement|clause)|arbitration agreement shall be governed/i],
      ['向法院聲請保全／緊急處分', /interim|injunctive|provisional|conservatory|emergency arbitrat|保全|假扣押|假處分|定暫時狀態/i]];
    const mm = need.filter(x => !x[1].test(artText));
    if (mm.length) add({ rule: 'arbitration', sev: '中', title: `${R(b)}：仲裁條款沒寫 ${mm.map(x => x[0]).join('、')}`, where: [b.i], hits: [], quote: b.text.slice(0, 200) + '…',
      detail: '仲裁條款要素不完整時，啟動仲裁時可能要先為程序爭執；需要馬上禁止對方洩密或使用商標時，也要確認能否向法院聲請保全。', src: SRC.msa + '第8點（爭議解決）', fix: ['arbitration', 'interim_relief'] });
  }

  // R9 當事人資訊
  const partyB = P.slice(0, 6).find(b => /by and between|between|立約人|立契約書人|訂約人/i.test(b.text));
  if (partyB) {
    const t = partyB.text;
    const addr = [...t.matchAll(/incorporated (?:in|at)\s+(?=[^,]{0,25}(?:\d|No\.|F\.|Floor|Road|Rd\.|Street|St\.|Lane|Ave))/gi)];
    if (addr.length) add({ rule: 'party', sev: '中', title: '當事人的設立地寫成地址', where: [partyB.i], hits: addr.map(m => m[0]), quote: snippet(t, addr[0].index, 40),
      detail: '「incorporated in」後面接的是地址，沒有寫依哪一國法律設立。建議寫成「a company incorporated under the laws of …, with its registered office at …」。', src: SRC.notes1 + '（各當事方 who）', fix: [] });
    if (!/(?:registration|company|business|UEN|registered) (?:no|number)|統一編號|統編/i.test(t)) add({ rule: 'party', sev: '低', title: '當事人沒有登記編號', where: [partyB.i], hits: [], quote: '', detail: '沒有公司登記號碼（如台灣統一編號、新加坡 UEN），同名或改名時較難特定當事人。', src: SRC.notes1 + '（各當事方 who）', fix: [] });
  }

  // R10 標題與內文
  const T = (title || (P[0] || {}).text || '');
  if (/\bexclusive\b/i.test(T) && !/non-?exclusive/i.test(T) && /non-?exclusive/i.test(all)) add({ rule: 'title', sev: '高', title: '標題寫「Exclusive」但內文是非獨家', where: [0], hits: [], quote: T, detail: '標題與內文矛盾。', src: SRC.draft, fix: ['headings'] });
  if (/master/i.test(T) && /non-?exclusive/i.test(all)) add({ rule: 'title', sev: '中', title: '標題用「Master」但內文是非獨家', where: [0], hits: [], quote: T, detail: '「Master Distributor」在實務上常指區域總經銷（可再找下游、常為獨家），與非獨家的內文不一致；若保留，可加「標題僅供參考」條款。', src: SRC.draft, fix: ['headings'] });
  if (!BOIL.find(x => x[0] === 'headings')[2].test(all) && /exclusive|master|獨家|總經銷/i.test(T)) add({ rule: 'title', sev: '低', title: '標題帶有權利性質用語，但沒有「標題僅供參考」條款', where: [0], hits: [], quote: T, detail: `標題「${T}」帶有權利性質的字眼。沒有「標題不影響解釋」條款時，發生爭議可能被拿來主張權利範圍。`, src: SRC.draft, fix: ['headings'] });

  // R11 未定義的全大寫用語、定義後未使用
  const defU = new Set(Object.keys(defs).map(s => s.toUpperCase()));
  const COMMON = new Set(['THIS', 'THAT', 'WITH', 'FROM', 'SHALL', 'WHEREAS', 'THEREFORE', 'WITNESSES', 'NOW', 'USD', 'NTD', 'TWD', 'SIAC', 'ICC', 'HKIAC', 'CIETAC', 'LTD', 'INC', 'PTE', 'LLC', 'CORP', 'APPENDIX', 'ARTICLE', 'SECTION', 'AND', 'THE', 'FOR', 'NOT', 'NON', 'EXCLUSIVE', 'AGREEMENT', 'PARTY', 'PARTIES', 'MNCS', 'COA', 'TDS', 'MOQ', 'FOB', 'CIF', 'EXW', 'DAP', 'DDP', 'FCA', 'VAT', 'GST', 'NOTE', 'NOTES', 'SIGNED', 'NAME', 'TITLE', 'DATE', 'BY', 'IN', 'OF', 'TO', 'ANY', 'ALL']);
  const caps = {};
  const firstApp = blocks.findIndex(x => x.appendix); const sigAt = P.findIndex(x => /IN WITNESS WHEREOF|立書人|立約人簽章/i.test(x.text));
  const body = P.filter(b => (firstApp < 0 || b.i < firstApp) && (sigAt < 0 || b.i < P[sigAt].i));
  for (const b of body.filter(b => !(b.text.length < 90 && b.text.replace(/[^A-Za-z]/g, '').length && b.text.replace(/[^A-Z]/g, '').length / b.text.replace(/[^A-Za-z]/g, '').length > .7))) for (const m of b.text.matchAll(/\b[A-Z]{4,}(?:\s[A-Z]{4,})?\b/g)) { const w = m[0]; if (COMMON.has(w) || defU.has(w) || w.split(' ').every(x => COMMON.has(x) || defU.has(x))) continue; (caps[w] = caps[w] || []).push(b.i); }
  const undef = Object.entries(caps).filter(([w, is]) => is.length >= 2 && !blocks.some(x => x.kind === 'head' && x.text.includes(w)));
  if (undef.length) add({ rule: 'undefined', sev: '低', title: `全大寫用語未定義：${undef.slice(0, 6).map(x => x[0]).join('、')}`, where: [...new Set(undef.flatMap(x => x[1]))].slice(0, 20), hits: undef.map(x => x[0]), quote: '',
    detail: '這些詞用全大寫，看起來是定義詞，但契約中找不到定義。', src: SRC.draft + '（用詞一致 consistency）', fix: [] });

  // R12 區域外銷售
  if (Object.keys(defs).some(d => /^TERRITORY$|^Territory$|區域/.test(d)) && !/outside (?:of )?(?:the )?TERRITORY|beyond the TERRITORY|outside (?:of )?(?:the )?Territory|區域(?:以)?外/i.test(all))
    add({ rule: 'territory', sev: '中', title: '沒有限制經銷商銷售到授權區域以外', where: P.filter(b => /TERRITORY/.test(b.text) && /shall encompass|means/i.test(b.text)).map(b => b.i), hits: [], quote: '',
      detail: '契約只寫可以在區域內銷售，沒有禁止賣到區域外（包含區域外客戶主動詢問的被動銷售）。若有其他區域的經銷商，可能引發通路衝突。限制的效力依準據法的競爭法規定，需人工判斷。', src: SRC.case942 + '；' + SRC.sourcing + '（反壟斷與公平競爭）', fix: [] });

  // R13 下游／分包
  const subHits = P.filter(b => /sub-?(?:agents?|distributors?|dealers?|contractors?|licensees?)\b|subcontract|下游|再委任|轉授權|複代理/i.test(b.text));
  const SUBRULE = /(?:shall not|may not|must not|is not (?:entitled|permitted))[^.]{0,80}(?:appoint|engage|subcontract|sub-?licen|sub-?distribut|sub-?agent)|(?:appoint|engage|subcontract)\w*[^.]{0,40}sub-?\w+[^.]{0,60}(?:prior written consent|without the (?:prior )?(?:written )?consent)|不得.{0,10}(?:委任|轉授權|複代理|下游)/i;
  if (['distribution', 'service'].includes(KIND) && subHits.length && !all.split(/(?<=\.)\s/).some(x => /sub-?\w+|subcontract|下游|轉授權/i.test(x) && SUBRULE.test(x)))
    add({ rule: 'sub', sev: '中', title: '提到下游代理／分包，但沒有規定可不可以找', where: subHits.map(b => b.i), hits: [], quote: subHits[0].text.slice(0, 160) + '…',
      detail: `${subHits.map(R).join('、')} 提到下游（sub-agents 等），但整份契約沒有條款規定能否委任下游、要不要事先同意、誰負責。`, src: SRC.sourcing + '（分包）', fix: ['assignment'] });

  // R14 商標使用
  for (const b of P) if (/trademark|brand name|trade name|商標/i.test(b.text) && /(?:permit|grant|licen[cs]e|authori[sz]e)\w*[^.]{0,80}(?:to use|use of|reasonable use|right to use)|授權.{0,6}使用|同意.{0,6}使用/i.test(b.text) && !/contest|infring/i.test(b.text.slice(0, 60))) {
    const need = [['非專屬', /non-?exclusive|非專屬/i], ['不得轉讓或再授權', /non-?transferable|not (?:be )?(?:assign|transfer|sub-?licen)|不得.{0,6}(?:轉讓|再授權)/i], ['終止後停止使用', /(?:cease|discontinue|stop)[^.]{0,60}use|upon (?:the )?(?:termination|expiration)[^.]{0,120}(?:trademark|brand)|終止.{0,20}停止使用/i]];
    const mm = need.filter(x => !x[1].test(b.text) && !x[1].test(all.slice(0, 0)));
    if (mm.length === need.length || mm.length >= 2) add({ rule: 'trademark', sev: '中', title: `${R(b)}：商標使用授權沒寫 ${mm.map(x => x[0]).join('、')}`, where: [b.i], hits: [], quote: b.text.slice(0, 180) + '…',
      detail: '商標授權範圍不清楚時，對方可能主張可再授權給下游，或合約結束後繼續使用。', src: SRC.sourcing + '（智慧財產權）', fix: ['ip'] });
    break;
  }

  // R15 自動續約
  for (const b of P) if (/automatic(?:ally)? renew|auto-?renew|自動續約|自動延長/i.test(b.text)) {
    const ps = per.filter(x => x.i === b.i);
    add({ rule: 'renewal', sev: '提示', title: `${R(b)}：自動續約機制`, where: [b.i], hits: [], quote: b.text.slice(0, 260) + (b.text.length > 260 ? '…' : ''),
      detail: `條文中的期間：${ps.map(x => x.raw).join('、') || '無'}。請確認：續約次數、何時前要通知不續約（基準日寫清楚，例如「本期到期前 60 天」）、是否符合商業預期。${/subsequent EFFECTIVE DATE|subsequent effective date/i.test(b.text) ? '條文用「subsequent EFFECTIVE DATE」當基準，但 EFFECTIVE DATE 只定義為簽約日，基準日不清楚。' : ''}`, src: SRC.msa + '第1點（期限）', fix: ['term_renewal'] });
  }

  // R16 同一事項用語不一致（交貨地／風險移轉）
  const LOC = /\b(warehouse|seaport|airport|port|premises|factory|plant|ex[- ]works|EXW|FOB|CIF|CFR|DAP|DDP|FCA|CPT|CIP)\b/gi;
  const dl = P.filter(b => /risk of (?:loss|damage)|deliver(?:y|ed)|picked up|交貨|風險/i.test(b.text)).map(b => ({ b, locs: [...new Set([...b.text.matchAll(LOC)].map(m => m[1].toLowerCase()))] })).filter(x => x.locs.length);
  const sig = new Set(dl.map(x => x.locs.sort().join('+')));
  if (sig.size > 1) add({ rule: 'consistency', sev: '中', title: '交貨地點／風險移轉的寫法不一致', where: dl.map(x => x.b.i), hits: [...new Set(dl.flatMap(x => x.locs))],
    detail: dl.map(x => `${R(x.b)}：${x.locs.join('、')}`).join('；') + '。交貨地與風險移轉點最好統一，或直接約定貿易條件（Incoterms）。', quote: '', src: SRC.draft + '（用詞一致）', fix: [] });

  // R19 一方的義務取決於另一方的裁量（庫存／訂單）
  const stockB = P.find(b => /adequate stock|maintain (?:an? )?(?:adequate |sufficient )?(?:inventory|stock)|stock (?:quantities|levels)|安全庫存|備貨/i.test(b.text));
  const accB = P.find(b => /orders?[^.]{0,80}(?:expressly )?accepted by|may (?:refuse|reject|decline)[^.]{0,30}orders?|(?:not|no) obligation to accept|有權拒絕.{0,6}訂單/i.test(b.text));
  if (stockB && accB) { const effB = P.find(b => /(?:every|all|commercially)? ?reasonable efforts?[^.]{0,40}(?:fill|supply|deliver)|盡力.{0,6}供貨/i.test(b.text));
    add({ rule: 'supply', sev: '中', title: `${R(stockB)} 要求備庫存，但 ${R(accB)} 對方可以不接單`, where: [stockB.i, accB.i, ...(effB ? [effB.i] : [])], hits: [], quote: '',
      detail: `${R(stockB)} 要求維持足夠庫存；${R(accB)} 寫訂單須經對方接受才成立${effB ? `；${R(effB)} 供貨方只負「盡力」義務` : ''}。三者放在一起，備貨方的義務是確定的，供貨方的義務卻取決於自己的決定。若代表供貨方，可加產能限制條款；若代表經銷方，可要求明確的接單或供貨義務。`,
      src: SRC.sourcing + '（背對背、對等不一定公平）', fix: [] }); }

  // R20 備忘錄：是否有法律拘束力
  if (KIND === 'mou') {
    const bind = P.filter(b => /(?:not|non-?)\s*(?:legally\s*)?binding|legally binding|binding (?:effect|obligation)|shall (?:not )?create (?:any )?(?:legal|binding)|不具(?:法律)?拘束力|具(?:有)?(?:法律)?拘束力/i.test(b.text));
    if (!bind.length) add({ rule: 'mou_binding', sev: '高', title: '備忘錄沒有寫明是否具法律拘束力', where: [], hits: [], quote: '', detail: '課程指出 MOU 的關鍵是「是否有法律約束力」。沒寫清楚時，一方可能主張已成立契約（或預約）。', src: SRC.notes1.replace('第一課「合約基本結構與條款」', '第二課「諒解備忘錄」第2點'), fix: [] });
    else add({ rule: 'mou_binding', sev: '提示', title: `拘束力的寫法在 ${bind.map(R).join('、')}`, where: bind.map(b => b.i), hits: [], quote: bind[0].text.slice(0, 220) + '…', detail: '請確認哪些條款有拘束力（常見：保密、排他協商、準據法），哪些沒有。', src: SRC.notes1.replace('第一課「合約基本結構與條款」', '第二課「諒解備忘錄」第2點'), fix: [] });
  }

  // R17 法規事實陳述
  for (const b of P) { const m = b.text.match(/(?:does not|do not|shall not|is not required to|will not) (?:require|need)[^.]{0,80}(?:registration|licen[cs]e|approval|permit|notification)|無須.{0,10}(?:註冊|許可|登記|查驗)/i);
    if (m) add({ rule: 'reg_fact', sev: '中', title: `${R(b)}：契約寫了一項法規事實，需要查證`, where: [b.i], hits: [m[0]], quote: snippet(b.text, m.index, m[0].length),
      detail: '這是對當地法規的事實陳述（例如產品不需註冊）。是否正確取決於產品在當地的分類與現行法規，簽約前應查證；若有誤，也要約定由誰承擔。', src: SRC.sourcing + '（法遵條款：遵規、守法）', fix: [] }); }

  // R18 單方變更權
  for (const b of P) { const m = b.text.match(/(?:reserves the right to|may at any time|may, at any time,)[^.]{0,120}(?:without (?:any )?(?:liability|consent|prior notice)|whatsoever)|without thereby incurring any liability/i);
    if (m && !issues.some(x => x.rule === 'subjective' && x.where[0] === b.i && x.sev === '高')) add({ rule: 'unilateral', sev: '低', title: `${R(b)}：一方可單方變更且不負責任`, where: [b.i], hits: [m[0]], quote: snippet(b.text, m.index, m[0].length), detail: '若代表另一方，可要求事前通知期間、補償或終止權。', src: SRC.sourcing + '（對等不一定公平）', fix: [] }); }

  const order = { '高': 0, '中': 1, '低': 2, '提示': 3 };
  issues.sort((a, b) => order[a.sev] - order[b.sev] || (a.where[0] ?? 1e9) - (b.where[0] ?? 1e9));
  issues.forEach((x, k) => x.id = 'I' + (k + 1));
  return { blocks, title, kind: KIND, kindName: KIND_NAME[KIND], defs, periods: per, issues, typeName: TYPE_NAME };
}

// ---------- 7. 匯出：把審閱意見插成 Word 批註 ----------
const XESC = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
async function exportComments(buf, items, JSZip, author) {
  const z = await JSZip.loadAsync(buf);
  let doc = await z.file('word/document.xml').async('string');
  const cf = z.file('word/comments.xml');
  let cx = cf ? await cf.async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:comments>';
  let maxId = -1; for (const m of (doc + cx).matchAll(/w:id="(\d+)"/g)) maxId = Math.max(maxId, +m[1]);
  const byPi = {}; items.forEach(it => { if (it.pi != null) (byPi[it.pi] = byPi[it.pi] || []).push(it); });
  const date = new Date().toISOString().replace(/\.\d+Z$/, 'Z'); let k = -1, added = 0; const comments = [];
  doc = doc.replace(PARA_RE, (whole, inner) => { k++; const its = byPi[k]; if (!its || inner == null) return whole;
    const open = whole.slice(0, whole.indexOf('>') + 1); let body = inner; let pPr = '';
    const pm = body.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/); if (pm) { pPr = pm[0]; body = body.slice(pm[0].length); }
    let starts = '', ends = '';
    for (const it of its) { const id = ++maxId; added++;
      starts += `<w:commentRangeStart w:id="${id}"/>`;
      ends += `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
      const ps = String(it.text).split('\n').map(l => `<w:p><w:r><w:t xml:space="preserve">${XESC(l)}</w:t></w:r></w:p>`).join('');
      comments.push(`<w:comment w:id="${id}" w:author="${XESC(author || '契約審閱台')}" w:date="${date}" w:initials="審">${ps}</w:comment>`); }
    return open + pPr + starts + body + ends + '</w:p>'; });
  cx = cx.replace('</w:comments>', comments.join('') + '</w:comments>');
  z.file('word/document.xml', doc); z.file('word/comments.xml', cx);
  if (!cf) {
    let rel = await z.file('word/_rels/document.xml.rels').async('string');
    if (!/comments\.xml"/.test(rel)) rel = rel.replace('</Relationships>', '<Relationship Id="rIdCR1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>');
    z.file('word/_rels/document.xml.rels', rel);
    let ct = await z.file('[Content_Types].xml').async('string');
    if (!/\/word\/comments\.xml/.test(ct)) ct = ct.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>');
    z.file('[Content_Types].xml', ct);
  }
  return { added, blob: await z.generateAsync({ type: typeof window !== 'undefined' ? 'blob' : 'nodebuffer', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' }) };
}

const API = { exportComments, readDocx, docxParas, textParas, structure, definitions, periods, review, classify, TYPE_NAME };
if (typeof module !== 'undefined' && module.exports) module.exports = API; else G.CR = API;
})(typeof window !== 'undefined' ? window : globalThis);
