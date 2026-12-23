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
    // 段落標記被隱藏（<w:pPr><w:rPr><w:vanish/>）：Word 會把下一段併進這一段顯示，下一段的編號看不到
    const ppr = (p.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0], prr = (ppr.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0];
    const hidMark = /<w:vanish\/>|<w:vanish w:val="(?:1|true|on)"\/>/.test(prr);
    paras.push({ text, label, style: sname, pi, hidMark });
  }
  const out = paras.filter(p => p.text || p.label);
  for (let k = 1; k < out.length; k++) if (out[k - 1].hidMark && out[k].label) { out[k].hiddenLabel = out[k].label; out[k].label = ''; out[k].joinPrev = true; }
  return out;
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
  const headLine = /^\s*(?:第\s*[一二三四五六七八九十百\d]+\s*條[\s　]*[^。，；：:\d]{0,20}|(?:Article|ARTICLE|Section|SECTION)\s+\d+\.?[^.;,]{0,50})\s*$/;
  t = lines.filter(l => { const k = l.trim(); const dup = seen[k]; seen[k] = 1; return !(k && ((cnt[k] >= 2 && dup && !/^\(?[a-z0-9]{1,3}[.)]/i.test(k)) || pageNo.test(k) || /\bPAGE\s*\d+\s*$/.test(k))); }).map(l => headLine.test(l) ? '\n' + l + '\n' : l).join('\n');
  const raw = t.replace(/\r/g, '').split(/\n\s*\n|\n(?=\s*(?:Article|ARTICLE|Section|SECTION|Clause|\d{1,2}(?:\.\d{1,2})+\.?\s|\d{1,2}(?:-\d{1,2}){1,3}[.、]?\s*[（(]?[一-鿿]|\d{1,2}\.\s+[A-Z]|\([a-z]{1,4}\)\s|\([ivx]+\)\s|第[一二三四五六七八九十百〇\d]+條|[一二三四五六七八九十]+、))/)
    .map(s => s.replace(/([\u4e00-\u9fff，、。；：）])\s*\n\s*(?=[\u4e00-\u9fff，、。；：（(A-Za-z0-9])/g, '$1').replace(/\s+/g, ' ').trim()).filter(Boolean);
  const out = [];
  for (const s of raw) { const prev = out[out.length - 1];
    if (prev && !/[.;:。；：!?」)]$/.test(prev) && !INLINE_LABEL.test(s) && !HEAD_RE.test(s) && prev.length > 40) out[out.length - 1] = prev + ' ' + s; else out.push(s); }
  return out.map(s => ({ text: s, label: '', style: '' }));
}

// ---------- 2. 結構 ----------
const HEAD_RE = /^(?:(?:Article|ARTICLE|Section|SECTION|Clause|CLAUSE)\s+(\d+)\b\.?|第\s*([一二三四五六七八九十百〇\d]+)\s*條)\s*(.*)$/;
const ZHNUM = s => { if (/^\d+$/.test(s)) return +s; const d = '〇一二三四五六七八九'; let n = 0, cur = 0; for (const ch of s) { if (ch === '十') { n += (cur || 1) * 10; cur = 0; } else if (ch === '百') { n += (cur || 1) * 100; cur = 0; } else cur = d.indexOf(ch); } return n + cur; };
const INLINE_LABEL = /^((?:\d{1,2}\.)+\d{1,2}\.?|\d{1,2}(?:-\d{1,2}){1,3}[.、]?(?=\s*[（(]?[一-鿿])|\d{1,2}\.(?=\s)|\([a-z]{1,2}\)|\([ivx]{1,5}\)|\(\d{1,2}\)|[一二三四五六七八九十]+、)\s*/;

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
    if (!label) { const m = text.match(INLINE_LABEL); if (m && text.length - m[0].length >= (/^\d+-\d/.test(m[0]) ? 4 : 25) && !/^\s*(?:g|kg|mg|ml|cm|mm|%)\b/.test(text.slice(m[0].length))) { label = m[1]; text = text.slice(m[0].length); } }
    let ref = '';
    const zl = label && label.match(/^第\s*([一二三四五六七八九十百〇\d]+)\s*條$/);
    if (zl) { art = ZHNUM(zl[1]); artTitle = text.length < 30 ? text.replace(/[：:]\s*$/, '') : ''; lastNum = '第' + zl[1] + '條'; blocks.push({ kind: 'para', art, artTitle, label, ref: lastNum, text, pi: p.pi }); continue; }
    if (label && /^第.+條$/.test(lastNum) && /^[一二三四五六七八九十]+、$/.test(label)) { ref = lastNum + '第' + label.replace('、', '') + '項'; blocks.push({ kind: 'para', art, artTitle, label, ref, text, pi: p.pi }); continue; }
    if (label) {
      const L = label.replace(/[.、]$/, '');
      if (/^\d+([.-]\d+)+$/.test(L)) { ref = L; lastNum = L; }
      else if (/^\d+$/.test(L)) { ref = art != null && /^\(/.test(label) ? lastNum + '(' + L + ')' : (art != null && L !== String(art) ? String(art) + '.' + L : L); if (!/^\(/.test(label)) lastNum = ref; }
      else ref = (lastNum || '') + (label.startsWith('(') ? label : '(' + label.replace(/[、.]/g, '') + ')');
    }
    if (!ref && art != null) ref = lastNum || String(art);
    if (p.hiddenLabel) { const H = p.hiddenLabel; const hb = /^\(/.test(H) ? (lastNum || '') + H : ''; blocks.push({ kind: 'para', art, artTitle, label: '', hiddenLabel: H, hiddenRef: hb, joinPrev: true, ref, text, pi: p.pi }); continue; }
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
    for (const m of s.matchAll(/[（(](?:以下|下)(?:簡稱|合稱|稱)(?:為|：|:)?[「“"]?([^」”）)"]{1,20})[」”"]?[）)]/g)) add(m[1], b.i, 'zh');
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
  if (/service|服務|勞務|委任|委託|顧問/i.test(title || '')) return 'service';
  if (/share purchase|stock purchase|equity transfer|股權(?:買賣|轉讓)/i.test(t)) return 'spa';
  if (/joint venture|合資/i.test(t)) return 'jv';
  if (/employment|offer letter|僱傭|聘僱|勞動/i.test(t)) return 'employment';
  if (/lease|tenancy|租賃/i.test(t)) return 'lease';
  if (/memorandum of understanding|\bMOU\b|term sheet|備忘錄/i.test(t)) return 'mou';
  return 'generic';
}
const KIND_NAME = { nda: '保密協議', distribution: '經銷／代理', service: '服務協議', spa: '股權買賣', jv: '合資', employment: '勞動／聘僱', lease: '租賃', mou: '備忘錄／條件書', generic: '一般契約', license: '授權' };

const SRC = {
  notes1: '課程講義 Notes 1 第一課「合約基本結構與條款」',
  nda: '課程講義 Notes 1 第二課「保密協議」審閱要點',
  msa: '課程講義 Notes 3 第五課「服務協議主要條款」',
  sourcing: '課程講義 Notes 3 第五課「採購協議」',
  draft: '課程講義 Notes 1 第一課「草擬原則：清晰直接、邏輯縝密、用詞一致」',
  case942: '課程案例：最高法院94年度台上字第942號（經銷契約性質）',
};
function snippet(t, idx, len) { const a = Math.max(0, idx - 60); return (a ? '…' : '') + t.slice(a, idx + len + 80) + (idx + len + 80 < t.length ? '…' : ''); }

// ---------- 當事人、句子 ----------
function partiesOf(blocks, defs) {
  const pb = blocks.slice(0, 8).find(b => /by and between|between|立約人|立契約書人/i.test(b.text));
  // 中文契約：（下稱甲方）、甲方：○○公司
  const zh = [...new Set(blocks.slice(0, 14).flatMap(b => [...b.text.matchAll(/[（(](?:以下|下)(?:簡稱|稱)(?:為|：|:)?[「“"]?([\u4e00-\u9fff]{1,4}(?:方|人|商|公司|戶|主))[」”"]?[）)]/g), ...b.text.matchAll(/(?:^|\s)(甲方|乙方|買方|賣方|委託人|受託人|出租人|承租人|授權人|被授權人)\s*[：:]/g)].map(m => m[1])))].slice(0, 2);
  // 沒有「between」前言的範本：以大寫開頭、反覆出現的角色詞當當事人
  if (!pb && zh.length < 2) { const t = blocks.map(b => b.text).join(' '), n = w => (t.match(new RegExp('\\b[Tt]he ' + w + '\\b', 'g')) || []).length;
    const top = ws => ws.map(w => [w, n(w)]).filter(x => x[1] >= 5).sort((a, b) => b[1] - a[1])[0];
    const s = top(['Supplier', 'Seller', 'Principal', 'Licensor', 'Manufacturer', 'Landlord', 'Lessor', 'Company', 'Contractor', 'Consultant', 'Service Provider']), d = top(['Distributor', 'Buyer', 'Purchaser', 'Licensee', 'Reseller', 'Tenant', 'Lessee', 'Customer', 'Client', 'Agent']); if (s && d) return [s[0], d[0]]; }
  if (!pb || (zh.length === 2 && !/between/i.test(pb.text))) return zh.length === 2 ? zh : [];
  return Object.values(defs).filter(d => d.at === pb.i && /^[A-Z][A-Z ]+$/.test(d.term) && !/AGREEMENT|EFFECTIVE|DATE|CONTRACT/.test(d.term)).map(d => d.term).slice(0, 2);
}
function sentences(t) {   // 句子切點（不切在 No. / Co. / Ltd. / e.g. 等縮寫）
  const out = []; let s = 0; const re = /[.;:](?=\s+(?:[A-Z("“]|\(?[a-z]\)|\(?[ivx]+\)))|[。！？](?=.)/g; let m;
  while ((m = re.exec(t))) { if (/[。！？]/.test(m[0])) { if (m.index + 1 - s >= 6) { out.push([s, m.index + 1]); s = m.index + 1; } continue; } const pre = t.slice(Math.max(0, m.index - 5), m.index + 1); if (/\b(No|Co|Ltd|Inc|PT|Pte|Bhd|Corp|e\.g|i\.e|Art|Sec|Mr|Ms|Dr|St|vs|etc)\.$/i.test(pre)) continue; if (m.index + 1 - s < 25) continue; out.push([s, m.index + 1]); s = m.index + 1; while (t[s] === ' ') s++ }
  if (s < t.length) out.push([s, t.length]);
  return out;
}
function sentAt(t, idx) { for (const [a, z] of sentences(t)) if (idx >= a && idx < z) return [a, z]; return [0, t.length]; }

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
  // 範本裡的選用條文：條號寫在引號或方括號後面（“2.4 In each…）也算存在
  for (const m of all.matchAll(/(?:[“"\[(]\s*|\]\s*)(\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)\s+[\["“(]?[A-Z\u4e00-\u9fff]/g)) refs.add(m[1]);
  for (const b of P) { const m = b.text.match(/^(\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)\s/); if (m) refs.add(m[1]); }
  const has = re => re.test(all);

  // R1 交叉引用不存在
  for (const b of P) for (const m of b.text.matchAll(/\b(?:Articles?|Sections?|Clauses?|Paragraphs?)\s+(\d{1,2}(?:\.\d{1,2})*)((?:\s*\([a-z0-9]{1,4}\))*)/gi)) {
    const base = m[1], sub = (m[2] || '').replace(/\s/g, ''); const full = base + sub;
    if (refs.has(full)) continue;
    if (!refs.has(base) && !refs.has(base.split('.')[0])) continue; // 引用外部文件，不判斷
    if (!refs.has(base) || (sub && !refs.has(full))) if (issues.some(x => x.rule === 'xref' && x.title === `引用的「${m[0].trim()}」在本契約找不到`)) issues.find(x => x.rule === 'xref' && x.title === `引用的「${m[0].trim()}」在本契約找不到`).where.push(b.i); else add({ rule: 'xref', sev: '高', title: `引用的「${m[0].trim()}」在本契約找不到`, where: [b.i], hits: [m[0]], quote: snippet(b.text, m.index, m[0].length),
      detail: !refs.has(base) ? `本契約沒有編號 ${base} 的條款。` : `第 ${base} 條存在，但底下沒有 ${sub}（目前 ${base} 底下的款次：${[...refs].filter(r => r.startsWith(base + '(')).join('、') || '無'}）。`,
      src: SRC.draft, fix: [] });
  }
  for (const b of P) for (const m of b.text.matchAll(/\b(Appendix|Annex|Schedule|Exhibit)\s+([A-Z0-9]{1,2})\b/g)) {
    const re = new RegExp('^' + m[1] + '\\s+' + m[2] + '\\b|(?:^|[.\\s])' + m[1] + '\\s+' + m[2] + '\\s*[:：]', 'i');
    if (!blocks.some(x => re.test(x.text.trim()))) { if (!issues.some(x => x.rule === 'xref' && x.hits[0] === m[0])) add({ rule: 'xref', sev: '中', title: `引用的「${m[0]}」沒有附在契約裡`, where: [b.i], hits: [m[0]], quote: snippet(b.text, m.index, m[0].length), detail: '找不到同名的附件標題。若附件另行提供，請確認版本一致。', src: SRC.draft, fix: [] }); }
  }

  // R2 終止條款通知期間不一致
  const termPer = per.filter(x => { const b = blocks[x.i]; return b.types.includes('termination') && /notice|communicated|in advance|通知/i.test(x.ctx); });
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
    ['高', '由一方主觀決定', /to the (?:sole |reasonable |complete |absolute )?satisfaction of(?: the)? (?:other party|non-breaching party|[A-Z]{3,}|[A-Z][a-z]+)|in the (?:honest |sole |reasonable |absolute )?(?:opinion|judge?ment|discretion) of(?: the)? [A-Za-z]+|at (?:its|their|the [A-Z]+'?s?) (?:sole|absolute|own) discretion|at the direction of(?: the)? [A-Za-z]+|[Uu]pon (?:the )?(?:confirmation|approval|determination)(?: and (?:agreement|approval|confirmation))? (?:of|by) the [A-Z]{3,}['’]s [a-z ]{3,40}(?:department|team|division)|as (?:determined|decided|specified) (?:solely )?by(?: the)? [A-Z]{3,}|\bunilaterally\b|由[甲乙]方(?:單方)?(?:決定|認定)|[甲乙]方認為/g],
    ['中', '留待日後協議', /(?:as|on such terms and conditions as) (?:the parties |both parties )?(?:shall|may|will)? ?(?:mutually )?agree(?:d)?(?: upon)?(?: in writing)?(?: from time to time)?|to be (?:mutually )?agreed|(?:subject to|by) mutual (?:written )?(?:agreement|consent)|subject to (?:further|separate) (?:agreement|negotiation)|另行協議|另議|雙方(?:另行)?協商/gi],
    ['低', '努力程度標準不明確', /\b(?:best|all reasonable|every reasonable|commercially reasonable) efforts?\b|\b(?:will|shall) endeavou?r to\b|\bto its best endeavou?rs?\b|盡力|盡最大努力/gi],
  ];
  for (const b of P) for (const [sev, name, re] of SUBJ) {
    const hs = [...b.text.matchAll(re)]; if (!hs.length) continue;
    if (sev === '中' && /amendment|expansion of the TERRITORY|modif/i.test(b.text) && hs.every(h => /mutual written agreement/i.test(h[0]))) continue;
    if (sev === '中' && /in the absence of (?:a |any )?(?:specific )?agreement|failing (?:such )?agreement|default provision/i.test(b.text)) continue;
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
    ['change_of_control', '控制權變更／併購', /change (?:of|in) (?:control|ownership)|(?:is|are|be) (?:sold|acquired) or merged|merger|amalgamat|控制權變更|合併/i],
    ['relationship', '當事人關係（非代理／合夥）', /independent contractor|nothing[^.]{0,120}(?:partnership|joint venture|agency|employment)|relationship of the parties|不構成.{0,10}(?:代理|合夥|僱傭)/i],
    ['third_party', '排除第三人權利', /third part(?:y|ies)[^.]{0,40}(?:rights|beneficiar)|rights of third parties|第三人.{0,10}(?:權利|主張)/i],
    ['data_protection', '個人資料保護', /personal data|data protection|privacy|個人資料|個資/i],
    ['survival', '終止後存續條款', /surviv|(?:continue|remain)[^.]{0,20}in (?:full )?force[^.]{0,60}after (?:the )?(?:termination|expir)|存續/i],
    ['entire_agreement', '完整協議', /entire agreement|whole agreement|supersedes? all prior|完整協議|全部合意/i],
    ['amendment', '修改須書面', /(?:amend|modif|vari)\w*[^.]{0,80}(?:in writing|written)|修改.{0,10}書面/i],
    ['severability', '可分割（部分無效）', /severab|invalid[^.]{0,100}(?:remaining|remainder|other provisions)|無效.{0,20}其餘/i],
    ['waiver', '不棄權', /no (?:failure|delay)[^.]{0,80}waiver|waiver[^.]{0,120}(?:in writing|written)|failure[^.]{0,80}(?:to enforce|to exercise)[^.]{0,80}(?:not|no)[^.]{0,30}waive|shall not (?:operate|constitute|be (?:deemed|construed))[^.]{0,20}waiver|non-?waiver|不視為.{0,6}拋棄/i],
    ['language', '語言版本效力', /language of (?:this |the )?(?:contract|agreement)|(?:prevail|govern|control)[^.]{0,40}(?:version|language|text)|(?:English|Chinese) (?:version|language|text)[^.]{0,40}prevail|以.{0,6}文.{0,4}為準/i],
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
  const fmScore = b => (/force majeure|不可抗力/i.test(b.artTitle || '') ? 5 : 0) + (b.text.match(/force majeure|不可抗力|天災|act of god|beyond (?:its|their|the) (?:reasonable )?control|epidemic|疫情|戰爭|war\b/gi) || []).length;
  const fmMain = fmB.slice().sort((p, q) => fmScore(q) - fmScore(p))[0];
  const fmArts = fmMain ? [fmMain.art] : [];
  for (const a of fmArts) { const bs = fmB.filter(b => b.art === a && (a != null || b === fmMain)); const b = fmMain; if (bs.some(x => /payment|pay\b|付款|給付金錢|金錢給付|價金/i.test(x.text))) continue;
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
  if (/master/i.test(T) && /distribut|經銷/i.test(T) && /non-?exclusive/i.test(all)) add({ rule: 'title', sev: '中', title: '標題用「Master」但內文是非獨家', where: [0], hits: [], quote: T, detail: '「Master Distributor」在實務上常指區域總經銷（可再找下游、常為獨家），與非獨家的內文不一致；若保留，可加「標題僅供參考」條款。', src: SRC.draft, fix: ['headings'] });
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
  const SUBRULE = /(?:shall not|may not|must not|is not (?:entitled|permitted))[^.]{0,80}(?:appoint|engage|subcontract|sub-?licen|sub-?distribut|sub-?agent)|(?:appoint|engage|subcontract)\w*[^.]{0,40}sub-?\w+[^.]{0,60}(?:prior written consent|without the (?:prior )?(?:written )?consent)|不得.{0,10}(?:委任|轉授權|再授權|複代理|下游|分包|轉包)|sub-?\s?(?:distribut|agent|dealer|contract)\w*[^.]{0,100}without[^.]{0,40}consent/i;
  if (['distribution', 'service'].includes(KIND) && subHits.length && !P.some(b => /^(?:sub-?contract|appoint|delegate|engage)/i.test(b.text) && blocks.slice(Math.max(0, b.i - 4), b.i).some(x => /shall not|may not|neither party|personal to the part/i.test(x.text))) && !all.split(/(?<=\.)\s/).some(x => /sub-?\w+|subcontract|下游|轉授權/i.test(x) && SUBRULE.test(x)))
    add({ rule: 'sub', sev: '中', title: '提到下游代理／分包，但沒有規定可不可以找', where: subHits.map(b => b.i), hits: [], quote: subHits[0].text.slice(0, 160) + '…',
      detail: `${subHits.map(R).join('、')} 提到下游（sub-agents 等），但整份契約沒有條款規定能否委任下游、要不要事先同意、誰負責。`, src: SRC.sourcing + '（分包）', fix: ['assignment'] });

  // R14 商標使用
  for (const b of P) if (/trademark|brand name|trade name|商標/i.test(b.text) && /(?:permit|grant|licen[cs]e|authori[sz]e)\w*[^.]{0,80}(?:to use|use of|reasonable use|right to use)|授權.{0,6}使用|同意.{0,6}使用/i.test(b.text) && !/contest|infring/i.test(b.text.slice(0, 60))) {
    const need = [['非專屬', /non-?exclusive|非專屬/i], ['不得轉讓或再授權', /non-?transferable|not (?:be )?(?:assign|transfer|sub-?licen)|不得.{0,6}(?:轉讓|再授權)/i], ['終止後停止使用', /(?:cease|discontinue|stop)[^.]{0,60}use|upon (?:the )?(?:termination|expiration)[^.]{0,120}(?:trademark|brand)|終止.{0,20}停止使用/i]];
    const mm = need.filter(x => !x[1].test(b.text) && !(/licen[cs]|授權/i.test(title || '') && x[1].test(all)) && !(/終止後/.test(x[0]) && /(?:cease|discontinue|stop)[^.]{0,80}use[^.]{0,40}trade ?marks?/i.test(all)));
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

  // ---------- R21 起：通用規則（經銷、供貨、服務、保密都適用） ----------
  const PARTIES = partiesOf(blocks, defs);
  const firstAppI = blocks.findIndex(x => x.appendix);
  const sigB = P.find(x => /IN WITNESS WHEREOF|立書人|立約人簽章/i.test(x.text));
  const isBody = b => (firstAppI < 0 || b.i < firstAppI) && (!sigB || b.i < sigB.i);
  const bodyP = P.filter(isBody);

  // R21 編號跳號（含 Word 隱藏段落標記造成的「看不到 (a)」）
  { const seq = {};
    for (const b of P) {
      if (b.pi == null) continue; // 只看 Word 自動編號（純文字／PDF 的條號來自文字辨識，不可靠）
      const lab = b.label || b.hiddenLabel; const m = (lab || '').match(/^\(([a-z])\)$/); if (!m) continue;
      const parent = b.hiddenLabel ? (b.hiddenRef || '').replace(/\([a-z]\)$/, '') : (b.ref || '').replace(/\([a-z]\)$/, '');
      (seq[parent] = seq[parent] || []).push({ b, ch: m[1], hidden: !!b.hiddenLabel });
    }
    for (const [parent, items] of Object.entries(seq)) {
      const vis = items.filter(x => !x.hidden); if (!vis.length || /^[ivx]$/.test(vis[0].ch)) continue;
      let exp = 'a', bad = null;
      for (const x of vis) { if (x.ch !== exp) { bad = x; break; } exp = String.fromCharCode(x.ch.charCodeAt(0) + 1); }
      if (!bad) continue;
      const hid = items.find(x => x.hidden);
      const refd = P.filter(x => x !== bad.b && x.text.includes(parent + '(' + bad.ch + ')'));
      add({ rule: 'numgap', sev: '中', title: `${parent} 底下的款次從 (${bad.ch}) 開始，看不到 (${exp})`, where: [bad.b.i, ...(hid ? [hid.b.i] : []), ...refd.map(x => x.i)], hits: [],
        anchorI: bad.b.i,
        detail: (hid ? `${parent} 的第一款（「${hid.b.text.slice(0, 40)}…」）在 Word 裡被設成「隱藏段落標記」，畫面上併到 ${parent} 的標題行，所以 (${hid.ch}) 不見了，讀者只看到 (${bad.ch})。` : `${parent} 底下應從 (${exp}) 開始，實際第一個是 (${bad.ch})。`) +
          (refd.length ? `另外 ${refd.map(R).join('、')} 引用了「${parent}(${bad.ch})」，修正編號時要一起核對。` : ''),
        src: SRC.draft, fix: [] });
    }
  }

  // R22 未完成的佔位文字／起草備註
  { const PH = /\[(?:insert|to be|tbd|tbc|__+|_+|•|\.\.\.|…|xx+|specify|fill)[^\]]{0,60}\]|\((?:if not|if applicable|delete|remove|note)[^)]{0,40}(?:remove|delete|applicable)?\)|\bTBD\b|\bTBC\b|\bX{3,}\b|＿{2,}|【待填】|\[待填[^\]]*\]/gi;
    const SIGPH = /^\[(?:full name|name|position|title|signature|date)\]$/i;
    const hitsBy = [];
    for (const b of P) for (const m of b.text.matchAll(PH)) { if (SIGPH.test(m[0].trim())) continue; hitsBy.push({ b, m }); }
    const seenPH = new Set();
    for (const { b, m } of hitsBy) { if (seenPH.has(b.i)) continue; seenPH.add(b.i); const allH = hitsBy.filter(y => y.b === b).map(y => y.m[0]);
      const ap = [...blocks.slice(0, b.i + 1)].reverse().find(x => x.appendix);
      const apName = ap && b.i > firstAppI && firstAppI >= 0 ? ap.text.trim() : '';
      const usedBy = apName ? bodyP.filter(x => new RegExp('\\b' + apName.replace(/\s+/g, '\\s+') + '\\b', 'i').test(x.text)) : [];
      add({ rule: 'placeholder', sev: usedBy.length && /^\[/.test(m[0]) ? '高' : '中', title: `${apName || R(b)}：還有未完成的「${m[0]}」${allH.length > 1 ? `等 ${allH.length} 處` : ''}`, where: [b.i, ...(ap && apName ? [ap.i] : []), ...usedBy.map(x => x.i)], hits: [...new Set(allH)], anchorI: b.i,
        detail: `原文留有起草用的佔位文字／備註「${m[0]}」。${usedBy.length ? `正文 ${usedBy.map(R).join('、')} 依賴${apName}的內容；簽約時若仍空白，這些條款的標準就不存在（例如品質保證沒有可對照的規格）。` : '簽約前要填入或刪除。'}`,
        src: SRC.draft, fix: [] });
    }
  }

  // R23 正文說「價格見附件」，附件卻沒有金額
  for (const b of bodyP) { const m = b.text.match(/\bprices?\b[^.]{0,60}\b(?:set out|outlined|specified|listed|stated|set forth)\s+in\s+(Appendix|Annex|Schedule|Exhibit)\s+([A-Z0-9]{1,2})\b/i); if (!m) continue;
    const hi = blocks.findIndex(x => x.appendix && new RegExp('^' + m[1] + '\\s+' + m[2] + '\\b', 'i').test(x.text.trim())); if (hi < 0) continue;
    let end = blocks.findIndex((x, k) => k > hi && x.appendix); if (end < 0) end = blocks.length;
    const ap = blocks.slice(hi + 1, end);
    const money = /(?:USD|US\$|NT\$|NTD|TWD|SGD|S\$|EUR|€|RMB|CNY|JPY|¥|\$)\s?\d|\d[\d,]*\.\d{2}\b|\d+\s?(?:USD|SGD|EUR|元)/;
    if (ap.length && !ap.some(x => money.test(x.text))) {
      const head = ap.find(x => /^prices?$|unit price|價格|單價/i.test(x.text.trim()));
      add({ rule: 'price_blank', sev: '高', title: `${R(b)} 的價格要看 ${m[1]} ${m[2]}，但 ${m[1]} ${m[2]} 沒有任何金額`, where: [b.i, ...(head ? [head.i] : [])], hits: [m[0]], anchorI: b.i,
        detail: `${m[1]} ${m[2]} 有${head ? '「' + head.text.trim() + '」欄位' : '產品表'}，但沒有填任何金額或幣別。價格是買賣契約的必要之點；空白時，實際價格只能靠個別訂單或事後協議，${/agreed upon in writing by the [A-Z]+|by the [A-Z]+ in writing/i.test(b.text) ? '而本條「另行約定」只需要一方書面同意，等於由一方定價。' : '容易發生爭議。'}`,
        src: SRC.draft, fix: [] });
    }
  }

  // R24 非獨家／客戶保護，但沒有保留「既有通路／既有協議」
  if (KIND === 'distribution') {
    const ne = bodyP.find(b => /non-?exclusive|非專屬|非獨家/i.test(b.text) && /(?:other|any) (?:distributors?|agents?|representatives?|resellers?)|third part/i.test(b.text));
    const prot = bodyP.find(b => /will not (?:sell|supply)[^.]{0,80}directly|nor will the [A-Z]+[^.]{0,40}authori[sz]e any other (?:distributor|agent|reseller)|shall not (?:appoint|authori[sz]e) any other (?:distributor|agent|reseller)/i.test(b.text));
    const carve = /existing (?:distributors?|agents?|agreements?|arrangements?|channels?|customers?|appointments?)|previously appointed|already appointed|prior (?:appointments?|agreements?) with third|既有(?:經銷|通路|契約|協議)/i;
    if ((ne || prot) && !carve.test(all)) {
      const ws = [ne, prot].filter(Boolean);
      add({ rule: 'existing_channels', sev: '中', title: `${ws.map(R).join('、')}：沒有保留「既有經銷商／既有協議」`, where: ws.map(b => b.i), hits: [], anchorI: (prot || ne).i,
        detail: `契約寫了非獨家${prot ? '，也承諾不直接賣、不授權其他經銷商賣給受保護客戶' : ''}，但沒有任何一句提到簽約前已存在的經銷商或協議。若授權方已經授權別人在同一區域銷售，該經銷商賣給同一客戶時，對方可能主張授權方違約。可加一句「既有通路不受影響」，用概括寫法即可，不必揭露既有協議的內容。`,
        src: SRC.case942 + '；' + SRC.sourcing, fix: [] });
    }
  }

  // R25 斜線用語（customer/project、and/or）：或、且不明
  for (const b of bodyP) { const ms = [...b.text.matchAll(/\b([a-z]{3,})\/([a-z]{3,})\b/g)].filter(m => !/^(?:and|or)$/i.test(m[1]) && !/^(?:his|her|he|she|him|hers|its|their)$/i.test(m[1]) && !/^(?:box|boxes|sachets?|capsules?|kg|unit|units|pcs|month|year|day)$/i.test(m[2])); if (!ms.length) continue;
    const m = ms[0];
    add({ rule: 'slash', sev: '低', title: `${R(b)}：「${m[0]}」看不出是「或」還是「且」`, where: [b.i], hits: ms.map(x => x[0]), anchorI: b.i,
      detail: `斜線可以讀成「${m[1]} 或 ${m[2]}」，也可以讀成「${m[1]} 且 ${m[2]}」。${new RegExp('["“]' + m[2], 'i').test(all) ? '' : `「${m[2]}」在契約中沒有定義，`}${/protect|exclusiv|保護|獨家/i.test(b.text) ? '這一條決定保護範圍：保護的是整個客戶，還是只有某個專案？' : '權利義務的範圍會不確定。'}`,
      src: SRC.draft + '（用詞一致、避免歧義）', fix: [] }); }

  // R26 定義詞大小寫不一致（AGREEMENT / Agreement、TERRITORY / Territory）
  { const caps = Object.keys(defs).filter(d => /^[A-Z][A-Z ]{3,}$/.test(d));
    const bad = [];
    for (const d of caps) { const tc = d.split(' ').map(w => w[0] + w.slice(1).toLowerCase()).join(' ');
      const re = new RegExp('\\b' + tc + 's?\\b', 'g');
      for (const b of bodyP) for (const m of b.text.matchAll(re)) { if (b.text.slice(Math.max(0, m.index - 6), m.index).match(/[“"]$/)) continue; if (b.i === defs[d].at) continue; bad.push({ d, b, m }); } }
    if (bad.length) { const byT = {}; bad.forEach(x => (byT[x.d] = byT[x.d] || []).push(x));
      const odd = bad.find(x => /(?:laws?|jurisdiction|courts?) of the$/i.test(x.b.text.slice(0, x.m.index).trim().split(/\s+/).slice(-3).join(' ')));
      add({ rule: 'defcase', sev: odd ? '中' : '低', title: `定義詞大小寫不一致：${Object.entries(byT).map(([d, xs]) => `${d}／${xs[0].m[0]}（${xs.length} 處）`).join('、')}`, where: [...new Set(bad.map(x => x.b.i))].slice(0, 12), hits: [...new Set(bad.map(x => x.m[0]))], anchorI: (odd || bad[0]).b.i,
        detail: `契約把 ${Object.keys(byT).join('、')} 定義成全大寫，但有些地方寫成首字大寫。用詞不一致時，對方可以主張兩者意思不同。${odd ? `特別是 ${R(odd.b)}「…${odd.b.text.slice(Math.max(0, odd.m.index - 30), odd.m.index + odd.m[0].length + 40)}…」：這裡的意思其實是「當事人設立地的法域」，若讀成已定義的 ${odd.d}，破產事由就只看 ${odd.d} 的法律，範圍變窄。` : ''}`,
        src: SRC.draft + '（用詞一致 consistency）', fix: [], _defcase: bad.slice(0, 12).map(x => ({ i: x.b.i, a: x.m.index, w: x.m[0], d: x.d, odd: x === odd })) }); }
  }

  // R27 定義為單一日期的詞，被當成每年重複的期日（subsequent EFFECTIVE DATE）
  for (const b of P) { const m = b.text.match(/\b(?:subsequent|next|following|each|every)\s+(EFFECTIVE DATE|Effective Date|COMMENCEMENT DATE|Commencement Date)\b/); if (!m) continue;
    add({ rule: 'date_anchor', sev: '中', title: `${R(b)}：「${m[0]}」基準日不明`, where: [b.i], hits: [m[0]], anchorI: b.i,
      detail: `${m[1]} 定義為一個特定日期（簽約／生效那一天），不會每年重複；「${m[0]}」沒有對應的日期，期限從哪天往回算會有爭議。建議改成「本期（或本合約年度）屆滿日」。`, src: SRC.draft + '（清晰直接）', fix: ['term_renewal'] }); }

  // R28 責任排除被放在不可抗力條款
  for (const b of P) { if (!(/force majeure|不可抗力/i.test(b.artTitle || '') || /force majeure|act of god/i.test(b.text))) continue;
    const m = b.text.match(/[^.]*\b(?:liable|liability)\b[^.]*\b(?:incidental|special|consequential|indirect)\b[^.]*\./i); if (!m) continue;
    add({ rule: 'excl_in_fm', sev: '中', title: `${R(b)}：間接損害排除被寫在不可抗力條款裡`, where: [b.i, ...capB.map(x => x.i)], hits: [m[0].trim()], anchorI: b.i,
      detail: `「${m[0].trim()}」是全契約的責任排除，卻放在不可抗力條款中，可能被解釋為只適用於不可抗力情形；同時它是雙方適用，也會限制${PARTIES[0] || '一方'}向對方請求所失利益等損害。${capB.length ? `建議移到責任限制條款（${capB.map(R).join('、')}），並寫清楚與上限的關係。` : ''}`,
      src: SRC.msa + '（責任排除、責任上限）', fix: ['exclusion_of_liability'] }); }

  // R29 付款條款沒有遲延效果
  { const payB = bodyP.find(b => /\bpayment shall be made|shall (?:pay|remit)\b[^.]{0,80}(?:within|prior to|before|upon)|payment term/i.test(b.text));
    if (payB && !/late payment|overdue|interest (?:on|at)|past due|suspend (?:any |all |further )?(?:deliver|shipment|performance|supply)|遲延利息|逾期/i.test(all)) {
      const payee = (payB.text.match(/to the ([A-Z]{3,})['’]s (?:designated )?(?:bank )?account/) || [])[1] || null;
      add({ rule: 'late_payment', sev: '中', title: `${R(payB)}：沒有約定遲延付款的效果`, where: [payB.i], hits: [], anchorI: payB.i, _payee: payee,
        detail: `付款條款只寫怎麼付，沒有寫逾期利息、暫停出貨或終止等效果。${payee ? `收款方 ${payee} 遇到遲延時，只能依一般違約規定請求，` : ''}主張損害要自行舉證。`, src: SRC.msa + '（價金與付款）', fix: ['payment_late_interest'] });
    } }

  // R30 明示保證沒有排除其他默示保證
  { const wB = bodyP.find(b => /\b(?:warrants?|guarantees?)\b[^.]{0,60}\b(?:quality|specification|conform|free from defects)/i.test(b.text));
    if (wB && !/in lieu of all other|all other warranties|(?:implied|statutory) (?:warranties|conditions|terms)[^.]{0,80}(?:excluded|disclaimed)|exclusive (?:remedy|warranty)|no other warrant|不負其他擔保|排除.{0,6}默示/i.test(all)) {
      const who = (wB.text.match(/\bThe ([A-Z]{3,}) (?:warrants|guarantees)/) || [])[1] || null;
      add({ rule: 'warranty_excl', sev: '低', title: `${R(wB)}：明示保證之外，沒有排除其他默示保證`, where: [wB.i], hits: [], anchorI: wB.i, _who: who,
        detail: `契約寫了${who ? ' ' + who + ' 的' : ''}品質保證，但沒有寫「除本條外不負其他保證」。依準據法，貨物買賣可能另有法定的默示條款（例如品質、適用於特定目的），保證範圍會比條文看起來大。是否排除、能排除到什麼程度，依準據法判斷。`,
        src: SRC.sourcing + '（保證）', fix: [] });
    } }

  // R31 法遵（守法、反貪腐、產品上市法規）
  if (['distribution', 'service'].includes(KIND) && !/comply with (?:all )?(?:applicable |relevant )?(?:laws|legislation|regulations)|in compliance with (?:all )?applicable (?:laws|regulations)|anti-?(?:bribery|corruption)|遵守.{0,6}法(?:令|規)/i.test(all)) {
    const anchor = bodyP.find(b => /regulat|registration|licen[cs]|authorit/i.test(b.text)) || bodyP[0];
    add({ rule: 'compliance', sev: '中', title: '沒有守法／反貪腐條款', where: anchor ? [anchor.i] : [], hits: [], anchorI: anchor ? anchor.i : null,
      detail: `全文找不到「遵守適用法令」或反貪腐的約定。${KIND === 'distribution' ? '經銷商在當地進口、標示、廣告、銷售是否合法，若沒有約定由經銷商負責，出事時授權方的名義與商標會被牽連。' : ''}`,
      src: SRC.sourcing + '（法遵條款：遵規、守法）', fix: ['anti_corruption', 'trade_controls'] });
  }

  // R32 有召回補償，卻沒有批號追溯／召回配合
  { const rc = bodyP.find(b => /\brecall/i.test(b.text));
    if (rc && !/trace|batch|lot (?:no|number)|serial number|召回.{0,10}配合|追溯/i.test(all))
      add({ rule: 'recall', sev: '低', title: `${R(rc)}：有召回條款，但沒有批號追溯與配合召回的義務`, where: [rc.i], hits: [], anchorI: rc.i,
        detail: '要召回產品，必須知道哪一批貨賣給了誰。沒有約定下游銷售紀錄（批號、客戶）與配合召回的義務時，召回時找不到貨，補償範圍也會擴大。', src: SRC.sourcing, fix: [] });
  }

  // ---------- 建議修改：每一則都產生「錨點句＋紅線（刪／增）＋中文一句話＋對誰有利」 ----------
  // edits: {i, a, z, ins}（刪除 blocks[i].text.slice(a,z)、插入 ins）；{i, after:true, ins}＝在該段後新增段落
  // 建議文字全部是固定範本（不呼叫任何模型）；[__] 是要律師自行填入的地方。
  const AG = defs.AGREEMENT ? 'this AGREEMENT' : defs.Agreement ? 'this Agreement' : 'this Agreement';
  const PROD = Object.keys(defs).find(d => /^(?:PRODUCTS?|Products?|GOODS|Goods)$/.test(d)) || 'the goods';
  const PRODT = /^the /.test(PROD) ? PROD : 'the ' + PROD;
  const role = re => PARTIES.find(p => re.test(p)) || null;
  const BUYER = role(/DISTRIBUTOR|DEALER|RESELLER|BUYER|PURCHASER|CUSTOMER|LICENSEE/i), SELLER = role(/PRINCIPAL|SUPPLIER|SELLER|MANUFACTURER|VENDOR|LICENSOR|COMPANY/i);
  const other = p => PARTIES.find(q => q !== p) || 'the other party';
  const thep = p => p ? (/^the /i.test(p) ? p : 'the ' + p) : 'the relevant party';
  const lawM = all.match(/governed by[^.]{0,80}?laws? of (?:the )?([A-Z][A-Za-z ]{2,40}?)(?=[.,;]|\s+(?:without|and|excluding))/);
  const LAW = lawM ? lawM[1].trim() : '';
  const lastOp = [...bodyP].reverse().find(b => !/^IN WITNESS/i.test(b.text) && b.text.length > 40) || bodyP[bodyP.length - 1];
  const maxArt = Math.max(0, ...blocks.filter(b => b.art != null && (b.kind === 'head' || /^第/.test(b.label || ''))).map(b => b.art));
  const artRef = re => { const h = blocks.find(b => b.kind === 'head' && b.art != null && re.test(b.title || b.text)); return h ? 'Article ' + h.art : null; };
  const near = (t, idx) => { let best = null, bi = -1; for (const p of PARTIES) { const k = t.lastIndexOf(p, idx); if (k > bi) { bi = k; best = p; } } return best; };
  const TX = i => (blocks[i] || { text: '' }).text;
  const find = (i, w, from = 0) => { const k = TX(i).indexOf(w, from); return k; };
  const rep = (i, w, ins, from = 0) => { const k = find(i, w, from); return k < 0 ? null : { i, a: k, z: k + w.length, ins }; };
  const app = (i, ins) => blocks[i] ? ({ i, a: TX(i).length, z: TX(i).length, ins: ' ' + ins }) : lastOp ? { i: lastOp.i, after: true, ins } : null;
  const beforeEnd = (i, idx, ins) => { const [, z] = sentAt(TX(i), idx); let e = z; while (e > 0 && /[.;:\s]/.test(TX(i)[e - 1])) e--; return { i, a: e, z: e, ins }; };
  const delSent = (i, s) => { const k = find(i, s); if (k < 0) return null; const a = k > 0 && TX(i)[k - 1] === ' ' ? k - 1 : k; return { i, a, z: k + s.length, ins: '' }; };
  const newPara = (i, ins) => ({ i, after: true, ins });
  const genIns = []; // 要放進「新增一般條款」的段落
  const SINGAPORE = /^Singapore$/i.test(LAW);

  // ---------- 檢核表（一套檢驗）與台灣法規檢查 ----------
  // 檢核表每一項：有找到且沒有風險＝✅；有找到但有風險則＝⚠️（對應到上面規則產生的批註）；找不到＝❌（產生「缺少條款」批註＋範本）。
  // 法條只引用 laws.js 裡逐字核對過的條文；沒有核對過的不引用。
  const ZHDOC = (all.match(/[一-鿿]/g) || []).length > all.length * 0.25;
  const zhLaw = all.match(/以\s*(中華民國|臺灣|台灣)\s*法律為準據法|準據法[^。]{0,12}(中華民國|臺灣|台灣)|適用\s*(中華民國|臺灣|台灣)\s*法律/);
  const LAWX = LAW || (zhLaw ? '中華民國' : '');
  const TWLAW = /Taiwan|Republic of China|R\.\s?O\.\s?C|中華民國|臺灣|台灣/i.test(LAWX) || (ZHDOC && !LAW);
  const partyBlk = blocks.slice(0, 12).filter(b => /between|立契約書人|立約人|甲方|乙方|incorporated|organi[sz]ed/i.test(b.text)).map(b => b.text).join(' ');
  const TWPARTY = /Taiwan|Republic of China|R\.\s?O\.\s?C\.|中華民國|臺灣|台灣|Taipei|Kaohsiung|Taichung|Hsinchu|Tainan|臺北|台北|新北|桃園|臺中|台中|臺南|台南|高雄|新竹/.test(partyBlk);
  const B2C = /\bconsumers?\b|消費者/i.test(all) && /定型化|standard (?:form )?terms|terms of (?:service|use)/i.test(all);
  const zhBefore = (i, idx, ins) => { const t = TX(i); let [, z] = sentAt(t, idx); while (z > 0 && /[。；;.\s]/.test(t[z - 1])) z--; return { i, a: z, z, ins }; };
  const addLaw = (x, ...k) => { x.laws = [...new Set([...(x.laws || []), ...k])]; };
  const firstSent = (b, re) => { const m = b.text.match(re); return m ? m[0] : null; };

  // ---- 台灣法（準據法為中華民國法，或中文契約未另定準據法） ----
  if (TWLAW) {
    // 民法 §222：免責／責任限制沒有排除故意、重大過失
    const seen222 = new Set();
    for (const b of bodyP) if (!seen222.has(b.art ?? b.i) && (b.types.includes('exclusion') || b.types.includes('cap') || /不負(?:任何)?(?:損害)?賠償責任|免除.{0,6}責任|概不負責/.test(b.text)) && !/gross negligence|wil(?:l)?ful|intentional|fraud|故意|重大過失/i.test(b.text)) {
      const h = (sentences(b.text).map(([a, z]) => b.text.slice(a, z)).find(t => /(?:shall not be liable|in no event shall|no liability|shall not exceed|不負(?:任何)?(?:損害)?賠償責任|免除[^。]{0,6}責任|概不負責|賠償[^。]{0,20}(?:以[^。]{0,20}為上限|總額[^。]{0,10}上限))/i.test(t) && !/違約金|liquidated|不可抗力|force majeure|不可歸責|beyond (?:its|their) (?:reasonable )?control|不得[^。]{0,30}免除|不負責任之[^。]{0,4}(?:除外|例外)/i.test(t)) || '').trim(); if (!h) continue;
      seen222.add(b.art ?? b.i);
      add({ rule: 'tw_222', sev: '中', title: `${R(b)}：免責／責任上限沒有排除故意、重大過失`, where: [b.i], hits: [h], anchorI: b.i, laws: ['B0000001-222'],
        detail: '依民法第222條，故意或重大過失之責任不得預先免除。條文若一律免責或一律受上限限制，涉及故意、重大過失的部分無效，反而讓條文效力不確定；明文排除可避免爭議。', src: '民法第222條' });
    }
    // 民法 §250、§252：違約金
    { const LD = /liquidated damages|penalt(?:y|ies)|違約金|懲罰性/i, ldB = bodyP.filter(b => LD.test(b.text)); const b = ldB[0];
      if (b) { const h = firstSent(b, LD);
      const nature = /pre-?estimate|not a penalty|總額之預定|懲罰性違約金|損害賠償總額/i.test(all);
      const refs = [...new Set(ldB.map(R))];
      add({ rule: 'tw_252', sev: nature ? '提示' : '低', title: `違約金（${refs.slice(0, 4).join('、')}${refs.length > 4 ? ` 等 ${refs.length} 處` : ''}）：${nature ? '性質已寫明，金額仍可能被酌減' : '沒有寫明性質（賠償總額預定或懲罰性）'}`, where: ldB.map(b => b.i), hits: [h], anchorI: b.i, laws: ['B0000001-250', 'B0000001-252'],
        detail: (nature ? '' : '依民法第250條第2項，違約金除另有約定外，視為損害賠償總額；若想在違約金之外另請求損害賠償，必須明文約定為懲罰性。') + '另依民法第252條，約定之違約金額過高者，法院得減至相當之數額。', src: '民法第250條、第252條' });
    } }
    // 公平交易法 §19：限制轉售價格
    for (const b of bodyP) { const h = firstSent(b, /(?:resale|retail) prices?[^.]{0,80}(?:shall not|not (?:be )?(?:lower|less)|must|shall be (?:fixed|maintained)|no less than)|(?:shall not|may not)[^.]{0,40}(?:sell|resell)[^.]{0,40}(?:below|lower than|less than)|(?:轉售|零售|售)價[^。]{0,20}(?:不得低於|應(?:依|按|維持)|統一)|不得(?:以)?低於[^。]{0,12}(?:價格|售價)/i); if (!h) continue;
      add({ rule: 'tw_19', sev: '高', title: `${R(b)}：限制對方的轉售價格`, where: [b.i], hits: [h], anchorI: b.i, laws: ['J0150002-19'],
        detail: '公平交易法第19條：事業不得限制交易相對人轉售商品之價格，但有正當理由者不在此限。把價格改成「建議售價」較安全；若真的要限制，須能說明正當理由。', src: '公平交易法第19條' });
    }
    // 公平交易法 §20 第5款：區域、競業、獨家等垂直限制（提示：是否違法視市場地位與限制競爭之虞）
    { const lim = bodyP.filter(b => b.types.includes('noncompete') || (b.types.includes('exclusivity') && /shall not (?:sell|distribute|solicit|market)|outside the territory|不得(?:於|在)[^。]{0,10}(?:區域|地區)外|不得[^。]{0,10}(?:銷售|經銷)[^。]{0,10}(?:競爭|同類)/i.test(b.text)));
      if (lim.length && (KIND === 'distribution' || KIND === 'generic')) add({ rule: 'tw_20', sev: '提示', title: '區域／競業限制：注意公平交易法第20條第5款', where: lim.map(b => b.i), hits: [], anchorI: lim[0].i, laws: ['J0150002-20'],
        detail: '公平交易法第20條第5款：以不正當限制交易相對人之事業活動為條件而與其交易，而有限制競爭之虞者，事業不得為之。是否違法要看雙方市場地位、限制期間與範圍，不是一律違法；市占率高或限制很廣時，建議限縮期間、區域與產品範圍。', src: '公平交易法第20條' });
    }
    // 勞動基準法 §9-1：離職後競業禁止
    if (KIND === 'employment' || /雇主|勞工|員工|employee|employer/i.test(all)) for (const b of bodyP) {
      const h = firstSent(b, /(?:after|following|upon) (?:the )?(?:termination|cessation|end) of (?:his|her|the|its|their)? ?employment[^.]{0,120}(?:shall not|not to)[^.]{0,60}(?:compet|engage|employ|work)|離職後[^。]{0,40}(?:不得|禁止)[^。]{0,30}(?:競業|任職|從事)|競業禁止/i); if (!h) continue;
      const comp = /compensat|補償/i.test(b.text);
      add({ rule: 'tw_9_1', sev: comp ? '提示' : '高', title: `${R(b)}：離職後競業禁止${comp ? '（請確認四要件）' : '沒有合理補償'}`, where: [b.i], hits: [h], anchorI: b.i, laws: ['N0030001-9-1'],
        detail: '勞動基準法第9條之1：須雇主有應受保護之正當營業利益、勞工職務能接觸營業秘密、期間區域範圍合理、且對勞工有合理補償（不含在職期間的給付），違反任一款約定無效；期間最長二年。' + (comp ? '' : '條文沒有補償約定。'), src: '勞動基準法第9條之1' });
      break;
    }
    // 個人資料保護法 §19、§20：契約涉及個人資料
    { const pd = bodyP.filter(b => /personal (?:data|information)|個人資料|個資/i.test(b.text));
      const pdUse = pd.filter(b => /(?:蒐集|處理|利用|collect|process|use|transfer)[^。.]{0,30}(?:個人資料|personal (?:data|information))|(?:個人資料|personal (?:data|information))[^。.]{0,30}(?:蒐集|處理|利用|collect|process|use|transfer)/i.test(b.text));
      if (pdUse.length && !pd.some(b => /specific purpose|purpose[^.]{0,40}(?:collect|process|use)|特定目的/i.test(b.text))) add({ rule: 'tw_pdpa', sev: '低', title: '個人資料：沒有寫明蒐集、處理、利用的特定目的', where: pdUse.map(b => b.i), hits: [], anchorI: pdUse[0].i, laws: ['I0050021-19', 'I0050021-20'],
        detail: '個人資料保護法第19條、第20條：非公務機關蒐集、處理個人資料應有特定目的並符合法定情形，利用應在特定目的必要範圍內。契約宜寫明目的、範圍與安全措施。', src: '個人資料保護法第19條、第20條' });
    }
    // 營業秘密法 §2：保密條款是「合理保密措施」的一環
    if (KIND === 'nda' || bodyP.some(b => b.types.includes('confidentiality'))) { const cb = bodyP.find(b => b.types.includes('confidentiality'));
      if (cb && !/mark(?:ed)?\s+(?:as\s+)?["“]?confidential|標示[^。]{0,6}(?:機密|保密)|identified as confidential/i.test(all)) add({ rule: 'tw_tsa', sev: '提示', title: `${R(cb)}：保密資訊的標示與管理方式`, where: [cb.i], hits: [], anchorI: cb.i, laws: ['J0080028-2'],
        detail: '營業秘密法第2條：受保護的營業秘密須符合「所有人已採取合理之保密措施」等要件。保密約款是措施之一；若另約定標示、存取權限與返還銷毀，日後較容易證明已採取合理保密措施。', src: '營業秘密法第2條' });
    }
    // 消費者保護法 §11-1、§12：只在 B2C 定型化契約
    if (B2C) { const b = bodyP[0]; if (b) add({ rule: 'tw_cpa', sev: '提示', title: '消費者定型化契約：審閱期間與顯失公平', where: [b.i], hits: [], anchorI: b.i, laws: ['J0170001-11-1', 'J0170001-12'],
      detail: '消費者保護法第11條之1：訂約前應給消費者30日以內的合理審閱期間；第12條：違反誠信原則、對消費者顯失公平的條款無效。', src: '消費者保護法第11條之1、第12條' }); }
  }
  // 外國準據法＋台灣當事人：提醒台灣民法規定（例如§222、§252）未必適用
  if (LAW && !TWLAW && TWPARTY) { const gl = bodyP.find(b => /governed by/i.test(b.text));
    if (gl) add({ rule: 'tw_choice', sev: '提示', title: `${R(gl)}：準據法為 ${LAW} 法，台灣法的保護規定未必適用`, where: [gl.i], hits: [(gl.text.match(/governed by[^.]*/i) || [''])[0]], anchorI: gl.i, laws: ['B0000007-20'],
      detail: `一方是台灣公司。涉外民事法律適用法第20條第1項：法律行為發生債之關係者，其成立及效力依當事人意思定其應適用之法律。本約選定 ${LAW} 法，契約效力、違約金酌減、免責條款效力等原則上依 ${LAW} 法判斷，不是依台灣民法。`, src: '涉外民事法律適用法第20條' }); }
  // 仲裁條款（台灣法或中文契約）：仲裁法 §1
  if (TWLAW) { const ab = bodyP.find(b => /arbitrat|仲裁/i.test(b.text));
    if (ab && !/(?:同意|合意)[^。]{0,20}(?:訂立仲裁協議|提付仲裁)|訂立仲裁協議(?:書)?後|by (?:mutual|separate) (?:written )?agreement[^.]{0,30}arbitrat/i.test(ab.text) && !/仲裁協會|仲裁中心|arbitration (?:association|centre|center)|SIAC|ICC|HKIAC|CIETAC|仲裁機構/i.test(ab.text)) add({ rule: 'tw_arb', sev: '低', title: `${R(ab)}：仲裁條款沒有指定仲裁機構`, where: [ab.i], hits: [(ab.text.match(/[^。.]*(?:arbitrat|仲裁)[^。.]*/i) || [''])[0]], anchorI: ab.i, laws: ['I0020001-1'],
      detail: '仲裁法第1條：當事人得就現在或將來之爭議訂立仲裁協議，仲裁協議應以書面為之，且以依法得和解者為限。條文已有仲裁合意，但未指定機構、地點、仲裁人人數時，啟動程序容易先有爭執。', src: '仲裁法第1條' }); }

  // 既有規則加註台灣法條（只在台灣法時）
  if (TWLAW) for (const x of issues) {
    if ((x.rule === 'subjective' && x.sev === '高') || x.rule === 'unilateral' || x.rule === 'cap_oneside') { addLaw(x, 'B0000001-247-1'); x.detail += '（若本契約條款是一方預先擬定、用於同類契約的定型化條款，依民法第247條之1，免除或減輕擬約方責任、加重他方責任、限制他方權利或使他方有重大不利益，按其情形顯失公平者，該部分約定無效。）'; }
    if (x.rule === 'price_blank' || (x.rule === 'unilateral' && /price|價/i.test(x.title + (x.hits || []).join(' ')))) { addLaw(x, 'B0000001-227-2'); x.detail += '（沒有調價機制時，日後只能依民法第227條之2情事變更請求法院增減給付，門檻是「非當時所得預料，而依其原有效果顯失公平」，很難成立；應在契約寫明調價方式。）'; }
  }

  // ---- 檢核表項目 ----
  const ALLK = ['distribution', 'service', 'nda', 'license', 'employment', 'generic', 'spa', 'jv', 'lease', 'mou'];
  const COMMERCIAL = ['distribution', 'service', 'license', 'generic'];
  const CKIND = KIND === 'generic' && /licen[cs]|授權/i.test(title || '') ? 'license' : KIND;
  const CK = [
    // [id, 名稱, 適用類型, 找得到的條件, 對應風險規則, 缺少時：[嚴重度, 為什麼, 英文範本, 中文範本]]
    ['parties', '當事人與簽約主體', ALLK, /between|by and between|立契約書人|立約人|甲方|乙方|機關|廠商|委託人|受託人|買方|賣方|出租人|承租人|雇主|勞工/i, ['party', 'title'], null],
    ['definitions', '定義條款', COMMERCIAL.concat(['nda']), /shall mean|\bmeans\b|係指|定義/i, ['undefined', 'defcase'], ['提示', '重要用語沒有定義時，範圍要靠解釋；長約建議集中定義。', null, null]],
    ['scope', '標的／服務範圍', ['distribution', 'service', 'license', 'generic'], /appoint|scope of (?:the )?(?:services|work)|statement of work|\bSOW\b|grants? to|hereby (?:sells?|agrees? to (?:sell|supply|provide))|標的|服務內容|工作範圍|授權範圍|委託[^。]{0,10}(?:事項|工作|內容)/i, ['territory', 'existing_channels', 'reg_fact'], ['中', '標的或服務範圍沒寫清楚，就無法判斷有沒有履約。', 'The scope of the [products/services] to be supplied under {AG} is set out in Schedule [__], which forms part of {AG}.', '本契約之標的（服務）範圍詳如附件[__]，附件為本契約之一部分。']],
    ['term', '契約期間與續約', ALLK.filter(k => k !== 'employment'), /term of (?:this|the)|for a (?:term|period) of|remain in (?:full )?force|shall (?:become|remain) (?:effective|in (?:full )?force)|commence|effective date|renew|有效期間|契約期間|期間自|(?:授權|租賃|委任|服務|履約)期間|續約/i, ['renewal', 'date_anchor'], ['中', '沒有期間時，何時結束要靠終止條款或法定規定，雙方都無法預期。', '{AG} shall commence on the date of signature and continue for a period of [__] years, unless terminated earlier in accordance with its terms.', '本契約有效期間自簽約日起[__]年，但依本契約提前終止者，不在此限。']],
    ['payment', '價金、付款與遲延效果', ['distribution', 'service', 'license', 'generic'], /\bprice|payment|invoice|\bfees?\b|royalt|價金|價款|付款|報酬|費用|權利金/i, ['price_blank', 'late_payment'], ['高', '商業契約沒有價金或付款條款，最重要的對價不確定。', 'The price and payment terms are set out in Schedule [__]. Invoices shall be paid within [30] days of receipt.', '價金及付款方式詳如附件[__]；請款後[30]日內付款。']],
    ['delivery', '交貨、驗收與風險移轉', ['distribution'], /deliver|shipment|incoterms|title (?:to|in) the|risk of (?:loss|damage)|交貨|交付|驗收/i, ['consistency', 'supply'], ['中', '沒有交貨與風險移轉的約定，貨物滅失由誰負擔會有爭議。', 'Delivery shall be made [FCA] [named place] (Incoterms® 2020). Risk and title shall pass to the buyer upon delivery.', '交貨地點為[__]，貨物之危險及所有權於交付時移轉。']],
    ['acceptance', '驗收標準', ['service'], /accept(?:ance|ed)|驗收/i, [], ['中', '服務或成果沒有驗收標準，對方可以一直說不滿意而不付款，或我方無法拒收。', 'Each deliverable shall be deemed accepted unless the customer notifies a material non-conformity in writing within [10] business days after delivery.', '受託人交付成果後，委託人應於[10]個工作日內驗收；逾期未以書面提出具體瑕疵者，視為驗收合格。']],
    ['warranty', '瑕疵擔保與保證', ['distribution', 'service', 'license', 'generic'], /warrant|guarantee|瑕疵|保證|擔保/i, ['warranty_excl'], ['中', '沒有保證條款時，瑕疵責任只能回到法定規定，範圍與期間不明。', 'The supplier warrants that the [products/services] shall conform to the agreed specifications for a period of [12] months from delivery.', '出賣人（受託人）保證標的符合約定規格，保固期間自交付日起[12]個月。']],
    ['liability', '責任限制與排除', ['distribution', 'service', 'license', 'generic'], /limitation of liability|total (?:cumulative |aggregate )?liability|shall not exceed|(?:indirect|consequential|special|incidental) (?:loss|damage)|責任上限|賠償總額|間接損害|所失利益|不負[^。]{0,6}責任/i, ['cap_indemnity', 'cap_oneside', 'excl_in_fm', 'tw_222'], ['中', '沒有責任上限，一次違約的賠償可能遠超過契約金額。', "Except for liability arising from wilful misconduct, gross negligence, breach of confidentiality or the indemnities, each party's total liability under {AG} shall not exceed the amounts paid or payable under {AG} in the [12] months preceding the claim.", '除故意、重大過失、違反保密義務或補償責任外，任一方依本契約所負賠償責任總額，以請求前[12]個月內依本契約已付或應付之金額為上限。']],
    ['indemnity', '補償（第三人求償）', ['distribution', 'service', 'license'], /indemnif|hold harmless|第三人[^。]{0,20}(?:請求|主張|求償|權益[^。]{0,20}負責)|補償/i, ['cap_indemnity'], ['中', '第三人（例如消費者、權利人）向我方求償時，沒有補償條款就要自己承擔或另行訴訟。', 'Each party shall indemnify the other against any third-party claim to the extent arising from its breach of {AG} or its negligence.', '因一方違約或過失致第三人向他方請求者，該方應負責處理並賠償他方因此所受之損害。']],
    ['ip', '智慧財產與商標', ['distribution', 'license', 'service'], /trademark|trade name|intellectual property|patent|copyright|商標|智慧財產|著作權|專利/i, ['trademark'], ['中', '沒有約定商標使用或成果歸屬，事後會爭執誰能用、誰擁有。', 'All intellectual property rights in the [products/deliverables] shall remain with [__]. No licence is granted except as expressly set out in {AG}.', '標的之智慧財產權歸屬[__]；除本契約明定者外，不授予他方任何權利。']],
    ['confidentiality', '保密義務與例外', ['distribution', 'service', 'license', 'nda', 'employment', 'generic', 'jv', 'spa'], /confidential|保密|機密/i, ['conf_exceptions', 'conf_term', 'tw_tsa'], ['中', '雙方會交換價格、客戶、技術資訊；沒有保密條款就沒有契約上的保密義務。', 'Each party shall keep confidential all non-public information received from the other party under {AG} and use it only for the purpose of {AG}, during the term and for [3] years thereafter.', '雙方因本契約知悉他方之非公開資訊，應予保密，僅得為履行本契約使用；本義務於契約終止後[3]年內仍有效。']],
    ['compliance', '遵守法令／反貪腐', ['distribution', 'service'], /comply with (?:all )?(?:applicable )?laws|anti-?(?:bribery|corruption)|遵守[^。]{0,10}法令|反貪/i, ['compliance'], null],
    ['data', '個人資料保護', ['service', 'employment'], /personal (?:data|information)|data protection|privacy|個人資料|個資/i, ['tw_pdpa'], ['低', '服務過程若會接觸對方客戶或員工的個人資料，應約定處理目的、安全措施與外洩通報。', 'Each party shall process any personal data received under {AG} only for the purpose of {AG}, implement appropriate security measures, and notify the other party without undue delay of any personal data breach.', '雙方因本契約取得之個人資料，僅得於履行本契約之目的範圍內蒐集、處理及利用，並應採取適當安全措施；發生個資外洩時應立即通知他方。']],
    ['termination', '終止事由與通知期間', ALLK, /terminat|終止|解除/i, ['period_term'], ['中', '沒有終止條款，一方違約時另一方難以脫身。', 'Either party may terminate {AG} by written notice if the other party commits a material breach and fails to remedy it within [30] days after receiving written notice.', '一方違約，經他方書面通知後[30]日內未改正者，他方得以書面終止本契約。']],
    ['post_term', '終止後效果（存續、返還、庫存）', ['distribution', 'service', 'license', 'nda', 'generic'], /upon (?:the )?(?:termination|expiry|expiration)|after (?:the )?(?:termination|expiry)|effect of termination|surviv|終止後|消滅後|屆滿後|存續/i, [], ['中', '終止後保密、付款、庫存、返還資料等怎麼處理沒寫，容易在結束時起爭議。', 'Upon termination or expiry of {AG}, each party shall return or destroy the other party’s confidential information, and the provisions which by their nature are intended to survive shall survive.', '本契約終止或屆滿後，雙方應返還或銷毀他方之機密資料；依其性質應繼續有效之條款，於終止後仍繼續有效。']],
    ['fm', '不可抗力', ['distribution', 'service', 'license', 'generic'], /force majeure|不可抗力/i, ['fm_payment', 'excl_in_fm'], ['低', '沒有不可抗力條款時，天災、疫情等導致無法履約要依法定規定判斷，結果不確定。', 'Neither party shall be liable for any delay or failure to perform caused by events beyond its reasonable control, provided that it promptly notifies the other party. This clause shall not excuse any obligation to pay money.', '因天災、戰爭、疫情等不可歸責於雙方之事由致無法履行者，受影響之一方應立即通知他方，於該事由存續期間免除履行責任；但金錢給付義務不在此限。']],
    ['governing_law', '準據法', ALLK, /governed by|governing law|laws of|準據法|適用[^。]{0,8}法律/i, ['tw_choice'], ['中', '跨國契約沒有準據法時，要先爭執適用哪國法。', '{AG} shall be governed by and construed in accordance with the laws of [__].', '本契約以中華民國法律為準據法。']],
    ['dispute', '爭議解決（法院或仲裁）', ALLK, /arbitrat|jurisdiction|courts? of|仲裁|管轄|法院/i, ['arbitration', 'tw_arb'], ['中', '沒有約定管轄或仲裁，起訴前要先爭執在哪裡打。', 'Any dispute arising out of or in connection with {AG} shall be submitted to the exclusive jurisdiction of the courts of [__].', '因本契約涉訟時，雙方合意以臺灣[__]地方法院為第一審管轄法院。']],
    ['notices', '通知方式', ['distribution', 'service', 'license', 'nda', 'generic'], BOIL.find(x => x[0] === 'notices')[2], [], ['低', '沒有約定通知方式，終止或催告是否已送達容易有爭議。', 'Any notice under {AG} shall be in writing and delivered by hand, courier or email to the address set out above.', '依本契約所為之通知，應以書面送達本契約首頁所載地址或電子郵件信箱。']],
    ['assignment', '轉讓限制', ['distribution', 'service', 'license', 'nda', 'generic'], BOIL.find(x => x[0] === 'assignment')[2], [], ['低', '沒有轉讓限制，對方可能把契約轉給你不認識的人。', 'Neither party may assign {AG} without the prior written consent of the other party.', '未經他方書面同意，任一方不得將本契約之權利義務轉讓予第三人。']],
    ['entire', '完整協議與修改方式', ['distribution', 'service', 'license', 'nda', 'generic', 'spa', 'jv'], BOIL.find(x => x[0] === 'entire_agreement')[2], ['boiler_embedded'], ['低', '沒有完整協議條款，先前的往來文件可能被主張為契約內容。', '{AG} constitutes the entire agreement between the parties and may be amended only in writing signed by both parties.', '本契約構成雙方之完整合意，取代先前之一切協議；非經雙方書面簽署，不得修改。']],
    // 類型專屬
    ['territory', '區域與獨家／非獨家', ['distribution'], /territory|exclusiv|區域|獨家/i, ['territory', 'existing_channels', 'tw_20'], ['中', '經銷沒有約定區域與是否獨家，兩方都不知道能不能另找通路。', 'The distributor is appointed on a [non-exclusive] basis for the territory of [__].', '甲方授權乙方於[__]地區為[非獨家]經銷商。']],
    ['minimum', '最低採購量／績效', ['distribution'], /minimum (?:purchase|order|quantit|sales)|target|quota|最低(?:進貨|採購|訂購)|業績目標/i, [], ['低', '沒有最低採購量或績效目標時，經銷商不積極推廣也無法終止。', 'The distributor shall purchase not less than [__] units of the products in each contract year. Failure to meet this minimum shall entitle the principal to terminate {AG} or convert it to non-exclusive.', '乙方每契約年度之最低進貨量為[__]；未達者，甲方得終止本契約或改為非獨家。']],
    ['noncompete', '競業限制', ['distribution', 'employment'], /compet(?:e|ing|itive)\b[^.]{0,40}products?|compete with|non-?compete|競業|競爭商品/i, ['tw_9_1', 'tw_20', 'subjective'], null],
    ['sub', '下游經銷／分包', ['distribution', 'service'], /sub-?(?:distribut|agent|contract|dealer)|分包|轉包|次經銷/i, ['sub'], ['提示', '沒有約定能否找下游或分包時，對方可能自行轉包、品質失控。', 'Neither party shall appoint any sub-distributor or subcontractor without the prior written consent of the other party, and shall remain responsible for their acts and omissions.', '未經他方書面同意，不得委由第三人（次經銷商或分包商）履行；經同意者，仍應對其行為負責。']],
    ['recall', '產品責任與召回', ['distribution'], /recall|product liability|召回|產品責任/i, ['recall'], ['低', '產品出問題要召回時，沒有約定誰負責、怎麼配合。', 'The distributor shall keep batch records of all sales and cooperate with any recall of the products; recall costs shall be borne by the party responsible for the defect.', '乙方應保存銷售批號紀錄並配合召回；召回費用由造成瑕疵之一方負擔。']],
    ['ci_def', '機密資訊的定義', ['nda'], /confidential information[^.]{0,30}(?:means|shall mean|includes)|機密資訊[^。]{0,6}(?:係指|指)/i, ['undefined'], ['中', '保密協議沒有定義機密資訊，範圍不明。', '"Confidential Information" means all non-public information disclosed by the disclosing party, in any form, which is marked as confidential or would reasonably be understood to be confidential.', '本契約所稱機密資訊，係指揭露方以任何形式提供之非公開資訊，經標示為機密或依其性質應認為機密者。']],
    ['ci_exc', '保密例外（已公開、原已知悉等）', ['nda'], /public(?:ly)? (?:available|known)|public domain|already (?:known|in the possession)|possession prior|independently (?:developed|of)|公開|已知悉|獨立開發/i, ['conf_exceptions'], ['中', '沒有例外，連公開資訊也可能被主張違約。', 'Confidential Information does not include information which is or becomes public other than by breach, was lawfully known before disclosure, is independently developed, or is lawfully received from a third party.', '下列資訊非屬機密資訊：已公開或非因違約而公開者、揭露前已合法知悉者、獨立開發者、自第三人合法取得者。']],
    ['return', '返還或銷毀', ['nda', 'service'], /return or destroy|destroy or return|return all|\breturn\b[^.]{0,80}(?:destroy|documents|materials|copies)|\bdestroy|返還|銷毀/i, [], ['低', '合作結束後資料沒有約定返還或銷毀，風險一直存在。', 'Upon request or termination, the receiving party shall promptly return or destroy all Confidential Information and confirm in writing that it has done so.', '契約終止或經揭露方請求時，接收方應立即返還或銷毀機密資訊，並以書面確認。']],
    ['remedy', '禁制令／保全救濟', ['nda'], /injunct|equitable relief|specific performance|假處分|假扣押|保全/i, ['arbitration'], ['低', '洩密時常需要立即禁止，沒有約定也可依法聲請，但明文寫出可避免以仲裁條款抗辯。', 'Nothing in {AG} shall prevent either party from seeking injunctive or other interim relief from any competent court.', '本契約不妨礙任一方向法院聲請假處分或其他保全程序。']],
    ['grant', '授權範圍（地域、期間、可否再授權）', ['license'], /grants?[^.]{0,60}licen[cs]e|授權[^。]{0,10}(?:範圍|地域|期間)|再授權/i, ['trademark'], ['高', '授權契約沒有授權範圍，被授權人可以怎麼用就不清楚。', 'The licensor grants the licensee a [non-exclusive], non-transferable licence to use [__] in [territory] for the term of {AG}, without the right to sublicense.', '授權人授權被授權人於[地域]、[期間]內[非專屬]使用[__]，被授權人不得再授權。']],
    ['royalty', '權利金計算與查帳', ['license'], /royalt|licen[cs]e fee|權利金|授權金/i, [], ['中', '沒有權利金計算與查帳權，授權人無法確認收入是否正確。', 'The licensee shall pay royalties of [__]% of net sales quarterly and keep accurate records, which the licensor may audit on [30] days’ notice.', '被授權人應按季支付淨銷售額[__]%之權利金，並保存帳冊供授權人查核。']],
    ['wage', '工資、工時與職務', ['employment'], /salary|wage|remuneration|working hours|工資|薪資|工時|職務/i, [], ['高', '勞動契約沒有工資、工時、職務約定。', null, '乙方之職務為[__]，每月工資新臺幣[__]元，工作時間依勞動基準法及公司工作規則。']],
  ];
  const ckWant = CK.filter(c => c[2].includes(CKIND));
  const ckFind = c => bodyP.filter(b => c[3].test(b.text + ' ' + (b.artTitle || '')));
  const boilMiss = new Set(miss.map(x => x[0]));
  const ckMissing = [];
  for (const c of ckWant) {
    if (ckFind(c).length || !c[5]) continue;
    // 已經由「缺少雜項條款」那一則處理的，不重複
    const bk = { notices: 'notices', assignment: 'assignment', entire: 'entire_agreement', governing_law: 'governing_law', dispute: 'arbitration', fm: 'force_majeure', data: 'data_protection' }[c[0]];
    if (bk && boilMiss.has(bk)) continue;
    if (bk && !boilMiss.has(bk) && BOIL.find(x => x[0] === bk)[2].test(all)) continue; // 雜項規則認為有（寫在附件等處）
    const [sev, why, en, zh] = c[5];
    const tpl = (ZHDOC ? zh : en) || null;
    add({ rule: 'ck_missing', sev, title: `缺少「${c[1]}」`, where: [], hits: [], _ck: c[0], _tpl: tpl ? tpl.replace(/\{AG\}/g, ZHDOC ? '本契約' : AG) : null,
      detail: why + '（以關鍵字判斷；若其實寫在附件或用了不同說法，請以人工確認為準。）', src: '本工具檢核表（' + (KIND_NAME[CKIND] || '契約') + '）' });
    ckMissing.push(c[0]);
  }

  for (const x of issues) {
    const s = { edits: [], zh: '', alt: [], why: '', fav: null };
    const i0 = x.anchorI != null ? x.anchorI : x.where[0];
    const t0 = i0 != null && blocks[i0] ? TX(i0) : '';
    const h = (x.hits || [])[0] || '';
    const hk = h ? t0.indexOf(h) : -1;
    switch (x.rule) {
      case 'subjective': {
        if (/satisfaction of/i.test(h)) { const e = rep(i0, ' ' + h, ''); if (e) s.edits.push(e); s.zh = '刪除「令對方滿意」：只要在期限內補正就不構成終止事由，標準客觀。'; s.fav = /other party/i.test(h) ? null : near(t0, hk); s.why = '「令對方滿意」讓對方永遠可以說「我不滿意」，補正期間形同虛設。'; }
        else if (/opinion|judge?ment/i.test(h)) { const X = (h.match(/of(?: the)? ([A-Za-z]+)$/) || [])[1] || near(t0, hk); s.fav = X; const e = rep(i0, h, `as reasonably determined by ${thep(X)} on the basis of objective criteria notified in writing to ${thep(other(X))}`); if (e) s.edits.push(e); s.zh = `把「${X} 認為」改成「${X} 依事先書面通知的客觀標準合理認定」，對方可以爭執。`; s.why = '由一方主觀認定，在新加坡等普通法地區可能被質疑限制過廣；就算有效，發生爭議也很難證明。'; s.alt.push(`更明確的寫法：直接在附件列出競爭產品清單（Appendix [__]），刪除主觀判斷。`); }
        else if (/discretion/i.test(h)) { const X = near(t0, hk); s.fav = X; const e = rep(i0, h, 'acting reasonably and in good faith'); if (e) s.edits.push(e); s.zh = '「自行裁量」改成「合理且誠信」，保留權利但可受檢驗。'; s.why = '「sole discretion」讓結果完全取決於一方，對方沒有爭執空間。'; }
        else if (/direction of/i.test(h)) { const X = (h.match(/of(?: the)? ([A-Za-z]+)$/) || [])[1] || near(t0, hk); s.fav = X; const e = rep(i0, h, `at ${thep(X)}’s option notified in writing within thirty (30) days after such termination or expiration,`.replace(/,$/, h.endsWith(',') ? ',' : '')); if (e) s.edits.push(e);
          if (/repurchase|buy(?:ing)? back|sell(?:ing)? back/i.test(t0)) s.edits.push(app(i0, `Any repurchase by ${thep(X)} shall be at the net invoice price paid by ${thep(other(X))} for such ${PROD}, and ${thep(X)} shall bear the cost of return shipment.`));
          s.zh = '把處理方式與買回價格「事後由一方決定」改成「期限內書面選擇＋事先約定的買回價（原進貨淨價）」。'; s.why = '終止後才由一方單方決定價格與處理方式，另一方無法預估終止成本；買回價格是談判籌碼，應在簽約時寫定。'; s.alt.push(`若代表 ${X}：保留選擇權，但可把買回價寫成「原進貨淨價扣除 [__]% 處理費」。`); }
        else if (/unilateral/i.test(h)) { const X = near(t0, hk); s.fav = X; s.edits.push(app(i0, `Any such change shall not apply to orders accepted before the date on which the change takes effect.`)); s.zh = '單方調價不溯及已接受的訂單。'; s.why = '可單方調價時，至少要保護已成立的訂單，否則已談好的交易價格會被改掉。'; s.alt.push(`若代表 ${other(X)}：再加「調幅超過 [__]% 時，${other(X)} 得於生效前以書面終止」。`); }
        else if (/confirmation|approval|determination/i.test(h)) { const X = (h.match(/the ([A-Z]{3,})['’]s/) || [])[1] || near(t0, hk); s.fav = X; s.edits.push(app(i0, `If the parties disagree as to whether a defect exists or as to its cause, either party may refer the matter to an independent laboratory mutually agreed by the parties, whose findings shall be final and binding absent manifest error, and whose costs shall be borne by the party found responsible.`)); s.zh = `瑕疵是否成立不再只由 ${X} 自己的品管認定，雙方爭執時交第三方實驗室。`; s.why = `目前是否構成瑕疵由 ${X} 自己的部門確認，等於球員兼裁判。`; }
        else if (/determined|decided|specified/i.test(h)) { const e = rep(i0, h, h.replace(/(determined|decided|specified)/, 'reasonably $1')); if (e) s.edits.push(e); s.fav = near(t0, hk); s.zh = '加上「合理」，裁量權受客觀檢驗。'; }
        else if (/agree|mutual|協議|協商|另議/i.test(h)) { s.edits.push(app(i0, `If the parties fail to agree within thirty (30) days after either party’s written request, the terms most recently agreed in writing shall continue to apply${/budget|representative|staff|personnel/i.test(t0) ? ' and, for the first contract year, the minimum budget and staffing shall be [__]' : ''}.`)); s.zh = '「之後再談」加上談不攏時的備案，避免條款無法執行。'; s.why = '只寫「雙方另行協議」屬於 agreement to agree，談不攏時這一條通常無法強制執行。'; }
        else if (/endeavou?r to/i.test(h) && /will|shall/i.test(h)) { const e = rep(i0, h, h.replace(/(will|shall) endeavou?r to/i, 'shall')); if (e) s.edits.push(e); s.fav = near(t0, hk); s.zh = '「盡量給」改成「應給」，事前通知變成真正的義務。'; s.why = '「will endeavor to」只是努力，沒做到也很難說違約。'; }
        else if (/efforts?/i.test(h) && /(?:use|make) (?:all |every )?reasonable efforts? to (notify|inform|report)/i.test(t0)) { const m = t0.match(/(?:use|make) (?:all |every )?reasonable efforts? to (notify|inform|report)/i); s.edits.push({ i: i0, a: m.index, z: m.index + m[0].length, ins: m[1] }); s.fav = null; s.zh = '通知義務不需要「盡力」，直接寫「應通知」。'; s.why = '通知是一方能完全控制的行為，加上 efforts 反而讓沒通知也可能不算違約。'; }
        else if (/best endeavou?r/i.test(h)) { const m = t0.match(/,?\s*to its best endeavou?rs?(?: and within a reasonable time(?: frame)?)?,?/i); if (m) s.edits.push({ i: i0, a: m.index, z: m.index + m[0].length, ins: ' within [thirty (30)] days after receipt of such notice' + (m[0].trim().endsWith(',') ? ',' : '') }); s.fav = near(t0, hk); s.zh = '「盡力、合理期間內」改成具體天數。'; s.why = '「best endeavor／reasonable time」沒有客觀期限，對方拖延時難以主張違約。'; }
        else if (/efforts?/i.test(h) && /orders?/i.test(t0) && /in a timely manner|promptly|without delay/i.test(t0)) { const m = t0.match(/in a timely manner|promptly|without delay/); s.edits.push({ i: i0, a: m.index, z: m.index + m[0].length, ins: 'within the delivery time stated in its written acceptance of each order' }); s.fav = near(t0, hk); s.zh = '「及時供貨」改成「依書面接單時載明的交期」，供貨義務有可檢驗的標準。'; s.why = '只有「盡力、及時」時，遲延交貨很難證明違約。'; }
        else if (/efforts?|endeavou?r/i.test(h)) { s.edits.push(beforeEnd(i0, hk, ', which shall include at a minimum the specific actions, quantities or time limits set out in Appendix [__]')); s.fav = null; s.zh = '把「盡力」具體化：列出最低要做的動作、數量或期限。'; s.why = 'best／reasonable efforts 在爭議時很難證明有沒有做到，標準越具體越好執行。'; }
        break; }
      case 'cap_oneside': { s.fav = h; const m = t0.match(new RegExp('the ' + h + "['’]s")); if (m) s.edits.push({ i: i0, a: m.index, z: m.index + m[0].length, ins: 'each party’s' }); s.zh = '責任上限改成雙方都適用。'; s.why = `目前只有 ${h} 有上限、${other(h)} 的責任無上限。`; s.alt.push(`若代表 ${h}：這是有利條款，可保留；對方很可能要求對等，可先準備讓步方案（例如對方上限較高）。`); break; }
      case 'cap_indemnity': { const capI = x.where[0]; const capper = (TX(capI).match(/the ([A-Z]{3,})['’]s (?:total|aggregate|cumulative)/) || [])[1]; let indW = x.where.slice(1); if (capper) { const f = indW.filter(i => new RegExp(capper + ' (?:agrees and undertakes to |undertakes to |agrees to |shall |will )(?:fully )?indemnif', 'i').test(TX(i))); if (f.length) indW = f; } const indRefs = indW.map(i => blocks[i].ref).filter(Boolean);
        s.fav = capper || null;
        s.edits.push(app(capI, `For the avoidance of doubt, the limitation in this Article ${blocks[capI].ref} shall apply to all liability under ${AG}, including the indemnities in Article${indRefs.length > 1 ? 's' : ''} ${indRefs.join(', ')}, but shall not apply to liability for fraud or wilful misconduct${SINGAPORE ? ', or for death or personal injury resulting from negligence' : ''}.`));
        s.zh = '寫明補償也受上限拘束，並把詐欺、故意（及過失致死傷）排除在上限外，避免上限整條被挑戰。';
        s.why = '上限條款沒提補償時，對方會主張補償不受上限限制（補償常被理解為獨立的給付義務）；反之也可能被主張補償已被上限掏空。';
        s.alt.push(`若代表被補償方${capper ? '（' + other(capper) + '）' : ''}：改成「…shall not apply to the indemnities in Article ${indRefs.join(', ')}」。`);
        if (SINGAPORE) addLaw(x, 'SG-UCTA-2'), x.detail += '（新加坡 Unfair Contract Terms Act 1977 第2條第1項：不得以契約條款排除或限制因過失致死或傷害的責任；同法第26條另有「國際供貨契約」的例外，本案是否適用需律師判斷。）';
        break; }
      case 'conf_exceptions': { const ob = x.where.find(i => /not to disclose|shall not disclose|keep[^.]{0,30}confidential|treat[^.]{0,40}confidential/i.test(TX(i))) ?? x.where[0];
        s.edits.push(app(ob, `The obligations in this Article shall not apply to information which: (a) is or becomes publicly available other than through a breach of ${AG}; (b) was lawfully in the receiving party’s possession before disclosure; (c) is independently developed by the receiving party without use of the Confidential Information; (d) is lawfully obtained from a third party without restriction; or (e) is required to be disclosed by law, court order or a competent authority, provided that the receiving party gives the disclosing party prompt written notice where lawful.`));
        s.zh = '加入五種標準例外：已公開、原已知悉、獨立開發、第三人合法提供、依法揭露。'; s.why = '沒有例外時，連公開資訊或依法必須交出的資料也可能被主張違約；對揭露方而言，例外寫清楚也能避免條款被認為過寬。'; break; }
      case 'conf_term': s.edits.push(app(x.where[0], 'Notwithstanding the foregoing, the obligations of confidentiality in respect of trade secrets shall continue for so long as such information remains a trade secret under applicable law.')); s.zh = '營業秘密的保密義務延續到它不再是營業秘密為止。'; s.why = '固定年限屆滿後，營業秘密在契約上就不再受保護。'; break;
      case 'fm_payment': s.edits.push(app(x.where[0], 'Force majeure shall not excuse or delay any obligation to pay money when due.')); s.zh = '加一句：不可抗力不免除、不延後付款義務。'; s.fav = BUYER; s.why = '付款方可能以疫情、罷工等事由主張延後付款。'; break;
      case 'excl_in_fm': { const d = delSent(i0, h); if (d) s.edits.push(d); const capI = x.where.find(i => i !== i0);
        if (capI != null) s.edits.push(app(capI, `Neither party shall be liable to the other for any indirect, incidental, special or consequential loss or damage, except in respect of breach of confidentiality, infringement of the other party’s intellectual property rights, or the indemnities given under ${AG}.`));
        s.zh = '從不可抗力條款刪除，移到責任限制條款，並保留保密、智財、補償不受排除。'; s.why = '放在不可抗力條款裡會被限縮解釋；而且雙方適用，也會讓授權方對經銷商違約（例如濫用商標）的所失利益求償受限。'; break; }
      case 'arbitration': { const artText = P.filter(y => y.art != null && y.art === blocks[i0].art).map(y => y.text).join(' ') || t0; const add2 = [];
        if (/仲裁人人數/.test(x.title)) add2.push('The Tribunal shall consist of [one (1)] arbitrator.');
        if (/仲裁地/.test(x.title)) add2.push(`The seat of the arbitration shall be [${LAW || '__'}].`);
        if (/仲裁語言/.test(x.title)) add2.push('The language of the arbitration shall be English.');
        if (/準據法/.test(x.title)) add2.push(`The law governing this arbitration agreement shall be the laws of ${LAW || '[__]'}.`);
        if (/保全/.test(x.title)) add2.push('Nothing in this Article shall prevent either party from applying to a court of competent jurisdiction for urgent interim or injunctive relief.');
        const k = t0.search(/The language of arbitration shall be [A-Za-z]+\.|The seat of arbitration shall be [A-Za-z ]+\./i);
        if (k >= 0) { const m2 = t0.slice(k).match(/^[^.]*\./); const e = k + m2[0].length; s.edits.push({ i: i0, a: e, z: e, ins: ' ' + add2.join(' ') }); } else s.edits.push(app(i0, add2.join(' ')));
        s.zh = '補上 SIAC 範本條款建議寫明的項目（仲裁人人數、仲裁協議準據法），並保留向法院聲請保全。'; s.why = '缺這些要素時，啟動仲裁要先為程序吵一輪；要立刻禁止對方洩密或用商標時，也要能找法院。'; void artText; break; }
      case 'boiler_embedded': { const moved = []; for (const re of [/This AGREEMENT, together with[^.]*\.|[^.]*\bentire agreement\b[^.]*\./i, /[^.]*\bshall not be amended\b[^.]*\.|[^.]*\b(?:amend|modif)\w*[^.]{0,80}in writing[^.]*\./i]) { const m = t0.match(re); if (m) { const d = delSent(i0, m[0].trim()); if (d) { s.edits.push(d); moved.push(m[0].trim()); } } }
        if (moved.length) genIns.push(['Entire Agreement; Amendment', moved.join(' ')]);
        s.zh = '從仲裁條款移出，獨立成「完整協議／修改」條款（內容不變）。'; s.why = '放在仲裁條款裡，可能被解釋為只適用於爭議解決。'; break; }
      case 'boiler': { const T2 = { notices: ['Notices', `Any notice under ${AG} shall be in writing in English and delivered by hand, by courier or by email to the address of the receiving party set out above (or such other address as it notifies in writing), and shall be deemed received on delivery by hand or courier, or on the next business day after transmission by email.`],
          assignment: ['Assignment', `Neither party shall assign, transfer or sub-contract any of its rights or obligations under ${AG} without the prior written consent of the other party.`],
          change_of_control: ['Change of Control', `Each party shall notify the other in writing within thirty (30) days after any change of control, and the other party may terminate ${AG} by written notice within sixty (60) days after receiving such notice.`],
          relationship: ['Relationship of the Parties', `The parties are independent contracting parties. Nothing in ${AG} creates any partnership, joint venture, agency or employment relationship, and neither party has authority to bind the other.`],
          third_party: ['Third Party Rights', `A person who is not a party to ${AG} shall have no right to enforce any of its terms.`],
          data_protection: ['Personal Data', `Each party shall comply with all data protection laws applicable to any personal data it receives under ${AG} and shall use such personal data only for the purposes of ${AG}.`],
          survival: ['Survival', `${[artRef(/confidential/i), artRef(/intellectual|trademark/i), artRef(/warrant|liabil/i), artRef(/governing|dispute|arbitrat/i)].filter(Boolean).join(', ') || 'Articles [__]'}, and any other provision which by its nature is intended to survive, shall survive the expiry or termination of ${AG}.`],
          entire_agreement: ['Entire Agreement', `${AG.replace(/^t/, 'T')} constitutes the entire agreement between the parties and supersedes all prior agreements and understandings relating to its subject matter.`],
          amendment: ['Amendment', `No amendment to ${AG} shall be effective unless made in writing and signed by both parties.`],
          severability: ['Severability', `If any provision of ${AG} is held invalid or unenforceable, the remaining provisions shall continue in full force and effect.`],
          waiver: ['No Waiver', 'No failure or delay in exercising any right shall operate as a waiver of that right.'],
          language: ['Language', `${AG.replace(/^t/, 'T')} is made in English. Any translation is for reference only, and the English text shall prevail.`],
          headings: ['Headings', `Headings and the title of ${AG} are for convenience only and shall not affect its interpretation.`],
          governing_law: ['Governing Law', `${AG.replace(/^t/, 'T')} shall be governed by the laws of [__].`],
          arbitration: ['Dispute Resolution', 'Any dispute arising out of or in connection with this Agreement shall be finally resolved by arbitration administered by [__] in accordance with its rules. The seat of the arbitration shall be [__].'],
          force_majeure: ['Force Majeure', 'Neither party shall be liable for any delay or failure to perform caused by events beyond its reasonable control, provided that it promptly notifies the other party. This shall not excuse any obligation to pay money when due.'] };
        if (ZHDOC) Object.assign(T2, { notices: ['通知', '依本契約所為之通知，應以書面送達本契約所載地址或他方書面指定之地址或電子郵件信箱，於送達時生效。'],
          assignment: ['轉讓', '未經他方書面同意，任一方不得將本契約之權利義務之全部或一部轉讓予第三人。'],
          change_of_control: ['控制權變更', '一方控制權變更時，應於變更後三十日內書面通知他方；他方得於收受通知後六十日內以書面終止本契約。'],
          relationship: ['當事人關係', '雙方為獨立之契約當事人，本契約不構成雙方間之合夥、合資、代理或僱傭關係。'],
          third_party: ['第三人權利', '本契約不賦予非契約當事人任何權利。'],
          data_protection: ['個人資料', '雙方因本契約取得之個人資料，應依個人資料保護法規定，僅於履行本契約之目的範圍內蒐集、處理及利用。'],
          survival: ['存續', '本契約關於保密、智慧財產權、損害賠償、準據法及管轄之約定，於本契約終止或屆滿後仍繼續有效。'],
          entire_agreement: ['完整合意', '本契約構成雙方就本契約標的之完整合意，並取代雙方先前之一切書面或口頭協議。'],
          amendment: ['修改', '本契約之修改，非經雙方書面簽署，不生效力。'],
          severability: ['可分割性', '本契約任何條款經認定無效或不能執行者，不影響其他條款之效力。'],
          waiver: ['不棄權', '一方未行使或遲延行使本契約之權利，不視為拋棄該權利。'],
          language: ['語言', '本契約以中文作成；如有其他語言譯本，以中文本為準。'],
          headings: ['標題', '本契約各條標題僅為便利參考，不影響條文之解釋。'],
          governing_law: ['準據法', '本契約以中華民國法律為準據法。'],
          arbitration: ['管轄', '因本契約涉訟時，雙方合意以臺灣[__]地方法院為第一審管轄法院。'],
          force_majeure: ['不可抗力', '因天災、戰爭、疫情或其他不可歸責於雙方之事由致不能履約者，受影響之一方應立即通知他方，於該事由存續期間免除履約責任；但金錢給付義務不在此限。'] });
        const hasTitle = issues.some(y => y.rule === 'title');
        for (const k of x.fix || []) if (T2[k] && !(k === 'headings' && hasTitle)) genIns.push(T2[k]);
        s.zh = `新增一般條款：${(x.fix || []).map(k => T2[k] ? T2[k][0] : k).join('、')}。`; s.why = '這些條款在爭議時決定通知是否生效、能否轉讓、契約關係性質、哪些義務終止後仍有效；缺漏時要回到準據法的一般規則，結果較難預測。';
        x.anchorI = lastOp ? lastOp.i : null; break; }
      case 'title': { const T0 = blocks[0].text; genIns.push(['Headings', `Headings and the title of ${AG} are for convenience only and shall not affect its interpretation${/exclusive|master/i.test(T0) || /non-?exclusive/i.test(all) ? `; in particular, nothing in the title of ${AG} shall confer any exclusive or master distributorship rights or any right to appoint sub-distributors` : ''}.`]);
        s.zh = '新增「標題僅供參考」，並寫明標題不賦予獨家或總經銷地位（若客戶要改標題為 Master，更需要這句）。'; s.why = '標題與內文不一致時，對方可以拿標題主張較大的權利（例如總經銷可再找下游）。'; s.alt.push('最穩妥：標題維持「NON-EXCLUSIVE」，不改成 Master。'); break; }
      case 'party': if (/地址/.test(x.title)) { for (const w of new Set(x.hits)) { let from = 0, k; while ((k = t0.indexOf(w, from)) >= 0) { s.edits.push({ i: i0, a: k, z: k + w.trimEnd().length, ins: 'a company incorporated under the laws of [__] (Company Registration No. [__]), with its registered office at' }); from = k + w.length; } }
          s.zh = '把「設立於＋地址」拆成「依某國法律設立＋登記號碼＋登記地址」，並確認名稱與登記一致。'; s.why = '設立準據法與地址混在一起，無法特定當事人，也影響送達與執行。'; }
        else { s.zh = issues.some(y => y.rule === 'party' && /地址/.test(y.title)) ? '已併入上一則（設立地）的修改：同時補上登記號碼。' : '在公司名稱後加上登記號碼。'; if (!issues.some(y => y.rule === 'party' && /地址/.test(y.title))) { const m = t0.match(/(?:Co\.,?\s*Ltd\.?|Pte\.?\s*Ltd\.?|Limited|Inc\.|LLC|GmbH|Corporation)/); if (m) s.edits.push({ i: i0, a: m.index + m[0].length, z: m.index + m[0].length, ins: ' (Company Registration No. [__])' }); } s.why = '同名、改名或集團內多家公司時，登記號碼才能特定是哪一家。'; }
        break;
      case 'territory': { const B = BUYER || 'the distributor', S = SELLER || 'the principal'; const terr = Object.keys(defs).find(d => /^territory$/i.test(d)) || 'the territory';
        s.edits.push(app(i0, `${thep(B).replace(/^t/, 'T')} shall not, directly or indirectly, market, sell or supply ${PRODT} to any customer located outside the ${terr}, or to any person whom it knows or has reason to believe intends to resell ${PRODT} outside the ${terr}, without ${thep(S)}’s prior written consent.`));
        s.fav = B; s.zh = '加上區域外銷售限制（含明知會轉賣到區域外）。'; s.why = '沒有限制時，經銷商可能跨區銷售、衝擊其他區域的經銷商。'; s.alt.push('限制「被動銷售」（區域外客戶主動來買）在部分法域受競爭法規範；若只想限制主動銷售，刪掉「or to any person whom it knows…」之後的文字，改寫成「shall not actively market」。'); break; }
      case 'sub': { const B = BUYER || 'the distributor', S = SELLER || 'the principal'; const subB = x.where.find(i => /sub-?\w+/i.test(TX(i))) ?? i0; const m = TX(subB).match(/sub-?(?:agents?|distributors?|dealers?|contractors?|licensees?)/i);
        void m; const apptB = bodyP.find(b => /non-?exclusive/i.test(b.text) && /appoint/i.test(b.text)) || blocks[subB];
        s.edits.push(app(apptB.i, `${thep(B).replace(/^t/, 'T')} shall not appoint any sub-distributor, sub-agent or other reseller without ${thep(S)}’s prior written consent, and shall be liable for the acts and omissions of any person so appointed as if they were its own.`));
        s.fav = B; s.zh = '找下游要事先書面同意，下游的行為由經銷商負責。'; s.why = '條文提到下游卻沒規定能不能找；標題若改成 Master，對方更容易主張可以自由找下游。'; x.anchorI = subB; break; }
      case 'trademark': { const B = BUYER || 'the licensee', S = SELLER || 'the licensor'; s.edits.push(app(i0, `Such use is non-exclusive, non-transferable and non-sublicensable, shall be limited to the promotion and sale of ${PRODT} in the ${Object.keys(defs).find(d => /^territory$/i.test(d)) || 'territory'}, and shall cease immediately upon the expiry or termination of ${AG}.`)); s.fav = B; s.zh = '商標使用寫明：非專屬、不得轉讓或再授權、限本約用途、終止後立即停止。'; s.why = `授權範圍不清時，${B} 可能主張可再授權下游，或終止後繼續使用。`; s.alt.push(`也要確認 ${S} 的商標在當地已註冊；未註冊時，經銷商搶註是常見糾紛（契約${/never to contest|apply for registration/i.test(all) ? '已有禁止搶註條款，可保留' : '可加禁止搶註條款'}）。`); break; }
      case 'renewal': s.zh = issues.some(y => y.rule === 'date_anchor' && y.where[0] === i0) ? '基準日的改法見「基準日不明」那一則；續約次數屬商業條件，確認是否符合預期即可。' : '確認續約次數、不續約通知期限的基準日（建議寫「本期屆滿前 [__] 日」）。'; s.why = '自動續約的通知期限錯過就被綁一年。'; break;
      case 'period_term': { const imm = x.where.find(i => /forthwith|immediately/i.test(TX(i))); const gen = x.where.find(i => /for any reason|in any event|in all cases/i.test(TX(i)));
        if (gen != null) { const m = TX(gen).match(/^The /); if (m) s.edits.push({ i: gen, a: 0, z: 4, ins: `Except where ${AG} expressly permits termination with immediate effect${imm != null ? ` (including under Article ${blocks[imm].ref})` : ''}, the ` }); } x.anchorI = imm != null ? imm : gen;
        s.zh = '在「任何終止都要提前 60 天」前加上「除本約明定可立即終止者外」，消除與立即終止條款的衝突。'; s.why = '一方依立即終止條款終止時，另一方可主張適用較長的通知期間、終止不生效。'; break; }
      case 'period_notice': s.zh = '不同事項的通知期間可以不同（例如移除產品 90 天、調價 60 天）；確認是刻意區分即可，不必統一。'; break;
      case 'supply': { const acc = x.where[1], sup = (TX(acc).match(/accepted by (?:the )?([A-Z]{3,})/) || [])[1] || SELLER, B = other(sup);
        s.edits.push(app(acc, `${thep(sup).replace(/^t/, 'T')} shall notify ${thep(B)} of its acceptance or rejection of each order within [five (5)] business days after receipt. Where production capacity is limited, ${thep(sup)} may allocate available ${PROD} among its customers on a fair and reasonable basis and shall not be liable for any shortfall so notified.`));
        s.fav = sup; s.zh = `訂單要在期限內回覆接受與否，並加入產能分配（產能不足時不負責）。`; s.why = `${B} 必須備庫存，但 ${sup} 可以不接單又只負「盡力」供貨；寫清楚接單回覆期限與產能限制，雙方都知道風險在哪。`; s.alt.push(`若代表 ${B}：改成「${sup} shall not unreasonably refuse orders consistent with the forecasts」。`); break; }
      case 'reg_fact': { const B = BUYER || 'the distributor', S = SELLER || 'the principal';
        s.edits.push(app(i0, `If any registration, licence, notification or approval is or becomes required for the import, promotion or sale of ${PRODT} in the ${Object.keys(defs).find(d => /^territory$/i.test(d)) || 'territory'}, ${thep(B)} shall promptly notify ${thep(S)}, and the parties shall cooperate to obtain it [at ${thep(B)}’s cost] in the name of ${thep(S)} or its designee.`));
        s.zh = '產品不需註冊這件事若有變動，誰通知、誰辦、以誰名義、誰出錢要寫清楚。'; s.why = '契約中的法規事實若錯誤，可能構成不實陳述；且產品分類（保健食品／藥品）會決定上市程序。'; s.alt.push('簽約前：請客戶向當地主管機關或顧問確認產品分類，契約中不宜由授權方單方保證。'); break; }
      case 'unilateral': { const X = near(t0, hk); s.fav = X; s.edits.push(app(i0, `If any such modification or discontinuance materially affects ${thep(other(X))}, ${thep(other(X))} may terminate ${AG} in respect of the affected ${PROD} by written notice within thirty (30) days after receiving notice of the change.`)); s.zh = '一方可單方變更規格或停產時，給對方就受影響產品的退出權。'; s.why = '變更規格、停產完全不負責，經銷商對下游的承諾會落空。'; break; }
      case 'consistency': { const tgt = x.where[0]; s.edits.push(app(tgt, `Unless otherwise agreed in writing for a specific order, delivery shall be made [FCA] [named place] (Incoterms® 2020), and delivery, passing of risk and the time for assessing the conformity of ${PRODT} shall all occur at that point.`)); s.zh = '用同一個 Incoterms 交貨點統一交貨、風險移轉與品質判斷時點。'; s.why = '一處寫倉庫、一處寫倉庫或港口，貨在港口受損時由誰承擔會有爭議。'; break; }
      case 'numgap': s.zh = `在 Word 中取消 ${x.title.split(' ')[0]} 段落標記的「隱藏」格式（選取該段結尾→字型→取消「隱藏」），讓 (a) 單獨顯示；再核對所有引用 (a)/(b) 的地方。`; s.why = '條號看起來跳號，引用時會指錯條文。'; break;
      case 'placeholder': { if (/^\(/.test(h)) { const e = rep(i0, ' ' + h, ''); if (e) s.edits.push(e); s.zh = '刪除起草備註；若沒有回饋方案，整句一起刪。'; s.alt.push('若沒有回饋方案：刪除整句。'); }
        else { const used = x.where.slice(1).map(i => blocks[i].ref).filter(Boolean); const e = rep(i0, h, `[The documents referred to in Article${used.length > 1 ? 's' : ''} ${used.join(', ') || '[__]'} shall be agreed in writing by both parties and attached hereto before the first order is placed.]`); if (e) s.edits.push(e); s.zh = `簽約前附上；若來不及，至少寫明「首張訂單前雙方書面確認後附入」。`; s.why = used.length ? `${used.join('、')} 以這份附件作為標準，空白時該條款沒有可比對的內容。` : ''; }
        break; }
      case 'price_blank': { const m = t0.match(/(?:if not|unless) otherwise agreed(?: upon)? in writing by the ([A-Z]{3,})/); if (m) { s.edits.push({ i: i0, a: m.index, z: m.index + m[0].length, ins: 'unless otherwise agreed in writing by both parties' }); s.fav = m[1]; }
        s.zh = '附件填入單價與幣別；「另行約定」改成雙方書面同意。'; s.why = '價格空白又可由一方另訂，實際價格只能事後決定。'; break; }
      case 'existing_channels': { const prot = x.where.find(i => /will not (?:sell|supply)|authori[sz]e any other/i.test(TX(i))), ne = x.where.find(i => /non-?exclusive/i.test(TX(i)));
        const G = prot != null ? near(TX(prot), TX(prot).search(/will not|shall not/)) : SELLER; const pc = Object.keys(defs).find(d => /protected/i.test(d)); const pcN = pc ? pc.replace(/\(s\)$/, '') : 'customer';
        if (prot != null) s.edits.push(beforeEnd(prot, TX(prot).length - 2, `, provided that this restriction shall not apply to sales by any distributor or other sales channel appointed by ${thep(G)} before the date on which such ${pcN} was approved`));
        if (ne != null) s.edits.push(app(ne, `${thep(other(G)).replace(/^t/, 'T')} acknowledges that ${thep(G)} has existing distributors and sales channels whose rights may extend to the ${Object.keys(defs).find(d => /^territory$/i.test(d)) || 'territory'}, and that sales by them shall not constitute a breach of ${AG} by ${thep(G)}.`));
        s.fav = other(G); s.zh = `加上「既有通路不受影響」：保護承諾不及於簽約／核准前已授權的經銷商，且不需揭露既有協議內容。`; s.why = `${G} 若在同一區域已有其他經銷商（或其他合約的例外條款允許他人在此銷售），沒有這句就可能同時對兩方負責。`; x.anchorI = prot ?? ne; break; }
      case 'slash': { const m = h.split('/'); const e = rep(i0, h, `${m[0]} or ${m[1]} (as specified in the approved registration)`); if (e) s.edits.push(e); s.zh = `「${h}」改成「${m[0]} or ${m[1]}（依核准登記的內容）」，並確認保護範圍是客戶還是專案。`; s.why = '斜線讓範圍不確定，爭議時雙方會各自採有利的讀法。'; break; }
      case 'defcase': for (const d of x._defcase || []) s.edits.push({ i: d.i, a: d.a, z: d.a + d.w.length, ins: d.odd ? 'jurisdiction' : (/s$/.test(d.w) && !/s$/i.test(d.d) ? d.d : d.d) });
        s.zh = '全部改成定義詞的全大寫寫法；「laws of the Territory」這種指法域的地方改成 jurisdiction。'; s.why = '定義詞寫法不一致，會被主張是不同的概念。'; break;
      case 'date_anchor': { const e = rep(i0, h, /renew|term\b/i.test(t0) ? 'expiry of the then-current term' : 'next anniversary of the EFFECTIVE DATE'); if (e) s.edits.push(e); s.zh = /renew|term\b/i.test(t0) ? '改成「本期屆滿前」。' : '改成「每年生效日週年前」。'; s.why = '基準日不明，通知期限是否遵守會有爭議。'; break; }
      case 'late_payment': { const payee = x._payee || SELLER || 'the payee'; s.edits.push(app(i0, `Any amount not paid when due shall bear interest at the rate of [__]% per annum from the due date until the date of actual payment, and ${thep(payee)} may suspend further deliveries while any amount remains overdue.`)); s.fav = other(payee); s.zh = '加上遲延利息與暫停出貨權。'; s.why = `${payee} 收不到款時，目前只能主張一般違約損害。`; break; }
      case 'warranty_excl': { const w = x._who || SELLER || 'the seller'; s.edits.push(app(i0, `Except as expressly set out in this Article ${blocks[i0].art != null ? blocks[i0].art : '[__]'}, ${thep(w)} gives no other warranty, and all other warranties, conditions and terms, whether express or implied by statute or otherwise, are excluded to the fullest extent permitted by law.`)); s.fav = other(w); s.zh = '寫明除本條外不負其他保證，排除法定默示條款（在法律允許範圍內）。'; s.why = '沒有排除時，保證範圍可能比條文寫的更大。'; break; }
      case 'compliance': genIns.push(['Compliance with Laws', `Each party shall comply with all laws and regulations applicable to its performance of ${AG}, including anti-bribery and anti-corruption laws.${BUYER ? ` ${thep(BUYER).replace(/^t/, 'T')} shall be responsible, at its own cost, for complying with all import, labelling, advertising and sale requirements applicable to ${PRODT} in the ${Object.keys(defs).find(d => /^territory$/i.test(d)) || 'territory'}.` : ''}`]);
        s.zh = KIND === 'distribution' ? '新增守法與反貪腐條款，並把當地進口、標示、廣告法規交由經銷商負責。' : '新增守法與反貪腐條款，約定雙方各自遵守履約所適用的法令。'; s.why = KIND === 'distribution' ? '經銷商在當地違法行銷（例如誇大療效），主管機關與消費者會連同品牌方一起追究。' : '一方違法履約時，另一方可以據此終止或求償，也能說明自己已盡注意義務。'; break;
      case 'recall': { const B = BUYER || 'the distributor', S = SELLER || 'the principal'; s.edits.push(app(i0, `${thep(B).replace(/^t/, 'T')} shall keep records of the batch or lot numbers of ${PRODT} supplied to each customer for at least [three (3)] years and shall cooperate fully with ${thep(S)} in any recall or withdrawal of ${PRODT}.`)); s.zh = '加上批號紀錄與配合召回義務。'; s.why = '要召回必須知道貨賣給誰；沒紀錄時召回範圍與補償都會擴大。'; break; }
      case 'xref': s.zh = '更正為正確的條號，或補上所引用的附件。'; break;
      case 'undefined': s.zh = '補上定義，或改成一般小寫用語。'; break;
      case 'tw_222': { const e = ZHDOC ? zhBefore(i0, Math.max(0, hk), '；但因故意或重大過失所生之責任，不在此限') : beforeEnd(i0, Math.max(0, hk), ', provided that nothing in this Article shall limit or exclude any liability arising from wilful misconduct or gross negligence'); s.edits.push(e);
        s.zh = '加上但書：故意、重大過失的責任不受免責或上限限制（民法第222條本來就不能預先免除）。'; s.why = '寫明可以避免整條被主張無效，也讓上限在其他情形確定有效。'; s.fav = null; break; }
      case 'tw_252': if (x.sev !== '提示') { s.edits.push(ZHDOC ? zhBefore(i0, Math.max(0, hk), '。前開違約金為[損害賠償總額之預定][懲罰性違約金，他方仍得另行請求損害賠償]') : beforeEnd(i0, Math.max(0, hk), '. The parties agree that such amount [is a genuine pre-estimate of loss and constitutes the total compensation for such breach] [is payable in addition to any damages recoverable at law]'));
          s.zh = '寫明違約金是「賠償總額預定」或「懲罰性」二擇一；不寫時依民法第250條視為賠償總額。'; s.why = '性質不同，能不能另外請求損害賠償就不同。'; } else s.zh = '違約金金額請確認與可能損失相當，避免被法院依民法第252條酌減。'; break;
      case 'tw_19': { const e = ZHDOC ? zhBefore(i0, Math.max(0, hk), '。前開價格僅為建議售價，乙方得自行決定實際轉售價格') : beforeEnd(i0, Math.max(0, hk), '. Any resale price communicated by the supplier is a recommendation only, and the distributor shall remain free to determine its own resale prices'); s.edits.push(e);
        s.zh = '把「限制轉售價格」改成「建議售價」，經銷商可自行決定實際售價。'; s.why = '公平交易法第19條禁止限制轉售價格（有正當理由除外）。'; s.alt.push('若確有正當理由（例如新品推廣期、防止搭便車），要在契約或內部文件記錄理由與期間。'); break; }
      case 'tw_20': s.zh = '確認雙方市場地位；限制期間、區域、產品範圍以必要為限。'; break;
      case 'tw_9_1': if (x.sev === '高') { s.edits.push(ZHDOC ? zhBefore(i0, Math.max(0, hk), '。雇主就勞工離職後不從事競業行為，應按月給付合理補償新臺幣[__]元，期間不得逾二年') : beforeEnd(i0, Math.max(0, hk), '. In consideration of this restriction, the employer shall pay the employee reasonable compensation of [__] per month for the restricted period, which shall not exceed two years'));
          s.zh = '補上離職後競業的合理補償，並把期間限在二年內。'; s.why = '沒有合理補償，依勞動基準法第9條之1約定無效。'; } else s.zh = '逐項核對四要件：正當營業利益、接觸營業秘密、期間區域範圍合理、合理補償。'; break;
      case 'tw_pdpa': s.edits.push(ZHDOC ? zhBefore(i0, TX(i0).length - 1, '。雙方蒐集、處理及利用個人資料，應限於履行本契約之特定目的必要範圍內，並採取適當之安全措施') : app(i0, 'Personal data shall be collected, processed and used only to the extent necessary for the specific purpose of performing this Agreement, and each party shall implement appropriate security measures.'));
        s.zh = '寫明個資的使用目的限於履約所需，並約定安全措施。'; break;
      case 'tw_tsa': s.edits.push(ZHDOC ? zhBefore(i0, TX(i0).length - 1, '。揭露方得將機密資訊標示「機密」；接收方應限於有知悉必要之人員接觸，並採取與保護自身機密相同程度之保密措施') : app(i0, 'The disclosing party may mark Confidential Information as "Confidential". The receiving party shall restrict access to those of its personnel who need to know it and shall protect it with at least the same degree of care as it uses for its own confidential information.'));
        s.zh = '加上標示與限制接觸人員：日後主張營業秘密時，可作為「已採取合理保密措施」的證據。'; break;
      case 'tw_choice': s.zh = '確認選擇外國法是否符合我方利益；若希望適用台灣法的保護規定，需改準據法。'; break;
      case 'tw_cpa': s.zh = '確認已給消費者合理審閱期間，並檢查有無顯失公平的條款。'; break;
      case 'tw_arb': s.edits.push(ZHDOC ? zhBefore(i0, Math.max(0, hk), '，並依中華民國仲裁協會之仲裁規則，於臺北以仲裁人[一]人進行仲裁') : beforeEnd(i0, Math.max(0, hk), ', administered by the Chinese Arbitration Association, Taipei in accordance with its arbitration rules. The seat of arbitration shall be Taipei and the tribunal shall consist of [one] arbitrator'));
        s.zh = '補上仲裁機構、地點、仲裁人人數。'; s.why = '要素不全時，啟動仲裁前要先為程序爭執。'; break;
      case 'ck_missing': if (x._tpl && lastOp) s.edits.push(newPara(lastOp.i, x._tpl)); s.zh = x._tpl ? '依範本補上這一項（[__] 請依交易條件填寫）。' : '請確認是否需要這一項。'; s.why = x.detail.replace(/（以關鍵字判斷.*$/, ''); break;
      case 'mou_binding': s.zh = '寫明哪些條款具拘束力（常見：保密、排他協商、準據法），其餘不具拘束力。'; break;
    }
    s.edits = s.edits.filter(e => e && blocks[e.i]);
    x.sug = s; if (s.fav == null && x.rule !== 'subjective') s.fav = null;
  }
  if (genIns.length && lastOp) {
    const n = maxArt + 1; const text = ZHDOC ? [`第${ZH(n)}條　其他約定`, ...genIns.map(([t, b], k) => `${ZH(k + 1)}、${t}：${b}`)].join('\n') : [`Article ${n}. General Provisions`, ...genIns.map(([t, b], k) => `${n}.${k + 1} ${t}. ${b}`)].join('\n');
    const hold = issues.filter(y => ['boiler', 'compliance', 'title', 'boiler_embedded'].includes(y.rule));
    const owner = hold.find(y => y.rule === 'boiler') || hold[0];
    owner.sug.edits.push(newPara(lastOp.i, text));
    for (const y of hold) if (y !== owner) y.sug.zh += ZHDOC ? `（新增文字併入第${ZH(n)}條「其他約定」，見「${owner.title}」那一則）` : `（新增文字併入 Article ${n}「General Provisions」，見「${owner.title}」那一則）`;
  }
  // 中文契約：英文範本換成中文範本；沒有中文範本的不給英文改寫（避免中英夾雜）
  if (ZHDOC) {
    const ZHFIX = { fm_payment: '；但金錢給付義務不因不可抗力而免除或延後', sub: '。未經他方書面同意，不得委由第三人履行本契約；經同意者，仍應就該第三人之行為負責',
      conf_exceptions: '。但下列資訊不在此限：（一）已公開或非因接收方違約而公開者；（二）揭露前已合法知悉者；（三）獨立開發者；（四）自有權揭露之第三人合法取得者；（五）依法令或主管機關要求揭露者，但應事先通知揭露方',
      subjective: '；雙方於[30]日內未能達成協議者，依[__]定之', late_payment: '。逾期未付者，應自到期日起按年息[__]%加計遲延利息',
      recall: '。經銷商應保存產品批號及銷售對象紀錄，並配合召回' };
    const ZHPOS = { fm_payment: /不可抗力|天災/, sub: /分包|轉包|再委託|委由第三人|次經銷|下游/, conf_exceptions: /洩漏|洩露|不得[^。]{0,10}揭露|保密義務|負保密/, late_payment: /付款|支付|給付/, recall: /召回|回收/ };
    const zhPos = x => { for (const i of [x.anchorI, ...x.where].filter(v => v != null)) { const t = TX(i);
        for (const h of x.hits || []) { const k = h ? t.indexOf(h) : -1; if (k >= 0) return [i, k]; }
        const re = ZHPOS[x.rule]; if (re) { const m = t.match(re); if (m) return [i, m.index]; } }
      const re = ZHPOS[x.rule]; if (re && x.rule === 'conf_exceptions') for (const b of bodyP) { const m = b.text.match(re); if (m) return [b.i, m.index]; }
      return null; };
    for (const x of issues) { const s = x.sug; if (!s) continue; let dropped = 0;
      s.edits = s.edits.flatMap(e => { if (!e.ins || /[\u4e00-\u9fff]/.test(e.ins) || !/[A-Za-z]{3,}(?:\s+[A-Za-z]{2,}){2}/.test(e.ins)) return [e];
        if (ZHFIX[x.rule] && !e.after && !(x.rule === 'subjective' && x.sev !== '中')) { const pos = zhPos(x); if (pos) { const ed = zhBefore(pos[0], pos[1], ZHFIX[x.rule]);
            if (/[：:]/.test(TX(pos[0])[ed.a - 1] || '')) { const art = blocks[pos[0]].art; let li = pos[0]; while (blocks[li + 1] && blocks[li + 1].kind === 'para' && blocks[li + 1].art === art && art != null && !/^第/.test(blocks[li + 1].label || '')) li++; return [newPara(li, '前項情形，' + ZHFIX[x.rule].replace(/^[；。]\s*(?:但)?/, '') + '。')]; }
            return [ed]; } }
        dropped++; return []; });
      if (dropped && !s.edits.length) s.zh = (s.zh ? s.zh + '（中文契約：請依此方向自行改寫條文。）' : '請依說明自行改寫條文。'); }
  }
  // 台灣法：仲裁要素改由 tw_arb（仲裁法）處理
  if (TWLAW) for (let k = issues.length - 1; k >= 0; k--) if (issues[k].rule === 'arbitration') issues.splice(k, 1);
  // 錨點：要畫底色的那一句（原文找得到才算）
  for (const x of issues) {
    const i = x.anchorI != null ? x.anchorI : x.where[0];
    if (i == null || !blocks[i]) { x.anchor = null; continue; }
    const t = blocks[i].text; let k = -1;
    for (const w of x.hits || []) { k = t.indexOf(w); if (k >= 0) break; }
    if (k < 0) { const e = (x.sug.edits || []).find(e => e.i === i && !e.after && e.z > e.a); if (e) k = e.a; }
    const [a, z] = k >= 0 ? sentAt(t, k) : sentences(t)[0] || [0, t.length];
    x.anchor = { i, a, z, text: t.slice(a, z) };
  }

  const order = { '高': 0, '中': 1, '低': 2, '提示': 3 };
  issues.sort((a, b) => order[a.sev] - order[b.sev] || (a.where[0] ?? 1e9) - (b.where[0] ?? 1e9));
  issues.forEach((x, k) => x.id = 'I' + (k + 1));
  // ---- 檢核表狀態（批註都產生完、錨點算好之後） ----
  const checklist = ckWant.map(c => {
    const found = ckFind(c), warn = issues.filter(x => c[4].includes(x.rule) && (!x.where.length || !found.length || x.where.some(i => found.some(b => b.i === i))));
    const missI = issues.find(x => x.rule === 'ck_missing' && x._ck === c[0]) || issues.find(x => x.rule === 'boiler' && (x.fix || []).includes({ notices: 'notices', assignment: 'assignment', entire: 'entire_agreement', governing_law: 'governing_law', dispute: 'arbitration', fm: 'force_majeure', data: 'data_protection' }[c[0]]));
    const st = !found.length && (missI || warn.length) ? 'miss' : warn.length ? 'warn' : found.length ? 'ok' : c[5] ? 'miss' : 'na';
    return { id: c[0], name: c[1], st, refs: found.slice(0, 4).map(b => ({ i: b.i, ref: b.ref || '' })), issues: (st === 'miss' && missI ? [missI] : warn).map(x => x.id) };
  });
  return { blocks, title, kind: KIND, kindName: KIND_NAME[KIND], defs, periods: per, issues, typeName: TYPE_NAME, parties: PARTIES, law: LAWX, twLaw: TWLAW, zhDoc: ZHDOC, checklist, ckKind: CKIND };
}

/** 某一段的修改 → 片段 [{t, k:'=', '-', '+'}]（給畫面與匯出用；edits 不可重疊，依位置排序） */
function applyEdits(text, edits) {
  const es = edits.filter(e => !e.after).slice().sort((p, q) => p.a - q.a || p.z - q.z);
  const out = []; let p = 0;
  for (const e of es) { if (e.a < p) continue; if (e.a > p) out.push({ t: text.slice(p, e.a), k: '=' }); if (e.z > e.a) out.push({ t: text.slice(e.a, e.z), k: '-' }); if (e.ins) out.push({ t: e.ins, k: '+' }); p = Math.max(p, e.z); }
  if (p < text.length) out.push({ t: text.slice(p), k: '=' });
  return out;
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

// ---------- 7b. 匯出：批註掛在「那一句」，建議修改寫成 Word 追蹤修訂（w:del / w:ins） ----------
const XUN = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
/** 段落 XML → 片段（run 可拆；其他標記原樣保留）。只計 w:t（與 paraText 一致；tab/br 視為空白） */
function runModel(inner) {
  const segs = []; let p = 0, inDel = 0;
  const re = /<w:del\b[^>]*>|<\/w:del>|<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g; let m;
  while ((m = re.exec(inner))) {
    if (m.index > p) segs.push({ x: inner.slice(p, m.index) });
    const w = m[0];
    if (/^<w:del\b/.test(w)) { inDel++; segs.push({ x: w }); }
    else if (w === '</w:del>') { inDel--; segs.push({ x: w }); }
    else if (inDel > 0 || /<w:(?:fldChar|instrText)\b/.test(w) && !/<w:t\b/.test(w)) segs.push({ x: w });
    else {
      const open = w.match(/^<w:r(?:\s[^>]*)?>/)[0]; let body = w.slice(open.length, -6);
      const rp = body.match(/^\s*<w:rPr>[\s\S]*?<\/w:rPr>/); const rPr = rp ? rp[0] : ''; if (rp) body = body.slice(rp[0].length);
      const kids = []; const kr = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:t\b[^>]*\/>|<w:tab\/>|<w:br\/>|<[^>]+\/>|<([\w:]+)\b[^>]*>[\s\S]*?<\/\2>/g; let k, q = 0;
      while ((k = kr.exec(body))) { if (k.index > q) kids.push({ x: body.slice(q, k.index), t: '' }); const tag = k[0];
        if (/^<w:t\b/.test(tag)) kids.push({ t: XUN(k[1] || ''), isT: true }); else if (tag === '<w:tab/>' || tag === '<w:br/>') kids.push({ x: tag, t: ' ', ws: true }); else kids.push({ x: tag, t: '' });
        q = k.index + tag.length; }
      if (q < body.length) kids.push({ x: body.slice(q), t: '' });
      segs.push({ run: true, open, rPr, kids });
    }
    p = m.index + w.length;
  }
  if (p < inner.length) segs.push({ x: inner.slice(p) });
  return segs;
}
const runText = r => r.kids.map(k => k.t).join('');
function splitRun(r, off) { // 回傳 [左, 右]
  const L = [], Rr = []; let c = 0;
  for (const k of r.kids) { const len = k.t.length;
    if (c + len <= off) L.push(k); else if (c >= off) Rr.push(k);
    else if (k.isT) { L.push({ t: k.t.slice(0, off - c), isT: true }); Rr.push({ t: k.t.slice(off - c), isT: true }); }
    else L.push(k);
    c += len; }
  return [{ run: true, open: r.open, rPr: r.rPr, kids: L }, { run: true, open: r.open, rPr: r.rPr, kids: Rr }];
}
const XT = s => XESC(s).replace(/"/g, '&quot;');
function emitRun(r, del) {
  const kids = r.kids.map(k => k.isT ? (del ? `<w:delText xml:space="preserve">${XT(k.t)}</w:delText>` : `<w:t xml:space="preserve">${XT(k.t)}</w:t>`) : k.x).join('');
  return `${r.open}${r.rPr}${kids}</w:r>`;
}
/** 依原始字元位移（raw）在段落中插入註記與修訂；ops: {cs:[{a,b,id}], ch:[{a,b,ins,id}]}，a/b 為 raw 位移 */
function markPara(inner, ops, meta) {
  let segs = runModel(inner);
  // 依所有切點拆 run
  const cuts = new Set(); ops.cs.forEach(o => { cuts.add(o.a); cuts.add(o.b); }); ops.ch.forEach(o => { cuts.add(o.a); cuts.add(o.b); });
  const out = []; let c = 0;
  for (const s of segs) { if (!s.run) { out.push(s); continue; } let r = s, st = c; const len = runText(s).length;
    const inner2 = [...cuts].filter(x => x > st && x < st + len).sort((a, b) => a - b);
    let base = st; for (const x of inner2) { const [L, Rr] = splitRun(r, x - base); out.push(Object.assign(L, { s: base })); r = Rr; base = x; }
    out.push(Object.assign(r, { s: base })); c = st + len; }
  out.forEach(s => { if (s.run) s.e = s.s + runText(s).length; });
  const total = c;
  let lastRPr = ''; for (const s of out) if (s.run && runText(s)) { lastRPr = s.rPr; break; }
  const D = meta.date, AU = XESC(meta.author);
  const insXml = (txt, rPr, id) => `<w:ins w:id="${id}" w:author="${AU}" w:date="${D}"><w:r>${rPr}<w:t xml:space="preserve">${XT(txt)}</w:t></w:r></w:ins>`;
  const startsAt = x => ops.cs.filter(o => o.a === x).map(o => `<w:commentRangeStart w:id="${o.id}"/>`).join('');
  const endsAt = x => ops.cs.filter(o => o.b === x).map(o => `<w:commentRangeEnd w:id="${o.id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${o.id}"/></w:r>`).join('');
  let h = ''; const doneIns = new Set(), doneS = new Set(), doneE = new Set();
  const flushAt = (x, rPr, phase) => { // phase 'pre'：run 開始前；'post'：run 結束後
    let o = '';
    if (phase === 'post') { for (const ch of ops.ch) if (ch.b === x && ch.ins && !doneIns.has(ch)) { doneIns.add(ch); o += insXml(ch.ins, rPr, ch.id); } if (!doneE.has(x)) { doneE.add(x); o += endsAt(x); } }
    else { if (!doneS.has(x)) { doneS.add(x); o += startsAt(x); } for (const ch of ops.ch) if (ch.a === x && ch.b === x && ch.ins && !doneIns.has(ch)) { doneIns.add(ch); o += insXml(ch.ins, rPr, ch.id); } }
    return o; };
  // 原檔本來就有的追蹤修訂：插入的文字不能巢狀放進 <w:ins>，先關閉、插入、再開回
  let inIns = '';
  const flushX = (x, rPr, ph) => { const o = flushAt(x, rPr, ph); return inIns && /<w:ins\b/.test(o) ? '</w:ins>' + o + inIns.replace(/w:id="\d+"/, () => `w:id="${9e5 + (meta.rq = (meta.rq || 0) + 1)}"`) : o; };
  for (const s of out) {
    if (!s.run || s.e === s.s) { const x = s.run ? emitRun(s, false) : s.x; if (!s.run) for (const m of x.matchAll(/<w:ins\b[^>]*>|<\/w:ins>/g)) inIns = m[0] === '</w:ins>' || /\/>$/.test(m[0]) ? '' : m[0]; h += x; continue; }
    h += flushX(s.s, s.rPr || lastRPr, 'pre');
    const del = ops.ch.find(ch => ch.b > ch.a && s.s >= ch.a && s.e <= ch.b);
    h += del ? `<w:del w:id="${del.id + 100000}" w:author="${AU}" w:date="${D}">${emitRun(s, true)}</w:del>` : emitRun(s, false);
    h += flushX(s.e, s.rPr || lastRPr, 'post');
  }
  // 段尾（或空段）還沒插入的
  h += flushAt(total, lastRPr, 'pre') + flushAt(total, lastRPr, 'post');
  return h;
}
/** 正規化文字（paraText 規則）位移 → 原始 run 文字位移 */
function normMap(segs) {
  const raw = segs.filter(s => s.run).map(runText).join('');
  const map = []; let n = '', prevSpace = true;
  for (let k = 0; k < raw.length; k++) { const ch = raw[k];
    if (/\s/.test(ch)) { if (!prevSpace) { map.push(k); n += ' '; prevSpace = true; } }
    else { map.push(k); n += ch; prevSpace = false; } }
  if (n.endsWith(' ')) { n = n.slice(0, -1); map.pop(); }
  map.push(raw.length);
  return { n, map, raw };
}

async function exportReview(buf, r, opt, JSZip) {
  opt = Object.assign({ author: '契約審閱台', track: true, me: null, skip: {} }, opt || {});
  const z = await JSZip.loadAsync(buf);
  let doc = await z.file('word/document.xml').async('string');
  const cf = z.file('word/comments.xml');
  let cx = cf ? await cf.async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"></w:comments>';
  let maxId = 0; for (const m of (doc + cx).matchAll(/w:id="(\d+)"/g)) maxId = Math.max(maxId, +m[1]);
  let nid = maxId + 1; const date = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const byPi = {}; const P = pi => (byPi[pi] = byPi[pi] || { cs: [], ch: [], after: [] });
  const comments = []; let nC = 0, nT = 0;
  const issues = r.issues.filter(x => !opt.skip[x.id]);
  const SEVW = { '高': '高風險', '中': '中風險', '低': '低風險', '提示': '提示' };
  for (const x of issues) {
    const A = x.anchor; const b = A ? r.blocks[A.i] : r.blocks.find(y => y.pi != null);
    if (!b || b.pi == null) continue;
    const s = x.sug || { edits: [] };
    const fav = s.fav ? (opt.me ? (s.fav === opt.me ? `對我方（${opt.me}）有利；對方可能要求修改` : `對 ${s.fav} 有利，對我方不利`) : `目前條文對 ${s.fav} 有利`) : '';
    const red = (s.edits || []).map(e => { const bt = r.blocks[e.i]; if (e.after) return `新增：${e.ins}`; const d = bt.text.slice(e.a, e.z).trim(); return `${bt.ref ? bt.ref + '：' : ''}${d ? `刪除「${d}」` : ''}${d && e.ins.trim() ? '，' : ''}${e.ins.trim() ? `${d ? '改為' : '增加'}「${e.ins.trim()}」` : ''}`; }).join('\n');
    const tr = opt.track && !x.noTrack;
    const text = [`【${SEVW[x.sev]}】${x.title}`, x.decision || '', x.detail, x.cross || '', fav ? `立場：${fav}` : '', s.why ? `為什麼要改：${s.why}` : '', red ? `建議修改${tr ? '（已用追蹤修訂標在原文）' : opt.track ? '（未套用，供參考）' : ''}：\n${red}` : '', s.zh ? `說明：${s.zh}` : '', ...(s.alt || []).map(a => '替代方案：' + a), `依據：${x.src}`, ...(x.basisLines || [])].filter(Boolean).join('\n');
    const id = nid++;
    comments.push(`<w:comment w:id="${id}" w:author="${XESC(opt.author)}" w:date="${date}" w:initials="審">${text.split('\n').map(l => `<w:p><w:r><w:t xml:space="preserve">${XESC(l)}</w:t></w:r></w:p>`).join('')}</w:comment>`);
    P(b.pi).cs.push({ na: A ? A.a : 0, nb: A ? A.z : b.text.length, id, text: b.text }); nC++;
    if (tr) for (const e of s.edits || []) { const bt = r.blocks[e.i]; if (bt.pi == null) continue;
      if (e.after) P(bt.pi).after.push(e); else P(bt.pi).ch.push({ na: e.a, nb: e.z, ins: e.ins, id: nid++, text: bt.text }); }
  }
  let k = -1; const meta = { author: opt.author, date };
  doc = doc.replace(PARA_RE, (whole, inner) => { k++; const ops = byPi[k]; if (!ops || inner == null) return whole;
    const open = whole.slice(0, whole.indexOf('>') + 1); let body = inner; let pPr = '';
    const pm = body.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/); if (pm) { pPr = pm[0]; body = body.slice(pm[0].length); }
    const nm = normMap(runModel(body));
    const want = ops.cs.concat(ops.ch)[0] ? (ops.cs.concat(ops.ch)[0].text) : nm.n;
    // 文字檔轉成的 Word：段落開頭多了條號（1.1、(a)、一、），引擎的段落文字是去掉條號後的部分
    const off = nm.n === want ? 0 : want && nm.n.endsWith(want) ? nm.n.length - want.length : -1, ok = off >= 0;
    const R2 = x => nm.map[Math.min(x + off, nm.map.length - 1)];
    const cs = ops.cs.map(o => ok ? { a: R2(o.na), b: o.nb + off >= nm.n.length ? nm.raw.length : R2(o.nb - 1) + 1, id: o.id } : { a: 0, b: nm.raw.length, id: o.id });
    // 修訂不可重疊
    const ch = []; if (ok) for (const o of ops.ch.sort((p, q) => p.na - q.na)) { const a = o.na + off >= nm.n.length ? nm.raw.length : R2(o.na), b = o.nb + off >= nm.n.length ? nm.raw.length : (o.nb > o.na ? R2(o.nb - 1) + 1 : a); if (ch.some(c => a < c.b && b > c.a)) continue; ch.push({ a, b, ins: o.ins, id: o.id }); }
    nT += ch.length;
    let res = open + pPr + markPara(body, { cs, ch }, meta) + '</w:p>';
    const f0 = (body.match(/<w:r(?:\s[^>]*)?>\s*<w:rPr>([\s\S]*?)<\/w:rPr>/) || [])[1] || '', keep = (f0.match(/<w:(?:rFonts|sz|szCs|color|lang)\b[^>]*\/>/g) || []).join(''), pk = (pPr.match(/<w:(?:spacing|jc)\b[^>]*\/>/g) || []).join('');
    for (const t of ops.after.sort((p, q) => (p.seq || 0) - (q.seq || 0)).map(e => e.ins)) { for (const line of t.split('\n')) { const id = nid++; nT++;
      res += `<w:p><w:pPr>${pk}<w:rPr><w:ins w:id="${nid++}" w:author="${XESC(opt.author)}" w:date="${date}"/></w:rPr></w:pPr><w:ins w:id="${id}" w:author="${XESC(opt.author)}" w:date="${date}"><w:r>${(b => b || keep ? `<w:rPr>${(keep.match(/<w:rFonts[^>]*>/) || [''])[0]}${b}${keep.replace(/<w:rFonts[^>]*>/, '')}</w:rPr>` : '')(/^Article \d+\.|^第.{1,4}條/.test(line) ? '<w:b/>' : '')}<w:t xml:space="preserve">${XT(line)}</w:t></w:r></w:ins></w:p>`; } }
    return res; });
  { let q = 1e6; doc = doc.replace(/<w:(?:ins|del)\b[^>]*>/g, t => t.replace(/w:id="\d+"/, () => `w:id="${++q}"`)); } // 修訂編號全文不重複
  cx = cx.replace(/<\/w:comments>\s*$/, comments.join('') + '</w:comments>');
  z.file('word/document.xml', doc); z.file('word/comments.xml', cx);
  if (!cf) {
    let rel = await z.file('word/_rels/document.xml.rels').async('string');
    if (!/comments\.xml"/.test(rel)) rel = rel.replace('</Relationships>', '<Relationship Id="rIdCR1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>');
    z.file('word/_rels/document.xml.rels', rel);
    let ct = await z.file('[Content_Types].xml').async('string');
    if (!/\/word\/comments\.xml/.test(ct)) ct = ct.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>');
    z.file('[Content_Types].xml', ct);
  }
  return { comments: nC, changes: nT, blob: await z.generateAsync({ type: typeof window !== 'undefined' ? 'blob' : 'nodebuffer', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' }) };
}

const API = { exportComments, exportReview, sentences, sentAt, partiesOf, applyEdits, readDocx, docxParas, textParas, structure, definitions, periods, review, classify, TYPE_NAME };
if (typeof module !== 'undefined' && module.exports) module.exports = API; else G.CR = API;
})(typeof window !== 'undefined' ? window : globalThis);
