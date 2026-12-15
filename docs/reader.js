/* 審閱閱讀器：契約全文為主，風險直接畫在句子上，右側（手機在段落下方）是 Word 式批註框。
   - 標註與建議修改都來自 engine.js（issues[].anchor / sug.edits）；渲染前會重新比對原文，比對不到就不畫。
   - 建議修改是固定範本（不呼叫任何模型），[__] 是要自行填入的地方。
   - 語言類別依 Adams《A Manual of Style for Contract Drafting》：義務 shall、禁止 shall not、裁量 may、條件 if/subject to…
   - 中文翻譯：送 Google 翻譯前先在手機上遮蔽公司名、地址、人名、Email、電話、帳號與定義詞，翻完再還原；遮蔽對照表不離開手機。 */
(function () {
  const SEVC = ['s0', 's1', 's2', 's3'];
  const sevI = s => ['高', '中', '低', '提示'].indexOf(s);
  const reEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const short = t => t.replace(/^[\d.()a-z]+[：:]\s*/i, '').replace(/^第\s*\d+\s*條[：:]?/, '');
  const LC = [
    ['pro', '禁止', /\b(shall not|must not|may not|will not)\b/gi],
    ['ob', '義務', /\b(shall|must|undertakes? to|agrees? to)\b/gi],
    ['dis', '裁量', /\b(may|is entitled to|are entitled to|is not required to)\b/gi],
    ['cond', '條件', /\b(provided,? however,?|provided that|subject to|on condition that|if|unless|in the event that)\b/gi],
    ['ovr', '凌駕', /\b(notwithstanding|except as (?:expressly )?provided|for the avoidance of doubt)\b/gi],
  ];
  const favTxt = (x, me) => { const f = x.sug && x.sug.fav; if (!f) return ''; if (!me) return `目前條文對 ${f} 有利`; return f === me ? `對我方（${me}）有利，對方可能要求修改` : `對 ${f} 有利、對我方不利，建議修改`; };
  const good = (x, me) => me && x.sug && x.sug.fav === me;

  /* ---------- 原文：逐字元算出樣式，再合併成 span（風險句、關鍵字、刪除、插入、用語、當事人、定義詞） ---------- */
  function layersFor(b, ctx) {
    const t = b.text, L = [], ins = [];
    for (const x of ctx.anchorBy[b.i] || []) L.push({ a: x.anchor.a, z: x.anchor.z, k: 'an', x });
    for (const x of ctx.byBlock[b.i] || []) for (const w of [...new Set((x.hits || []).filter(Boolean))]) { let i = -1; while ((i = t.indexOf(w, i + 1)) >= 0) L.push({ a: i, z: i + w.length, k: 'rk', x }); }
    if (ctx.red) for (const e of ctx.editsBy[b.i] || []) { if (e.after) continue; if (e.z > e.a && t.slice(e.a, e.z)) L.push({ a: e.a, z: e.z, k: 'del', x: e.x }); if (e.ins) ins.push({ at: e.z, t: e.ins, x: e.x }); }
    if (ctx.lc) for (const [k, lab, re] of LC) { re.lastIndex = 0; let m; while ((m = re.exec(t))) L.push({ a: m.index, z: m.index + m[0].length, k: 'lc', c: k, lab }); }
    for (const [re, k] of [[ctx.pre, 'pt'], [ctx.dre, 'dt']]) if (re) { re.lastIndex = 0; let m; while ((m = re.exec(t))) L.push({ a: m.index, z: m.index + m[0].length, k, w: m[0] }); }
    return { L, ins };
  }
  function paint(t, a, z, lay, ctx) {
    const cuts = new Set([a, z]); for (const l of lay.L) { if (l.a > a && l.a < z) cuts.add(l.a); if (l.z > a && l.z < z) cuts.add(l.z); }
    for (const n of lay.ins) if (n.at >= a && n.at <= z) cuts.add(n.at);
    const cs = [...cuts].sort((p, q) => p - q); let o = '';
    const insAt = p => lay.ins.filter(n => n.at === p && !n.done && (p < z || p === z)).map(n => { n.done = 1; return `<ins class="sg" data-rk="${n.x.id}">${esc(n.t)}</ins>`; }).join('');
    for (let k = 0; k < cs.length - 1; k++) { const p = cs[k], q = cs[k + 1];
      o += insAt(p);
      const act = lay.L.filter(l => l.a <= p && l.z >= q && l.z > l.a);
      const an = act.filter(l => l.k === 'an'), rk = act.filter(l => l.k === 'rk'), del = act.find(l => l.k === 'del'), lc = act.find(l => l.k === 'lc'), pt = act.find(l => l.k === 'pt'), dt = act.find(l => l.k === 'dt');
      const cls = [];
      let note = '';
      const top = [...an, ...rk].sort((u, v) => sevI(u.x.sev) - sevI(v.x.sev))[0];
      if (an.length) cls.push('an', good(top.x, ctx.me) ? 'g' : SEVC[sevI(top.x.sev)]);
      if (rk.length) { const r0 = rk.sort((u, v) => sevI(u.x.sev) - sevI(v.x.sev))[0]; cls.push('rk', good(r0.x, ctx.me) ? 'good' : SEVC[sevI(r0.x.sev)]);
        if (!ctx.noted.has(r0.x.id) && r0.a === p) { ctx.noted.add(r0.x.id); note = `<i class="nt">${good(r0.x, ctx.me) ? '✓ 有利' : '⚠'} ${esc(short(r0.x.title)).slice(0, 26)}</i>`; } }
      if (del) cls.push('dl');
      if (lc) cls.push('lg', lc.c); if (pt) cls.push('pt', 'p' + ctx.ps.indexOf(pt.w)); if (dt && !pt) cls.push('dt');
      const anchorStart = an.filter(l => l.a === p).map(l => `<sup class="cn ${good(l.x, ctx.me) ? 'g' : SEVC[sevI(l.x.sev)]}" data-rk="${l.x.id}">${ctx.num[l.x.id]}</sup>`).join('');
      const txt = esc(t.slice(p, q));
      const attrs = (top ? ` data-rk="${top.x.id}"` : '') + (lc ? ` data-l="${lc.lab}"` : '') + (dt && !pt ? ` data-def="${esc(dt.w)}"` : '');
      o += anchorStart + (cls.length ? `<span class="${cls.join(' ')}"${attrs}>${note}${txt}</span>` : txt);
    }
    o += insAt(z);
    return o;
  }
  const sentences = t => CR.sentences(t);
  const zhUseful = (zh, src) => zh && /[\u4e00-\u9fff]/.test(zh) && zh.trim() !== src.trim();
  const needZh = src => /[a-z]{3,}/i.test(src) && !/^[\s_\d.()\-–—\[\]]*$/.test(src);
  const zhLine = (key, zh, src, failed) => true ? '' : !needZh(src) ? '' : zh ? (zhUseful(zh, src) ? `<span class="zh" data-zk="${key}">${esc(zh)}</span>` : '') : `<span class="zh wait${failed ? ' fail' : ''}" data-zk="${key}"${failed ? ' data-act="zhretry"' : ''}>${failed ? '翻譯失敗，點此重試' : '翻譯載入中…'}</span>`;

  /* ---------- 批註框（像 Word 右側的批註） ---------- */
  function redHtml(x, r) {
    const out = [];
    for (const e of (x.sug && x.sug.edits) || []) { const b = r.blocks[e.i];
      if (e.after) { out.push(`<div class="rl"><span class="rf">新增條款</span>${e.ins.split('\n').map(l => `<ins>${esc(l)}</ins>`).join('<br>')}</div>`); continue; }
      const t = b.text, a0 = Math.max(0, t.lastIndexOf(' ', Math.max(0, e.a - 38))), z0 = Math.min(t.length, (t.indexOf(' ', e.z + 30) + 1 || t.length + 1) - 1);
      out.push(`<div class="rl"><span class="rf">${esc(b.ref || '')}</span>${a0 > 0 ? '…' : ''}${esc(t.slice(a0, e.a))}${e.z > e.a ? `<del>${esc(t.slice(e.a, e.z))}</del>` : ''}${e.ins ? `<ins>${esc(e.ins)}</ins>` : ''}${esc(t.slice(e.z, z0))}${z0 < t.length ? '…' : ''}</div>`); }
    return out.join('');
  }
  function balloon(x, r, c, st) {
    const g = good(x, c.me), sev = g ? 'g' : SEVC[sevI(x.sev)], f = favTxt(x, c.me), s = x.sug || {};
    const open = c.open.has(x.id);
    return `<div class="cm ${sev} ${st[x.id] ? 'done' : ''} ${open ? 'open' : ''}" id="cm-${x.id}" data-cm="${x.id}">
      <div class="ch"><span class="cn ${sev}">${c.num[x.id]}</span><b>${esc(x.title)}</b><span class="pill sev ${g ? 'good' : SEVC[sevI(x.sev)]}">${g ? '有利' : x.sev}</span></div>
      <div class="cz">${esc(s.zh || '')}</div>
      <div class="cx">
        <div class="cr"><em>風險</em>${esc(x.detail)}</div>
        ${f ? `<div class="cr"><em>立場</em>${esc(f)}</div>` : ''}
        ${s.why ? `<div class="cr"><em>為什麼</em>${esc(s.why)}</div>` : ''}
        ${s.edits && s.edits.length ? `<div class="cr"><em>建議修改</em></div>${redHtml(x, r)}` : ''}
        ${(s.alt || []).map(a => `<div class="alt">替代方案：${esc(a)}</div>`).join('')}
        <div class="src2">依據：${esc(x.src)}${s.edits && s.edits.length ? '；建議文字為本工具固定範本，[__] 請自行填入。' : ''}</div>
        <div class="ca">${s.edits && s.edits.some(e => e.ins) ? `<button data-cp="${x.id}">複製建議文字</button>` : ''}${(x.fix || []).length ? `<button data-fix="${x.id}">課程範本</button>` : ''}${x.where.filter(i => i !== (x.anchor || {}).i).slice(0, 3).map(i => `<button data-jump="${i}">看 ${esc(r.blocks[i].ref || '相關段落')}</button>`).join('')}<button class="st ${st[x.id] || ''}" data-st2="${x.id}">${st[x.id] === 'done' ? '✓ 已處理' : st[x.id] === 'na' ? '不適用' : '標記已處理'}</button></div>
      </div><button class="cmore" data-cmt="${x.id}">${open ? '收合' : '展開：風險、立場、紅線修改'}</button></div>`;
  }
  /* ---------- 遮蔽＋翻譯 ---------- */
  const SECRET = [
    ['公司名', /\bPT\.?\s+(?:[A-Z][A-Za-z]+\s?){1,5}|(?:[A-Z][A-Za-z0-9&'’.-]*\s+){1,6}(?:Co\.,?\s*Ltd\.?|Company Limited|Pte\.?\s*Ltd\.?|Sdn\.?\s*Bhd\.?|Limited|Ltd\.?|Inc\.|LLC|Corporation|Corp\.|GmbH|S\.A\.|B\.V\.|PLC|Tbk\.?)/g],
    ['地址', /(?<=\b(?:incorporated in|located at|registered (?:office|address) at|principal (?:office|place of business) at|residing at|address(?: is|:)?)\s)[^()“"]{8,160}?(?=\s*\(|\s*[,;]?\s*(?:and|hereinafter)\b|[;“"]|$)/gi],
    ['Email', /[\w.+-]+@[\w-]+\.[\w.-]+/g],
    ['網址', /\bhttps?:\/\/\S+|\bwww\.\S+/g],
    ['電話', /\+?\d[\d ()-]{7,}\d/g],
    ['人名', /\b(?:Mr|Ms|Mrs|Dr)\.?\s+[A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,2}|(?<=\b(?:Name|Attn|Attention|By)\s*[:：]\s*)[A-Z][A-Za-z.]+(?:\s+[A-Z][A-Za-z.]+){0,3}/g],
    ['帳號', /\b\d{8,}\b/g],
  ];
  function mask(text, ctx) {
    const map = ctx.mask.map, rev = ctx.mask.rev; let t = text;
    const put = (kind, s) => { s = s.trim(); if (!s) return s; if (!rev[s]) { const k = '⟦' + kind[0] + (Object.keys(map).length + 1) + '⟧'; map[k] = s; rev[s] = k; ctx.mask.count[kind] = (ctx.mask.count[kind] || 0) + 1 } return rev[s] };
    for (const s of ctx.mask.extra) if (s && t.includes(s)) t = t.split(s).join(put('公司名', s));
    for (const s of ctx.mask.extra) { const w = s.split(/\s+/)[0].replace(/[.,]$/, ''); if (t.length < 70 && w.length >= 3 && t.includes(w) && !/⟦/.test(t.replace(w, ''))) { t = put('公司名', t); continue; } if (w.length >= 3 && /[A-Z]/.test(w) && !/^(?:PT|The|THE|Co|Ltd)$/.test(w)) t = t.replace(new RegExp('(?<![A-Za-z⟦])' + reEsc(w) + '(?![A-Za-z])', 'g'), m => put('公司名', m)); }
    for (const [kind, re] of SECRET) { re.lastIndex = 0; t = t.replace(re, m => (/⟦/.test(m) ? m : put(kind, m))) }
    for (const d of ctx.terms) t = t.replace(new RegExp('(?<![A-Za-z⟦])' + reEsc(d) + '(?![A-Za-z])', 'g'), () => { const k = ctx.mask.term[d] || (ctx.mask.term[d] = '⟦D' + Object.keys(ctx.mask.term).length + '⟧'); return k });
    return t;
  }
  function unmask(z, ctx) {
    for (const [k, v] of Object.entries(ctx.mask.map)) z = z.split(k).join(v);
    for (const [d, k] of Object.entries(ctx.mask.term)) z = z.split(k).join(d);
    return z.replace(/⟦\s*([A-Z]\d+)\s*⟧/g, (m) => m);
  }
  async function gt(arr) {
    throw new Error('cloud translation disabled');  // 契約文字一律不外送
    const qs = arr.map(s => 'q=' + encodeURIComponent(s)).join('&');
    const r = await fetch('https://clients5.google.com/translate_a/t?client=dict-chrome-ex&sl=en&tl=zh-TW&' + qs); if (!r.ok) throw new Error(r.status);
    const d = await r.json(); const out = d.map(x => Array.isArray(x) ? x[0] : x);
    if (out.length !== arr.length) throw new Error('len'); return out.map(s => String(s).replace(/\s+/g, ' ').trim());
  }

  /* ---------- 畫面 ---------- */
  let CTX = null;
  function ctxOf() {
    if (CTX && CTX.doc === DOC) return CTX;
    const r = DOC.r, ps = r.parties || [];
    const byBlock = {}, anchorBy = {}, editsBy = {}, num = {};
    r.issues.forEach(x => { x.where.forEach(i => (byBlock[i] = byBlock[i] || []).push(x)); if (x.anchor) (anchorBy[x.anchor.i] = anchorBy[x.anchor.i] || []).push(x);
      ((x.sug && x.sug.edits) || []).forEach(e => (editsBy[e.i] = editsBy[e.i] || []).push(Object.assign({ x }, e))); });
    // 批註編號依原文順序
    [...r.issues].sort((p, q) => ((p.anchor || {}).i ?? 1e9) - ((q.anchor || {}).i ?? 1e9) || ((p.anchor || {}).a || 0) - ((q.anchor || {}).a || 0)).forEach((x, k) => num[x.id] = k + 1);
    const terms = Object.keys(r.defs).filter(t => t.length > 1).sort((a, b) => b.length - a.length);
    const others = terms.filter(t => !ps.includes(t));
    const pb = r.blocks.slice(0, 8).find(b => /by and between|between/i.test(b.text));
    const extra = [];
    if (pb) for (const m of pb.text.matchAll(/(?:between|and)\s+([^(“"]{4,90}?),\s*(?:a company|incorporated|with|having|located|organized|established|registered)/gi)) extra.push(m[1].replace(/^(?:between|and)\s+/i, '').trim());
    CTX = { doc: DOC, ps, byBlock, anchorBy, editsBy, num, terms, me: LS.get('me:' + DOC.id, null), open: new Set(),
      pre: ps.length ? new RegExp('(?<![A-Za-z])(' + ps.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      dre: others.length ? new RegExp('(?<![A-Za-z])(' + others.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      zh: LS.get('zh:' + DOC.id, {}), mask: { map: {}, rev: {}, term: {}, count: {}, extra }, noted: new Set() };
    return CTX;
  }
  T.rev = () => {
    const r = DOC.r, c = ctxOf(); c.noted = new Set();
    const st = LS.get('st:' + DOC.id, {});
    const showZh = LS.get('zhon', true); c.lc = LS.get('lcon', false); c.red = LS.get('redon', true); const showCm = LS.get('cmon', true);
    let h = '';
    for (const b of r.blocks) {
      const cms = showCm ? (c.anchorBy[b.i] || []).slice().sort((p, q) => c.num[p.id] - c.num[q.id]) : [];
      const side = cms.length ? `<div class="mg">${cms.map(x => balloon(x, r, c, st)).join('')}</div>` : '<div class="mg"></div>';
      const after = c.red ? (c.editsBy[b.i] || []).filter(e => e.after) : [];
      const afterH = after.map(e => `<div class="rc"><span class="ref"></span><div class="rb newp">${e.ins.split('\n').map(l => `<ins class="sg" data-rk="${e.x.id}">${esc(l)}</ins>`).join('<br>')}</div><div class="mg"></div></div>`).join('');
      if (b.kind === 'head') { h += `<div class="rc hd" id="b${b.i}"><span class="ref"></span><div class="rb"><div class="rh"><span class="n">${b.art != null ? 'Article ' + b.art : ''}</span>${esc(b.art != null ? b.title || b.text : b.text)}${showZh && zhUseful(c.zh[b.i + ':0'], b.title || b.text) ? `<small>${esc(c.zh[b.i + ':0'])}</small>` : ''}</div></div>${side}</div>${afterH}`; continue; }
      const lay = layersFor(b, c), S = sentences(b.text);
      let body = '';
      S.forEach(([a, z], k) => { const zh = c.zh[b.i + ':' + k];
        body += `<span class="sn">${paint(b.text, a, z, lay, c)}</span>${showZh ? zhLine(b.i + ':' + k, zh, b.text.slice(a, z), c.failed) : ' '}` });
      h += `<div class="rc ${c.lc ? '' : 'nolc'} ${b.joinPrev ? 'jp' : ''}" id="b${b.i}"><span class="ref">${esc(b.label || '')}</span><div class="rb">${body}</div>${side}</div>${afterH}`;
    }
    const nOpen = r.issues.filter(x => !st[x.id]).length;
    const me = c.me;
    return `<div class="rvbar">
      <div class="rvme">${c.ps.length ? `我方：${c.ps.map(p => `<button data-me="${p}" class="${me === p ? 'on' : ''}">${esc(p)}</button>`).join('')}` : ''}</div>
      <div class="rvtg"><button data-act="cm" class="${showCm ? 'on' : ''}">批註</button><button data-act="red" class="${c.red ? 'on' : ''}">紅線</button><button data-act="zh" class="${showZh ? 'on' : ''}">中文</button><button data-act="lc" class="${c.lc ? 'on' : ''}">用語</button></div></div>
      <button class="rvnext" data-act="next">下一則 ↓</button>
      <div class="rvleg"><span class="an s0">高風險句</span><span class="an s1">中</span><span class="an s2">低</span><span class="an g">對我方有利</span><span><del class="dl">刪除</del> <ins class="sg">建議新增</ins></span><span>共 ${r.issues.length} 則・未處理 ${nOpen}</span></div>
      ${!me && c.ps.length ? `<div class="rvtip">先選「我方」是哪一方：批註會說明每條對我方有利或不利。</div>` : ''}
      <div class="rdoc ${showCm ? 'withm' : ''}">${h}</div>
      <div class="src">${showZh ? `中文由 Google 翻譯產生（翻的是原文，不含紅線修改），送出前已在本機遮蔽：${Object.entries(c.mask.count).map(([k, v]) => k + ' ' + v).join('、') || '（尚未翻譯）'}；定義詞保留英文。<button class="lnk" data-act="sent">看實際送出的文字</button><br>` : ''}風險與建議修改由規則比對原文產生（固定範本，不用 AI 生成），可能漏抓或誤報，以原文與律師判斷為準。</div>`;
  };
  async function translate() {
    return;  // 暫停：改為本機翻譯前，不送任何文字出去
    if (!LS.get('zhon', true) || TAB !== 'rev') return;
    const c = ctxOf(), r = DOC.r, todo = [];
    c.failed = false; c.fail = 0;
    for (const b of r.blocks) { const S = b.kind === 'head' ? [[0, b.text.length]] : sentences(b.text); S.forEach(([a, z], k) => { if (!c.zh[b.i + ':' + k] && needZh(b.kind === 'head' ? (b.title || b.text) : b.text.slice(a, z))) todo.push([b.i + ':' + k, (b.kind === 'head' ? (b.title || b.text) : b.text.slice(a, z))]) }) }
    if (!todo.length) return;
    c.sent = c.sent || [];
    for (let i = 0; i < todo.length; i += 12) {
      const ch = todo.slice(i, i + 12); const m = ch.map(([, s]) => mask(s, c)); c.sent.push(...m);
      try { const z = await gt(m); ch.forEach(([k, src], j) => { const v = unmask(z[j], c); c.zh[k] = v; const el = document.querySelector(`[data-zk="${k}"]`); if (el) { if (zhUseful(v, src)) { el.textContent = v; el.classList.remove('wait', 'fail') } else el.remove() } }) }
      catch (e) { await new Promise(ok => setTimeout(ok, 1500)); i -= 12; if ((c.fail = (c.fail || 0) + 1) > 6) { c.failed = true; document.querySelectorAll('.zh.wait').forEach(el => { el.textContent = '翻譯失敗，點此重試'; el.classList.add('fail'); el.dataset.act = 'zhretry' }); toast('翻譯服務暫時連不上，可點「翻譯失敗」重試'); break } continue }
      LS.set('zh:' + DOC.id, c.zh);
    }
  }
  const fixNotes = () => requestAnimationFrame(() => { const d = document.querySelector('.rdoc'); if (!d) return; const R = d.getBoundingClientRect();
    document.querySelectorAll('.rk .nt').forEach(n => { n.style.left = '0px'; const r = n.getBoundingClientRect(); if (r.right > R.right - 6) n.style.left = Math.max(R.left + 4 - r.left, R.right - 6 - r.right) + 'px'; }); });
  const rerender = () => { const y = scrollY; $('#tab').innerHTML = T.rev(); bind(); scrollTo(0, y); fixNotes() };
  function focusIssue(id, from) {
    const c = ctxOf(); const cm = document.getElementById('cm-' + id);
    if (cm) { if (!c.open.has(id)) { c.open.add(id); cm.outerHTML = balloon(DOC.r.issues.find(y => y.id === id), DOC.r, c, LS.get('st:' + DOC.id, {})); }
      const el = document.getElementById('cm-' + id); if (from !== 'cm') el.scrollIntoView({ behavior: 'smooth', block: 'center' }); el.classList.remove('flash'); void el.offsetWidth; el.classList.add('flash'); }
    else card(id);
    document.querySelectorAll('.an.hot').forEach(e => e.classList.remove('hot'));
    document.querySelectorAll(`.an[data-rk="${id}"]`).forEach(e => e.classList.add('hot'));
  }
  function card(id) {
    const r = DOC.r, c = ctxOf(), x = r.issues.find(y => y.id === id); if (!x) return;
    c.num = c.num || {}; sheet(`<div class="ic">${balloon(x, r, Object.assign({}, c, { open: new Set([id]) }), LS.get('st:' + DOC.id, {}))}${x.anchor ? `<div class="a"><button data-jump="${x.anchor.i}">看原文 ${esc(r.blocks[x.anchor.i].ref || '')}</button></div>` : ''}</div>`);
  }
  // 事件
  document.addEventListener('click', async e => {
    const t = e.target.closest('[data-act="zhretry"],[data-cmt],[data-st2],[data-cp],[data-rk],[data-cm],[data-me],[data-act="zh"],[data-act="lc"],[data-act="red"],[data-act="cm"],[data-act="next"],[data-act="sent"]'); if (!t) return;
    if (e.target.closest('[data-jump],[data-fix]')) return;
    const d = t.dataset; e.stopPropagation();
    const c = DOC && ctxOf();
    if (d.act === 'zhretry') { document.querySelectorAll('.zh.fail').forEach(el => { el.textContent = '翻譯載入中…'; el.classList.remove('fail'); delete el.dataset.act }); translate(); }
    else if (d.cmt) { const id = d.cmt; c.open.has(id) ? c.open.delete(id) : c.open.add(id); const el = document.getElementById('cm-' + id); if (el) el.outerHTML = balloon(DOC.r.issues.find(y => y.id === id), DOC.r, c, LS.get('st:' + DOC.id, {})); }
    else if (d.st2) { const st = LS.get('st:' + DOC.id, {}); st[d.st2] = !st[d.st2] ? 'done' : st[d.st2] === 'done' ? 'na' : undefined; if (!st[d.st2]) delete st[d.st2]; LS.set('st:' + DOC.id, st); const el = document.getElementById('cm-' + d.st2); if (el) el.outerHTML = balloon(DOC.r.issues.find(y => y.id === d.st2), DOC.r, c, st); else card(d.st2); }
    else if (d.cp) { const x = DOC.r.issues.find(y => y.id === d.cp); const txt = x.sug.edits.filter(e2 => e2.ins).map(e2 => e2.ins.trim()).join('\n\n'); try { await navigator.clipboard.writeText(txt); toast('已複製建議文字') } catch (_) { toast('無法複製') } }
    else if (d.rk) focusIssue(d.rk, 'doc');
    else if (d.cm) focusIssue(d.cm, 'cm');
    else if (d.me) { const k = 'me:' + DOC.id; LS.set(k, LS.get(k, null) === d.me ? null : d.me); CTX.me = LS.get(k, null); rerender() }
    else if (d.act === 'zh') { LS.set('zhon', !LS.get('zhon', true)); rerender(); translate() }
    else if (d.act === 'lc') { LS.set('lcon', !LS.get('lcon', false)); rerender() }
    else if (d.act === 'red') { LS.set('redon', !LS.get('redon', true)); rerender() }
    else if (d.act === 'cm') { LS.set('cmon', !LS.get('cmon', true)); rerender() }
    else if (d.act === 'sent') { sheet(`<h3>實際送到 Google 翻譯的文字</h3><p class="sp">⟦公/地/E/電/人/帳…⟧ 是遮蔽記號，原文只留在這支手機上；⟦D…⟧ 是定義詞。</p><div class="lc"><div class="x">${esc((c.sent || []).join('\n\n')) || '尚未送出任何文字'}</div></div>`) }
    else if (d.act === 'next') { const els = [...document.querySelectorAll('.cm:not(.done)')]; const y = innerHeight * 0.3; const n = els.find(el => el.getBoundingClientRect().top > y + 4); if (n) { n.scrollIntoView({ behavior: 'smooth', block: 'center' }); n.classList.remove('flash'); void n.offsetWidth; n.classList.add('flash') } else toast('已經是最後一則') }
  }, true);
  window.RV = { fixNotes, translate, card, focus: focusIssue, mask: (t) => mask(t, ctxOf()), reset: () => { CTX = null } };
})();
