/* 審閱閱讀器 v3：版面安靜為原則。
   - 預設只顯示契約原文、淡色風險底色與小號碼；點號碼才看批註（一次只開一則）。
   - 手機：底部「‹ 3/48 ›」導覽列＋點開的批註卡（抽屜）；寬螢幕：右側 Word 式批註欄（收合成一行，點開一則）。
   - 標註與建議修改都來自 engine.js（issues[].anchor / sug.edits）；建議修改是固定範本，[__] 是要自行填入的地方。
   - 法條只顯示 laws.js 裡逐字核對過的條文（點法條看全文與出處）。
   - 中文對照：在這台裝置上用本機翻譯模型（mt-worker.js）；只下載模型檔，契約文字不會送到任何伺服器。 */
(function () {
  const SEVC = ['s0', 's1', 's2', 's3'];
  const sevI = s => ['高', '中', '低', '提示'].indexOf(s);
  const reEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const LC = [
    ['pro', '禁止', /\b(shall not|must not|may not|will not)\b/gi],
    ['ob', '義務', /\b(shall|must|undertakes? to|agrees? to)\b/gi],
    ['dis', '裁量', /\b(may|is entitled to|are entitled to|is not required to)\b/gi],
    ['cond', '條件', /\b(provided,? however,?|provided that|subject to|on condition that|if|unless|in the event that)\b/gi],
    ['ovr', '凌駕', /\b(notwithstanding|except as (?:expressly )?provided|for the avoidance of doubt)\b/gi],
  ];
  const favTxt = (x, me) => { const f = x.sug && x.sug.fav; if (!f) return ''; if (!me) return `目前條文對 ${f} 有利`; return f === me ? `對我方（${me}）有利，對方可能要求修改` : `對 ${f} 有利、對我方不利，建議修改`; };
  const good = (x, me) => me && x.sug && x.sug.fav === me;
  const sevCls = (x, me) => good(x, me) ? 'g' : SEVC[sevI(x.sev)];
  const isWide = () => innerWidth >= 1000;
  const LAWS = () => window.LAWS || {};
  const lawName = k => { const l = LAWS()[k]; return l ? (/^\w/.test(l.law) ? l.law + ' ' + l.art : l.law + l.art) : ''; };

  /* ---------- 原文：逐字元算出樣式，再合併成 span ---------- */
  function layersFor(b, ctx) {
    const t = b.text, L = [], ins = [];
    for (const x of ctx.anchorBy[b.i] || []) L.push({ a: x.anchor.a, z: x.anchor.z, k: 'an', x });
    if (ctx.red) for (const e of ctx.editsBy[b.i] || []) { if (e.after) continue; if (e.z > e.a && t.slice(e.a, e.z)) L.push({ a: e.a, z: e.z, k: 'del', x: e.x }); if (e.ins) ins.push({ at: e.z, t: e.ins, x: e.x }); }
    if (ctx.lc) { for (const [k, lab, re] of LC) { re.lastIndex = 0; let m; while ((m = re.exec(t))) L.push({ a: m.index, z: m.index + m[0].length, k: 'lc', c: k, lab }); }
      for (const [re, k] of [[ctx.pre, 'pt'], [ctx.dre, 'dt']]) if (re) { re.lastIndex = 0; let m; while ((m = re.exec(t))) L.push({ a: m.index, z: m.index + m[0].length, k, w: m[0] }); } }
    return { L, ins };
  }
  function paint(t, a, z, lay, ctx) {
    const cuts = new Set([a, z]); for (const l of lay.L) { if (l.a > a && l.a < z) cuts.add(l.a); if (l.z > a && l.z < z) cuts.add(l.z); }
    for (const n of lay.ins) if (n.at >= a && n.at <= z) cuts.add(n.at);
    const cs = [...cuts].sort((p, q) => p - q); let o = '';
    const insAt = p => lay.ins.filter(n => n.at === p && !n.done).map(n => { n.done = 1; return `<ins class="sg" data-rk="${n.x.id}">${esc(n.t)}</ins>`; }).join('');
    for (let k = 0; k < cs.length - 1; k++) { const p = cs[k], q = cs[k + 1];
      o += insAt(p);
      const act = lay.L.filter(l => l.a <= p && l.z >= q && l.z > l.a);
      const an = act.filter(l => l.k === 'an').sort((u, v) => sevI(u.x.sev) - sevI(v.x.sev)), del = act.find(l => l.k === 'del'), lc = act.find(l => l.k === 'lc'), pt = act.find(l => l.k === 'pt'), dt = act.find(l => l.k === 'dt');
      const cls = [];
      if (an.length) cls.push('an', sevCls(an[0].x, ctx.me));
      if (del) cls.push('dl');
      if (lc) cls.push('lg', lc.c); if (pt) cls.push('pt', 'p' + ctx.ps.indexOf(pt.w)); if (dt && !pt) cls.push('dt');
      const marks = act.filter(l => l.k === 'an' && l.a === p).map(l => `<sup class="cn ${sevCls(l.x, ctx.me)}" data-rk="${l.x.id}">${ctx.num[l.x.id]}</sup>`).join('');
      const attrs = (an.length ? ` data-rk="${an[0].x.id}"` : '') + (lc ? ` data-l="${lc.lab}"` : '') + (dt && !pt ? ` data-def="${esc(dt.w)}"` : '');
      o += marks + (cls.length ? `<span class="${cls.join(' ')}"${attrs}>${esc(t.slice(p, q))}</span>` : esc(t.slice(p, q)));
    }
    return o + insAt(z);
  }

  /* ---------- 批註卡 ---------- */
  function redHtml(x, r) {
    const out = [];
    for (const e of (x.sug && x.sug.edits) || []) { const b = r.blocks[e.i];
      if (e.after) { out.push(`<div class="rl"><span class="rf">新增條文</span>${e.ins.split('\n').map(l => `<ins>${esc(l)}</ins>`).join('<br>')}</div>`); continue; }
      const t = b.text, zh = /[一-鿿]/.test(t);
      const a0 = zh ? Math.max(0, e.a - 40) : Math.max(0, t.lastIndexOf(' ', Math.max(0, e.a - 38))), z0 = zh ? Math.min(t.length, e.z + 20) : Math.min(t.length, (t.indexOf(' ', e.z + 30) + 1 || t.length + 1) - 1);
      out.push(`<div class="rl"><span class="rf">${esc(b.ref || '')}</span>${a0 > 0 ? '…' : ''}${esc(t.slice(a0, e.a))}${e.z > e.a ? `<del>${esc(t.slice(e.a, e.z))}</del>` : ''}${e.ins ? `<ins>${esc(e.ins)}</ins>` : ''}${esc(t.slice(e.z, z0))}${z0 < t.length ? '…' : ''}</div>`); }
    return out.join('');
  }
  function cardHtml(x, r, c, st, open) {
    const sev = sevCls(x, c.me), f = favTxt(x, c.me), s = x.sug || {}, g = good(x, c.me);
    const head = `<div class="ch"><span class="cn ${sev}">${c.num[x.id]}</span><b>${esc(x.title)}</b><span class="pill sev ${g ? 'good' : SEVC[sevI(x.sev)]}">${g ? '有利' : x.sev}</span></div>`;
    if (!open) return `<div class="cm ${sev} ${st[x.id] ? 'done' : ''}" id="cm-${x.id}" data-cm="${x.id}">${head}${s.zh ? `<div class="cz">${esc(s.zh)}</div>` : ''}</div>`;
    const laws = (x.laws || []).filter(k => LAWS()[k]);
    return `<div class="cm open ${sev} ${st[x.id] ? 'done' : ''}" id="cm-${x.id}" data-cm="${x.id}">${head}
      <div class="cr"><em>風險</em>${esc(x.detail)}</div>
      ${f ? `<div class="cr"><em>立場</em>${esc(f)}</div>` : ''}
      ${s.why ? `<div class="cr"><em>為什麼要改</em>${esc(s.why)}</div>` : ''}
      ${s.edits && s.edits.length ? `<div class="cr"><em>建議修改</em><span class="lg2"><del>刪除</del> <ins>新增</ins></span></div>${redHtml(x, r)}` : ''}
      ${s.zh ? `<div class="cr"><em>說明</em>${esc(s.zh)}</div>` : ''}
      ${(s.alt || []).map(a => `<div class="alt">替代方案：${esc(a)}</div>`).join('')}
      ${laws.length ? `<div class="cr"><em>法條</em>${laws.map(k => `<button class="lawc" data-law="${k}">${esc(lawName(k))}</button>`).join('')}</div>` : ''}
      <div class="src2">依據：${esc(x.src)}${s.edits && s.edits.length ? '；建議文字為固定範本，[__] 請自行填入。' : ''}</div>
      <div class="ca">${s.edits && s.edits.some(e => e.ins) ? `<button data-cp="${x.id}">複製建議文字</button>` : ''}${(x.fix || []).length ? `<button data-fix="${x.id}">課程範本</button>` : ''}${x.where.filter(i => i !== (x.anchor || {}).i).slice(0, 3).map(i => `<button data-jump="${i}">看 ${esc(r.blocks[i].ref || '相關段落')}</button>`).join('')}<button class="st ${st[x.id] || ''}" data-st2="${x.id}">${st[x.id] === 'done' ? '✓ 已處理' : st[x.id] === 'na' ? '不適用' : '標記已處理'}</button></div></div>`;
  }

  /* ---------- 本機翻譯：契約文字不出這支手機 ---------- */
  const MT = { w: null, st: LS.get('mtok', false) ? 'idle' : 'off', pct: 0, cb: {}, n: 0, busy: false };
  function mtWorker() {
    if (MT.w) return MT.w;
    MT.w = new Worker('mt-worker.js', { type: 'module' });
    MT.w.onmessage = ({ data: d }) => {
      if (d.type === 'progress') { MT.st = 'loading'; MT.pct = d.total ? Math.round(d.loaded / d.total * 100) : 0; MT.mb = Math.round(d.total / 1e6); mtBar(); }
      else if (d.type === 'ready') { MT.st = 'ready'; mtBar(); }
      else if (d.type === 'error') { MT.st = 'error'; MT.err = d.msg; mtBar(); }
      else if (MT.cb[d.id]) { const f = MT.cb[d.id]; delete MT.cb[d.id]; f(d); }
    };
    MT.w.onerror = e => { MT.st = 'error'; MT.err = e.message || '無法啟動'; mtBar(); };
    return MT.w;
  }
  const mtRun = texts => new Promise(ok => { const id = ++MT.n; MT.cb[id] = ok; mtWorker().postMessage({ type: 'tr', id, texts }); });
  function mtBarHtml() {
    if (!LS.get('zhon', true)) return '';
    if (MT.st === 'off') return `<div class="mtbar"><b>中文對照</b>在這台裝置上翻譯，契約文字不會送出。第一次要下載翻譯模型約 115 MB（建議用 Wi-Fi），之後離線也能用。<button data-act="mtgo">下載並翻譯</button></div>`;
    if (MT.st === 'loading') return `<div class="mtbar">下載翻譯模型 ${MT.pct}%${MT.mb ? `（共 ${MT.mb} MB）` : ''}…只下載模型，契約文字不會送出。<i style="width:${MT.pct}%"></i></div>`;
    if (MT.st === 'error') return `<div class="mtbar bad">翻譯模型載入失敗（${esc(MT.err || '')}）。<button data-act="mtgo">重試</button></div>`;
    if (MT.left) return `<div class="mtbar thin">本機翻譯中，剩 ${MT.left} 句（先翻畫面上的段落）</div>`;
    return '';
  }
  const mtBar = () => { const el = document.getElementById('mtbar'); if (el) el.innerHTML = mtBarHtml(); };
  // 定義詞、公司名、全大寫用語先換成 X1、X2…（模型會原樣保留），翻完再換回英文原詞，避免 PRINCIPAL 被譯成「原則」
  const CO = /\bPT\.?\s+(?:[A-Z][A-Za-z]+\s?){1,4}|(?:[A-Z][A-Za-z0-9&'’.-]*\s+){1,6}(?:Co\.,?\s*Ltd\.?|Company Limited|Pte\.?\s*Ltd\.?|Sdn\.?\s*Bhd\.?|Limited|Ltd\.?|Inc\.|LLC|Corporation|Corp\.|GmbH|PLC|Tbk\.?)/g;
  function protect(s, c) {
    const map = []; const put = w => { const k = 'X' + (map.length + 1); map.push(w.trim()); return k + (/\s$/.test(w) ? ' ' : ''); };
    let t = s.replace(CO, put);
    if (c.protRe) t = t.replace(c.protRe, m => /^X\d+$/.test(m) ? m : put(m));
    t = t.replace(/\b[A-Z][A-Z-]{2,}(?:\s+[A-Z][A-Z-]{2,})*\b/g, m => /^(?:AND|THE|OR|OF|IN|TO|FOR|NOT|ANY|ALL|NO|BY|IS|BE|AS)$/.test(m) || /^X\d+$/.test(m) ? m : put(m));
    return { t, map };
  }
  const unprotect = (z, map) => z.replace(/X\s?(\d{1,2})/g, (m, n) => map[n - 1] != null ? ' ' + map[n - 1] + ' ' : m).replace(/\s+([，。；：、）」])/g, '$1').replace(/([（「])\s+/g, '$1').replace(/^\s+|\s+$/g, '').replace(/ {2,}/g, ' ');
  async function translate() {
    if (!LS.get('zhon', true) || TAB !== 'rev' || MT.st === 'off' || MT.busy) return;
    const c = ctxOf();
    MT.busy = true;
    try {
      for (;;) {
        if (CTX !== c || TAB !== 'rev' || !LS.get('zhon', true)) break;
        const wait = [...document.querySelectorAll('.zs.wait[data-zk]')];
        MT.left = wait.length; mtBar();
        if (!wait.length) break;
        const mid = innerHeight * 0.45;
        wait.sort((p, q) => Math.abs(p.getBoundingClientRect().top - mid) - Math.abs(q.getBoundingClientRect().top - mid));
        const pick = wait.slice(0, 3), keys = pick.map(el => el.dataset.zk), src = keys.map(k => c.src[k]);
        const pr = src.map(s => protect(s, c));
        const d = await mtRun(pr.map(p => p.t));
        if (d.type !== 'done') { pick.forEach(el => { el.textContent = '翻譯失敗，點此重試'; el.classList.remove('wait'); el.classList.add('fail'); el.dataset.act = 'zhretry'; }); break; }
        keys.forEach((k, j) => { const v = unprotect(d.out[j], pr[j].map); c.zh[k] = v; const el = document.querySelector(`[data-zk="${k}"]`); if (el) { if (zhUseful(v, src[j])) { el.textContent = v + ' '; el.classList.remove('wait'); } else el.remove(); } });
        LS.set('zh3:' + DOC.id, c.zh);
      }
    } finally { MT.busy = false; MT.left = 0; mtBar(); }
  }
  const sentences = t => CR.sentences(t);
  const zhUseful = (zh, src) => zh && /[一-鿿]/.test(zh) && zh.trim() !== src.trim();
  const needZh = src => /[a-z]{3,}/i.test(src) && !/[一-鿿]/.test(src) && !/^[\s_\d.()\-–—\[\]]*$/.test(src);

  /* ---------- 狀態 ---------- */
  let CTX = null;
  function ctxOf() {
    if (CTX && CTX.doc === DOC) return CTX;
    const r = DOC.r, ps = r.parties || [];
    const anchorBy = {}, editsBy = {}, num = {};
    r.issues.forEach(x => { if (x.anchor) (anchorBy[x.anchor.i] = anchorBy[x.anchor.i] || []).push(x);
      ((x.sug && x.sug.edits) || []).forEach(e => (editsBy[e.i] = editsBy[e.i] || []).push(Object.assign({ x }, e))); });
    const order = [...r.issues].sort((p, q) => ((p.anchor || {}).i ?? 1e9) - ((q.anchor || {}).i ?? 1e9) || ((p.anchor || {}).a || 0) - ((q.anchor || {}).a || 0));
    order.forEach((x, k) => num[x.id] = k + 1);
    const terms = Object.keys(r.defs).filter(t => t.length > 1).sort((a, b) => b.length - a.length);
    const others = terms.filter(t => !ps.includes(t));
    const prot = [...new Set([...ps, ...terms])].filter(t => /[A-Z]/.test(t)).sort((a, b) => b.length - a.length);
    CTX = { doc: DOC, ps, anchorBy, editsBy, num, order: order.map(x => x.id), terms, me: LS.get('me:' + DOC.id, null), cur: null, zp: new Set(), src: {},
      pre: ps.length ? new RegExp('(?<![A-Za-z])(' + ps.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      dre: others.length ? new RegExp('(?<![A-Za-z])(' + others.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      protRe: prot.length ? new RegExp('(?<![A-Za-z])(' + prot.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      zh: LS.get('zh3:' + DOC.id, {}) };
    return CTX;
  }

  /* ---------- 畫面 ---------- */
  T.rev = () => {
    const r = DOC.r, c = ctxOf();
    const st = LS.get('st:' + DOC.id, {});
    const zhAll = LS.get('zhon', true); c.lc = LS.get('lcon', false); c.red = LS.get('redon2', false);
    const wide = isWide();
    let h = '';
    for (const b of r.blocks) {
      const cms = wide ? (c.anchorBy[b.i] || []).slice().sort((p, q) => c.num[p.id] - c.num[q.id]) : [];
      const side = `<div class="mg">${cms.map(x => cardHtml(x, r, c, st, c.cur === x.id)).join('')}</div>`;
      const after = c.red ? (c.editsBy[b.i] || []).filter(e => e.after) : [];
      const afterH = after.map(e => `<div class="rc"><span class="ref"></span><div class="rb newp">${e.ins.split('\n').map(l => `<ins class="sg" data-rk="${e.x.id}">${esc(l)}</ins>`).join('<br>')}</div><div class="mg"></div></div>`).join('');
      const S = b.kind === 'head' ? [[0, b.text.length]] : sentences(b.text);
      const zhOn = zhAll !== c.zp.has(b.i);
      const canZh = S.some(([a, z]) => needZh(b.text.slice(a, z)));
      let zh = '';
      if (zhOn && canZh && !(MT.st === 'off' && !S.some((_, k) => c.zh[b.i + ':' + k]))) {
        zh = S.map(([a, z], k) => { const key = b.i + ':' + k, src = b.kind === 'head' ? (b.title || b.text) : b.text.slice(a, z); if (!needZh(src)) return ''; c.src[key] = src; const v = c.zh[key];
          return v ? (zhUseful(v, src) ? `<span class="zs">${esc(v)} </span>` : '') : MT.st === 'off' ? '' : `<span class="zs wait" data-zk="${key}">…</span>`; }).join('');
        zh = zh ? `<div class="zhp">${zh}</div>` : '';
      }
      const tg = canZh && MT.st !== 'off' ? `<button class="zt ${zhOn ? 'on' : ''}" data-zp="${b.i}" aria-label="中文對照">譯</button>` : '';
      if (b.kind === 'head') { h += `<div class="rc hd" id="b${b.i}"><span class="ref">${tg}</span><div class="rb"><div class="rh">${b.art != null ? `<span class="n">${/^第/.test(b.ref || '') ? '' : 'Article ' + b.art}</span>` : ''}${paint(b.title || b.text, 0, (b.title || b.text).length, { L: [], ins: [] }, c)}</div>${zh}</div>${side}</div>${afterH}`; continue; }
      const lay = layersFor(b, c);
      const body = S.map(([a, z]) => paint(b.text, a, z, lay, c)).join(' ');
      h += `<div class="rc ${c.lc ? '' : 'nolc'} ${b.joinPrev ? 'jp' : ''}" id="b${b.i}"><span class="ref"><span class="lb">${esc(b.label || '')}</span>${tg}</span><div class="rb"><div class="tx">${body}</div>${zh}</div>${side}</div>${afterH}`;
    }
    const cnt = [0, 0, 0, 0]; r.issues.forEach(x => cnt[sevI(x.sev)]++);
    const me = c.me;
    return `<div class="rvbar">
      ${c.ps.length ? `<button class="chip ${me ? 'on' : ''}" data-act="mesheet">${me ? '我方：' + esc(me) : '選擇我方'} ▾</button>` : '<span></span>'}
      <span class="rvsum">${r.issues.length} 則${cnt[0] ? `・<i class="d s0"></i>高 ${cnt[0]}` : ''}${cnt[1] ? `・<i class="d s1"></i>中 ${cnt[1]}` : ''}</span>
      <button class="chip" data-act="view">顯示 ▾</button></div>
      <div id="mtbar">${mtBarHtml()}</div>
      <div class="rdoc ${wide ? 'withm' : ''}">${h}</div>
      <div class="src">${zhAll ? '中文為本機機器翻譯，僅供閱讀參考（翻的是原文，不含建議修改）。<br>' : ''}風險與建議修改由規則比對原文產生（固定範本，不用 AI 生成），可能漏抓或誤報，以原文與律師判斷為準。</div>
      <div class="rvnav" id="rvnav">${navHtml()}</div>`;
  };
  function navHtml() {
    const c = CTX; if (!c || !DOC) return '';
    const ids = c.order, k = c.cur ? ids.indexOf(c.cur) : -1, x = k >= 0 ? DOC.r.issues.find(y => y.id === c.cur) : null;
    return `<button data-act="prev" aria-label="上一則">‹</button><button class="mid" data-act="${x ? 'opencur' : 'next'}">${x ? `<span class="cn ${sevCls(x, c.me)}">${c.num[x.id]}</span><b>${esc(x.title)}</b>` : `<b>從第 1 則開始看（共 ${ids.length} 則）</b>`}</button><button data-act="next" aria-label="下一則">›</button>`;
  }
  const rerender = () => { const y = scrollY; $('#tab').innerHTML = T.rev(); bind(); scrollTo(0, y); translate(); };
  function setCur(id, how) {
    const c = ctxOf(), prev = c.cur; c.cur = id;
    const st = LS.get('st:' + DOC.id, {}), r = DOC.r;
    document.querySelectorAll('.an.hot,.cn.hot').forEach(e => e.classList.remove('hot'));
    document.querySelectorAll(`.an[data-rk="${id}"],sup.cn[data-rk="${id}"]`).forEach(e => e.classList.add('hot'));
    if (isWide()) { for (const p of [prev, id]) { if (!p) continue; const el = document.getElementById('cm-' + p); const x = r.issues.find(y => y.id === p); if (el && x) el.outerHTML = cardHtml(x, r, c, st, p === id); } }
    const nav = document.getElementById('rvnav'); if (nav) nav.innerHTML = navHtml();
    const x = r.issues.find(y => y.id === id); if (!x) return;
    const tgt = document.querySelector(`sup.cn[data-rk="${id}"]`) || (x.anchor && document.getElementById('b' + x.anchor.i));
    if (how !== 'tap' && tgt) tgt.scrollIntoView({ behavior: 'smooth', block: 'center' });
    if (isWide()) { const el = document.getElementById('cm-' + id); if (el) { el.classList.remove('flash'); void el.offsetWidth; el.classList.add('flash'); } }
  }
  function openCard(id) {
    const r = DOC.r, c = ctxOf(), x = r.issues.find(y => y.id === id); if (!x) return;
    const k = c.order.indexOf(id);
    sheet(`<div class="ic">${cardHtml(x, r, c, LS.get('st:' + DOC.id, {}), true)}
      <div class="a"><button data-act="sprev" ${k <= 0 ? 'disabled' : ''}>‹ 上一則</button>${x.anchor ? `<button data-act="showsrc" data-i="${x.anchor.i}">看原文 ${esc(r.blocks[x.anchor.i].ref || '')}</button>` : ''}<button data-act="snext" ${k >= c.order.length - 1 ? 'disabled' : ''}>下一則 ›</button></div></div>`);
  }
  function lawSheet(k) {
    const l = LAWS()[k]; if (!l) return;
    sheet(`<h3>${esc(lawName(k))}</h3><div class="lawt">${esc(l.text).replace(/\n/g, '<br>')}</div><div class="sp">出處：<a href="${esc(l.url)}" target="_blank" rel="noopener">${/moj\.gov\.tw/.test(l.url) ? '全國法規資料庫' : 'Singapore Statutes Online'}</a>・2026-12-15 逐字核對。條文僅供參照，是否適用仍需依個案判斷。</div>`);
  }
  function viewSheet() {
    const zh = LS.get('zhon', true), red = LS.get('redon2', false), lc = LS.get('lcon', false);
    const row = (k, t, on, d) => `<button class="vrow" data-vset="${k}"><span><b>${t}</b><small>${d}</small></span><i class="sw ${on ? 'on' : ''}"></i></button>`;
    sheet(`<h3>顯示</h3><div class="card">${row('zhon', '中文對照', zh, '每段下方顯示本機翻譯；也可以點段落旁的「譯」單獨開關')}${row('redon2', '在原文顯示建議修改', red, '刪除線＋底線直接畫在條文裡（像 Word 追蹤修訂）')}${row('lcon', '用語標記', lc, '標出 shall／may／provided that 等用語，以及當事人與定義詞')}</div>`);
  }
  function meSheet() {
    const c = ctxOf();
    sheet(`<h3>我方是哪一方？</h3><div class="sp">選了之後，每則批註會說明對我方有利或不利。</div><div class="card">${c.ps.map(p => `<button class="vrow" data-me="${esc(p)}"><span><b>${esc(p)}</b></span><i class="rd ${c.me === p ? 'on' : ''}"></i></button>`).join('')}${c.me ? `<button class="vrow" data-me=""><span><b>不指定</b></span><i class="rd"></i></button>` : ''}</div>`);
  }

  /* ---------- 檢核表 ---------- */
  T.chk = () => {
    const r = DOC.r, cl = r.checklist || [], c = ctxOf();
    const n = { ok: 0, warn: 0, miss: 0, na: 0 }; cl.forEach(x => n[x.st]++);
    const ICON = { ok: '<i class="ckI ok">✓</i>', warn: '<i class="ckI warn">!</i>', miss: '<i class="ckI miss">✕</i>', na: '<i class="ckI na">–</i>' };
    const TX = { ok: '有，未發現問題', warn: '有，但有風險', miss: '缺少', na: '未見（此類契約不一定需要）' };
    const row = it => `<div class="ckr ${it.st}">${ICON[it.st]}<div class="ckb"><b>${esc(it.name)}</b><small>${TX[it.st]}${it.refs.length ? '・' + it.refs.filter(f => f.ref).map(f => `<button class="lnk" data-jump="${f.i}">${esc(f.ref)}</button>`).join(' ') : ''}</small>
      ${it.issues.length ? `<div class="cki">${it.issues.map(id => { const x = r.issues.find(y => y.id === id); return x ? `<button data-rk="${id}"><span class="cn ${sevCls(x, c.me)}">${c.num[id]}</span>${esc(x.title)}</button>` : ''; }).join('')}</div>` : ''}</div></div>`;
    return `<div class="sub">依「${esc(r.kindName)}」逐項檢查：<b class="okc">✓ ${n.ok}</b>・<b class="wnc">! ${n.warn}</b>・<b class="msc">✕ ${n.miss}</b>${n.na ? `・– ${n.na}` : ''}。點批註號碼看說明與改法。</div>
      ${r.twLaw ? `<div class="sub">準據法為中華民國法（或中文契約未另定準據法），已加做台灣法規檢查；引用的法條都附全文，可點開核對。</div>` : r.law ? `<div class="sub">準據法：${esc(r.law)}。</div>` : ''}
      <div class="card ck2">${cl.map(row).join('')}</div>
      <div class="src">檢核以關鍵字判斷條款是否存在，「有」不代表內容妥當；請搭配批註與原文確認。</div>`;
  };

  // 事件
  document.addEventListener('click', async e => {
    const t = e.target.closest('[data-act="zhretry"],[data-st2],[data-cp],[data-rk],[data-cm],[data-me],[data-zp],[data-law],[data-vset],[data-act="view"],[data-act="mesheet"],[data-act="prev"],[data-act="next"],[data-act="opencur"],[data-act="sprev"],[data-act="snext"],[data-act="showsrc"],[data-act="mtgo"]'); if (!t) return;
    if (e.target.closest('[data-jump],[data-fix]') && !t.matches('[data-jump],[data-fix]')) return;
    if (!DOC) return;
    const d = t.dataset; e.stopPropagation();
    const c = ctxOf();
    if (d.act === 'zhretry') { document.querySelectorAll('.zs.fail').forEach(el => { el.textContent = '…'; el.classList.remove('fail'); el.classList.add('wait'); delete el.dataset.act }); translate(); }
    else if (d.st2) { const st = LS.get('st:' + DOC.id, {}); st[d.st2] = !st[d.st2] ? 'done' : st[d.st2] === 'done' ? 'na' : undefined; if (!st[d.st2]) delete st[d.st2]; LS.set('st:' + DOC.id, st); const x = DOC.r.issues.find(y => y.id === d.st2); document.querySelectorAll('#cm-' + d.st2).forEach(el => { el.outerHTML = cardHtml(x, DOC.r, c, st, true); }); }
    else if (d.cp) { const x = DOC.r.issues.find(y => y.id === d.cp); const txt = x.sug.edits.filter(e2 => e2.ins).map(e2 => e2.ins.trim()).join('\n\n'); try { await navigator.clipboard.writeText(txt); toast('已複製建議文字') } catch (_) { toast('無法複製') } }
    else if (d.law) lawSheet(d.law);
    else if (d.rk) { const from = e.target.closest('#sheet') || TAB !== 'rev' ? 'nav' : 'tap'; if (TAB !== 'rev') { TAB = 'rev'; LS.set('tab2', TAB); render(); } closeSheet(); setCur(d.rk, from); if (!isWide()) setTimeout(() => openCard(d.rk), from === 'nav' ? 500 : 0); }
    else if (d.cm) { if (c.cur === d.cm) { c.cur = null; const x = DOC.r.issues.find(y => y.id === d.cm); const el = document.getElementById('cm-' + d.cm); if (el) el.outerHTML = cardHtml(x, DOC.r, c, LS.get('st:' + DOC.id, {}), false); document.querySelectorAll('.an.hot').forEach(e2 => e2.classList.remove('hot')); const nav = document.getElementById('rvnav'); if (nav) nav.innerHTML = navHtml(); } else setCur(d.cm, 'card'); }
    else if (d.me != null) { LS.set('me:' + DOC.id, d.me || null); c.me = d.me || null; closeSheet(); rerender(); }
    else if (d.zp) { const i = +d.zp; c.zp.has(i) ? c.zp.delete(i) : c.zp.add(i); if (MT.st === 'off' && LS.get('zhon', true) === c.zp.has(i)) { /* 關閉 */ } rerender(); if (MT.st === 'off' && (LS.get('zhon', true) !== c.zp.has(i))) toast('先在上方「下載並翻譯」下載本機翻譯模型'); }
    else if (d.vset) { LS.set(d.vset, !LS.get(d.vset, d.vset === 'zhon')); viewSheet(); rerender(); }
    else if (d.act === 'view') viewSheet();
    else if (d.act === 'mesheet') meSheet();
    else if (d.act === 'mtgo') { LS.set('mtok', true); MT.st = 'loading'; MT.pct = 0; mtBar(); mtWorker().postMessage({ type: 'load' }); rerender(); }
    else if (d.act === 'prev' || d.act === 'next' || d.act === 'sprev' || d.act === 'snext') {
      const ids = c.order; let k = c.cur ? ids.indexOf(c.cur) : -1; k += /prev/.test(d.act) ? -1 : 1; if (k < 0 || k >= ids.length) { toast(k < 0 ? '已經是第一則' : '已經是最後一則'); return; }
      setCur(ids[k], /^s/.test(d.act) ? 'sheet' : 'nav'); if (/^s/.test(d.act)) openCard(ids[k]); }
    else if (d.act === 'opencur') { if (isWide()) setCur(c.cur, 'card'); else openCard(c.cur); }
    else if (d.act === 'showsrc') { closeSheet(); setCur(c.cur, 'nav'); }
  }, true);
  addEventListener('scroll', () => { if (TAB === 'rev' && MT.st !== 'off' && !MT.busy && document.querySelector('.zs.wait')) { clearTimeout(MT.t); MT.t = setTimeout(translate, 300); } }, { passive: true });
  let lastW = isWide(); addEventListener('resize', () => { if (DOC && TAB === 'rev' && isWide() !== lastW) { lastW = isWide(); rerender(); } });
  window.RV = { translate, card: openCard, focus: id => setCur(id, 'nav'), reset: () => { CTX = null }, fixNotes: () => {} };
})();
