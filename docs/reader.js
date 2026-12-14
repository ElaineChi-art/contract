/* 審閱閱讀器：契約全文為主，風險直接畫在句子上（螢光筆＋手寫旁註），每句下方中文。
   - 標註只來自 engine.js 的 issues（每則都有原文位置 where/hits），畫面渲染前會重新比對原文，比對不到就不畫。
   - 語言類別依 Adams《A Manual of Style for Contract Drafting》：義務 shall、禁止 shall not、裁量 may、條件 if/subject to…
   - 中文翻譯：送 Google 翻譯前先在手機上遮蔽公司名、地址、人名、Email、電話、帳號與定義詞，翻完再還原；遮蔽對照表不離開手機。 */
(function () {
  const SRC = {
    adams: 'Adams《A Manual of Style for Contract Drafting》第5版 語言類別速查表（adamsdrafting.com）',
    gtown: 'Georgetown Law〈Tips for Achieving Clarity in Contract Drafting〉（依 Adams、Stark）',
    acc: 'ACC／Sterling Miller〈Ten Things: How to Read a Contract〉',
    siac: 'DAC Beachcroft〈SIAC Factsheet〉',
    cms: 'CMS〈Limitations and exclusions of liability in B2B contracts — Singapore〉',
    tilleke: 'Tilleke & Gibbins〈Preventing Distributor Trademark Infringement〉',
    sprint: 'Sprintlaw〈International Distribution Agreement Checklist〉',
    icc: 'ICC Model Distributorship Contract（2024）',
  };
  const SEVC = ['s0', 's1', 's2', 's3'];
  const sevI = s => ['高', '中', '低', '提示'].indexOf(s);
  const reEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const short = t => t.replace(/^[\d.()a-z]+[：:]\s*/i, '').replace(/^第\s*\d+\s*條[：:]?/, '');

  /* ---------- 當事人與立場 ---------- */
  function partiesOf(r) {
    const pb = r.blocks.slice(0, 8).find(b => /by and between|between|立約人|立契約書人/i.test(b.text));
    const ps = Object.values(r.defs).filter(d => pb && d.at === pb.i && /^[A-Z][A-Z ]+$/.test(d.term) && !/AGREEMENT|EFFECTIVE|DATE|CONTRACT/.test(d.term)).map(d => d.term);
    return { block: pb ? pb.i : -1, list: ps.slice(0, 2) };
  }
  function favors(x, ps) {   // 這則對哪一方有利（只在原文明確點名時判斷）
    const t = (x.hits || []).join(' ') + ' ' + x.title;
    for (const p of ps) if (new RegExp('\\b' + reEsc(p) + '\\b').test(t) && ['subjective', 'unilateral', 'cap_oneside'].includes(x.rule)) return p;
    return null;
  }

  /* ---------- 建議修改（本工具依來源擬的寫法，非範本原文） ---------- */
  function redline(x, r, ps, me) {
    const other = p => ps.find(q => q !== p) || 'the other party';
    const h = (x.hits || [])[0] || '';
    const fav = favors(x, ps);
    const out = { why: '', del: '', ins: '', alt: [], src: [] };
    switch (x.rule) {
      case 'subjective':
        if (/opinion|discretion|deems?|consider|satisf/i.test(h)) {
          out.del = h; out.ins = `as reasonably determined by the ${fav || 'PARTY'} in good faith on the basis of objective criteria notified to the ${other(fav)} in writing`;
          out.alt = [`若無法刪除主觀標準：加上「…provided that the ${other(fav)} may dispute such determination under Article [__]」（保留爭執管道）`];
          out.why = '把「一方怎麼想」改成「客觀可驗證的標準＋書面通知」，發生爭議時才有判斷依據。';
          out.src = [SRC.gtown, SRC.adams];
        } else if (/agree|協議|協商|mutual/i.test(h)) {
          out.del = h; out.ins = 'as set out in Appendix [__]';
          out.alt = ['若現在無法約定：寫出決定機制，例如「…failing agreement within thirty (30) days, [price/quantity] shall be [__]」'];
          out.why = '「日後再協議」等於沒有約定（agreement to agree），談不攏時這一條無法執行。';
          out.src = [SRC.gtown];
        } else if (/efforts?/i.test(h)) {
          out.del = ''; out.ins = `, which shall include at a minimum: (i) [__]; (ii) [__]; and (iii) [__]`;
          out.why = 'best／reasonable／commercially reasonable efforts 各種寫法在判決上實質差別不大，要列出具體行為（拜訪家數、行銷預算、回報頻率）才有標準。';
          out.src = [SRC.gtown];
        }
        break;
      case 'cap_oneside':
        out.del = (x.hits || [])[0] ? `the ${x.hits[0]}'s total` : ''; out.ins = "each party's total";
        out.why = me && fav === me ? '這條目前只保護我方，屬於有利條款；對方審閱時很可能要求改成雙方對等。' : '只有一方享有責任上限，另一方責任無上限，可要求對等。';
        out.src = [SRC.cms]; break;
      case 'cap_indemnity':
        out.ins = 'The limitation of liability in Article [__] shall [not] apply to the indemnification obligations under Article [__], or to liability for fraud, or for death or personal injury caused by negligence.';
        out.why = '要寫清楚補償（indemnity）是否受責任上限拘束；詐欺與過失致人死傷依新加坡法原則上不能排除。';
        out.src = [SRC.cms]; break;
      case 'conf_exceptions':
        out.ins = 'The obligations in this Article shall not apply to information which: (a) is or becomes publicly available other than through a breach of this AGREEMENT; (b) was lawfully in the receiving party\'s possession before disclosure; (c) is independently developed by the receiving party; (d) is lawfully obtained from a third party without restriction; or (e) is required to be disclosed by law, court order or a competent authority, provided that the receiving party gives prompt notice where lawful.';
        out.why = '沒有例外時，連公開資訊、自己原本就知道的資訊都要保密，對接收方不合理，也容易被主張違約。';
        out.src = []; break;
      case 'fm_payment':
        out.ins = 'Force majeure shall not excuse or delay any obligation to pay money when due.';
        out.why = '不可抗力條款沒有排除付款義務時，對方可能以不可抗力為由拖延付款。';
        out.src = [SRC.icc]; break;
      case 'arbitration':
        out.ins = 'The seat of the arbitration shall be Singapore. The tribunal shall consist of [one] arbitrator. The language of the arbitration shall be English. The law governing this arbitration agreement shall be the laws of Singapore.';
        out.why = 'SIAC 仲裁條款應寫明仲裁地、仲裁人人數、仲裁語言、仲裁協議準據法，缺漏時容易先為程序爭執。';
        out.src = [SRC.siac]; break;
      case 'trademark':
        out.ins = 'Such licence is non-exclusive, non-transferable and non-sublicensable and shall terminate automatically upon expiry or termination of this AGREEMENT. The DISTRIBUTOR shall not register any trademark, trade name or domain name identical or similar to the PRINCIPAL\'s trademarks and shall assign to the PRINCIPAL any such registration made in breach of this provision.';
        out.why = '經銷商在當地搶先註冊原廠商標是常見糾紛；授權範圍、終止後停用、禁止搶註要寫清楚。';
        out.src = [SRC.tilleke, SRC.sprint]; break;
      case 'renewal':
        out.ins = 'Either party may elect not to renew this AGREEMENT by giving written notice at least [ninety (90)] days before the end of the then-current term.';
        out.why = '自動續約要保留不續約的權利與通知期限，否則表現不佳的經銷關係也會被續下去。';
        out.src = [SRC.sprint]; break;
      case 'territory':
        out.ins = 'The DISTRIBUTOR shall not actively market or sell the PRODUCT outside the TERRITORY.';
        out.why = '沒有限制區域外銷售時，經銷商可能跨區銷售衝擊其他通路。（限制被動銷售可能涉及競爭法，需另行確認）';
        out.src = [SRC.sprint]; break;
      case 'sub':
        out.ins = 'The DISTRIBUTOR shall not appoint any sub-distributor or agent without the PRINCIPAL\'s prior written consent and shall remain liable for their acts and omissions.';
        out.why = '提到下游但沒規定能不能找、誰負責時，下游出事責任歸屬不明。';
        out.src = [SRC.sprint]; break;
      case 'title':
        out.ins = 'Headings in this AGREEMENT are for convenience only and shall not affect its interpretation.';
        out.why = '標題帶有權利性質的字眼（例如 Customer Protection）時，可能被拿來解釋條文範圍。';
        out.src = []; break;
      case 'party':
        if (/地址/.test(x.title)) { out.del = (x.hits || [])[0] || ''; out.ins = 'a company incorporated under the laws of [__], with its registered office at'; out.why = '「設立於某地址」混淆了設立準據法與營業地址，應分開寫。'; }
        else { out.ins = '(Company Registration No. / UEN: [__])'; out.why = '加上登記號碼才能特定當事人。'; }
        out.src = []; break;
      case 'unilateral':
        out.ins = 'upon not less than [thirty (30)] days\' prior written notice'; out.why = '一方可以單方變更且不負責時，至少要求事前書面通知與合理期間。'; out.src = [SRC.gtown]; break;
      case 'conf_term':
        out.ins = 'The obligations under this Article shall survive for [three (3)] years after expiry or termination of this AGREEMENT.'; out.why = '保密義務的存續期間要寫明。'; out.src = []; break;
    }
    return out;
  }

  /* ---------- 原文標註 ---------- */
  const LC = [
    ['pro', '禁止', /\b(shall not|must not|may not|will not)\b/gi],
    ['ob', '義務', /\b(shall|must|undertakes? to|agrees? to)\b/gi],
    ['dis', '裁量', /\b(may|is entitled to|are entitled to|is not required to)\b/gi],
    ['cond', '條件', /\b(provided,? however,?|provided that|subject to|on condition that|if|unless|in the event that)\b/gi],
    ['ovr', '凌駕', /\b(notwithstanding|except as (?:expressly )?provided|for the avoidance of doubt)\b/gi],
  ];
  function marksFor(b, r, ctx) {
    const t = b.text, M = [];
    const add = (a, z, k, o) => { if (a >= 0 && z > a) M.push({ a, z, k, o }) };
    // 1. 風險（只畫能在原文找到的字）
    for (const x of ctx.byBlock[b.i] || []) {
      const hits = [...new Set((x.hits || []).filter(Boolean))].sort((p, q) => q.length - p.length);
      let any = false;
      for (const w of hits) { let i = -1; while ((i = t.indexOf(w, i + 1)) >= 0) { add(i, i + w.length, 'rk', x); any = true } }
      if (!any) ctx.blockNotes[b.i] = (ctx.blockNotes[b.i] || []).concat([x]);
    }
    // 2. 語言類別
    for (const [k, lab, re] of LC) { re.lastIndex = 0; let m; while ((m = re.exec(t))) add(m.index, m.index + m[0].length, 'lc', { k, lab }); }
    // 3. 當事人、定義詞
    if (ctx.pre) { ctx.pre.lastIndex = 0; let m; while ((m = ctx.pre.exec(t))) add(m.index, m.index + m[0].length, 'pt', { p: m[0] }); }
    if (ctx.dre) { ctx.dre.lastIndex = 0; let m; while ((m = ctx.dre.exec(t))) add(m.index, m.index + m[0].length, 'dt', { d: m[0] }); }
    return M;
  }
  function paint(t, a, z, M, ctx) {   // 把 [a,z) 這段文字依標記畫出來（風險可以包住其他標記）
    const rk = M.filter(m => m.k === 'rk' && m.a < z && m.z > a).sort((p, q) => p.a - q.a || q.z - p.z);
    const inner = M.filter(m => m.k !== 'rk' && m.a >= a && m.z <= z).sort((p, q) => p.a - q.a || q.z - p.z);
    const pl = (s, e) => { let o = '', p = s; for (const m of inner) { if (m.a < p || m.a < s || m.z > e) continue; o += esc(t.slice(p, m.a)); const w = esc(t.slice(m.a, m.z));
        if (m.k === 'lc') o += `<span class="lg ${m.o.k}" data-l="${m.o.lab}">${w}</span>`;
        else if (m.k === 'pt') o += `<span class="pt p${ctx.ps.indexOf(m.o.p)}">${w}</span>`;
        else o += `<span class="dt" data-def="${esc(m.o.d)}">${w}</span>`;
        p = m.z } return o + esc(t.slice(p, e)) };
    let o = '', p = a;
    for (const m of rk) { const s = Math.max(m.a, a), e = Math.min(m.z, z); if (s < p) continue;
      o += pl(p, s);
      const first = !ctx.noted.has(m.o.id); ctx.noted.add(m.o.id);
      const me = ctx.me, fav = favors(m.o, ctx.ps), good = me && fav === me;
      o += `<span class="rk ${good ? 'good' : SEVC[sevI(m.o.sev)]}" data-rk="${m.o.id}">${first ? `<i class="nt">${good ? '✓ 對我方有利' : (m.o.sev === '提示' ? '提示' : '⚠ ')}${good ? '' : esc(short(m.o.title))}</i>` : ''}${pl(s, e)}</span>`;
      p = e }
    return o + pl(p, z);
  }
  function sentences(t) {   // 句子切點（不切在 No. / Co. / Ltd. / e.g. 等縮寫）
    const out = []; let s = 0; const re = /[.;:](?=\s+(?:[A-Z("“]|\(?[a-z]\)|\(?[ivx]+\)))/g; let m;
    while ((m = re.exec(t))) { const pre = t.slice(Math.max(0, m.index - 5), m.index + 1); if (/\b(No|Co|Ltd|Inc|e\.g|i\.e|Art|Sec|Mr|Ms|Dr|St|vs|etc)\.$/i.test(pre)) continue; if (m.index + 1 - s < 25) continue; out.push([s, m.index + 1]); s = m.index + 1; while (t[s] === ' ') s++ }
    if (s < t.length) out.push([s, t.length]);
    return out;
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
    const qs = arr.map(s => 'q=' + encodeURIComponent(s)).join('&');
    const r = await fetch('https://clients5.google.com/translate_a/t?client=dict-chrome-ex&sl=en&tl=zh-TW&' + qs); if (!r.ok) throw new Error(r.status);
    const d = await r.json(); const out = d.map(x => Array.isArray(x) ? x[0] : x);
    if (out.length !== arr.length) throw new Error('len'); return out.map(s => String(s).replace(/\s+/g, ' ').trim());
  }

  /* ---------- 畫面 ---------- */
  let CTX = null;
  function ctxOf() {
    if (CTX && CTX.doc === DOC) return CTX;
    const r = DOC.r, P = partiesOf(r);
    const byBlock = {}; r.issues.forEach(x => x.where.forEach(i => (byBlock[i] = byBlock[i] || []).push(x)));
    const terms = Object.keys(r.defs).filter(t => t.length > 1).sort((a, b) => b.length - a.length);
    const others = terms.filter(t => !P.list.includes(t));
    const pb = r.blocks[P.block];
    const extra = [];
    if (pb) for (const m of pb.text.matchAll(/(?:between|and)\s+([^,(“"]{4,90}?),\s*(?:a company|incorporated|with|having|located|organized|established)/gi)) extra.push(m[1].trim());
    CTX = { doc: DOC, ps: P.list, byBlock, terms, me: LS.get('me:' + DOC.id, null),
      pre: P.list.length ? new RegExp('(?<![A-Za-z])(' + P.list.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      dre: others.length ? new RegExp('(?<![A-Za-z])(' + others.map(reEsc).join('|') + ')(?![A-Za-z])', 'g') : null,
      zh: LS.get('zh:' + DOC.id, {}), mask: { map: {}, rev: {}, term: {}, count: {}, extra }, noted: new Set(), blockNotes: {} };
    return CTX;
  }
  T.rev = () => {
    const r = DOC.r, c = ctxOf(); c.noted = new Set(); c.blockNotes = {};
    const st = LS.get('st:' + DOC.id, {});
    const showZh = LS.get('zhon', true), showLc = LS.get('lcon', true);
    const missing = r.issues.filter(x => !x.where.length || (x.rule === 'boiler'));
    let h = '';
    for (const b of r.blocks) {
      if (b.kind === 'head') { const n = (c.byBlock[b.i] || []).length; h += `<div class="rh" id="b${b.i}"><span class="n">${b.art != null ? 'Article ' + b.art : ''}</span>${esc(b.art != null ? b.title || b.text : b.text)}${c.zh[b.i + ':0'] ? `<small>${esc(c.zh[b.i + ':0'])}</small>` : ''}</div>`; continue }
      const M = marksFor(b, r, c), S = sentences(b.text);
      let body = '';
      S.forEach(([a, z], k) => { const zh = c.zh[b.i + ':' + k];
        body += `<span class="sn">${paint(b.text, a, z, M, c)}</span>${showZh ? `<span class="zh${zh ? '' : ' wait'}" data-zk="${b.i}:${k}">${zh ? esc(zh) : '　'}</span>` : ' '}` });
      const notes = (c.blockNotes[b.i] || []).filter(x => x.rule !== 'boiler');
      const nh = notes.map(x => { const fav = favors(x, c.ps), good = c.me && fav === c.me; return `<button class="bn ${good ? 'good' : SEVC[sevI(x.sev)]} ${st[x.id] ? 'done' : ''}" data-rk="${x.id}">${good ? '✓' : '⚠'} ${esc(short(x.title))}</button>` }).join('');
      h += `<div class="rc ${showLc ? '' : 'nolc'}" id="b${b.i}"><span class="ref">${esc(b.label || '')}</span><div class="rb">${body}${nh ? `<div class="bns">${nh}</div>` : ''}</div></div>`;
    }
    const cnt = [0, 0, 0, 0]; r.issues.forEach(x => { if (!st[x.id]) cnt[sevI(x.sev)]++ });
    const me = c.me;
    return `<div class="rvbar">
      <div class="rvme">${c.ps.length ? `我方：${c.ps.map(p => `<button data-me="${p}" class="${me === p ? 'on' : ''}">${esc(p)}</button>`).join('')}` : ''}</div>
      <div class="rvtg"><button data-act="zh" class="${showZh ? 'on' : ''}">中文</button><button data-act="lc" class="${showLc ? 'on' : ''}">用語</button></div></div><button class="rvnext" data-act="next">下一個風險 ↓</button>
      <div class="rvleg"><span class="rk s0">高</span><span class="rk s1">中</span><span class="rk s2">低</span><span class="rk good">對我方有利</span><span class="lg ob" data-l="義務">shall</span><span class="lg pro" data-l="禁止">shall not</span><span class="lg dis" data-l="裁量">may</span><span class="lg cond" data-l="條件">if</span></div>
      ${!me && c.ps.length ? `<div class="rvtip">先選「我方」是哪一方，風險會依立場標示（例如只保護我方的條款會標成有利）。</div>` : ''}
      <div class="rdoc">${h}</div>
      ${missing.length ? `<div class="rmiss"><h3>＋ 缺漏的條款</h3>${missing.map(x => `<button class="bn ${SEVC[sevI(x.sev)]}" data-rk="${x.id}">＋ ${esc(short(x.title))}</button>`).join('')}<p>缺漏是「在全文中搜尋不到」，搜尋的關鍵字列在每則卡片裡。</p></div>` : ''}
      <div class="src">${showZh ? `中文由 Google 翻譯產生，送出前已在手機上遮蔽：${Object.entries(c.mask.count).map(([k, v]) => k + ' ' + v).join('、') || '（尚未翻譯）'}；定義詞保留英文原詞。<button class="lnk" data-act="sent">看實際送出的文字</button><br>` : ''}語言類別依 Adams 分類；風險由規則比對原文產生，可能漏抓或誤報，以原文為準。</div>`;
  };
  async function translate() {
    if (!LS.get('zhon', true) || TAB !== 'rev') return;
    const c = ctxOf(), r = DOC.r, todo = [];
    for (const b of r.blocks) { const S = b.kind === 'head' ? [[0, b.text.length]] : sentences(b.text); S.forEach(([a, z], k) => { if (!c.zh[b.i + ':' + k]) todo.push([b.i + ':' + k, (b.kind === 'head' ? (b.title || b.text) : b.text.slice(a, z))]) }) }
    if (!todo.length) return;
    c.sent = c.sent || [];
    for (let i = 0; i < todo.length; i += 12) {
      const ch = todo.slice(i, i + 12); const m = ch.map(([, s]) => mask(s, c)); c.sent.push(...m);
      try { const z = await gt(m); ch.forEach(([k], j) => { const v = unmask(z[j], c); c.zh[k] = v; const el = document.querySelector(`[data-zk="${k}"]`); if (el) { el.textContent = v; el.classList.remove('wait') } }) }
      catch (e) { await new Promise(ok => setTimeout(ok, 1500)); i -= 12; if ((c.fail = (c.fail || 0) + 1) > 6) { toast('翻譯服務忙碌，稍後再試'); break } continue }
      LS.set('zh:' + DOC.id, c.zh);
    }
    const s = document.querySelector('.src'); if (s && TAB === 'rev') { const keep = window.scrollY; $('#tab').innerHTML = T.rev(); bind(); window.scrollTo(0, keep) }
  }
  function card(id) {
    const r = DOC.r, c = ctxOf(), x = r.issues.find(y => y.id === id); if (!x) return;
    const st = LS.get('st:' + DOC.id, {}); const fav = favors(x, c.ps), good = c.me && fav === c.me;
    const rl = redline(x, r, c.ps, c.me);
    const b = r.blocks[x.where[0]];
    let q = x.quote || (b ? b.text : '');
    let qh = esc(q); for (const w of [...new Set(x.hits || [])].filter(Boolean)) qh = qh.split(esc(w)).join('<mark>' + esc(w) + '</mark>');
    const verified = !x.hits || !x.hits.length || x.where.some(i => x.hits.some(w => r.blocks[i].text.includes(w)));
    const risk = good ? `這條對我方（${esc(c.me)}）有利。對方審閱時可能要求修改，可以先想好讓步底線。` : c.me && fav && fav !== c.me ? `這條讓 ${esc(fav)} 片面有利，對我方（${esc(c.me)}）不利，建議修改。` : '';
    const red = rl.ins || rl.del ? `<div class="rl">${rl.del ? `<del>${esc(rl.del)}</del> ` : ''}${rl.ins ? `<ins>${esc(rl.ins)}</ins>` : ''}</div>${rl.alt.map(a => `<div class="alt">退讓版：${esc(a)}</div>`).join('')}<div class="hint">建議寫法由本工具依下列來源擬定，不是範本原文；[__] 請自行填入。</div>` : '';
    sheet(`<div class="ic"><div class="h"><span class="pill sev ${good ? 'good' : SEVC[sevI(x.sev)]}">${good ? '有利' : x.sev}</span><b>${esc(x.title)}</b></div>
      ${q ? `<h4>原文 ${b ? esc(b.ref || '') : ''}</h4><div class="q">${qh}</div>${verified ? '' : '<div class="hint">⚠ 這段文字在原文找不到，請自行核對。</div>'}` : ''}
      <h4>問題</h4><p>${esc(x.detail)}</p>
      ${risk ? `<h4>對我方</h4><p>${risk}</p>` : ''}
      ${rl.why ? `<h4>為什麼要改</h4><p>${esc(rl.why)}</p>` : ''}
      ${red ? `<h4>建議修改</h4>${red}` : ''}
      <h4>依據</h4><p class="s">${esc(x.src)}${rl.src.length ? '<br>' + rl.src.map(esc).join('<br>') : ''}</p>
      <div class="a">${x.where.slice(0, 4).map(i => `<button data-jump="${i}">看 ${esc(r.blocks[i].ref || '原文')}</button>`).join('')}${(x.fix || []).length ? `<button data-fix="${x.id}">課程範本寫法</button>` : ''}${rl.ins ? `<button data-cp="${x.id}">複製建議文字</button>` : ''}
      <button class="st ${st[x.id] || ''}" data-st="${x.id}">${st[x.id] === 'done' ? '✓ 已處理' : st[x.id] === 'na' ? '不適用' : '標記已處理'}</button></div></div>`);
  }
  // 事件
  document.addEventListener('click', async e => {
    const t = e.target.closest('[data-rk],[data-me],[data-cp],[data-act="zh"],[data-act="lc"],[data-act="next"],[data-act="sent"]'); if (!t) return;
    const d = t.dataset; e.stopPropagation();
    if (d.rk) card(d.rk);
    else if (d.me) { const k = 'me:' + DOC.id; LS.set(k, LS.get(k, null) === d.me ? null : d.me); CTX.me = LS.get(k, null); const y = scrollY; $('#tab').innerHTML = T.rev(); bind(); scrollTo(0, y) }
    else if (d.cp) { const x = DOC.r.issues.find(y => y.id === d.cp); const c = ctxOf(); const rl = redline(x, DOC.r, c.ps, c.me); try { await navigator.clipboard.writeText(rl.ins); toast('已複製') } catch (_) { toast('無法複製') } }
    else if (d.act === 'zh') { LS.set('zhon', !LS.get('zhon', true)); $('#tab').innerHTML = T.rev(); bind(); translate() }
    else if (d.act === 'lc') { LS.set('lcon', !LS.get('lcon', true)); $('#tab').innerHTML = T.rev(); bind() }
    else if (d.act === 'sent') { const c = ctxOf(); sheet(`<h3>實際送到 Google 翻譯的文字</h3><p class="s">⟦公/地/E/電/人/帳…⟧ 是遮蔽記號，原文只留在這支手機上；⟦D…⟧ 是定義詞。</p><div class="q" style="white-space:pre-wrap;font-size:13px">${esc((c.sent || []).join('\n\n')) || '尚未送出任何文字'}</div>`) }
    else if (d.act === 'next') { const els = [...document.querySelectorAll('.rk:not(.good),.bn:not(.good)')]; const y = innerHeight * 0.35; const n = els.find(el => el.getBoundingClientRect().top > y + 4); if (n) { n.scrollIntoView({ behavior: 'smooth', block: 'center' }); n.classList.remove('flash'); void n.offsetWidth; n.classList.add('flash') } else toast('已經是最後一個') }
  }, true);
  window.RV = { translate, card, mask: (t) => mask(t, ctxOf()), reset: () => { CTX = null } };
})();
