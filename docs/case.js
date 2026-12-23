/* 審閱流程：多檔＋委託事項 → 結論／契約／風險／比對；掃描檔在本機辨識；讀取 Word 修訂與批註；匯出。
   檔案只存在這台裝置（IndexedDB），不上傳。 */
let CASE = null, DI = 0, NEW = { docs: [], req: '' };

/* ---------- 本機儲存 ---------- */
const DB = { p: null,
  open() { return this.p = this.p || new Promise((ok, no) => { const q = indexedDB.open('cr', 1); q.onupgradeneeded = () => q.result.createObjectStore('cases', { keyPath: 'id' }); q.onsuccess = () => ok(q.result); q.onerror = () => no(q.error); }); },
  async run(mode, f) { try { const d = await this.open(); return await new Promise((ok, no) => { const t = d.transaction('cases', mode), q = f(t.objectStore('cases')); t.oncomplete = () => ok(q && q.result); t.onerror = () => no(t.error); }); } catch (e) { console.warn(e); return null; } } };
const saveCase = () => CASE && !CASE.temp && DB.run('readwrite', s => s.put({ id: CASE.id, at: CASE.at, req: CASE.req, docs: CASE.docs.map(d => ({ name: d.name, kind: d.kind, paras: d.paras, buf: d.buf, ocr: d.ocr, me: d.me, mk: d.mk, dec: LS.get('dec:' + d.id, {}), log: LS.get('log:' + d.id, []) })) }));

/* ---------- 讀檔 ---------- */
const step = t => { $('#busy div').textContent = t; };
const addJs = u => new Promise((ok, no) => { const s = document.createElement('script'); s.src = u; s.onload = ok; s.onerror = () => no(new Error('下載辨識程式失敗，請確認網路')); document.head.appendChild(s); });
async function ocrPdf(buf) {
  await loadPdfJs(); step('下載文字辨識程式（第一次約 10 MB）…');
  if (!window.Tesseract) await addJs('https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js');
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise; let cur = 0;
  const w = await Tesseract.createWorker(['chi_tra', 'eng'], 1, { logger: m => { if (m.status === 'recognizing text') step(`在這台裝置上辨識第 ${cur}／${pdf.numPages} 頁 ${Math.round(m.progress * 100)}%`); } });
  let out = '', conf = 0;
  try { for (let i = 1; i <= pdf.numPages; i++) { cur = i; step(`在這台裝置上辨識第 ${i}／${pdf.numPages} 頁`); const pg = await pdf.getPage(i), v0 = pg.getViewport({ scale: 1 }), vp = pg.getViewport({ scale: Math.min(4, 2200 / v0.width) });
      const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; await pg.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
      const r = await w.recognize(c); conf += r.data.confidence; out += r.data.text + '\n'; c.width = c.height = 0; } } finally { await w.terminate(); }
  // 辨識結果整理：中文旁的半形標點改全形、去掉字間空格、條號後的雜訊
  const Z = '[\\u4e00-\\u9fff，。、；：「」（）]', FW = { ',': '，', ';': '；', ':': '：', '(': '（', ')': '）' };
  out = out.split('\n').map(l => { if (!/[一-鿿]/.test(l)) return l; l = l.replace(/[ \t]*([,;:()])[ \t]*/g, (m, c, i, t) => new RegExp(Z).test(t.slice(Math.max(0, i - 1), i)) || new RegExp(Z).test(t.slice(i + m.length, i + m.length + 1)) || /[()]/.test(c) ? FW[c] : m);
    return l.replace(new RegExp(`(${Z})[ \\t]+(?=${Z})`, 'g'), '$1').replace(/([一-鿿])[ \t]+(?=\d)/g, '$1').replace(/(\d)[ \t]*[-–—][ \t]*(?=\d)/g, '$1-').replace(/^[^\w一-鿿]*(\d{1,2}(?:-\d{1,2})+)[ \t]*[”"“.][ \t]*/, '$1 ').replace(/^第[ \t]*([\d一二三四五六七八九十]+)[ \t]*條[ \t]*/, '第$1條 '); }).join('\n');
  return { t: out, conf: Math.round(conf / pdf.numPages) };
}
async function readFile(f) {
  const buf = await f.arrayBuffer(), d = { name: f.name, kind: 'text', buf: null, ocr: 0, me: null };
  if (/\.docx$/i.test(f.name)) { d.paras = await CR.readDocx(buf.slice(0), JSZip); d.kind = 'docx'; d.buf = buf; await loadMarks(d); }
  else if (/\.pdf$/i.test(f.name)) { d.kind = 'pdf'; step('讀取 PDF…'); const t = await pdfText(buf.slice(0)); if (t.replace(/\s/g, '').length < 200) { const o = await ocrPdf(buf.slice(0)); d.ocr = o.conf || 1; d.paras = CR.textParas(o.t); } else d.paras = CR.textParas(t); }
  else if (/\.doc$/i.test(f.name)) throw new Error('舊版 .doc 請先在 Word 另存成 .docx');
  else d.paras = CR.textParas(new TextDecoder().decode(buf));
  if (!d.paras.length) throw new Error('裡面沒有讀到文字');
  return d;
}
async function loadMarks(d) { const z = await JSZip.loadAsync(d.buf.slice(0)); const g = async n => z.file(n) ? z.file(n).async('string') : ''; const doc = await g('word/document.xml'); if (!/<w:(?:ins|del|commentReference)\b/.test(doc)) { d.mk = null; return; } const m = CRX.readMarkup(doc, await g('word/comments.xml'), d.paras); d.mk = m.ins || m.del || m.comments.length ? m : null; }
async function addFiles(list) {
  busy(true); for (const f of list) { try { step('讀取 ' + f.name); const d = await readFile(f); prep(d); NEW.docs.push(d); } catch (e) { console.error(e); toast(`「${f.name}」讀不到。請確認是 Word（.docx）、PDF 或文字檔，且沒有加密碼；也可以改用「直接貼契約文字」`); } } busy(false); step('分析中…');
  guessSide(NEW.docs); if (VIEW !== 'home') { VIEW = 'home'; } render();
}
function prep(d) { if (d.kind !== 'docx') d.paras.forEach((p, k) => { p.pi = k; }); d.v4 = null; d._v4p = null; d._v4err = null; d.r = CRX.analyze(d.paras, { ocr: !!d.ocr, me: d.me }); d.id = (d.name + '|' + d.paras.length + '|' + ((d.paras[1] || d.paras[0] || {}).text || '').slice(0, 30)).replace(/\s/g, ''); return d; }
// 我方在每一份契約裡是誰：第一份選定後，其他份先猜同一個角色（賣方／買方）或同名公司
function guessSide(docs) { const m = docs[0]; if (!m) return; const p0 = m.r.pinfo.find(p => p.term === m.me); if (!p0) return; docs.slice(1).forEach(d => { if (d.me) return; const p = d.r.pinfo.find(p => p.name && p0.name && p.name === p0.name) || d.r.pinfo.find(p => p.role && p.role === p0.role); if (p) d.me = p.term; }); }
function build(docs, req, o = {}) {
  docs.forEach((d, k) => { CRX.side(d.r, d.me); const t = d.r.facts.territory; d.short = docs.length > 1 ? (t.length === 1 && docs.every((e, j) => j === k || e.r.facts.territory[0] !== t[0]) ? t[0] + '約' : '檔案' + (k + 1)) : ''; });
  const cmp = docs.length > 1 ? CRX.compare(docs) : null; const ans = CRX.answer(req, docs, cmp);
  return { id: o.id || 'c' + Date.now(), at: o.at || Date.now(), req, docs, cmp, ans };
}
function openCase(c, tab) { CASE = c; DI = 0; DOC = c.docs[0]; window.RV && RV.reset(); VIEW = 'doc'; TAB = tab || (c.req ? 'sum' : DOC.mk && DOC.mk.comments.length > 3 ? 'rev' : 'desk'); window.DESK && DESK.reset(); LS.set('mkon', !!DOC.mk); render(); scrollTo(0, 0); }
function refresh() { const c = build(CASE.docs, CASE.req, CASE); Object.assign(CASE, c); window.RV && RV.reset(); saveCase(); }
/** 單一契約（課程範本、舊紀錄）仍可直接打開 */
function setDoc(d) { prep(d); const c = build([d], ''); c.temp = !!d.temp; openCase(c); if (!c.temp) saveCase(); }

/* ---------- 首頁＝開始審閱 ---------- */
const FILEI = '<svg width="20" height="24" viewBox="0 0 20 24"><path d="M3 1h9l6 6v14a2 2 0 01-2 2H3a2 2 0 01-2-2V3a2 2 0 012-2z" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M12 1v6h6M5 12h10M5 16h7" fill="none" stroke="currentColor" stroke-width="1.6"/></svg>';
const IC = {
  find: '<svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><rect x="3" y="2" width="11" height="15" rx="1.5"/><path d="M6 6h5M6 9h5M6 12h3"/><circle cx="14" cy="14" r="3"/><path d="M16.2 16.2L18.5 18.5"/></svg>',
  map: '<svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><rect x="2.5" y="3" width="15" height="14" rx="1.5"/><path d="M2.5 7.5h15M7.5 7.5V17"/></svg>',
  cite: '<svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><path d="M4 4h9l3 3v9H4z"/><path d="M7 9h6M7 12h6"/><path d="M13 4v3h3"/></svg>',
  up: '<svg width="22" height="22" viewBox="0 0 22 22" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M11 14V4M7 8l4-4 4 4"/><path d="M4 14v3a1 1 0 001 1h12a1 1 0 001-1v-3"/></svg>' };
function HOME() {
  const n = NEW.docs;
  const files = n.map((d, k) => { const ps = d.r.pinfo, w = d.mk ? `含 ${d.mk.ins + d.mk.del} 處修訂、${d.mk.comments.length} 則批註` : d.ocr ? '掃描檔，已在這台裝置辨識成文字' : `${d.r.kindName}・${d.r.blocks.length} 段`;
    return `<div class="fr"><span class="fi">${FILEI}</span><div class="fb"><b>${esc(d.name)}</b><small>${k === 0 && n.length > 1 ? '主要審閱・' : k ? '對照・' : ''}${w}</small>
      <div class="sd"><span>我方</span>${ps.map(p => `<button class="${d.me === p.term ? 'on' : ''}" data-side="${k}:${esc(p.term)}" aria-pressed="${d.me === p.term}">${esc(p.name ? p.term + '｜' + p.name : p.term)}</button>`).join('') || '<small>認不出當事人，先用中立立場審閱</small>'}</div>
      <div class="fa">${n.length > 1 && k ? `<button data-main="${k}">改為主要審閱</button>` : ''}<button data-rm="${k}">移除</button></div></div></div>`; }).join('');
  return frame('契約審閱台', `<main class="home">
  <section class="hero">
    <div class="hero-t">
      <p class="eyb">契約審閱工作台</p>
      <h1>逐條審閱契約，<br>每個問題都附原文與依據</h1>
      <p class="lead">放進一份契約，系統先整理合約總覽與條款地圖，再依問題性質（違反法規、缺漏條款、內部不一致、用語不明確…）逐條列出，附可點回的原文、法條與公告原文，以及建議改法。你逐條接受、改寫或略過，決定自動存在這台裝置。</p>
      <ul class="feats">
        <li>${IC.map}<div><b>合約總覽與條款地圖</b><span>類型、當事人、期間、準據法；哪些常見條款有寫、哪些沒找到</span></div></li>
        <li>${IC.find}<div><b>依問題性質分類</b><span>不用高中低風險一刀切；每則附需處理優先度與判斷來源</span></div></li>
        <li>${IC.cite}<div><b>每個結論都可驗證</b><span>法條、行政院公告原文、CUAD 市場統計逐字引用</span></div></li>
      </ul>
    </div>
    <div class="intake">
      ${n.length ? `<div class="files">${files}<button class="addf" data-act="open">＋ 再加一份對照<small>例如其他區域的同類合約</small></button></div>`
        : `<button class="drop" data-act="open"><span class="drop-i">${IC.up}</span><b>拖曳契約到這裡，或選擇檔案</b><span>Word（.docx）、PDF（含掃描檔）、文字檔；可一次選多份</span></button>`}
      <label class="lbx" for="req">審閱要求<small>選填</small></label>
      <textarea class="paste req" id="req" placeholder="把客戶的信或主管的指示貼在這裡。例如：1. 整體風險是否妥適？ 2. 標題改成…是否合理？">${esc(NEW.req)}</textarea>
      <button class="btn" data-act="go" ${n.length ? '' : 'disabled'}>開始審閱</button>
      <button class="btn txt" data-go="paste">沒有檔案？直接貼上契約文字</button>
      <div class="priv">${LOCK}<div><b>契約不會離開這台裝置</b><span>解析、比對、審閱紀錄都在瀏覽器內完成；網路只用來下載本站程式與公開規則檔。<button class="lnk3" data-act="local">資料安全說明</button></span></div></div>
    </div>
  </section>
  <div class="home-b"><div id="recent"></div>
  <details class="dt2"><summary>課程範本與審閱清單</summary><div id="libhome"></div></details>
  <p class="src">結果由規則比對原文產生，沒有使用生成式 AI；可能漏抓或誤報，法律判斷由你作成。</p></div>
  </main>`);
}
function PASTE() { return frame('貼上契約文字', `<main class="pg"><div class="pg-h"><h1>貼上契約文字</h1></div><p class="sub">條號（1.1、(a)、第一條）保留在每段開頭，結構才會正確；至少 100 字。</p>
  <textarea class="paste" id="ptxt" aria-label="契約文字" placeholder="This Agreement is made on …"></textarea><div class="pg-a"><button class="b1" data-act="paste">加入並返回</button><button class="b2" data-go="home">取消</button></div></main>`, { crumb: '貼上文字' }); }
async function drawRecent() {
  const el = $('#recent'); if (!el) return; const cs = ((await DB.run('readonly', s => s.getAll())) || []).sort((a, b) => b.at - a.at).slice(0, 8), old = LS.get('recent', []);
  if (!$('#recent') || !(cs.length + old.length)) return;
  const dt = t => new Date(t).toLocaleString('zh-TW', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
  const prog = c => { const d = c.docs[0], n = d.dec ? Object.keys(d.dec).length : 0; return n ? `已處理 ${n} 則` : '尚未開始'; };
  const row = (k, n, s, p) => `<button class="rrow" ${k}><span class="fi">${FILEI}</span><span class="rn">${esc(n)}</span><span class="rs">${s}</span><span class="rp">${p || ''}</span>${CHEV}</button>`;
  $('#recent').innerHTML = `<div class="lb2">最近審閱<small>存在這台裝置，重新打開會接續上次的決定</small><button data-act="clear">全部清除</button></div><div class="card">${cs.map(c => row(`data-case="${c.id}"`, c.docs[0].name, dt(c.at) + (c.docs.length > 1 ? `・共 ${c.docs.length} 份` : '') + (c.req ? '・有要求' : ''), prog(c))).join('')}${old.map(x => row(`data-recent="${esc(x.id)}"`, x.name, dt(x.at))).join('')}</div>`;
}

/* ---------- 結果 ---------- */
function DOCV() {
  const tabs = [['desk', '審閱'], ['sum', '結論'], ['rev', '契約'], ['risk', '問題清單'], ...(CASE.docs.length > 1 ? [['cmp', '比對']] : []), ['more', '更多']], sub = { tbl: 1, chk: 1, ck: 1 };
  const pick = CASE.docs.length > 1 && /^(?:rev|risk|tbl|chk|ck)$/.test(TAB) ? `<div class="fsel">${CASE.docs.map((d, k) => `<button class="${k === DI ? 'on' : ''}" data-di="${k}">${esc(d.short)}</button>`).join('')}</div>` : '';
  const st = window.DESK && DESK.status && DESK.status();
  const status = st ? `<span class="tb-st ${st.done >= st.total ? 'done' : ''}"><i aria-hidden="true"></i>${st.done >= st.total ? '已全部處理' : `審閱中・待處理 ${st.total - st.done}`}</span>` : '';
  const tb = tabs.map(([k, t]) => `<button role="tab" aria-selected="${TAB === k || k === 'more' && !!sub[TAB]}" data-tab="${k}" class="${TAB === k || k === 'more' && sub[TAB] ? 'on' : ''}">${t}</button>`).join('');
  const menu = `<div class="mn"><button class="b2 mn-b" data-act="menu" aria-haspopup="true" aria-expanded="false" aria-label="更多動作"><svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><circle cx="3.5" cy="8" r="1.3" fill="currentColor"/><circle cx="8" cy="8" r="1.3" fill="currentColor"/><circle cx="12.5" cy="8" r="1.3" fill="currentColor"/></svg></button>
    <div class="mn-p" role="menu" hidden>${TAB === 'desk' ? '<button role="menuitem" data-dk="log">審閱紀錄</button><button role="menuitem" data-dkkeys="1">鍵盤快速鍵</button>' : ''}<button role="menuitem" ${TAB === 'desk' ? 'data-dk="export"' : 'data-act="export"'}>匯出 Word…</button><button role="menuitem" data-act="local">資料安全</button></div></div>`;
  const body = TAB === 'desk' ? `<div id="tab">${T[TAB]()}</div>` : `<main class="pg ${TAB === 'rev' ? 'pg-w' : ''}">${pick}<div id="tab">${T[TAB]()}</div></main>`;
  return frame(DOC.name, body, { doc: 1, status, tabs: tb, right: menu });
}

const qref = q => { const d = CASE.docs[q.d], b = d.r.blocks[q.i]; return b ? (d.short ? d.short + ' ' : '') + (b.ref || '前言') : ''; };
const qbox = q => { const b = CASE.docs[q.d].r.blocks[q.i]; return b ? `<button class="qt" data-src="${q.d}:${q.i}"><span>${esc(qref(q))}</span>${esc(b.text.length > 220 ? b.text.slice(0, 220) + '…' : b.text)}</button>` : ''; };
T.sum = () => `<div class="pg-h"><h1>${CASE.req ? '回答審閱要求' : '整體結論'}</h1><small>由規則比對原文產生</small></div>` + CASE.ans.map((a, k) => `<section class="an2"><div class="qn">${CASE.req ? `問題 ${k + 1}` : '整體'}</div>${CASE.req ? `<p class="qq">${esc(a.q)}</p>` : ''}
    <h3 class="vd ${a.level}">${esc(a.tag)}</h3>
    ${a.alt ? `<div class="altt">可以考慮的標題<b>${esc(a.alt)}</b></div>` : ''}
    <ul class="pts">${a.pts.slice(0, 5).map(p => `<li>${esc(p)}</li>`).join('')}</ul>
    ${a.pts.length > 5 ? `<details class="dt2 in"><summary>再看 ${a.pts.length - 5} 點</summary><ul class="pts">${a.pts.slice(5).map(p => `<li>${esc(p)}</li>`).join('')}</ul></details>` : ''}
    ${a.more ? `<p class="mr">${esc(a.more)}</p>` : ''}
    ${a.quotes.length ? `<details class="dt2 in"><summary>引用的原文（${a.quotes.length}）</summary>${a.quotes.map(qbox).join('')}</details>` : ''}
    ${a.laws && a.laws.length ? `<details class="dt2 in"><summary>參考法源（${a.laws.length}）</summary><ul class="pts">${a.laws.map(l => `<li>${esc(l)}</li>`).join('')}</ul></details>` : ''}
    <div class="ab">${a.cross ? '<button data-tab="cmp">看兩約比對</button>' : ''}${a.issues.length ? `<button data-iss="${a.issues[0].d}:${a.issues[0].id}">到契約看修改文字（${a.issues.length} 則）</button>` : ''}</div></section>`).join('') + `<div class="src">由規則比對原文產生，沒有使用 AI。寄出前請核對原文與法源；外國法請由當地律師確認。</div>`;
T.desk = () => window.DESK ? DESK.T() : '';
T.risk = () => { const r = DOC.r, st = LS.get('st:' + DOC.id, {}), bad = r.issues.filter(x => !x.good), good = r.issues.filter(x => x.good), D = window.DESK;
  const li = x => `<button class="rk2 ${st[x.id] ? 'done' : ''}" data-rk="${x.id}"><span><b>${esc(D.cleanT(x).t)}</b><small>${esc((x.sug && x.sug.zh) || x.detail)}</small></span><span class="rm"><span class="tag">${esc(x.anchor ? (r.blocks[x.anchor.i].ref ? (r.zhDoc ? '第 ' + r.blocks[x.anchor.i].ref + ' 條' : '§' + r.blocks[x.anchor.i].ref) : '前言') : '全文')}</span>${x.good ? '' : D.prio(x)}</span></button>`;
  const order = ['law', 'missing', 'position', 'conflict', 'vague', 'form', 'lawnote', 'other'], g = order.map(k => [k, bad.filter(x => D.cat(x) === k)]).filter(x => x[1].length);
  return `<div class="pg-h"><h1>問題清單</h1><small>${bad.length} 則・依問題性質分類・點一則到原文看批註</small></div>${g.map(([k, xs]) => `<div class="lb2"><span class="cat c-${k}">${D.icon(k)}${esc(D.catName(k))}</span><small>${xs.length}</small></div><div class="card">${xs.map(li).join('')}</div>`).join('')}
  ${good.length ? `<details class="dt2"><summary>目前對我方有利，保留即可（${good.length}）</summary><div class="sub">對方可能要求修改。匯出時不會寫進修訂版。</div><div class="card">${good.map(li).join('')}</div></details>` : ''}${DOC.me ? '' : '<div class="src">還沒選我方，以中立立場列出。到「更多」可以選。</div>'}`; };
T.cmp = () => { const c = CASE.cmp, L = { '高': 's0', '中': 's1', '低': 's2', '提示': 's3', '無': 'sg' };
  return `<div class="pg-h"><h1>兩約比對</h1></div><div class="lb2">衝突與風險</div>${c.con.map(x => `<section class="an2 c"><h4><i class="d ${L[x.lv]}"></i>${esc(x.title)}</h4><p>${esc(x.why)}</p>${x.act ? `<p class="act">${esc(x.act)}</p>` : ''}<details class="dt2 in"><summary>兩邊的原文</summary>${x.refs.map(qbox).join('')}</details>${x.issue ? `<div class="ab"><button data-iss="${x.issue.d}:${x.issue.id}">看修改文字</button></div>` : ''}</section>`).join('')}
  <div class="lb2">逐項對照</div><div class="card tw"><table class="cpt"><tr><th></th>${c.names.map(n => `<th>${esc(n)}</th>`).join('')}</tr>${c.rows.map(r => `<tr><th>${esc(r.name)}</th>${r.cells.map((v, k) => `<td>${v.i != null ? `<button data-src="${k}:${v.i}">${esc(v.t)}</button>` : esc(v.t)}</td>`).join('')}</tr>`).join('')}</table></div><div class="src">「沒寫」代表用關鍵字找不到，不等於契約一定沒有。</div>`; };
T.more = () => { const row = (k, t, s) => `<button class="row" ${k}><span class="t"><b>${t}</b><small>${s}</small></span>${CHEV}</button>`;
  return `<div class="pg-h"><h1>更多</h1></div><div class="card">${row('data-act="mesheet"', '我方是誰', DOC.me ? esc(DOC.me) : '還沒選')}${row('data-act="reqsheet"', '修改要求', CASE.req ? esc(CASE.req.slice(0, 40)) + '…' : '沒有填')}${row('data-act="view"', '顯示方式', '中文對照、在原文顯示修改、用語標記')}</div>
  <div class="card">${row('data-tab="chk"', '檢核表', '這類契約該有的條款，有沒有寫')}${row('data-tab="tbl"', '期間與定義詞', '所有天數、年限與名詞定義')}${row('data-tab="ck"', '課程審閱清單', '需要解鎖碼')}</div>`; };

/* ---------- 匯出 ---------- */
function exportMenu() { const dx = DOC.kind === 'docx' && DOC.buf;
  sheet(`<h3>匯出「${esc(DOC.short || DOC.name)}」</h3>${dx ? `<div class="sp">原檔不會變，另存新檔。標「不適用」和對我方有利的條款不會寫進去。${DOC.mk ? '原本的修訂與批註會保留。' : ''}</div><button class="btn" data-xp="track">修訂版 Word（追蹤修訂＋批註）</button><button class="btn sec2" data-xp="plain">只加批註</button>` : '<div class="sp">這份不是 Word 檔，沒辦法直接在原檔上修訂。可以匯出審閱意見。</div>'}<button class="btn sec2" data-xp="memo">審閱意見 Word（回答＋風險清單）</button>`); }
const XP = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
const wp = (t, o = {}) => `<w:p><w:pPr>${o.h ? '<w:keepNext/>' : ''}<w:spacing w:before="${o.h ? 240 : 0}" w:after="80" w:line="360" w:lineRule="auto"/>${o.li ? '<w:ind w:left="360"/>' : ''}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="標楷體"/>${o.h ? '<w:b/>' : ''}<w:sz w:val="${o.s || 24}"/></w:rPr><w:t xml:space="preserve">${XP(t)}</w:t></w:r></w:p>`;
async function memoDoc() {
  const h = [wp('審閱意見：' + DOC.name, { h: 1, s: 32 })]; if (CASE.docs.length > 1) h.push(wp('對照：' + CASE.docs.filter(d => d !== DOC).map(d => d.name).join('、')));
  h.push(wp('一、回答', { h: 1, s: 28 })); CASE.ans.forEach((a, k) => { h.push(wp(`${k + 1}. ${CASE.req ? a.q : '整體'}`, { h: 1 }), wp('結論：' + a.tag)); if (a.alt) h.push(wp('可以考慮的標題：' + a.alt)); a.pts.forEach(p => h.push(wp('・' + p, { li: 1 }))); if (a.quotes.length) h.push(wp('引用條文：' + a.quotes.map(qref).join('、'), { li: 1 })); (a.laws || []).forEach(l => h.push(wp('法源：' + l, { li: 1 }))); });
  if (CASE.cmp) { h.push(wp('二、兩約比對', { h: 1, s: 28 })); CASE.cmp.con.forEach(x => { h.push(wp(`【${x.lv}】${x.title}`, { h: 1 }), wp(x.why)); if (x.act) h.push(wp('建議：' + x.act)); }); }
  h.push(wp((CASE.cmp ? '三' : '二') + '、風險清單', { h: 1, s: 28 })); const st = LS.get('st:' + DOC.id, {});
  for (const x of DOC.r.issues.filter(x => !x.good && st[x.id] !== 'na')) { h.push(wp(`【${window.DESK ? DESK.catName(DESK.cat(x)) + '｜需處理優先度 ' + x.sev : x.sev}】${window.DESK ? DESK.cleanT(x).t : x.title}`, { h: 1 }), wp(x.detail + (x.cross || ''))); if (x.sug && x.sug.zh) h.push(wp('建議：' + x.sug.zh)); for (const e of (x.sug && x.sug.edits) || []) if (e.ins && e.ins.trim()) h.push(wp('建議文字：' + e.ins.trim(), { li: 1 })); }
  h.push(wp('本文件由規則比對產生，沒有使用 AI，需由律師核對後使用。', { s: 20 }));
  const z = new JSZip(); z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${h.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  return z.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
async function exportDoc(mode) { const base = DOC.name.replace(/\.\w+$/, ''); busy(true);
  try { if (mode === 'memo') { download(await memoDoc(), base + '_審閱意見.docx'); closeSheet(); toast('已匯出審閱意見'); }
    else { const st = LS.get('st:' + DOC.id, {}), skip = {}; DOC.r.issues.forEach(x => { if (st[x.id] === 'na' || x.good) skip[x.id] = 1; });
      const o = await CR.exportReview(DOC.buf.slice(0), DOC.r, { author: '契約審閱台', track: mode === 'track', me: DOC.me, skip }, JSZip); closeSheet(); download(o.blob, base + (mode === 'track' ? '_修訂版.docx' : '_批註版.docx')); toast(`已加入 ${o.comments} 則批註${mode === 'track' ? `、${o.changes} 處修訂` : ''}`); }
  } catch (e) { console.error(e); toast('匯出失敗：' + e.message); } busy(false); }

/* ---------- 事件 ---------- */
document.addEventListener('input', e => { if (e.target.id === 'req') NEW.req = e.target.value; });
document.addEventListener('click', async e => { const t = e.target.closest('[data-side],[data-main],[data-rm],[data-act="go"],[data-act="reqsheet"],[data-act="reqsave"],[data-case],[data-di],[data-src],[data-iss]'); if (!t) return; const d = t.dataset;
  if (d.side) { const [k, p] = [d.side.slice(0, d.side.indexOf(':')), d.side.slice(d.side.indexOf(':') + 1)]; const x = NEW.docs[+k]; x.me = x.me === p ? null : p; if (+k === 0) guessSide(NEW.docs); render(); }
  else if (d.main) { NEW.docs.unshift(NEW.docs.splice(+d.main, 1)[0]); render(); }
  else if (d.rm) { NEW.docs.splice(+d.rm, 1); render(); }
  else if (d.act === 'go') { const c = build(NEW.docs, NEW.req.trim()); NEW = { docs: [], req: '' }; openCase(c); saveCase(); }
  else if (d.case) { const c = await DB.run('readonly', s => s.get(d.case)); if (c) { c.docs.forEach(prep); c.docs.forEach(x => { if (x.dec && !Object.keys(LS.get('dec:' + x.id, {})).length) { LS.set('dec:' + x.id, x.dec); LS.set('log:' + x.id, x.log || []); } }); openCase(build(c.docs, c.req, c)); } }
  else if (d.di) { DI = +d.di; DOC = CASE.docs[DI]; window.RV && RV.reset(); render(); }
  else if (d.src) { const [a, b] = d.src.split(':'); go(+a); TAB = 'rev'; LS.set('mkon', false); render(); jump(+b); }
  else if (d.iss) { const k = d.iss.indexOf(':'); go(+d.iss.slice(0, k)); TAB = 'rev'; LS.set('mkon', false); render(); RV.focus(d.iss.slice(k + 1)); }
  else if (d.act === 'reqsheet') sheet(`<h3>要求</h3><textarea class="paste req" id="req2" aria-label="要求" style="background:var(--fill)">${esc(CASE.req)}</textarea><button class="btn" data-act="reqsave">重新回答</button>`);
  else if (d.act === 'reqsave') { CASE.req = $('#req2').value.trim(); closeSheet(); refresh(); TAB = 'sum'; render(); }
});
function go(k) { if (k !== DI) { DI = k; DOC = CASE.docs[k]; RV.reset(); } }
['dragover', 'drop', 'dragleave'].forEach(n => addEventListener(n, e => { e.preventDefault(); document.body.classList.toggle('dragging', n === 'dragover'); if (n === 'drop' && e.dataTransfer.files.length) { VIEW = 'home'; addFiles([...e.dataTransfer.files]); } }));
