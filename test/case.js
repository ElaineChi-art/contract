// 多檔＋委託事項的完整流程（只在本機跑）：node test/case.js 委託.txt 檔1 檔2 [-v]
const fs = require('fs'), JSZip = require('jszip'), CR = require('../docs/engine.js'), X = require('../docs/more.js');
(async () => {
  const a = process.argv.slice(2).filter(x => x[0] !== '-'), v = process.argv.includes('-v'), me = (process.argv.find(x => x.startsWith('-me=')) || '').slice(4).split(',');
  const req = a[0] === 'none' ? '' : fs.readFileSync(a[0], 'utf8'), docs = [];
  for (const [k, f] of a.slice(1).entries()) { const paras = /docx$/.test(f) ? await CR.readDocx(fs.readFileSync(f), JSZip) : CR.textParas(fs.readFileSync(f, 'utf8')); const r = X.analyze(paras, {}); const p = r.pinfo.find(p => p.term === me[k]) || (me[0] === 'none' ? null : r.pinfo.find(p => p.role === (me[0] || 'seller'))); X.side(r, p && p.term); docs.push({ name: f.split('/').pop(), short: '檔案' + (k + 1), r, me: p && p.term }); }
  const cmp = docs.length > 1 ? X.compare(docs) : null, ans = X.answer(req, docs, cmp);
  for (const d of docs) { console.log('\n###', d.name, '我方', d.me, JSON.stringify(d.r.pinfo)); const f = Object.assign({}, d.r.facts); delete f.products; console.log(JSON.stringify(f)); const c = {}; d.r.issues.forEach(x => c[x.good ? '有利' : x.sev] = (c[x.good ? '有利' : x.sev] || 0) + 1); console.log(c, '共', d.r.issues.length); for (const x of d.r.issues) console.log(`  [${x.good ? '有利' : x.sev}] ${x.rule} ${x.title}${v && x.anchor ? '\n      > ' + x.anchor.text.slice(0, 110) : ''}`); }
  if (cmp) { console.log('\n### 比對'); cmp.rows.forEach(r => console.log(r.name, '|', r.cells.map(c => c.t).join(' | '))); cmp.con.forEach(c => console.log(`[${c.lv}] ${c.title}｜${c.why}｜${c.act}`)); }
  console.log('\n### 回答'); ans.forEach(x => { console.log('\nQ', x.q, '\n→', x.tag, x.alt ? '｜折衷標題 ' + x.alt : ''); x.pts.forEach(p => console.log('  -', p)); console.log('  引用', x.quotes.map(q => docs[q.d].short + ':' + docs[q.d].r.blocks[q.i].ref).join(', '), '｜', x.issues.length, '則'); });
})();
