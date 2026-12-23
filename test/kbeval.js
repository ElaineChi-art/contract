// 用 contract-kb 的公開範本自我檢驗比對器：node test/kbeval.js 範本.json（由 test/make_fixtures.py 產生）
const fs = require('fs'), path = require('path'), CR = require('../docs/engine.js'), K = require('../docs/kbmatch.js');
const idx = JSON.parse(fs.readFileSync(path.join(__dirname, '../docs/kb/index.json'), 'utf8'));
const tpl = JSON.parse(fs.readFileSync(process.argv[2], 'utf8')), v = process.argv.includes('-v');
const load = t => JSON.parse(fs.readFileSync(path.join(__dirname, '../docs/kb', idx.tw.find(x => x.type === t).file), 'utf8'));
let mOk = 0, mN = 0, nFalse = 0, detOk = 0, detN = 0, xFound = 0, xN = 0, numFalse = 0;
const types = idx.tw.map(t => t.type);
for (const [k, d] of tpl.entries()) {
  if (!types.includes(d.type)) continue;
  const { blocks, title } = CR.structure(CR.textParas(d.text));
  const det = K.detect(idx, d.title, d.text); detN++; if (det[0] && det[0].type === d.type) detOk++; else if (v) console.log('類型', d.title, '→', det[0] && det[0].label);
  const r = K.check(load(d.type), blocks);
  const m = r.rows.filter(x => x.k === 'M'); mN += m.length; mOk += m.filter(x => x.st !== 'missing').length;
  nFalse += r.rows.filter(x => x.k === 'N' && x.st === 'hit').length; numFalse += r.issues.filter(x => x.rule === 'tw_num').length;
  if (v) { const miss = m.filter(x => x.st === 'missing'); if (miss.length) console.log(d.type, '漏', miss.map(x => x.title + ':' + x.score).join('｜')); r.rows.filter(x => x.st === 'hit').forEach(x => console.log('  N誤報', x.title, '<', x.sent)); r.issues.filter(x => x.rule === 'tw_num').forEach(x => console.log('  數字', x.detail)); }
  // 對照：拿另一種類型的規則來比，看「找到」比例
  const other = types[(types.indexOf(d.type) + 17) % types.length];
  const r2 = K.check(load(other), blocks); const m2 = r2.rows.filter(x => x.k === 'M'); xN += m2.length; xFound += m2.filter(x => x.st === 'ok').length;
}
console.log(`類型辨識 ${detOk}/${detN}｜同類型應記載事項找到 ${mOk}/${mN}（${(100 * mOk / mN).toFixed(1)}%）｜範本被判不得記載 ${nFalse}｜數字誤報 ${numFalse}｜他類型規則誤判為已記載 ${xFound}/${xN}（${(100 * xFound / xN).toFixed(1)}%）`);
