// 「找條款」在 CUAD 律師標註上的成績：node test/findereval.js cuad.json（由 test/make_fixtures.py 產生；公開資料）
// 段落層級：段落與某類型的標註重疊＝正例；文件層級：整份有沒有這類條款。
const fs = require('fs'), F = require('../docs/finder.js');
(async () => {
  const D = JSON.parse(fs.readFileSync(process.argv[2], 'utf8')), v = process.argv.includes('-v');
  const S = {}, s = k => (S[k] = S[k] || { tp: 0, fp: 0, fn: 0, dtp: 0, dfp: 0, dfn: 0 });
  for (const d of D) {
    const paras = []; const re = /\S[\s\S]*?(?=\n\s*\n|$)/g; let m; while ((m = re.exec(d.text))) paras.push({ a: m.index, z: m.index + m[0].length, t: m[0].replace(/\s+/g, ' ') });
    const P = await F.classify(paras.map(p => p.t));
    for (const id of F.LABELS) {
      const an = d.ann.filter(x => x[0] === id); let any = false, anyT = an.length > 0;
      paras.forEach((p, k) => { const pred = (P[k][id] || 0) >= 0.5, tru = an.some(x => x[1] < p.z && x[2] > p.a); if (pred) any = true; const e = s(id); if (pred && tru) e.tp++; else if (pred) e.fp++; else if (tru) e.fn++; });
      const e = s(id); if (any && anyT) e.dtp++; else if (any) e.dfp++; else if (anyT) e.dfn++;
    }
  }
  const sum = k => Object.values(S).reduce((a, e) => a + e[k], 0), pct = (a, b) => b ? (100 * a / b).toFixed(1) + '%' : '—';
  if (v) for (const [k, e] of Object.entries(S)) console.log(k.padEnd(48), '段落 召回', pct(e.tp, e.tp + e.fn).padStart(6), '精確', pct(e.tp, e.tp + e.fp).padStart(6), '｜文件 召回', pct(e.dtp, e.dtp + e.dfn).padStart(6), '精確', pct(e.dtp, e.dtp + e.dfp).padStart(6));
  const o = process.argv.indexOf('-o'); if (o > 0) { const r = (a, b) => b ? +(a / b).toFixed(3) : null; fs.writeFileSync(process.argv[o + 1], JSON.stringify({ impl: F.impl.id, n: D.length, at: new Date().toISOString().slice(0, 10),
    para: { recall: r(sum('tp'), sum('tp') + sum('fn')), precision: r(sum('tp'), sum('tp') + sum('fp')) }, doc: { recall: r(sum('dtp'), sum('dtp') + sum('dfn')), precision: r(sum('dtp'), sum('dtp') + sum('dfp')) },
    types: Object.fromEntries(Object.entries(S).map(([k, e]) => [k, { pr: r(e.tp, e.tp + e.fn), pp: r(e.tp, e.tp + e.fp), dr: r(e.dtp, e.dtp + e.dfn), dp: r(e.dtp, e.dtp + e.dfp) }])) })); }
  console.log(`CUAD ${D.length} 份｜段落層級 召回 ${pct(sum('tp'), sum('tp') + sum('fn'))} 精確 ${pct(sum('tp'), sum('tp') + sum('fp'))}｜文件層級 召回 ${pct(sum('dtp'), sum('dtp') + sum('dfn'))} 精確 ${pct(sum('dtp'), sum('dtp') + sum('dfp'))}｜實作 ${F.impl.id}`);
})();
