// 匯出檢查：node test/export.js 原檔.docx 輸出.docx [我方]
const fs = require('fs'), JSZip = require('jszip'), CR = require('../docs/engine.js'), X = require('../docs/more.js');
(async () => { const b = fs.readFileSync(process.argv[2]), p = await CR.readDocx(b, JSZip), r = X.analyze(p, { me: process.argv[4] || null }), skip = {}; r.issues.forEach(x => { if (x.good) skip[x.id] = 1; }); const o = await CR.exportReview(b, r, { me: r.me, skip }, JSZip); fs.writeFileSync(process.argv[3], o.blob); console.log(o.comments, o.changes); })();
