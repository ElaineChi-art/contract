const fs=require('fs'),CR=require('../docs/engine.js');
const t=fs.readFileSync(process.argv[2],'utf8').replace(/=== p\d+ ===/g,'\n');
const r=CR.review(CR.textParas(t));
if(process.argv.includes('-b')) r.blocks.forEach(b=>console.log(b.i,b.kind,JSON.stringify(b.ref),b.text.slice(0,80)));
console.log('段落',r.blocks.length,'定義',Object.keys(r.defs).slice(0,15).join(' | '));
for(const x of r.issues) console.log(`[${x.sev}] ${x.rule} @${x.where.slice(0,5).map(i=>r.blocks[i].ref||i).join(',')} ${x.title}`);
