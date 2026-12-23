/* 進階審閱：通用規則、我方立場、跨約比對、回答委託事項、標題變更分析、讀取 Word 修訂與批註。
   全部在本機執行；只依原文比對，不呼叫任何模型或外部服務。判斷不了的就寫「規則無法回答」。 */
(function (G) {
'use strict';
const CR = (typeof module !== 'undefined' && module.exports) ? require('./engine.js') : G.CR;
const CJK = /[一-鿿]/;
const R = b => b.ref || ('第' + (b.i + 1) + '段');
const GEN = '本工具通用規則（關鍵字比對，需人工確認）';

/* ---------- 國家／地區 ---------- */
const PLACES = [
  ['新加坡', /Singapore|新加坡/i], ['馬來西亞', /Malaysia|馬來西亞/i], ['印尼', /Indonesia|印尼|印度尼西亞|\bPT\.?\s+[A-Z][a-z]/], ['泰國', /Thailand|泰國/i], ['越南', /Viet\s?nam|越南/i], ['菲律賓', /Philippines|菲律賓/i],
  ['台灣', /Taiwan|Republic of China|臺灣|台灣|中華民國|Taipei|臺北|台北/i], ['中國大陸', /People[’']s Republic of China|\bPRC\b|mainland China|中國大陸|大陸地區|中华人民共和国/i], ['香港', /Hong Kong|香港/i], ['澳門', /Maca[ou]|澳門/i],
  ['日本', /Japan|日本/i], ['韓國', /\bKorea|韓國/i], ['印度', /\bIndia\b|印度(?!尼)/i], ['澳洲', /Australia|澳洲|澳大利亞/i], ['紐西蘭', /New Zealand|紐西蘭/i], ['美國', /United States of America|\bU\.?S\.?A\.?\b|(?:State|Commonwealth) of [A-Z][a-z]+|Delaware|California|New York|美國/], ['加拿大', /Canada|加拿大/i],
  ['英國', /United Kingdom|England|\bU\.K\.|英國/i], ['德國', /Germany|德國/i], ['法國', /\bFrance\b|法國/i], ['歐盟', /European Union|歐盟/i], ['阿聯', /United Arab Emirates|\bUAE\b|Dubai|阿聯|杜拜/i],
];
const placesIn = t => PLACES.filter(p => p[1].test(t)).map(p => p[0]);

/* ---------- 當事人：角色詞＋名稱＋買方／賣方 ---------- */
const SELLERW = /PRINCIPAL|SUPPLIER|SELLER|MANUFACTURER|VENDOR|LICENSOR|LANDLORD|LESSOR|授權人|賣方|供應|出租人/i, BUYERW = /DISTRIBUTOR|DEALER|RESELLER|BUYER|PURCHASER|CUSTOMER|LICENSEE|AGENT|TENANT|LESSEE|被授權人|買方|經銷商|承租人/i;
function partyInfo(r) {
  const head = r.blocks.slice(0, 14).map(b => b.text).join('\n'), all = r.blocks.map(b => b.text).join('\n');
  return (r.parties || []).map(p => {
    let name = '', m, desc = '';
    const q = p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    if (CJK.test(p)) {
      m = head.match(new RegExp('([\\u4e00-\\u9fff A-Za-z.,]{2,40}?)\\s*[（(](?:以下|下)(?:簡稱|稱)(?:為|：|:)?[「“"]?' + q)) || head.match(new RegExp(q + '\\s*[：:]\\s*([^\\n（(，,；;]{2,40})'));
      if (m) name = m[1].trim();
      // 「授權人（以下簡稱甲方）：某某公司」：括號前是角色、冒號後才是名稱
      const aft = head.match(new RegExp('([\\u4e00-\\u9fff]{2,6}人|[買賣]方)?\\s*[（(](?:以下|下)(?:簡稱|稱)(?:為|：|:)?[「“"]?' + q + '[」”"]?[）)]\\s*[：:]\\s*([^\\n]{2,40}?)(?=\\s|$)')); if (aft) { desc = aft[1] || ''; name = aft[2]; }
      const c = name.match(/[一-鿿]{2,20}?(?:股份有限公司|有限公司)$/); if (c) { name = c[0]; const k = name.lastIndexOf('如下'); if (k >= 0) name = name.slice(k + 2); }
      name = name.replace(/^[）)、\s]+/, '');
    } else {
      m = head.match(new RegExp('(?:between|and|,)\\s+([A-Z][^()“”"]{2,90}?)(?:,?\\s*(?:incorporated|a (?:company|corporation|limited)|an? [A-Z]|having|with its|organi[sz]ed|whose)[^()]*)?\\s*\\([^()]{0,60}[“"]' + q + '[”"]'));
      if (m) name = m[1].replace(/^.*\bbetween\s+/i, '').replace(/,\s*$/, '').trim();
    }
    if (desc) { if (/^被|買|承租|受/.test(desc)) return { term: p, name, role: 'buyer' }; if (/授權人|賣|出租|委託/.test(desc)) return { term: p, name, role: 'seller' }; }
    let role = BUYERW.test(p) && !/^授權人$/.test(p) ? 'buyer' : SELLERW.test(p) ? 'seller' : null;
    if (!role && CJK.test(p)) { const n = re => (all.match(new RegExp(q + '[^。，；]{0,10}(?:' + re + ')', 'g')) || []).length;
      const s = n('供應|提供產品|製造|製作|交貨|出貨') + (new RegExp('由' + q + '授權').test(all) ? 3 : 0) + (new RegExp('取得' + q + '授權').test(all) ? 3 : 0), b = n('銷售|採購|訂購|付款|支付|經銷|下訂') + (new RegExp('由' + q + '(?:取得|於)').test(all) ? 2 : 0);
      r._roleScore = Object.assign(r._roleScore || {}, { [p]: s - b }); }
    return { term: p, name, role };
  }).map((x, k, arr) => { if (!x.role && arr.length === 2 && r._roleScore) { const d = (r._roleScore[arr[0].term] || 0) - (r._roleScore[arr[1].term] || 0); if (d) x.role = (k === 0) === (d > 0) ? 'seller' : 'buyer'; } return x; });
}

/* ---------- 通用規則 ---------- */
const MON = { january: 1, february: 2, march: 3, april: 4, may: 5, june: 6, july: 7, august: 8, september: 9, october: 10, november: 11, december: 12 };
function dateIn(t) {
  let m = t.match(/\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2})(?:\^?\(?(?:st|nd|rd|th)\)?)?,?\s+(\d{4})/i); if (m) return { y: +m[3], m: MON[m[1].toLowerCase()], d: +m[2], raw: m[0] };
  m = t.match(/\b(\d{1,2})(?:st|nd|rd|th)?\s+(?:day of\s+)?(January|February|March|April|May|June|July|August|September|October|November|December),?\s+(\d{4})/i); if (m) return { y: +m[3], m: MON[m[2].toLowerCase()], d: +m[1], raw: m[0] };
  m = t.match(/(?:中華\s*民\s*國\s*)?(\d{2,4})\s*年[\s\n]{0,6}(\d{1,2})\s*月[\s\n]{0,6}(\d{1,2})\s*日/); if (m) return { y: +m[1] < 1000 ? +m[1] + 1911 : +m[1], m: +m[2], d: +m[3], raw: m[0] };
  return null;
}
const iso = d => `${d.y}/${d.m}/${d.d}`;
// 看得出疾病名稱的字根（醫學字根通用清單，不是特定產品）
const DISEASE = /\b[A-Za-z]*(?:onco|cancer|tumou?r|carcin|diabet|glyc(?:em)|hypertens|arthrit|hepatit|alzheim|parkinson|stroke|asthma|antivir)[A-Za-z]*\b|抗癌|癌|腫瘤|糖尿|高血壓|肝炎|失智|中風/i;
const REGULATED = /dietary|supplement|nutraceutical|health food|functional food|pharmaceutical|medicin(?:e|al)|\bdrugs?\b|cosmetic|medical device|infant formula|保健|健康食品|健康產品|營養補充|藥品|化粧品|化妝品|醫療器材|食品/i;

function extra(r, opt) {
  const out = [], B = r.blocks, P = B.filter(b => b.kind === 'para');
  const main = P.filter(b => !(B.slice(0, b.i).some(x => x.appendix)));
  const all = P.map(b => b.text).join('\n'), zh = r.zhDoc, pi = r.pinfo;
  const S = (pi.find(p => p.role === 'seller') || {}).term, D = (pi.find(p => p.role === 'buyer') || {}).term;
  const the = p => p ? 'the ' + p : 'the relevant party', The = p => p ? 'The ' + p : 'The relevant party';
  const AG = r.defs.AGREEMENT ? 'this AGREEMENT' : 'this Agreement', PR = r.defs.PRODUCT ? 'the PRODUCT' : r.defs.Products ? 'the Products' : 'the products';
  const ops = main.filter(b => !/^IN WITNESS|立契約(?:書)?人/i.test(b.text) && b.text.length > 40), last = ops[ops.length - 1] || P[P.length - 1];
  const has = re => re.test(all), find = re => main.find(b => re.test(b.text));
  const add = (rule, sev, b, hit, title, detail, sug, o = {}) => { if (!b) return; out.push(Object.assign({ rule, sev, title, where: [b.i, ...(o.also || [])], hits: hit ? [hit] : [], detail, quote: '', src: o.src || GEN, laws: o.laws || [], fix: [], anchorI: b.i, gen2: true, sug: Object.assign({ edits: [], zh: '', why: '', alt: [], fav: null }, sug) }, {})); };
  const app = (b, ins) => ({ i: b.i, a: b.text.length, z: b.text.length, ins: (/[一-鿿。]$/.test(b.text) ? '' : ' ') + ins }), np = (b, ins) => ({ i: b.i, after: true, ins });
  const rep = (b, w, ins) => { const k = b.text.indexOf(w); return { i: b.i, a: k, z: k + w.length, ins }; };
  const SALE = r.kind === 'distribution' || /sale (?:of|and purchase)|purchase order|採購|買賣|訂單/i.test(all) && r.kind !== 'nda' && r.kind !== 'employment' && r.kind !== 'lease';
  let m, b;

  // 1 生效日已過
  const hb = P.slice(0, 4).find(x => /made (?:on|as of|and entered)|effective|entered into|生效/i.test(x.text) && dateIn(x.text));
  if (hb) { const d = dateIn(hb.text), t = opt.today || new Date(), dt = new Date(d.y, d.m - 1, d.d), days = (t - dt) / 864e5;
    if (days > 0 && days < 366) add('eff_past', '中', hb, d.raw, `契約日期 ${iso(d)} 已經過了`, '如果這份還沒簽，照簽會讓契約溯及既往：契約期間、續約通知日都從過去起算，也可能把簽約前的往來納入。已經簽好的契約可忽略這一則。', zh ? { zh: '生效日改為最後一方簽署之日。' } : { zh: '生效日改為最後一方簽署之日。', edits: [rep(hb, d.raw, '[the date of the last signature below]')] }); }

  // 2 自動續約但沒寫首期多長
  b = main.find(x => /automatic(?:ally)?[^.]{0,30}renew|renewed automatically|自動(?:續約|延續|展延)/i.test(x.text));
  if (b) { const scope = main.filter(x => x.art === b.art || x.i === b.i).map(x => x.text).join('\n') + (zh ? '\n' + all : '');
    const pre = scope.slice(0, Math.max(0, scope.search(/automatic(?:ally)?|renew/i)));
    if (!zh && !/initial (?:term|period)|(?:term|period) of|continue (?:for|until)|remain in (?:full )?(?:force|effect)[^.]{0,30}(?:for|until)|expir(?:e|y) on/i.test(pre + ' ' + (scope.match(/initial (?:term|period)[^.]*/i) || [''])[0])) add('term_initial', '中', b, (b.text.match(/automatic\w*/i) || [])[0], `${R(b)}：寫了自動續約，但沒寫第一期多長`, '條文直接從續約開始寫，第一期的長度要用推算的；續約通知的截止日也因此不確定。', { zh: '補上第一期的期間，並讓續約通知從「當期屆滿日」回推。', edits: [app(b, 'The initial term shall be [one (1)] year from the effective date, and any notice of non-renewal shall be given before the expiry of the then-current term.')], why: '期間是終止、續約、競業與保密年限的起點。' }); }

  // 3 立即終止 vs 任何終止都要先通知 N 天
  const now = main.find(x => /terminat[^.]{0,60}(?:forthwith|immediately|with immediate effect)|(?:forthwith|immediately)[^.]{0,40}terminat|立即終止/i.test(x.text));
  const anyN = main.find(x => { const k = x.text.match(/terminat\w*[^.]{0,40}for any reason[^.]{0,160}?\((\d+)\)\s*-?\s*days?|(?:任何|不論)[^。]{0,8}(?:原因|事由)[^。]{0,10}終止[^。]{0,30}(\d+)\s*[日天]前/i); if (k) m = k; return k; });
  if (now && anyN && now.i !== anyN.i) add('term_conflict', '高', anyN, 'for any reason', `${R(now)} 可以立即終止，${R(anyN)} 又要求任何終止都要 ${m[1] || m[2]} 天前通知`, `對方重大違約時，到底能不能馬上終止會有爭議；提前終止的一方可能反被主張違約。`, { zh: `寫明 ${R(now)} 的立即終止不受這個通知期限制。`, edits: zh ? [] : [app(anyN, `This notice period shall not apply to termination under Article ${R(now)}, which takes effect on receipt of the notice or on any later date stated in it.`)], why: '兩條對同一件事給了不同答案。' }, { also: [now.i] });

  // 4 任何違約（不論輕重）都能終止
  b = main.find(x => /any breach of/i.test(x.text) && /terminat|cured|remed/i.test(x.text) && !/material breach/i.test(x.text));
  if (b) add('any_breach', '低', b, 'any breach', `${R(b)}：任何違約都能終止，沒有限於重大違約`, '輕微違約也可以啟動終止，對雙方都一樣；長期合作契約通常限於重大違約。', { zh: '改成「重大違約」。', edits: [rep(b, 'any breach', 'any material breach')] });

  // 5 用對方的訂單格式
  b = main.find(x => x.text.match(/(\w+)['’]s\s+(?:own\s+|standard\s+)*(?:purchase\s+)?order forms?/i)); if (b) { m = b.text.match(/(\w+)['’]s\s+(?:own\s+|standard\s+)*(?:purchase\s+)?order forms?/i);
    if (!/(?:prevail|precedence|supersede)[^.]{0,80}(?:order|terms)|(?:order|terms)[^.]{0,80}(?:prevail|precedence|no effect|not apply)/i.test(all)) add('po_form', '中', b, m[0], `${R(b)}：用 ${m[1]} 的制式訂單下單，沒寫兩邊條款衝突時以誰為準`, '制式訂單背面常印有對方自己的條款（保固、責任、付款）。沒有優先順序，可能被主張已改變本約。', { zh: '加一句：以本約為準，訂單上的其他條款不生效力。', fav: m[1] === D || m[1] === S ? m[1] : null, edits: [app(b, `The terms of ${AG} shall prevail over any terms printed on or referred to in any purchase order, acknowledgement or invoice, which shall have no effect.`)] }); }

  // 6 沒有所有權移轉／保留
  if (SALE) { b = main.find(x => /risk of (?:loss|damage)|\brisk\b[^.]{0,40}(?:pass|transfer)|危險負擔|風險[^。]{0,8}移轉/i.test(x.text)) || main.find(x => /prepayment|prior to shipment|within \w+[^.]{0,12}days[^.]{0,40}invoice|付款方式|匯款/i.test(x.text));
    if (b && !/\btitle (?:to|in)\b|\bownership of\b|title shall|property in the (?:goods|product)|所有權/i.test(all)) add('no_title', '中', b, (b.text.match(/risk of (?:loss|damage)|風險/i) || [])[0], `${R(b)}：沒寫貨物所有權何時移轉`, '只寫了風險或付款，沒寫所有權。買方還沒付清就倒閉或拒付時，賣方能不能取回貨物會有爭議。', { fav: D || null, zh: '加上「付清前保留所有權」。', edits: [zh ? app(b, '貨款付清前，貨物所有權仍屬賣方。') : app(b, `Title to ${PR} shall remain with ${the(S)} until ${the(S)} has received payment in full, notwithstanding the passing of risk.`)] }, { src: /singapore/i.test(r.law || '') ? GEN + '；參照 Sale of Goods Act 1979 (Singapore) s 20：除另有約定，風險隨所有權移轉' : GEN }); }

  // 7 併購即可終止
  b = main.find(x => /either party|any party|任一方/i.test(x.text) && (m = x.text.match(/\b(?:is )?(?:sold or merged|merged or sold|merged|acquired|undergoes a change of control)\b|被併購|合併/i)) && /terminat|ceases|終止/i.test(x.text + (B[x.i - 1] || {}).text));
  if (b) add('merger_term', '中', b, m[0], `${R(b)}：公司一被併購，對方就能終止`, '這項權利雙方都有。我方被收購、集團重組時，對方可以用它來重談條件或退出，也會影響我方未來併購的價值。', { zh: '改成只在「被競爭對手取得控制權」時才能終止，或限定只有一方可用。', alt: ['排除集團內部重組。'] });

  // 8 法規遵循分配（受管制商品）
  const regHit = REGULATED.exec(all);
  if (SALE && regHit) { const rb = P.find(x => REGULATED.test(x.text));
    const ok = zh ? /(?:應|須|必須|負責)[^。]{0,25}(?:查驗登記|許可|標示|廣告|法規|法令)/.test(all) : new RegExp(`(?:${D || 'distributor|buyer'})[^.]{0,80}(?:shall|must|responsible)[^.]{0,80}(?:comply with|obtain)[^.]{0,80}(?:laws?|regulat|licen[cs]e|permit|label)`, 'i').test(all);
    if (!ok) add('reg_comply', '高', find(/appoint|obligations? of|undertakes to (?:diligently|promote)|promote/i) || rb, null, '受管制的商品，卻沒寫誰負責法規遵循', `條文提到「${regHit[0]}」。這類商品通常涉及分類認定、輸入許可、標示、廣告宣稱、召回通報，沒寫由誰負責，出事時雙方會互推。各國規定不同，實際要件請查當地主管機關。`, { zh: '加一條：由經銷商負責當地許可、標示、廣告與通報，並賠償違反所生損失。', fav: D || null, edits: [zh ? np(last, '經銷商應自行負責授權區域內之產品分類、輸入許可、標示、廣告及不良事件通報等法令遵循，並賠償因違反所生之一切損害。') : np(last, `Regulatory compliance. ${The(D || S)} shall at its own cost confirm the regulatory classification of ${PR}, obtain and maintain all licences and permits, and comply with all laws on import, labelling, advertising and adverse-event reporting in the territory. It shall make no health, medicinal or performance claim that has not been approved in writing by ${the(S)}, shall keep batch records sufficient for a recall, and shall indemnify ${the(S)} against any loss arising from its breach of this clause.`)] }); }
  // 9 產品名稱含疾病字根
  if (SALE && regHit) { const seen = new Set(), w = []; let fb; for (const x of P) { for (const k of x.text.matchAll(new RegExp(DISEASE.source, 'gi'))) if (/^[A-Z]/.test(k[0]) || CJK.test(k[0])) { if (!seen.has(k[0])) { seen.add(k[0]); w.push(k[0]); } fb = fb || x; } }
    if (fb) add('disease_name', '高', fb, w[0], `名稱或文字「${w[0]}」會讓人聯想到疾病`, '食品、保健品或化粧品用帶有疾病意涵的名稱，在許多國家可能被認定為醫療宣稱而違規。這是依字根判斷，名稱能不能用要向當地主管機關或律師確認。', { zh: '簽約前先確認該名稱在當地能不能使用；並約定若需改名、改標示由誰負擔。' }); }

  // 10 跨國買賣未處理 CISG
  const pre = P.slice(0, 5).map(x => x.text).join(' '), cs = placesIn(pre + ' ' + (pi.map(p => p.name).join(' ')));
  if (SALE && cs.length >= 2) { const lb = main.find(x => /governed by|governing law|準據法/i.test(x.text));
    if (lb && !/CISG|Contracts for the International Sale|國際(?:貨物|商品)(?:買賣|銷售)/i.test(all)) add('cisg', '低', lb, (lb.text.match(/governed by|準據法/i) || [])[0], `${R(lb)}：跨國買賣，沒寫要不要適用 CISG（聯合國國際貨物買賣公約）`, '選某國法律時，若該國是締約國，公約可能一併適用。是否適用要看雙方營業地是否都在締約國，需個案確認。', { zh: '不想適用就明文排除。', edits: [zh ? app(lb, '本契約不適用聯合國國際貨物買賣契約公約。') : app(lb, `The United Nations Convention on Contracts for the International Sale of Goods shall not apply to ${AG}.`)] }); }
  // 11 印尼當事人：印尼文版本
  if (cs.includes('印尼') && !/Bahasa|Indonesian (?:language|version|text)|印尼文/i.test(all)) add('lang_id', '中', P.slice(0, 5).find(x => PLACES[2][1].test(x.text)) || P[0], null, '對方是印尼公司，契約沒有處理印尼文版本', '印尼對其國內機構簽的契約有使用印尼文的規定，曾有欠缺印尼文版而爭執效力的案例。本工具沒有核對印尼法原文，請由印尼律師確認。', { zh: '約定同時簽印尼文版，並寫明不一致時以哪一版為準。', edits: zh ? [] : [np(last, `Language. ${AG.replace(/^t/, 'T')} shall be executed in English and in Bahasa Indonesia. In the event of any inconsistency, the English version shall prevail and the Bahasa Indonesia version shall be conformed to it.`)] }, { src: GEN + '；待印尼律師確認' });
  // 12 當事人在授權區域以外
  const F = r.facts; const dp = pi.find(p => p.role === 'buyer'); if (dp && F.territory.length && r.kind === 'distribution') { const k = pre.indexOf('“' + dp.term) >= 0 ? pre.indexOf('“' + dp.term) : pre.indexOf('"' + dp.term); const j = k > 0 ? Math.max(pre.lastIndexOf('), and', k), pre.lastIndexOf('), ', k - 5)) : -1; const own = k > 0 ? placesIn(pre.slice(Math.max(0, j), k)) : [];
    if (own.length === 1 && !F.territory.includes(own[0])) add('terr_foreign', '中', B[F.territoryAt] || P[0], null, `經銷商在${own[0]}，授權區域卻是${F.territory.join('、')}`, '貨物容易流到經銷商自己的市場或鄰近國家；在授權區域當進口商、申請許可，也可能需要當地公司。', { zh: '確認由誰當進口商、是否需要當地實體；並加上禁止區域外銷售。', fav: null }); }
  // 13 進口商約定互相矛盾
  const im1 = main.find(x => /importer of record|進口人|進口商/i.test(x.text)), im2 = main.find(x => /(?:right|reserves?|retains?)[^.]{0,60}\bimport\b/i.test(x.text) && (!im1 || x.i !== im1.i));
  if (im1 && im2) add('importer', '中', im1, (im1.text.match(/importer of record/i) || [])[0], `${R(im1)} 與 ${R(im2)}：誰是進口商、誰能進口，要寫清楚`, '一條指定一方為進口商，另一條保留他方自行進口的權利。報關、稅費與法規責任由誰負擔會混在一起。', { zh: '寫明「進口商」只限它自己買的那批貨；他方自行進口的由他方負責。', edits: zh ? [] : [app(im1, `The party importing a shipment shall be the importer of record for that shipment only.`)] }, { also: [im2.i] });
  // 14 終止後的補償請求
  if (r.kind === 'distribution') { const tb = main.find(x => /(?:upon|after|effect of)[^.]{0,30}(?:termination|expir)|終止後|屆滿後/i.test(x.text)) || main.find(x => /terminat|終止/i.test(x.text));
    if (tb && !/(?:no|not)[^.]{0,60}(?:compensation|indemnity|goodwill)[^.]{0,80}(?:terminat|expir|non-?renew)|(?:terminat|expir)[^.]{0,120}(?:no|not)[^.]{0,40}(?:compensation|goodwill)|終止[^。]{0,40}不得[^。]{0,15}(?:補償|賠償)/i.test(all)) add('no_comp', '中', tb, null, '沒寫終止或不續約時，經銷商能不能要求補償', '經銷商投入推廣後，常在合作結束時主張客戶開發費、投資或商譽補償；有些國家對經銷終止另有強制規定，需查經銷商所在地法。', { fav: D || null, zh: '明文排除終止補償。', edits: [zh ? np(last, '本契約屆滿、不續約或依約終止時，經銷商不得請求商譽、客戶開發、投資或預期利益之補償。') : np(last, `No compensation on termination. Neither the expiry, non-renewal nor lawful termination of ${AG} shall entitle ${the(D)} to any compensation for goodwill, customer base, investment or loss of prospective profits.`)] }); }
  // 15 庫存買回沒寫價格
  b = main.find(x => /(?:sell(?:ing)?\s+back|buy\s?-?back|repurchase)/i.test(x.text) && /stock|inventor/i.test(x.text)); if (b && !/(?:invoice (?:price|value)|book value|price (?:originally )?paid|at (?:the )?(?:cost|invoice)|landed cost|repurchase price)/i.test(b.text)) add('buyback', '中', b, (b.text.match(/sell(?:ing)? back|repurchase|buy-?back/i) || [])[0], `${R(b)}：要處理剩餘庫存，但沒寫買回價格`, '終止時最常吵的就是庫存價格；沒寫就得重新談判，也可能被主張低價買回不合理。', { zh: '寫明買回價（例如原發票價扣除運費稅費）。', edits: [app(b, 'Unless otherwise agreed in writing, any repurchase price shall be the invoice price actually paid, less freight, taxes and reasonable inspection costs.')] });
  // 16 責任上限以「前 12 個月已付金額」計算
  b = main.find(x => /(?:liability)[^.]{0,400}(?:paid|payable|received)[^.]{0,160}(?:preceding|prior|previous|immediately)/i.test(x.text)) ; if (b) add('cap_zero', '低', b, (b.text.match(/(?:immediately )?(?:preceding|prior|previous)/i) || [])[0], `${R(b)}：責任上限以先前已付金額計算，合作初期可能接近零`, '第一年或沒有交易的期間，上限會非常低。受限的一方容易爭執不合理；受保護的一方也要擔心效力。', { fav: S && b.text.includes(S) ? S : null, zh: '改成「已付金額與固定金額，以較高者為準」，爭議較少。' });
  // 17 完整協議沒有「不信賴」聲明
  b = P.find(x => x.text.length > 45 && /entire agreement|entire understanding|supersedes? all|完整(?:之)?(?:協議|合意)/i.test(x.text)); if (b && !/(?:\bnot\b|neither|without|\bno\b)[^.]{0,80}\breli(?:ed|ance|es)\b|non-?reliance|未信賴|並未依賴/i.test(all)) add('non_reliance', '中', b, (b.text.match(/entire agreement|entire understanding|supersedes? all/i) || [])[0], `${R(b)}：完整協議條款沒有「不信賴先前說法」的聲明`, '只說取代先前協議，未必擋得住「簽約前你口頭跟我說……」的不實陳述主張。', { zh: '加上雙方聲明未信賴契約以外的陳述，但保留詐欺責任。', edits: [zh ? app(b, '雙方聲明並未信賴本契約所未記載之任何陳述或保證；但因詐欺所生之責任不受影響。') : app(b, `Each party confirms that it has not relied on any statement or representation not set out in ${AG}, save that nothing in this clause shall limit liability for fraud.`)] }, { src: /singapore/i.test(r.law || '') ? GEN + '；參照 Misrepresentation Act 1967 (Singapore) s 3（排除不實陳述責任的條款須符合合理性要求）' : GEN });
  // 18 同一保護期間，兩處起算點不同
  { const hs = []; for (const x of P) for (const k of x.text.matchAll(/(?:\((\d+)\)|\b(\d+))[\s-]*(month|year|day)s?\s+(?:[a-z ]{0,20})?from\s+(?:the |its |their )?([^,.;()]{4,60})/gi)) hs.push({ b: x, n: +(k[1] || k[2]), u: k[3].toLowerCase(), from: k[4].trim(), raw: k[0], topic: (x.text.match(/protect\w*|warrant\w*|licen[cs]\w*|confidential\w*/i) || [''])[0].slice(0, 6).toLowerCase() });
    const kind = s => /approv/i.test(s) ? 'approval' : /effective/i.test(s) ? 'effective' : /deliver|receipt/i.test(s) ? 'delivery' : /terminat|expir/i.test(s) ? 'end' : /sign/i.test(s) ? 'sign' : null;
    outer: for (const x of hs) for (const y of hs) if (x.b.i < y.b.i && x.n === y.n && x.u === y.u && x.topic && x.topic === y.topic && kind(x.from) && kind(y.from) && kind(x.from) !== kind(y.from)) { add('start_mismatch', '中', y.b, y.raw, `${R(x.b)} 與 ${R(y.b)}：同樣 ${x.n} ${({ month: '個月', year: '年', day: '天' })[x.u]}，起算日不同`, `一處從「${x.from}」起算，一處從「${y.from}」起算，到期日會差很多。`, { zh: `統一起算日。`, edits: [rep(y.b, y.from, x.from)] }, { also: [x.b.i] }); break outer; } }
  // 19 貿易條件代碼不是 Incoterms
  { const IN = ['EXW', 'FCA', 'CPT', 'CIP', 'DAP', 'DPU', 'DDP', 'FAS', 'FOB', 'CFR', 'CIF', 'DAT', 'DAF', 'DES', 'DEQ', 'DDU']; for (const x of P) { const k = x.text.match(/(?:貿易條件|交易條件|Incoterms?|trade terms?|delivery terms?)[^A-Za-z]{0,6}([A-Z]{3})\b/); if (k && !IN.includes(k[1])) { add('incoterm', '高', x, k[1], `${R(x)}：「${k[1]}」不是國際貿易條件（Incoterms）的代碼`, '沒有這個代碼，運費、保險、風險由誰負擔就不明確。如果這份是掃描檔，也可能是文字辨識錯誤，請先核對原檔。', { zh: '改成正確代碼並加上地點與版本，例如「CIF [港口]（Incoterms® 2020）」。' }); break; } } }
  // 20 明示「同意將來再協議」
  return out;
}

/* ---------- 契約事實（跨約比對用） ---------- */
function facts(r) {
  const B = r.blocks, P = B.filter(b => b.kind === 'para'), all = P.map(b => b.text).join('\n'), zh = r.zhDoc;
  const f = { territory: [], territoryAt: null, excl: null, exclAt: null, allow: [], allowAt: null, noExport: null, noImport: null, protect: null, conf: null, sub: null, years: null, termAt: null, start: null, law: r.law || (r.twLaw && zh && /中華民國/.test(all) ? '中華民國' : ''), forum: '', forumAt: null, penalty: null, products: [] };
  const T = P.filter(b => /TERRITORY|territory|授權區域|經銷區域|銷售區域|地區/.test(b.text));
  const defB = T.find(b => /(?:TERRITORY|territory)[”"]?[^.]{0,60}(?:means?|encompass|shall mean|is|refers)/i.test(b.text) && placesIn(b.text).length) || T.find(b => placesIn(b.text).length);
  if (defB) { const s = zh ? defB.text.split(/[。]/)[0] : (defB.text.match(/[“"]?territory[^.]*/i) || [defB.text])[0]; const k = zh ? s.slice(0, (s.search(/授權區域|地區/) + 6) || undefined) : s; f.territory = placesIn(k).length ? placesIn(k) : placesIn(s); f.territoryAt = defB.i; }
  const nonB = P.find(b => b.text.length > 60 && /non-?exclusive (?:right|distribut|basis|licen|agen)|非獨家|非專屬/i.test(b.text) && !/代理權後/.test(b.text)), exB = P.find(b => b.text.length > 20 && /(?<!non-?)\b(?:exclusive|sole)\b (?:right|distribut|licen|agen)|獨家|專屬/i.test(b.text.replace(/non-?exclusive|非獨家|非專屬/gi, '')));
  if (nonB && (!exB || nonB.i <= exB.i) && !(zh && exB)) { f.excl = false; f.exclAt = nonB.i; } else if (exB) { f.excl = true; f.exclAt = exB.i; }
  // 允許／禁止賣到區域外
  for (const b of P) for (const s of b.text.split(/(?<=[。.;；])/)) {
    const ban = zh ? /不得[^。]{0,60}(?:銷售|販售|出口|經銷)/.test(s) : /shall not[^.]{0,120}(?:sell|export|supply|market)[^.]{0,160}(?:outside|other than|beyond)/i.test(s);
    if (!ban) continue;
    const ex = s.match(/(?:惟|但|除)([^。，]{1,14}?)(?:除外|不在此限|以外|外[，。])|(?:except(?: for)?|other than|save for)\s+(?:in |to )?([A-Z][^.;]{2,40})/);
    const out = zh ? /(?:區域|地區)(?:以)?外|非(?:專屬|授權)[^。]{0,8}(?:區域|地區)|銷售至/.test(s) : /outside|beyond/i.test(s);
    const who = (r.pinfo.find(p => p.role === 'buyer') || {}).term, sub = zh ? (s.match(/(甲方|乙方|買方|賣方|[一-鿿]{0,4}商)[^。，]{0,3}不得/) || [])[1] || (s.match(/^(甲方|乙方)/) || [])[1] : null;
    if (out && (!sub || !who || sub === who)) { if (!f.noExport) f.noExport = b.i; if (ex) { const pl = placesIn(ex[1] || ex[2]); if (pl.length) { f.allow.push(...pl); f.allowAt = b.i; f.allowText = s.trim(); } } }
  }
  const ni = P.find(b => zh ? /平行輸入|不得[^。]{0,60}引進[^。]{0,20}(?:授權區域|區域)/.test(b.text) : /parallel import|shall not[^.]{0,120}(?:sell|supply|import)[^.]{0,60}into the territory/i.test(b.text)); if (ni) f.noImport = ni.i;
  f.noImports = P.filter(b => zh && /平行輸入|不得[^。]{0,60}引進[^。]{0,20}(?:授權區域|區域|授權區)/.test(b.text)).map(b => b.i);
  const pb = P.find(b => /protected customers?|customer protection|客戶保護|報備客戶/i.test(b.text)); if (pb) f.protect = (P.find(b => /will not sell|shall not sell|knowingly authori[sz]e|不得銷售予/i.test(b.text) && /protect|保護/i.test(b.text)) || pb).i;
  const cb = P.find(b => /confidential information|保密|機密/i.test(b.text)); if (cb) f.conf = cb.i;
  const sb = P.find(b => /sub-?(?:distribut|agent|dealer)|分經銷|次經銷|再授權/i.test(b.text)); if (sb) f.sub = sb.i;
  const pen = P.find(b => /罰款|違約金|liquidated damages|penalty/i.test(b.text) && /供貨|交貨|訂單|deliver|supply|order/i.test(b.text)); if (pen) f.penalty = pen.i;
  const YR = /(?:為期|共計?|期間)\s*\d+[^\d。，]{0,8}年|maximum total duration|initial (?:term|period)[^.]{0,30}years?|(?:term|period) of[^.]{0,20}years?/i;
  const tb = P.find(b => YR.test(b.text) && /期間|\bterm\b|duration|renew/i.test(b.artTitle || '')) || P.find(b => YR.test(b.text) && /effective|commenc|renew|期間|起算/i.test(b.text) && !/confiden|warrant|保密|保固/i.test(b.text));
  if (tb) { f.termAt = tb.i; for (const q of [/maximum total duration of[^.(]{0,12}\((\d+)\)\s*years?/i, /為期\s*(\d+)[^\d。，]{0,8}年/, /\((\d+)\)\s*-?\s*years?/i, /(\d+)\s*(?:年|years?)/i]) { const k = tb.text.match(q); if (k) { f.years = +k[1]; break; } } }
  const tail = B.slice(-8).map(b => b.text).join(' '), hd = P.slice(0, 4).map(b => b.text).join(' '); f.start = dateIn(hd) || dateIn(tail) || (() => { const k = tail.match(/民\s*國?[\s\S]{0,14}?(\d{2,3})\s*年[\s\S]{0,10}?(\d{1,2})\s*月[\s\S]{0,8}?(\d{1,2})\s*日/); return k ? { y: +k[1] + 1911, m: +k[2], d: +k[3], raw: k[0] } : null; })();
  const fb = P.find(b => /arbitrat|仲裁/i.test(b.text)), ct = P.find(b => /管轄法院|jurisdiction of the courts?|courts? of/i.test(b.text));
  if (fb) { f.forum = '仲裁' + (placesIn(fb.text).length ? '（' + placesIn(fb.text).join('、') + '）' : ''); f.forumAt = fb.i; } else if (ct) { const k = ct.text.match(/((?:臺灣|台灣)?(?:臺北|台北|新北|士林|桃園|新竹|苗栗|臺中|台中|彰化|南投|雲林|嘉義|臺南|台南|高雄|橋頭|屏東|宜蘭|花蓮|臺東|台東|基隆|澎湖)地方法院)/); f.forum = '法院' + (k ? '（' + k[1] + '）' : placesIn(ct.text).length ? '（' + placesIn(ct.text).join('、') + '）' : ''); f.forumAt = ct.i; }
  // 產品：拉丁字品牌字樣
  const pTxt = P.filter(b => /product|brand|appendix|品牌|商品|產品/i.test(b.text + (b.artTitle || ''))).map(b => b.text).join(' ') + ' ' + (r.title || '') + ' ' + r.pinfo.map(p => p.name).join(' ');
  f.products = [...new Set((pTxt.match(/\b[A-Z][a-z]*(?:-[A-Z])?[A-Za-z]{0,}(?:[®™])?/g) || []).filter(w => w.length > 2).map(w => w.replace(/[®™]/, '').toLowerCase()))];
  f.prodAt = (P.find(b => /品牌之|[“"]?PRODUCTS?[”"]? (?:shall )?means?/i.test(b.text)) || {}).i ?? null;
  return f;
}

/* ---------- 我方立場：對我方有利的條款改列「提示」，預設不寫進修訂版 ---------- */
// 不論站哪一邊都要處理的：漏填、歧義、矛盾
const NEUTRAL = new Set(['price_blank', 'placeholder', 'cap_indemnity', 'date_anchor', 'numgap', 'consistency', 'slash', 'defcase', 'term_conflict', 'term_initial', 'start_mismatch', 'importer', 'eff_past', 'xref', 'title']);
function side(r, me) {
  r.me = me || null; const O = { '高': 0, '中': 1, '低': 2, '提示': 3 };
  for (const x of r.issues) { if (x.sev0 == null) x.sev0 = x.sev; x.sev = x.boost || x.sev0; x.good = !!(me && x.sug && x.sug.fav === me && !NEUTRAL.has(x.rule)); if (x.good) x.sev = '提示'; }
  r.issues.sort((a, b) => O[a.sev] - O[b.sev] || ((a.anchor || {}).i ?? 1e9) - ((b.anchor || {}).i ?? 1e9));
  return r;
}

/** 完整審閱：基本規則＋通用規則＋立場。id 以「規則＋位置」命名，重跑不會跳號 */
function analyze(paras, opt = {}) {
  const r = CR.review(paras, opt);
  // 附錄裡的段落：條號前加上附錄名稱，避免和本文條號混淆
  { let ap = ''; const body0 = r.blocks.findIndex(x => x.kind === 'para' && x.text.length > 80); for (const b of r.blocks) { if (b.appendix && b.i < body0) { ap = ''; continue; } if (b.appendix) ap = ((b.text.match(/^(?:APPENDIX|ANNEX|SCHEDULE|EXHIBIT)\s*[A-Z0-9]+|^(?:附件|附錄)\s*[A-Z0-9一二三四五六七八九十]*/i) || [b.ref])[0]).replace(/\s+/g, ' '); else if (b.kind === 'head' && b.art != null) ap = ''; else if (ap && !(b.ref || '').startsWith(ap)) b.ref = b.ref ? ap + ' 第' + b.ref + '點' : ap; } }
  r.pinfo = partyInfo(r); r.facts = facts(r);
  const ex = extra(r, opt);
  for (const x of ex) { const t = r.blocks[x.anchorI].text; const k = x.hits[0] ? t.indexOf(x.hits[0]) : -1; const [a, z] = k >= 0 ? CR.sentAt(t, k) : CR.sentences(t)[0] || [0, t.length]; x.anchor = { i: x.anchorI, a, z, text: t.slice(a, z) }; x.quote = x.anchor.text.slice(0, 220); }
  r.issues.push(...ex);
  const drop = x => x.rule === 'territory' && r.facts.noExport != null || x.rule === 'ck_missing' && x._ck === 'sub' && r.facts.sub != null;
  const free = /無償|免費授權|royalty-?free|free of charge/i.test(r.blocks.map(b => b.text).join('\n'));
  r.issues = r.issues.filter(x => !drop(x) && !(free && x.rule === 'ck_missing' && /^(?:payment|royalty)$/.test(x._ck)) && !(x.rule === 'slash' && /delete (?:as|if)|exclusive\/|s?he\/|\/non/i.test((x.anchor || {}).text || '')));
  // 空白範本：待填處太多時合成一則
  { const ph = r.issues.filter(x => x.rule === 'placeholder'); if (ph.length > 6) { const f = ph[0], n = ph.reduce((a, x) => a + (+(x.title.match(/等 (\d+) 處/) || [])[1] || 1), 0); f.title = `這份還是空白範本：有 ${n} 處待填`; f.detail = `待填處在 ${ph.slice(0, 12).map(x => r.blocks[x.anchor.i].ref || '前段').filter((v, k, a) => a.indexOf(v) === k).join('、')}${ph.length > 12 ? ' 等' : ''}。簽約前要填入或刪除。`; f.where = ph.map(x => x.anchor.i); r.issues = r.issues.filter(x => x.rule !== 'placeholder' || x === f); } }
  if (opt.ocr) for (const x of r.issues) if (x.rule === 'incoterm' || x.rule === 'numgap' || x.rule === 'undefined') { x.sev = '提示'; x.detail += '（這份是掃描辨識的文字，請先核對原檔。）'; }
  // 新增的一般條款排成同一條的連續款次
  { const own = r.issues.flatMap(x => (x.sug || {}).edits || []).find(e => e.after && /^(?:Article (\d+)\. General Provisions|第.+條　其他約定)/.test(e.ins));
    const rest = ex.flatMap(x => x.sug.edits).filter(e => e.after), cnt = own ? own.ins.split('\n').length - 1 : 0; if (own) own.seq = 0;
    const art = own && (own.ins.match(/^Article (\d+)/) || [])[1]; rest.forEach((e, k) => { e.seq = k + 1; if (art) e.ins = `${art}.${cnt + k + 1} ${e.ins}`; else if (own) e.ins = `（第${cnt + k + 1}項）${e.ins}`; }); }
  const n = {}, map = {};
  for (const x of r.issues) { const k = x.rule + '_' + (x.anchor ? x.anchor.i : 'n'); n[k] = (n[k] || 0) + 1; const id = n[k] > 1 ? k + '_' + n[k] : k; if (x.id) map[x.id] = id; x.id = id; }
  (r.checklist || []).forEach(c => c.issues = c.issues.map(i => map[i] || i));
  return side(r, opt.me);
}

/* ---------- 標題變更 ---------- */
const TT = [
  ['獨家', /(?<!non-?\s?)\b(?:exclusive|sole)\b|(?<!非)獨家|(?<!非)專屬/i], ['非獨家', /non-?\s?exclusive|非獨家|非專屬/i], ['總經銷（Master）', /\bmaster\b|總經銷|總代理/i], ['代理（Agency）', /\bagen(?:t|cy)\b|代理/i],
  ['合夥／合資', /partnership|joint venture|合夥|合資/i], ['加盟', /franchis|加盟/i], ['授權', /licen[cs]e|授權/i], ['備忘錄（MOU）', /memorandum|\bMOU\b|備忘錄|意向書/i],
];
const titleTags = t => TT.filter(x => x[1].test(t)).map(x => x[0]);
function titleCheck(r, want) {
  const cur = r.title || (r.blocks[0] || {}).text || '', a = titleTags(cur), b = titleTags(want), f = r.facts, gone = a.filter(x => !b.includes(x)), came = b.filter(x => !a.includes(x));
  const pts = [], q = []; let verdict = '可以改，但要先補幾個條款', level = 'mid';
  const at = re => r.blocks.find(x => x.kind === 'para' && re.test(x.text));
  if (f.exclAt != null) q.push(f.exclAt);
  if (f.excl === false) {
    pts.push(`內文寫明非獨家（${R(r.blocks[f.exclAt])}）。只改標題，通常不會讓契約變成獨家：解釋契約要看雙方實際約定了什麼，不是只看標籤。`);
    if (gone.includes('非獨家')) { pts.push('新標題拿掉了「Non-Exclusive／非獨家」，等於主動移除一項對授權方有利的證據，會增加「名實不符」的爭執空間。'); level = 'bad'; verdict = '不建議照這個標題改'; }
  }
  if (came.includes('獨家') && f.excl === false) { pts.unshift('新標題寫「獨家」，內文卻是非獨家，直接矛盾。'); level = 'bad'; verdict = '不應該這樣改'; }
  if (came.includes('總經銷（Master）')) {
    pts.push('「Master／總經銷」在商業上常被理解為「區域總經銷、可以再找下游」。內文若沒有這種權利，就要寫明標題不給予這些權利。');
    const sb = f.sub != null ? r.blocks[f.sub] : null, ok = at(/(?:shall not|may not)[^.]{0,80}(?:appoint|engage)[^.]{0,60}sub|不得[^。]{0,20}(?:再授權|分經銷|次經銷|轉授權)/i);
    if (ok) { pts.push(`內文已限制再找下游（${R(ok)}），這部分風險較低。`); q.push(ok.i); }
    else if (sb && /得[^。]{0,20}授權分經銷/.test(sb.text)) { pts.push(`內文本來就允許再找下游（${R(sb)}）。`); q.push(sb.i); }
    else { pts.push(sb ? `內文提到下游（${R(sb)}），卻沒寫能不能委任：這是真正的缺口，「默示授權」的主張最可能從這裡來。` : '內文完全沒寫能不能再找下游：這是真正的缺口，「默示授權」的主張最可能從這裡來。'); if (sb) q.push(sb.i); }
    pts.push('對外：對方拿著「Master」標題的契約去招商，第三人可能以為它能代表授權方。應約定對外不得自稱總代理，並寫明雙方不是代理關係。');
  }
  if (came.includes('代理（Agency）')) pts.push('「代理」與「經銷」不同：代理人以本人名義訂約，效果歸本人。內文若是自己買進再賣出，標題不要用代理。');
  if (came.includes('合夥／合資')) pts.push('「合夥／合資」會讓人主張共同負責、分享盈虧，內文沒有這個意思就不要用。');
  const hd = at(/headings?[^.]{0,80}(?:convenience|reference|not affect)|標題[^。]{0,20}(?:參考|不影響|方便)/i);
  if (hd) { pts.push(`契約已有「標題不影響解釋」條款（${R(hd)}）。`); q.push(hd.i); } else pts.push('契約沒有「標題僅供參考、不影響解釋」條款，改標題前應先補上。');
  const ent = at(/entire agreement|supersede|完整(?:協議|合意)/i); if (ent && !/reli(?:ed|ance)/i.test(ent.text)) pts.push(`完整協議條款（${R(ent)}）沒有「不信賴先前說法」的聲明，擋不住「當初說好我是總經銷」這種主張。`);
  let alt = want; if (f.excl === false && !/non-?\s?exclusive|非獨家/i.test(want)) alt = CJK.test(want) ? '非獨家' + want : (want === want.toUpperCase() || /^[A-Z]{3}/.test(cur) ? 'NON-EXCLUSIVE ' + want.toUpperCase() : 'Non-Exclusive ' + want);
  const laws = /singapore/i.test(r.law || '') ? ['新加坡：Guy Neale v Ku De Ta SG Pte Ltd [2015] SGCA 28, [53]（看實際約定，不以當事人的標籤為準；附帶說明）', '新加坡：Sembcorp Marine v PPL Holdings [2013] SGCA 43, [94]–[101]（默示條款以契約有未預見的缺口、為商業效果所必要，且當事人顯然會同意為前提）', '新加坡：Skandinaviska Enskilda Banken v Asia Pacific Breweries [2011] SGCA 22, [38]、[51]、[53]（表見代理須以本人曾作出授權外觀為前提，代理人不能自我授權）'] : r.twLaw ? ['民法第98條：解釋意思表示，應探求當事人之真意，不得拘泥於所用之辭句。'] : [];
  return { cur, want, verdict, level, pts, quotes: [...new Set(q)], alt, laws };
}

/* ---------- 跨約比對 ---------- */
function compare(docs) { // docs: [{name,r,me}]
  const rows = [], con = []; const F = docs.map(d => d.r.facts), N = docs.map((d, k) => String.fromCharCode(65 + k));
  const c = (k, i) => ({ d: k, i });
  const add = (lv, title, why, act, refs, issue) => con.push({ lv, title, why, act, refs: refs.filter(x => x.i != null), issue });
  const end = f => f.start && f.years ? new Date(f.start.y + f.years, f.start.m - 1, f.start.d) : null;
  const row = (name, fn) => rows.push({ name, cells: F.map((f, k) => { const v = fn(f, docs[k].r); return { t: v[0] || (docs[k].ocr ? '沒讀到' : '沒寫'), i: v[1] ?? null }; }) });
  row('授權區域', f => [f.territory.join('、'), f.territoryAt]); row('獨家或非獨家', f => [f.excl == null ? '' : f.excl ? '獨家' : '非獨家', f.exclAt]);
  row('區域外銷售', f => [f.allow.length ? `禁止，但${[...new Set(f.allow)].join('、')}除外` : f.noExport != null ? '禁止' : '沒有禁止', f.allowAt ?? f.noExport]);
  row('防止貨物流入區域的義務', f => [f.noImport != null ? '有' : '', f.noImport]); row('客戶保護', f => [f.protect != null ? '有' : '', f.protect]); row('下游經銷', f => [f.sub != null ? '有提到' : '', f.sub]);
  row('起始日', f => [f.start ? iso(f.start) : '', null]); row('期間', f => [f.years ? f.years + ' 年' : '', f.termAt]); row('準據法', (f, r) => [f.law === 'Singapore' ? '新加坡' : f.law, null]); row('爭議解決', f => [f.forum, f.forumAt]); row('保密', f => [f.conf != null ? '有' : '', f.conf]);
  for (let x = 0; x < docs.length; x++) for (let y = 0; y < docs.length; y++) { if (x === y) continue; const a = F[x], b = F[y], na = docs[x].short || N[x], nb = docs[y].short || N[y];
    const sellerBoth = [docs[x], docs[y]].every(d => { const p = d.r.pinfo.find(p => p.term === d.me); return !p || p.role !== 'buyer'; });
    if (x < y) { const ov = a.territory.filter(t => b.territory.includes(t));
      if (ov.length && (a.excl || b.excl)) add('高', `兩約都授權${ov.join('、')}，而且至少一份是獨家`, '同一地區給了獨家又給別人，會直接違反獨家約定。', '先處理既有獨家（取得書面同意、排除該客群或該產品），再簽新約。', [c(x, a.exclAt ?? a.territoryAt), c(y, b.exclAt ?? b.territoryAt)]);
      else if (a.territory.length && b.territory.length && !ov.length) add('無', `授權區域不重疊：${a.territory.join('、')}／${b.territory.join('、')}`, '獨家範圍只及於各自的區域，這部分沒有直接衝突。', '', [c(x, a.territoryAt), c(y, b.territoryAt)]);
      if (a.law && b.law && a.law !== b.law || a.forum && b.forum && a.forum !== b.forum) add('提示', '準據法或爭議解決方式不同', '同一件事（例如貨物跨區流動）可能要在兩地分別處理，證據與結論不一定一致。', '知道即可；若要統一，在新約調整。', [c(x, a.forumAt), c(y, b.forumAt)]);
      const ea = end(a), eb = end(b); if (a.start && b.start) { const sa = new Date(a.start.y, a.start.m - 1, a.start.d), sb = new Date(b.start.y, b.start.m - 1, b.start.d); const over = (!ea || ea > sb) && (!eb || eb > sa); if (over) add('提示', '兩約期間會重疊', `依契約日期與年數推算，兩約有同時有效的期間${ea ? `（${na} 約到 ${ea.getFullYear()} 年 ${ea.getMonth() + 1} 月）` : ''}。日期若是掃描辨識而來請核對。`, '', [c(x, a.termAt), c(y, b.termAt)]); }
      const cw = new Set(['the', 'and', 'products', 'product', 'appendix', 'agreement', 'distributor', 'principal', 'territory', 'co', 'ltd', 'this', 'for', 'limited', 'company', 'any', 'all', 'brand', 'health', 'technical', 'data', 'sheet', 'certificate', 'analysis', 'confidential', 'information', 'customer']);
      const sh = a.products.filter(w => b.products.includes(w) && !cw.has(w) && !docs[x].r.parties.some(p => p.toLowerCase() === w)).filter(w => w.length > 3 || /-/.test(w));
      add(sh.length ? '中' : '提示', sh.length ? `兩約的品牌或產品字樣有重複：${sh.slice(0, 4).join('、')}` : '兩約的產品是否相同，文字上看不出來', sh.length ? '若是同一品牌，兩邊經銷商就可能在同一市場賣同樣的東西。' : '產品清單可能在附件。產品不同，下面的區域風險會小很多。', '請客戶提供兩約的產品清單對照。', [c(x, a.prodAt), c(y, b.prodAt)]); }
    const ban = docs[y].r.issues.find(i => i.rule === 'territory'), chan = docs[y].r.issues.find(i => i.rule === 'existing_channels');
    const hit = a.allow.filter(t => b.territory.includes(t));
    if (hit.length && x !== y) {
      if (b.excl) add('高', `${na} 的經銷商可以賣到${hit.join('、')}，但 ${nb} 在那裡是獨家`, `「除外」讓 ${na} 的經銷商不受禁止，會直接侵入 ${nb} 的獨家市場。`, `在 ${nb} 把 ${na} 的經銷商列為例外，或先修改 ${na}。`, [c(x, a.allowAt), c(y, b.exclAt)]);
      else add('提示', `${na} 的經銷商可以賣到${hit.join('、')}；${nb} 是非獨家，本身不衝突`, `原文是「${a.allowText.slice(0, 120)}」。它只是把${hit.join('、')}從禁止範圍拿掉，沒有正面寫「授權」，所以算不算授權還有解釋空間。`, '請客戶找出當時為何這樣寫（往來郵件、會議紀錄）。', [c(x, a.allowAt), c(y, b.exclAt)]);
      if (b.protect != null) add('高', `${nb} 的客戶保護，擋不住 ${na} 的經銷商`, `${nb} 承諾不把受保護客戶交給別人，但 ${na} 的經銷商在${hit.join('、')}合法銷售，供應方無權阻止。賣到同一客戶時，${nb} 的對方會主張違約。`, `在 ${nb} 寫明：既有經銷商的銷售不算違反客戶保護。`, [c(y, b.protect), c(x, a.allowAt)], chan && { d: y, id: chan.id });
      if (b.conf != null) add('低', '告知既有通路時，留意保密條款', `要讓 ${nb} 的對方知道已有其他通路，又不能洩漏 ${na} 的內容。`, '只揭露「已有其他通路可在當地銷售」這件事，不給名稱與條件。', [c(y, b.conf), c(x, a.conf)]);
    }
    if (a.noImport != null && b.noExport == null && !a.territory.some(t => b.territory.includes(t))) add('高', `${nb} 沒有禁止賣到區域外，貨物可能流進${a.territory.join('、') || na + ' 的區域'}`, `${na} 要求防止或處理貨物流入該區域。${nb} 的經銷商一旦轉賣過去，供應方會對 ${na} 的獨家經銷商違約，卻沒有契約依據追究 ${nb} 的經銷商。`, `在 ${nb} 加上禁止區域外銷售，並約定違反時可立即終止、應賠償。`, [c(x, a.noImport), ...a.noImports.filter(i => i !== a.noImport).slice(0, 1).map(i => c(x, i)), c(y, b.territoryAt)], ban && { d: y, id: ban.id });
    if (a.penalty != null && sellerBoth) add('低', `${na} 有供貨不足的罰則，缺貨時要優先出給 ${na}`, '產能不足時，兩份契約會搶同一批貨。', `在 ${nb} 保留產能分配權：產能不足時可自行決定分配，不負責任。`, [c(x, a.penalty)]);
  }
  const tidy = t => t.replace(/([\u4e00-\u9fff0-9]約|檔案\d) (?=[\u4e00-\u9fff])/g, '$1').replace(/([\u4e00-\u9fff，。；]) (?=(?:[\u4e00-\u9fff]+約|檔案\d))/g, '$1'); for (const k of con) { k.title = tidy(k.title); k.why = tidy(k.why); k.act = tidy(k.act || ''); }
  const O = { '高': 0, '中': 1, '低': 2, '提示': 3, '無': 4 }; con.sort((p, q) => O[p.lv] - O[q.lv]);
  // 被跨約事實印證的條款，風險升為高
  for (const k of con) if (k.issue && k.lv === '高') { const is = docs[k.issue.d].r.issues.find(i => i.id === k.issue.id); if (is) { is.boost = '高'; is.cross = `另一份契約會放大這個風險：${k.title}。`; } }
  docs.forEach(d => side(d.r, d.me));
  return { rows, con, names: docs.map((d, k) => d.short || N[k]) };
}

/* ---------- 委託事項：拆題與回答 ---------- */
function splitReq(t) {
  const lines = String(t || '').replace(/\r/g, '').split('\n').map(s => s.trim()).filter(Boolean), out = [];
  const isQ = s => /是否|請|確認|[？?]|如何|可否|能否|建議|協助|\b(?:please|whether|confirm|review|advise|can we|is it|should)\b/i.test(s);
  const num = /^(?:\d{1,2}|[一二三四五六七八九十]{1,2}|[(（]\d{1,2}[)）])\s*[.、．)）]\s*/;
  const hasNum = lines.some(l => num.test(l));
  for (const l of lines) {
    if (num.test(l)) { out.push({ q: l.replace(num, ''), ctx: lines.join('\n') }); continue; }
    if (/外流|保密|confidential/i.test(l) && l.length < 40) continue;
    for (const s of l.split(/(?<=[。？?！!；;])|(?<=\.)\s+(?=[A-Z])/).map(s => s.trim()).filter(Boolean)) {
      if (!isQ(s) || s.length < 6) continue;
      if (hasNum && /(?:以下|下列)[^。]{0,6}[點項]|following/i.test(s)) continue;
      const pre = l.slice(0, l.indexOf(s)); out.push({ q: s, ctx: pre + s });
    }
  }
  // 純交辦、沒有問題的開場句不列
  return out.filter((x, k) => out.length === 1 || /是否|[？?]|確認|妥適|風險|衝突|如何|可否|能否|whether|confirm|risk|\?/i.test(x.q) && !/^(?:附件|如附件)/.test(x.q));
}
const TOPICS = [
  ['付款與價格', /付款|價格|價金|貨款|遲延|payment|price|invoice/i, ['payment']], ['終止', /終止|解約|解除|terminat/i, ['termination']], ['期間與續約', /期間|期限|續約|到期|\bterm\b|renew/i, ['term']], ['保密', /保密|機密|confiden/i, ['confidentiality']],
  ['責任與賠償', /責任|賠償|上限|補償|liabilit|indemn|damages/i, ['cap', 'exclusion', 'indemnity']], ['準據法與爭議', /準據法|仲裁|管轄|法院|governing law|arbitrat|jurisdiction/i, ['law', 'dispute']], ['智慧財產與商標', /商標|智慧財產|著作|專利|品牌|trade ?mark|intellectual|\bIP\b/i, ['ip']],
  ['交貨與風險', /交貨|運送|出貨|驗收|deliver|shipment/i, ['delivery']], ['保固與瑕疵', /保固|瑕疵|保證|warrant/i, ['warranty']], ['獨家與區域', /獨家|區域|專屬|exclusiv|territor/i, ['exclusivity']], ['競業限制', /競業|競爭|compet/i, ['noncompete']], ['不可抗力', /不可抗力|force majeure/i, ['fm']], ['轉讓', /轉讓|assign/i, ['assignment']],
];
const normRef = s => s.replace(/[‐-―－]/g, '-').replace(/\s/g, '');
function refsIn(q) { const o = []; for (const m of q.matchAll(/第\s*(\d{1,2}(?:\s*[-.－]\s*\d{1,2}){0,2}|[一二三四五六七八九十]{1,3})\s*條|(?:Article|Clause|Section)\s+(\d{1,2}(?:\.\d{1,2})?(?:\([a-z]\))?)/gi)) o.push(normRef(m[1] || m[2])); return [...new Set(o)]; }
function findRef(r, ref) { const e = r.blocks.filter(b => b.kind === 'para' && b.ref === ref); if (e.length) return e; if (/^[\d.-]+$/.test(ref) || /^[一二三四五六七八九十]+$/.test(ref)) return r.blocks.filter(b => b.kind === 'para' && (b.ref === '第' + ref + '條' || (b.ref || '').replace('-', '.') === ref.replace('-', '.') || String(b.art) === ref && !/[-.]/.test(ref))).slice(0, 4); return []; }
/** docs:[{name,r,me,short}]；main＝本次要審的那一份 */
function answer(text, docs, cmp) {
  const items = splitReq(text), tgt = docs[0], out = [];
  const want = (() => { const m = String(text || '').match(/(?:改為|改成|改作|變更為|更名為|renamed?(?: to)?|changed? to)\s*[「“"']?([A-Za-z][A-Za-z \-]{5,70}|[^「」“”"，。\n]{3,40})[」”"']?/i); return m ? m[1].trim() : null; })();
  if (want && /master|總經銷/i.test(want) && items.some(it => /標題|名稱|title/i.test(it.q))) { for (const x of tgt.r.issues) if (x.rule === 'sub') x.boost = '高'; side(tgt.r, tgt.me); }
  for (const it of items.length ? items : [{ q: '整體審閱', ctx: '' }]) {
    const q = it.q, a = { q, tag: '', level: 'mid', pts: [], quotes: [], issues: [], how: '規則比對' }; let done = false;
    const isTitle = /標題|名稱|title/i.test(q) && want, rf = refsIn(q), multi = docs.length > 1 && /衝突|牴觸|另一份|兩約|兩份|本次擬|之間|conflict|inconsisten|other (?:agreement|contract)/i.test(q), overall = /整體|全文|風險控管|是否妥適|通盤|overall|general review|whole/i.test(q) && !isTitle;
    if (isTitle) { const t = titleCheck(tgt.r, want); Object.assign(a, { tag: t.verdict, level: t.level, pts: t.pts, alt: t.alt !== want ? t.alt : null, laws: t.laws }); a.quotes = t.quotes.map(i => ({ d: 0, i })); a.issues = tgt.r.issues.filter(x => ['title', 'sub', 'existing_channels', 'non_reliance'].includes(x.rule)).map(x => ({ d: 0, id: x.id })); done = true; }
    // 來文引用的條號：先把原文找出來，並核對來文對條文的描述
    for (const ref of rf) docs.forEach((d, k) => { const bs = findRef(d.r, ref); if (!bs.length) return; const named = /[-]/.test(ref) ? bs[0].ref === ref : true; if (!named && docs.length > 1) return;
      bs.slice(0, 2).forEach(b => a.quotes.push({ d: k, i: b.i }));
      for (const m of q.matchAll(/[（(「“"]([^（）()「」“”"]{2,20})[）)」”"]/g)) { const w = m[1].trim(); if (/契約|合約|agreement|如附件/i.test(w)) continue; if (!bs.some(b => b.text.replace(/\s/g, '').includes(w.replace(/\s/g, '')))) { a.pts.push(`來文說這一條是「${w}」，但 ${ref} 原文沒有這幾個字，請以原文為準。`); } } });
    if (multi && cmp) { const hi = cmp.con.filter(x => x.lv === '高'), direct = hi.find(x => /獨家/.test(x.title)); a.tag = direct ? '有直接衝突' : hi.length ? `沒有直接衝突，但有 ${hi.length} 項履約風險` : '沒有找到直接衝突'; a.level = direct ? 'bad' : hi.length ? 'mid' : 'ok';
      const no = cmp.con.find(x => x.lv === '無'); if (no) a.pts.push(no.title + '。' + no.why); for (const x of cmp.con.filter(x => x.lv !== '無').slice(0, 5)) { a.pts.push(`【${x.lv}】${x.title}。${x.why}${x.act ? '建議：' + x.act : ''}`); x.refs.forEach(r => { if (!a.quotes.some(z => z.d === r.d && z.i === r.i)) a.quotes.push(r); }); if (x.issue) a.issues.push(x.issue); } a.cross = true; done = true; }
    if (overall) { const is = tgt.r.issues.filter(x => !x.good), hi = is.filter(x => x.sev === '高'); a.tag = hi.length ? `現稿不建議直接簽，先處理 ${hi.length} 項高風險` : is.filter(x => x.sev === '中').length ? '沒有高風險項目，仍有條款要補' : '沒有找到明顯問題'; a.level = hi.length ? 'bad' : 'mid'; hi.slice(0, 10).forEach(x => a.pts.push(`${x.title}。${(x.sug && x.sug.zh) || ''}`)); a.issues.push(...hi.map(x => ({ d: 0, id: x.id }))); const g = tgt.r.issues.filter(x => x.good).length; if (g) a.pts.push(`另有 ${g} 條目前對我方有利，保留即可，對方可能會要求修改。`); a.more = `中風險 ${is.filter(x => x.sev === '中').length} 項、低風險 ${is.filter(x => x.sev === '低').length} 項，見「風險」。`; done = true; }
    if (!done) { const tp = TOPICS.filter(t => t[1].test(q)); const types = tp.flatMap(t => t[2]);
      if (types.length) { const bs = tgt.r.blocks.filter(b => b.kind === 'para' && (b.types || []).some(t => types.includes(t))); const is = tgt.r.issues.filter(x => x.anchor && bs.some(b => b.i === x.anchor.i) || /ck_missing|boiler/.test(x.rule) && tp.some(t => t[1].test(x.title))); a.tag = !bs.length ? `契約裡沒有找到「${tp.map(t => t[0]).join('、')}」的條款` : is.length ? `相關條款有 ${is.length} 個提醒` : '相關條款在下面，規則沒有找到問題'; a.level = !bs.length ? 'bad' : is.some(x => x.sev === '高' && !x.good) ? 'bad' : 'mid'; is.slice(0, 5).forEach(x => a.pts.push(`【${x.sev}】${x.title}。${(x.sug && x.sug.zh) || ''}`)); a.issues = is.slice(0, 8).map(x => ({ d: 0, id: x.id })); bs.slice(0, 4).forEach(b => a.quotes.push({ d: 0, i: b.i })); a.pts.push('這是依主題找出的條款與提醒，問題本身的法律判斷仍要由你作成。'); }
      else if (a.quotes.length) { a.tag = '已找出條文，判斷需由你作成'; }
      else { a.tag = '規則無法回答這一題'; a.level = 'none'; a.pts.push('這一題需要法律判斷或契約以外的事實，程式不猜。'); } }
    a.quotes = a.quotes.filter((x, k, z) => z.findIndex(y => y.d === x.d && y.i === x.i) === k).slice(0, 8); a.issues = a.issues.filter((x, k, z) => z.findIndex(y => y.d === x.d && y.id === x.id) === k);
    out.push(a);
  }
  return out;
}

/* ---------- 讀取 Word 修訂與批註 ---------- */
const XE = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&amp;/g, '&');
const attr = (t, k) => { const m = t.match(new RegExp('w:' + k + '="([^"]*)"')); return m ? XE(m[1]) : ''; };
function readMarkup(docXml, cmXml, paras) {
  const cm = {}; for (const m of (cmXml || '').matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) cm[attr(m[1], 'id')] = { id: attr(m[1], 'id'), author: attr(m[1], 'author'), date: attr(m[1], 'date').slice(0, 10), text: [...m[2].matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(p => [...p[0].matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map(t => XE(t[1])).join('')).join('\n').trim() };
  const lab = {}; (paras || []).forEach(p => { lab[p.pi] = p.label; });
  const out = [], open = []; let pi = -1, nIns = 0, nDel = 0; const order = [];
  for (const pm of docXml.matchAll(/<w:p(?:\s[^>]*?)?(?<!\/)>([\s\S]*?)<\/w:p>|<w:p\b[^>]*\/>/g)) { pi++; const x = pm[1] || ''; const ppr = (x.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0]; const body = x.slice(ppr.length);
    const segs = []; let ins = null, del = null; const mark = /<w:rPr>[\s\S]*<w:ins\b/.test(ppr) ? '+' : /<w:rPr>[\s\S]*<w:del\b/.test(ppr) ? '-' : '';
    for (const t of body.matchAll(/<w:ins\b[^>]*?(\/)?>|<\/w:ins>|<w:del\b[^>]*?(\/)?>|<\/w:del>|<w:commentRangeStart\b[^>]*>|<w:commentRangeEnd\b[^>]*>|<w:commentReference\b[^>]*>|<w:(?:t|delText)\b[^>]*>([\s\S]*?)<\/w:(?:t|delText)>|<w:tab\/>|<w:br\/>/g)) { const s = t[0];
      if (/^<w:ins\b/.test(s)) { if (!t[1]) { ins = attr(s, 'author') || '?'; nIns++; } } else if (s === '</w:ins>') ins = null;
      else if (/^<w:del\b/.test(s)) { if (!t[2]) { del = attr(s, 'author') || '?'; nDel++; } } else if (s === '</w:del>') del = null;
      else if (/RangeStart/.test(s)) { const id = attr(s, 'id'); open.push(id); } else if (/RangeEnd/.test(s)) { const k = open.indexOf(attr(s, 'id')); if (k >= 0) open.splice(k, 1); }
      else if (/commentReference/.test(s)) { const id = attr(s, 'id'); segs.push({ t: '', k: 'c', id }); if (cm[id] && !order.includes(id)) order.push(id); }
      else segs.push({ t: t[3] != null ? XE(t[3]) : ' ', k: del ? '-' : ins ? '+' : '=', by: del || ins || '', c: open.slice() }); }
    const st = (ppr.match(/<w:pStyle w:val="([^"]+)"/) || [])[1] || ''; const txt = segs.map(s => s.t).join('');
    if (txt.trim() || segs.length) out.push({ pi, label: lab[pi] || '', segs, mark, head: /^(?:Article|第\s*[\d一二三四五六七八九十]+\s*條|APPENDIX|Appendix|附件|附錄)/.test(txt.trim()) && txt.trim().length < 80 || /^(?:Title|Heading)/i.test(st), center: /<w:jc w:val="center"/.test(ppr) }); }
  return { paras: out, comments: order.map(id => cm[id]), ins: nIns, del: nDel, authors: [...new Set(order.map(id => cm[id].author))] };
}

const API = { analyze, side, compare, answer, splitReq, titleCheck, partyInfo, facts, readMarkup, placesIn, dateIn };
if (typeof module !== 'undefined' && module.exports) module.exports = API; else G.CRX = API;
})(typeof window !== 'undefined' ? window : globalThis);
