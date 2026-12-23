/* 「找條款」：段落 → 41 種 CUAD 條款類型的機率。可插拔：
     FINDER.use(impl)            換成別的實作（之後的 ONNX 模型只要實作同一介面）
     await FINDER.classify(texts) → [{ 'cuad:Cap On Liability': 0.9, … }, …]（與輸入同順序）
   介面：impl = { id, label, version, ready():Promise, predict(texts:string[]):Promise<Array<Object<string,number>>> }
   現在的預設實作 = 關鍵字規則（keyword-v1），機率只有 0 / 0.5 / 0.9 三種，代表「沒命中／弱命中／強命中」。
   全部在這台裝置執行，段落文字不會送出。 */
(function (G) {
'use strict';
const LABELS = ['Document Name', 'Parties', 'Agreement Date', 'Effective Date', 'Expiration Date', 'Renewal Term', 'Notice Period To Terminate Renewal', 'Governing Law',
  'Most Favored Nation', 'Non-Compete', 'Exclusivity', 'No-Solicit Of Customers', 'Competitive Restriction Exception', 'No-Solicit Of Employees', 'Non-Disparagement',
  'Termination For Convenience', 'Rofr/Rofo/Rofn', 'Change Of Control', 'Anti-Assignment', 'Revenue/Profit Sharing', 'Price Restrictions', 'Minimum Commitment',
  'Volume Restriction', 'Ip Ownership Assignment', 'Joint Ip Ownership', 'License Grant', 'Non-Transferable License', 'Affiliate License-Licensor', 'Affiliate License-Licensee',
  'Unlimited/All-You-Can-Eat-License', 'Irrevocable Or Perpetual License', 'Source Code Escrow', 'Post-Termination Services', 'Audit Rights', 'Uncapped Liability',
  'Cap On Liability', 'Liquidated Damages', 'Warranty Duration', 'Insurance', 'Covenant Not To Sue', 'Third Party Beneficiary'].map(x => 'cuad:' + x);

// [類型, 強命中, 弱命中]：英文依 CUAD 類型定義寫的關鍵字；中文對應常見契約用語
const K = [
  ['Document Name', /^\s*(?:[A-Z][A-Z\s,&\-]{6,80}AGREEMENT|[^\n。]{0,30}(?:契約書|合約書|協議書))\s*$/],
  ['Parties', /\bby and between\b|\bentered into (?:by|between)\b|立(?:契約|合約|協議)書人|(?:以下|下)(?:簡稱|稱)[「“]?[甲乙丙]方/i],
  ['Agreement Date', /\b(?:made|entered into|dated)\b[^.]{0,40}\b(?:as of|on|this)\b[^.]{0,30}\b(?:19|20)\d\d\b|(?:中華)?民國\s*[\d○〇一二三四五六七八九十]+\s*年[^。]{0,10}簽(?:訂|署)/i],
  ['Effective Date', /\beffective (?:date|as of)\b|\bshall (?:become|be) effective\b|自[^。]{0,20}(?:起生效|生效)/i],
  ['Expiration Date', /\b(?:initial )?term of (?:this agreement|[^.]{0,20}) (?:shall|will) (?:be|commence|continue|expire)|\bshall (?:expire|terminate) on\b|\bcontinue in (?:full )?(?:force|effect) (?:for|until)\b|(?:有效|契約|合約|租賃)期間(?:自|為)[^。]{0,40}(?:止|年)/i, /\bexpir(?:e|ation)\b|\bterm of\b[^.]{0,30}\byears?\b|期滿|屆滿/i],
  ['Renewal Term', /\b(?:automatically|auto-?)\s*renew|\brenew(?:ed|al)? for (?:successive|additional|one|a further)|\bsuccessive (?:one|two|\d)[^.]{0,20}(?:year|term|period)|自動(?:延長|續約|展延)|續約[^。]{0,10}(?:年|期)/i, /\brenew(?:al)?\b|續約|展延/i],
  ['Notice Period To Terminate Renewal', /\bunless (?:either|one) party[^.]{0,80}\bnotice\b[^.]{0,80}\b(?:renew|expir|end of)|\bnotice of (?:non-?renewal|its intention not to renew)|(?:屆滿|期滿)前[^。]{0,20}(?:通知|表示)[^。]{0,20}(?:不續約|不再續)/i, /\bnon-?renewal\b|不續約/i],
  ['Governing Law', /\bgoverned by\b|\bgoverning law\b|\b(?:pursuant to|in accordance with|under|by) the (?:internal |substantive )?laws? of (?:the )?(?:State|Commonwealth|Province|Republic|People|Kingdom|United)\b|\bconstrued (?:in accordance with|under) the laws?\b|準據法|依中華民國法律|以[^。]{0,10}法(?:律)?為準據/i],
  ['Most Favored Nation', /\bmost favou?red (?:nation|customer)\b|\bno less favou?rable than\b[^.]{0,60}\b(?:any other|third part)|\bprices? (?:no|not) (?:higher|greater) than\b[^.]{0,40}\bother|最惠(?:待遇|國)/i],
  ['Non-Compete', /\bnon-?compet|\bshall not[^.]{0,80}\b(?:compet(?:e|ing|itive)|engage in (?:any )?(?:business|activit))|\bcompeting products?\b|競業(?:禁止)?|不得[^。]{0,20}(?:經營|從事)[^。]{0,20}(?:相同|類似|競爭)/i],
  ['Exclusivity', /\bexclusive (?:distributor|dealer|right|license|agent|basis|supplier|reseller|territory)|\bsole and exclusive\b|\bshall not appoint any other\b|\bexclusively (?:from|to|through)\b|獨家|專屬(?:經銷|代理|授權)/i, /\bexclusiv/i],
  ['No-Solicit Of Customers', /\b(?:shall|will) not[^.]{0,60}\bsolicit[^.]{0,60}\b(?:customer|client)s?\b|不得[^。]{0,20}招攬[^。]{0,10}客戶/i],
  ['Competitive Restriction Exception', /\b(?:notwithstanding|except|provided(?:,)? however)[^.]{0,120}\b(?:compet|exclusiv|non-?compete|solicit)/i],
  ['No-Solicit Of Employees', /\b(?:shall|will) not[^.]{0,60}\b(?:solicit|hire|employ|recruit)[^.]{0,60}\b(?:employees?|personnel|staff)\b|不得[^。]{0,20}(?:挖角|招募|僱用)[^。]{0,20}(?:員工|人員)/i],
  ['Non-Disparagement', /\bdisparag|\bderogatory\b|\bnegative (?:statements?|comments?)\b|不得[^。]{0,20}(?:詆毀|毀謗|貶損)/i],
  ['Termination For Convenience', /\b(?:terminate|termination)[^.]{0,60}\b(?:for any reason|for convenience|without cause|at any time)\b|\bat any time[^.]{0,40}\bterminat|任意終止|得隨時(?:終止|解除)|無須任何理由[^。]{0,10}終止/i],
  ['Rofr/Rofo/Rofn', /\bright of first (?:refusal|offer|negotiation)\b|\bfirst right to (?:purchase|negotiate|offer)\b|優先(?:承購|購買|承買|協商|議約)權/i],
  ['Change Of Control', /\bchange (?:of|in) control\b|\bmerger\b|\bacquisition of (?:all|substantially all)|\bsale of (?:all or )?substantially all\b|控制權(?:變更|變動|移轉)|合併或收購/i],
  ['Anti-Assignment', /\b(?:shall|may) not (?:be )?assign|\bnot (?:be )?assignable\b|\bwithout the prior (?:written )?consent[^.]{0,60}\bassign|\bassign(?:ment)?[^.]{0,60}\bwithout[^.]{0,30}consent|不得[^。]{0,20}(?:轉讓|讓與)|非經[^。]{0,20}同意[^。]{0,20}(?:轉讓|讓與)/i],
  ['Revenue/Profit Sharing', /\broyalt(?:y|ies)\b|\brevenue shar|\bprofit shar|\bcommissions?\b[^.]{0,40}\b(?:percent|%)|\bpercent(?:age)? of (?:the )?(?:net|gross) (?:sales|revenue|profits?)\b|權利金|佣金|分潤|利潤分配/i],
  ['Price Restrictions', /\bresale price\b|\b(?:shall|may) not (?:increase|raise|change) (?:the )?prices?\b|\bminimum (?:advertised|resale) price\b|\bprice (?:increase|adjustment)s? (?:shall|may) not\b|轉售價格|不得[^。]{0,10}(?:調漲|調整)[^。]{0,6}(?:價格|租金)/i],
  ['Minimum Commitment', /\bminimum (?:purchase|order|quantity|annual|sales|volume|commitment|requirement)s?\b|\bshall (?:purchase|order) (?:at least|a minimum)\b|最低(?:採購|進貨|訂購|銷售|業績)/i],
  ['Volume Restriction', /\b(?:not|no) (?:to )?exceed[^.]{0,40}\b(?:units|quantit|volume|users|copies)\b|\bmaximum (?:number|quantity) of\b|\bup to (?:a maximum of )?\d[\d,]* (?:units|users|copies)\b|數量上限|不得超過[^。]{0,10}(?:數量|台|件|人)/i],
  ['Ip Ownership Assignment', /\b(?:hereby )?assigns?[^.]{0,60}\b(?:all )?(?:right,? title and interest|intellectual property)|\bshall (?:be|become|remain) the (?:sole and )?(?:exclusive )?property of\b|\bwork(?:s)? made for hire\b|智慧財產權[^。]{0,20}(?:歸屬|屬於|移轉)/i],
  ['Joint Ip Ownership', /\bjointly own|\bjoint(?:ly)? (?:owned|ownership)\b|\bco-?own|共(?:同)?有[^。]{0,10}(?:智慧財產|專利|著作)/i],
  ['License Grant', /\bhereby grants?[^.]{0,80}\blicen[cs]e\b|\blicen[cs]e to (?:use|make|sell|reproduce|distribute)|\bgrants?[^.]{0,40}\bright to (?:use|sell|distribute|market)\b|授權[^。]{0,20}(?:使用|實施|重製|銷售)/i, /\blicen[cs]e\b|授權/i],
  ['Non-Transferable License', /\bnon-?transferable\b|\bnot transferable\b|\bnon-?sublicensable\b|不得(?:再)?(?:轉授權|再授權)/i],
  ['Affiliate License-Licensor', /\b(?:licensor|company|supplier)[^.]{0,30}\band its affiliates\b[^.]{0,80}\bgrant/i],
  ['Affiliate License-Licensee', /\blicen[cs]e[^.]{0,80}\b(?:to|for)[^.]{0,30}\b(?:and|or) its (?:affiliates|subsidiaries)\b/i],
  ['Unlimited/All-You-Can-Eat-License', /\bunlimited (?:number|use|copies|users|license)\b|\benterprise-?wide\b|無限(?:量|次)[^。]{0,6}(?:使用|授權)/i],
  ['Irrevocable Or Perpetual License', /\b(?:irrevocable|perpetual)\b[^.]{0,40}\blicen[cs]e|\blicen[cs]e[^.]{0,40}\b(?:irrevocable|perpetual)\b|永久[^。]{0,6}授權|不可撤銷[^。]{0,6}授權/i],
  ['Source Code Escrow', /\bsource code\b[^.]{0,60}\bescrow\b|\bescrow agent\b|原始碼[^。]{0,10}(?:寄存|交付第三人)/i],
  ['Post-Termination Services', /\b(?:after|following|upon) (?:the )?(?:expiration or )?(?:termination|expiration)\b[^.]{0,120}\b(?:continue to|shall (?:provide|support|purchase|repurchase|sell off)|transition|wind[- ]?down|inventory)|\bsell[- ]off period\b|終止後[^。]{0,30}(?:庫存|售後|持續提供|買回)/i],
  ['Audit Rights', /\baudit\b|\binspect (?:the )?(?:books|records)\b|\bbooks and records\b|查核|稽核|查帳/i],
  ['Uncapped Liability', /\b(?:shall not|will not) (?:apply|limit)[^.]{0,60}\b(?:liability|indemnif)|\bunlimited liability\b|\bexclusions? (?:and|or) limitations?[^.]{0,40}\bshall not apply\b|責任[^。]{0,10}不受[^。]{0,10}限制/i],
  ['Cap On Liability', /\b(?:aggregate|total|maximum|cumulative) liability\b|\bliability[^.]{0,80}\b(?:shall not exceed|limited to|in no event exceed)\b|\bin no event shall[^.]{0,80}\bliab|\blimitation of liability\b|賠償(?:責任|總額)[^。]{0,20}(?:以[^。]{0,20}為限|上限)|責任上限/i],
  ['Liquidated Damages', /\bliquidated damages\b|\bas a penalty\b|\bpenalty of\b|懲罰性違約金|違約金/i],
  ['Warranty Duration', /\bwarrant(?:y|ies|s)?\b[^.]{0,80}\b(?:period of|for a period|months?|years?|days?) (?:from|after|following)|\bwarranty period\b|保固期|保證期間|瑕疵擔保期間/i, /\bwarrant/i],
  ['Insurance', /\binsurance\b|\binsured\b|\bpolicy of insurance\b|保險|投保/i],
  ['Covenant Not To Sue', /\bcovenants? not to sue\b|\bnot (?:to )?(?:bring|institute|commence)[^.]{0,40}\b(?:claim|suit|action)|\bshall not challenge\b|不得(?:提起|主張)[^。]{0,10}(?:訴訟|異議)/i],
  ['Third Party Beneficiary', /\bthird[- ]party beneficiar|\bno third part(?:y|ies)[^.]{0,60}\b(?:rights|benefit|enforce)|\bnothing in this agreement[^.]{0,80}\b(?:confer|third part)|第三人[^。]{0,20}(?:利益|權利)/i],
];

const keyword = {
  id: 'keyword-v1', label: '關鍵字規則', version: '1',
  async ready() { return true; },
  async predict(texts) {
    return texts.map(t => { const o = {}; for (const [n, strong, weak] of K) { const id = 'cuad:' + n; if (strong.test(t)) o[id] = 0.9; else if (weak && weak.test(t)) o[id] = 0.5; } return o; });
  },
};

/* 之後的 ONNX 條款分類模型：設定 FINDER.use(FINDER.onnx({ url })) 即可替換（尚未提供模型檔時不使用）。
   模型只從本網站或公開模型站下載，段落在這台裝置推論，不會送出。 */
function onnx(o) {
  let sess = null, tok = null;
  return { id: 'onnx:' + (o.id || 'clause-model'), label: o.label || '條款分類模型', version: o.version || '0',
    async ready() { if (sess) return true; if (!o.load) throw new Error('沒有模型載入函式'); ({ sess, tok } = await o.load()); return true; },
    async predict(texts) { await this.ready(); return o.run(sess, tok, texts, LABELS); } };
}

let cur = keyword, fallbackNote = '';
const FINDER = {
  LABELS, keyword, onnx,
  get impl() { return cur; }, get note() { return fallbackNote; },
  use(impl) { cur = impl; fallbackNote = ''; },
  async classify(texts) {
    try { await cur.ready(); return await cur.predict(texts); }
    catch (e) { if (cur === keyword) throw e; fallbackNote = `模型載入失敗，已改用關鍵字規則（${e.message || e}）`; cur = keyword; return keyword.predict(texts); }
  },
  top(p, th = 0.5) { return Object.entries(p || {}).filter(([, v]) => v >= th).sort((a, b) => b[1] - a[1]).map(([k]) => k); },
};
if (typeof module !== 'undefined' && module.exports) module.exports = FINDER; else G.FINDER = FINDER;
})(typeof window !== 'undefined' ? window : globalThis);
