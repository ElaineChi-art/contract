// 本機翻譯（Web Worker）。
// 只從 CDN 下載「程式與模型檔」（第一次約 115 MB，之後存在瀏覽器快取）；契約文字只在這支手機的記憶體裡運算，不會送到任何伺服器。
// 模型：Helsinki-NLP opus-mt-en-zh（Xenova 轉成 ONNX 的 8 位元量化版）；簡體輸出再用 OpenCC 轉成台灣正體與用語。
import { pipeline, env } from 'https://cdn.jsdelivr.net/npm/@huggingface/transformers@3.8.1/dist/transformers.min.js';
import * as OpenCC from 'https://cdn.jsdelivr.net/npm/opencc-js@1.0.5/dist/esm/cn2t.js';
env.allowLocalModels = false;
env.useBrowserCache = true;
const MODEL = 'Xenova/opus-mt-en-zh';
const cv = OpenCC.Converter({ from: 'cn', to: 'twp' });
// 契約常見誤譯的固定修正（只改用語，不增減內容）
const FIX = [[/本協定/g, '本協議'], [/協定/g, '協議'], [/分配者|分銷商|分配商/g, '經銷商'], [/領土/g, '區域'], [/,/g, '，'], [/;/g, '；'], [/:/g, '：']];
const post = s => { let t = cv(String(s || '').trim()); for (const [a, b] of FIX) t = t.replace(a, b); return t; };
// 長句切成較短的片段再翻（模型對太長的輸入會漏譯）
function chunks(s) {
  if (s.length <= 280) return [s];
  const parts = s.split(/(?<=;|:)\s+|\s+(?=\([a-z0-9ivx]{1,4}\)\s)/i), out = [];
  let cur = '';
  for (const p of parts) { if (cur && (cur + ' ' + p).length > 280) { out.push(cur); cur = p; } else cur = cur ? cur + ' ' + p : p; }
  if (cur) out.push(cur);
  return out.flatMap(c => c.length <= 420 ? [c] : c.split(/(?<=,)\s+(?=(?:and|or|provided|which|including|except|unless)\b)/));
}
let tr = null, loading = null;
function load() {
  if (loading) return loading;
  const files = {};
  loading = pipeline('translation', MODEL, {
    dtype: 'q8',
    progress_callback: p => {
      if (p.status === 'progress' && p.file) { files[p.file] = [p.loaded || 0, p.total || 0];
        let a = 0, b = 0; for (const [x, y] of Object.values(files)) { a += x; b += y; }
        postMessage({ type: 'progress', loaded: a, total: b }); }
    },
  }).then(p => { tr = p; postMessage({ type: 'ready' }); return p; })
    .catch(e => { loading = null; postMessage({ type: 'error', msg: String(e && e.message || e) }); throw e; });
  return loading;
}
self.onmessage = async ({ data }) => {
  if (data.type === 'load') { load().catch(() => {}); return; }
  if (data.type === 'tr') {
    try {
      await load();
      const out = [];
      for (const s of data.texts) { let z = ''; for (const c of chunks(s)) { const o = await tr(c, { max_new_tokens: 400 }); z += post(o[0].translation_text); } out.push(z); }
      postMessage({ type: 'done', id: data.id, out });
    } catch (e) { postMessage({ type: 'fail', id: data.id, msg: String(e && e.message || e) }); }
  }
};
