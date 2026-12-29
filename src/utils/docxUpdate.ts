// ─── Word「更新翻譯」：客戶改了某一段中文，只重翻那一段 ─────────────────────
//
// 移件翻輸出的雙語 Word，每一段的譯文前後會放一組隱藏書籤：
//   <w:bookmarkStart w:id="..." w:name="_YCT_vi_<原文指紋>"/> 換行＋譯文 <w:bookmarkEnd w:id="..."/>
// 書籤名稱以底線開頭，Word 當成隱藏書籤，畫面上看不到，存檔時會保留。
// 指紋是「這一段原文（書籤外面的文字）」算出來的。檔案再上傳時：
//   - 原文跟指紋一樣：這一段沒改，譯文照舊保留、不重翻。
//   - 原文跟指紋不一樣：客戶改過中文，把舊譯文（書籤裡的內容）拿掉，這一段重翻。
//
// 舊版輸出（還沒有書籤）：認得出「中文＋換行＋移件翻格式的譯文」的段落，
// 先請模型判斷譯文還對不對得上中文（mode: 'match'），對不上的才重翻。

export const YCT_PREFIX = '_YCT_';

const HAN_RE = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]/;
const TARGET_SCRIPT_RE = /[A-Za-z\u00c0-\u024f\u1e00-\u1eff\u0e00-\u0e7f]/;

const decodeXml = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
  .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
  .replace(/&amp;/g, '&');

/** 段落裡的文字（<w:t> 的內容接起來） */
export const docxText = (xml: string) =>
  [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(m => decodeXml(m[1])).join('');

/** 指紋：FNV-1a 32 位元，空白不算（客戶多打或少打空白不算改過） */
export const sourceFingerprint = (text: string) => {
  const s = text.replace(/\s+/g, '');
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h.toString(36);
};

const LANG_CODE: Record<string, string> = { 越南文: 'vi', 泰文: 'th', 印尼文: 'id', 英文: 'en', 繁體中文: 'zh' };
export const yctLangCode = (lang: string) => LANG_CODE[lang] || 'xx';

const BM_START_RE = /<w:bookmarkStart\b[^>]*w:name="(_YCT_[^"]*)"[^>]*\/>/g;
const bmId = (tag: string) => (tag.match(/w:id="([^"]+)"/) || [])[1];

/** 段落裡移件翻放的書籤範圍（名稱、開始、結束位置） */
const yctRanges = (pXml: string) => {
  const out: { name: string; start: number; end: number }[] = [];
  for (const m of pXml.matchAll(BM_START_RE)) {
    const id = bmId(m[0]);
    if (!id) continue;
    const endRe = new RegExp(`<w:bookmarkEnd\\b[^>]*w:id="${id.replace(/[^\w-]/g, '')}"[^>]*/>`);
    const rest = pXml.slice(m.index! + m[0].length);
    const e = endRe.exec(rest);
    if (!e) continue;
    out.push({ name: m[1], start: m.index!, end: m.index! + m[0].length + e.index + e[0].length });
  }
  return out;
};

/** 拿掉移件翻的書籤範圍（連同裡面的舊譯文） */
export const stripYctRanges = (pXml: string) => {
  const ranges = yctRanges(pXml).sort((a, b) => b.start - a.start);
  let out = pXml;
  for (const r of ranges) out = out.slice(0, r.start) + out.slice(r.end);
  // 書籤範圍外面落單的（客戶刪了一半）也清掉
  return out
    .replace(/<w:bookmarkStart\b[^>]*w:name="_YCT_[^"]*"[^>]*\/>/g, '');
};

/** 這一段的原文：書籤範圍外面的文字 */
export const docxSourceText = (pXml: string) => docxText(stripYctRanges(pXml));

/** 把一個語言的「換行＋譯文 runs」包進書籤 */
export const markDocxTranslation = (runsXml: string, lang: string, fingerprint: string, id: number) =>
  `<w:bookmarkStart w:id="${id}" w:name="${YCT_PREFIX}${yctLangCode(lang)}_${fingerprint}"/>${runsXml}<w:bookmarkEnd w:id="${id}"/>`;

/** 這份 XML 裡最大的書籤編號，新書籤從它後面接著編，不會撞號 */
export const maxBookmarkId = (xml: string) =>
  [...xml.matchAll(/<w:bookmark(?:Start|End)\b[^>]*w:id="(\d+)"/g)].reduce((m, x) => Math.max(m, Number(x[1])), 0);

export interface DocxUpdateResult {
  xml: string;
  hasMarks: boolean;       // 這份是有書籤的移件翻輸出
  unchanged: number;       // 中文沒改、保留原譯文的段落數
  changed: string[];       // 中文改過、要重翻的段落（原文，最多 60 字）
  changedChars: number;    // 要重翻的字數
}

const P_RE = /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g;

/**
 * 有書籤的段落：中文沒改就不動；改過就拿掉舊譯文，標上 data-yct="changed"，
 * 讓後面的流程當成新段落重翻（而且不看下一段有沒有譯文）。
 */
export function refreshMarkedParagraphs(xml: string): DocxUpdateResult {
  const res: DocxUpdateResult = { xml, hasMarks: false, unchanged: 0, changed: [], changedChars: 0 };
  if (!xml.includes(YCT_PREFIX)) return res;
  res.xml = xml.replace(P_RE, (p) => {
    if (!p.includes(YCT_PREFIX)) return p;
    const ranges = yctRanges(p);
    if (!ranges.length) return stripYctRanges(p);
    res.hasMarks = true;
    const src = docxSourceText(p);
    const fp = sourceFingerprint(src);
    const same = ranges.every(r => r.name.slice(r.name.lastIndexOf('_') + 1) === fp);
    if (same) { res.unchanged++; return p; }
    const text = src.trim();
    if (text) {
      res.changed.push(text.slice(0, 60));
      res.changedChars += text.replace(/\s+/g, '').length;
    }
    return stripYctRanges(p).replace(/^<w:p\b/, '<w:p data-yct="changed"');
  });
  return res;
}

// ─── 舊版輸出（沒有書籤）──────────────────────────────────────────────────
// 舊版的譯文是：原文 runs → <w:r><w:br/></w:r> → 譯文 runs（字型 Arial、w:hint="default"、<w:noProof/>、w:lang）
const LEGACY_BREAK = '<w:r><w:br/></w:r>';
const isLegacyTranslationRuns = (seg: string) => {
  const runs = seg.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g) || [];
  const textRuns = runs.filter(r => /<w:t\b/.test(r));
  if (!textRuns.length) return false;
  if (!textRuns.every(r => /<w:noProof\/>/.test(r) && /w:hint="default"/.test(r) && /<w:lang w:val="[a-z]{2}-[A-Z]{2}"/.test(r))) return false;
  const t = docxText(seg);
  return !HAN_RE.test(t) && TARGET_SCRIPT_RE.test(t);
};

export interface LegacyPair { key: string; source: string; translation: string }

/**
 * 找出舊版輸出的雙語段落，標上 data-yct-legacy="編號"，回傳每一段的原文和譯文。
 * 只認得移件翻自己的格式，客戶自己做的雙語文件不會被當成要檢查的段落。
 */
export function findLegacyPairs(xml: string, keyPrefix: string): { xml: string; pairs: LegacyPair[] } {
  const pairs: LegacyPair[] = [];
  if (xml.includes(YCT_PREFIX)) return { xml, pairs };
  let n = 0;
  const out = xml.replace(P_RE, (p) => {
    const at = p.indexOf(LEGACY_BREAK);
    if (at < 0) return p;
    const parts = p.slice(0, p.lastIndexOf('</w:p>')).split(LEGACY_BREAK);
    const source = docxText(parts[0]).trim();
    if (!HAN_RE.test(source)) return p;
    const tail = parts.slice(1);
    if (!tail.length || !tail.every(isLegacyTranslationRuns)) return p;
    const translation = tail.map(seg => docxText(seg).trim()).join('\n');
    const key = `${keyPrefix}${n++}`;
    pairs.push({ key, source, translation });
    return p.replace(/^<w:p\b/, `<w:p data-yct-legacy="${key}"`);
  });
  return { xml: out, pairs };
}

/** 舊版輸出裡對不上的段落：拿掉譯文，標上 data-yct="changed" 重翻 */
export function applyLegacyChanges(xml: string, changedKeys: Set<string>): string {
  return xml.replace(/<w:p\b[^>]*data-yct-legacy="([^"]+)"[^>]*>[\s\S]*?<\/w:p>/g, (p, key: string) => {
    const clean = p.replace(/ data-yct-legacy="[^"]*"/, '');
    if (!changedKeys.has(key)) return clean;
    const body = clean.slice(0, clean.lastIndexOf('</w:p>'));
    const first = body.split(LEGACY_BREAK)[0];
    return first.replace(/^<w:p\b/, '<w:p data-yct="changed"') + '</w:p>';
  });
}

/** 輸出前清掉流程中用的標記屬性 */
export const stripYctAttrs = (xml: string) => xml.replace(/ data-yct(?:-legacy)?="[^"]*"/g, '');

// ─── 放檔案時的估計（給額度判斷用）──────────────────────────────────────
export interface DocxUpdatePlan {
  marked: boolean;          // 有書籤（新版輸出）
  changedChars: number;     // 要重翻的字數（中文改過的段落＋新加的純中文段落）
  checkChars: number;       // 舊版輸出要請模型比對的字數（原文＋譯文）
}

/** 看 word/document.xml 是不是移件翻翻過的檔案；不是就回傳 null */
export function planDocxUpdate(xml: string): DocxUpdatePlan | null {
  const r = refreshMarkedParagraphs(xml);
  if (r.hasMarks) {
    let newChars = 0;
    for (const p of r.xml.match(P_RE) || []) {
      if (p.includes('data-yct="changed"') || p.includes(YCT_PREFIX)) continue;
      const t = docxText(p);
      if (HAN_RE.test(t) && !TARGET_SCRIPT_RE.test(t)) newChars += t.replace(/\s+/g, '').length;
    }
    return { marked: true, changedChars: r.changedChars + newChars, checkChars: 0 };
  }
  const legacy = findLegacyPairs(xml, 'k');
  if (legacy.pairs.length < 3) return null;   // 只有一兩段像的：當成一般文件
  const checkChars = legacy.pairs.reduce((s, p) => s + p.source.length + p.translation.length, 0);
  let newChars = 0;
  for (const p of legacy.xml.match(P_RE) || []) {
    if (p.includes('data-yct-legacy')) continue;
    const t = docxText(p);
    if (HAN_RE.test(t) && !TARGET_SCRIPT_RE.test(t)) newChars += t.replace(/\s+/g, '').length;
  }
  return { marked: false, changedChars: newChars, checkChars };
}
