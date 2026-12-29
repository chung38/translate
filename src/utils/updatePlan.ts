// ─── Excel、PowerPoint「更新翻譯」共用的比對邏輯 ─────────────────────────
//
// 移件翻輸出的雙語 Excel 儲存格、PowerPoint 段落都是「原文 + 換行 + 譯文」。
// 輸出時另外存一份紀錄：每一筆是（原文指紋, 換行開頭的整段譯文）。
//   Excel：存在隱藏的工作表「_YCT」（Excel、LibreOffice 存檔都會保留）
//   PowerPoint：存在檔案裡的自訂 XML 部件（PowerPoint 存檔會保留；LibreOffice 會丟掉）
// 再上傳時，一格／一段的文字如果結尾是紀錄裡的某段譯文，前面就是原文：
//   - 原文指紋一樣 → 沒改，保留
//   - 原文指紋不一樣 → 客戶改過中文，拿掉舊譯文重翻
// 沒有紀錄（舊版輸出、用 LibreOffice 存過的簡報）：認得出「中文 + 換行 + 外文」的
// 才請模型比對（mode: 'match'），對不上的才重翻。
import { sourceFingerprint } from './docxUpdate';

export type UpdateStore = Map<string, Set<string>>;   // 譯文（含開頭換行）→ 原文指紋

const HAN_RE = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]/;
const TARGET_SCRIPT_RE = /[A-Za-z\u00c0-\u024f\u1e00-\u1eff\u0e00-\u0e7f]/;

/** 換行統一成 \n（Excel 有時存成 \r\n） */
export const normNewlines = (s: string) => s.replace(/\r\n?/g, '\n');

export function storeFromEntries(entries: [string, string][]): UpdateStore {
  const store: UpdateStore = new Map();
  for (const [fp, tail] of entries) {
    const t = normNewlines(tail || '');
    if (!fp || !t.startsWith('\n')) continue;
    if (!store.has(t)) store.set(t, new Set());
    store.get(t)!.add(fp);
  }
  return store;
}

export interface TailMatch { source: string; tail: string; same: boolean }

/** 這段文字的結尾是不是紀錄裡的某段譯文；是的話拆成原文＋譯文，並看原文有沒有改 */
export function matchTail(text: string, store: UpdateStore | null): TailMatch | null {
  if (!store || !store.size) return null;
  const t = normNewlines(text);
  for (let i = t.indexOf('\n'); i >= 0; i = t.indexOf('\n', i + 1)) {
    const tail = t.slice(i);
    const fps = store.get(tail);
    if (!fps) continue;
    const source = t.slice(0, i);
    return { source, tail, same: fps.has(sourceFingerprint(source)) };
  }
  return null;
}

/** 沒有紀錄時：「中文 + 換行 + 外文（沒有中文）」拆成原文和譯文 */
export function splitLegacy(text: string): { source: string; translation: string } | null {
  const t = normNewlines(text);
  for (let i = t.indexOf('\n'); i >= 0; i = t.indexOf('\n', i + 1)) {
    const source = t.slice(0, i);
    const rest = t.slice(i + 1);
    if (!HAN_RE.test(source)) continue;
    if (HAN_RE.test(rest) || !TARGET_SCRIPT_RE.test(rest)) continue;
    return { source: source.trim(), translation: rest.trim() };
  }
  return null;
}

export interface TextsUpdatePlan {
  marked: boolean;         // 有紀錄
  matched: number;         // 認得出來的雙語格子／段落
  changedChars: number;    // 要重翻的字數（中文改過的＋新加的純中文）
  checkChars: number;      // 沒有紀錄、要請模型比對的字數（原文＋譯文）
  legacyPairs: number;     // 沒有紀錄時認得出來的雙語格子／段落數
}

const bare = (s: string) => s.replace(/\s+/g, '').length;

/**
 * 放檔案時估計（給額度判斷用）：一串格子／段落的文字，對照紀錄算出要重翻多少。
 * 看不出是移件翻翻過的檔案就回傳 null，照一般檔案處理。
 */
export function planTextsUpdate(texts: string[], store: UpdateStore | null): TextsUpdatePlan | null {
  if (store && store.size) {
    let matched = 0, changedChars = 0;
    for (const text of texts) {
      const m = matchTail(text, store);
      if (m) {
        matched++;
        if (!m.same) changedChars += bare(m.source);
      } else if (HAN_RE.test(text) && !TARGET_SCRIPT_RE.test(text)) {
        changedChars += bare(text);
      }
    }
    if (matched) return { marked: true, matched, changedChars, checkChars: 0, legacyPairs: 0 };
  }
  let legacyPairs = 0, checkChars = 0, newChars = 0;
  for (const text of texts) {
    const p = splitLegacy(text);
    if (p) { legacyPairs++; checkChars += p.source.length + p.translation.length; }
    else if (HAN_RE.test(text) && !TARGET_SCRIPT_RE.test(text)) newChars += bare(text);
  }
  if (legacyPairs < 3) return null;
  return { marked: false, matched: 0, changedChars: newChars, checkChars, legacyPairs };
}

// ─── 紀錄的存放格式 ───────────────────────────────────────────────────────
export const XLSX_STORE_SHEET = '_YCT';
export const PPTX_STORE_NS = 'urn:yicipass:yct-update';

const escapeXml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unescapeXml = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
  .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
  .replace(/&amp;/g, '&');

/** PowerPoint 的紀錄（自訂 XML 部件的內容）；換行寫成 &#10; 才不會被 XML 解析時吃掉 */
export const pptxStoreXml = (entries: [string, string][]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><yct xmlns="${PPTX_STORE_NS}">`
  + entries.map(([fp, tail]) => `<e f="${escapeXml(fp)}">${escapeXml(tail).replace(/\n/g, '&#10;')}</e>`).join('')
  + '</yct>';

export const parsePptxStoreXml = (xml: string): [string, string][] => {
  if (!xml.includes(PPTX_STORE_NS)) return [];
  return [...xml.matchAll(/<e f="([^"]*)">([\s\S]*?)<\/e>/g)].map(m => [unescapeXml(m[1]), unescapeXml(m[2])]);
};

/** 去掉重複的紀錄 */
export const uniqueEntries = (entries: [string, string][]): [string, string][] => {
  const seen = new Set<string>();
  return entries.filter(([fp, tail]) => {
    const k = `${fp}\u0001${tail}`;
    if (seen.has(k)) return false;
    seen.add(k);
    return true;
  });
};

// ─── PowerPoint 段落 ─────────────────────────────────────────────────────
// 段落的「顯示文字」：<a:t> 的字接起來，<a:br> 算一個換行。記下每個換行在 XML 裡的位置。
const PPTX_TOKEN_RE = /<a:br\b[^>]*?(?:\/>|>[\s\S]*?<\/a:br>)|<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>|<a:t\/>/g;

export function pptxParagraphText(pXml: string): { text: string; breaks: { offset: number; at: number }[] } {
  let text = '';
  const breaks: { offset: number; at: number }[] = [];
  for (const m of pXml.matchAll(PPTX_TOKEN_RE)) {
    if (m[0].startsWith('<a:br')) { breaks.push({ offset: text.length, at: m.index! }); text += '\n'; }
    else if (m[1] !== undefined) text += unescapeXml(m[1]);
  }
  return { text, breaks };
}

/** 從第 offset 個字（一定是某個 <a:br>）起，把後面的換行和文字全部拿掉（保留 endParaRPr） */
export function stripPptxTail(pXml: string, offset: number): string {
  const { breaks } = pptxParagraphText(pXml);
  const br = breaks.find(b => b.offset === offset);
  if (!br) return pXml;
  const endRe = /<a:endParaRPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:endParaRPr>)\s*<\/a:p>$|<\/a:p>$/;
  const end = pXml.search(endRe);
  if (end < 0 || end < br.at) return pXml;
  return pXml.slice(0, br.at) + pXml.slice(end);
}

/** 換行標籤帶的語言是不是外文（移件翻舊版輸出的譯文換行都帶目標語言） */
const brLangAt = (pXml: string, at: number) => (pXml.slice(at).match(/^<a:br\b[^>]*>\s*<a:rPr\b[^>]*\blang="([^"]+)"/) || [])[1] || '';

/** 舊版輸出：中文 + 帶外文語言的換行 + 外文 → 拆開；回傳換行的位置 */
export function pptxLegacySplit(pXml: string): { source: string; translation: string; offset: number } | null {
  const { text, breaks } = pptxParagraphText(pXml);
  const p = splitLegacy(text);
  if (!p) return null;
  const br = breaks.find(b => text.slice(0, b.offset).trim() === p.source);
  if (!br) return null;
  const lang = brLangAt(pXml, br.at);
  if (!lang || /^(zh|ja|ko)/i.test(lang)) return null;
  return { ...p, offset: br.offset };
}

// 自訂 XML 部件：找出、寫入移件翻的紀錄（PowerPoint 存檔會保留這種部件）
export async function readPptxStore(zip: any): Promise<[string, string][] | null> {
  for (const name of Object.keys(zip.files)) {
    if (!/^customXml\/item\d+\.xml$/.test(name)) continue;
    const xml = await zip.file(name).async('text');
    if (xml.includes(PPTX_STORE_NS)) return parsePptxStoreXml(xml);
  }
  return null;
}

export async function writePptxStore(zip: any, entries: [string, string][]): Promise<void> {
  const files: string[] = Object.keys(zip.files);
  let path = '';
  for (const name of files) {
    if (!/^customXml\/item\d+\.xml$/.test(name)) continue;
    if ((await zip.file(name).async('text')).includes(PPTX_STORE_NS)) { path = name; break; }
  }
  if (path) {
    if (entries.length) zip.file(path, pptxStoreXml(entries));
    return;   // 沒有紀錄也留著舊的空殼不影響；有的話直接覆寫
  }
  if (!entries.length) return;
  const nums = files.map(n => (n.match(/^customXml\/item(\d+)\.xml$/) || [])[1]).filter(Boolean).map(Number);
  const n = Math.max(0, ...nums) + 1;
  const relsPath = 'ppt/_rels/presentation.xml.rels';
  const rels: string | null = zip.file(relsPath) ? await zip.file(relsPath).async('text') : null;
  const types: string | null = zip.file('[Content_Types].xml') ? await zip.file('[Content_Types].xml').async('text') : null;
  if (!rels || !types) return;   // 結構不如預期：不寫紀錄，之後再上傳會改用 AI 比對
  const rIds = [...rels.matchAll(/Id="rId(\d+)"/g)].map(m => Number(m[1]));
  const rId = `rId${Math.max(0, ...rIds) + 1}`;
  const guid = '{' + 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, () => Math.floor(Math.random() * 16).toString(16).toUpperCase()) + '}';
  zip.file(`customXml/item${n}.xml`, pptxStoreXml(entries));
  zip.file(`customXml/itemProps${n}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="${guid}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`);
  zip.file(`customXml/_rels/item${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps${n}.xml"/></Relationships>`);
  zip.file(relsPath, rels.replace('</Relationships>', `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item${n}.xml"/></Relationships>`));
  let t = types;
  if (!/Extension="xml"/i.test(t)) t = t.replace('</Types>', '<Default Extension="xml" ContentType="application/xml"/></Types>');
  t = t.replace('</Types>', `<Override PartName="/customXml/itemProps${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>`);
  zip.file('[Content_Types].xml', t);
}

/** 「另加譯文頁」插進去的譯文頁，投影片名稱標成這個，再上傳時認得出來 */
export const PPTX_TRANSLATED_SLIDE_NAME = '移件翻譯文頁';
