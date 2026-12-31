import { applyLegacyChanges, docxSourceText, findLegacyPairs, markDocxTranslation, maxBookmarkId, refreshMarkedParagraphs, sourceFingerprint, stripYctAttrs, type LegacyPair } from './docxUpdate';
import { matchTail, normNewlines, pptxLegacySplit, pptxParagraphText, PPTX_TRANSLATED_SLIDE_NAME, readPptxStore, splitLegacy, storeFromEntries, stripPptxTail, uniqueEntries, writePptxStore, XLSX_STORE_SHEET, type UpdateStore } from './updatePlan';
import React from 'react';
import type { Worksheet } from 'exceljs';
import { fitWorksheet, isSymbolFont, setCellAlignment, splitSymbolRuns, symbolCharsOf, type MeasureText } from './excelFit';
import { defaultFontOf, readDiagonals, repairExcelPackage, type CellBox } from './excelPackage';
import {
  detectGridLines, fitText, groupFontSizes, isCenteredIn, layoutSegments, layoutTextItems, lineTokens, pageTextSize, scriptMetrics,
  sampleBlockColors, textItemBoxes, wrapText,
  type Box, type GridLines, type LayoutBlock, type RawTextItem, type Segment,
} from './pdfLayout';
import {
  OCR_PASSES, OCR_RESIDUAL_PASS, OCR_BAND_PASS, missedTextBands, missedSideBands, mergeLineFragments, needsRecheck, readingKey, extendedReading, scriptOf, sameReading, overlapsLine, cleanOcrGrid, freeTextBox, inkBounds, inpaintTexts, isBusyBackground, isUsableOcrText, ocrLineCandidates, pickOcrLines,
  type OcrCandidate, type OcrLine, type OcrPass,
} from './pdfOcr';

type TranslationStatus = 'idle' | 'processing' | 'translating' | 'generating' | 'completed' | 'error';

// [修正] 原本寫成 /\[\/?\f\d+\]/，其中 \f 是「換頁字元 U+000C」而不是字母 f，
// 這條 replace 永遠不會命中。只要 LLM 回傳的 [f0]...[/f0] 配對壞掉，
// 字面的標籤就會直接印在文件上。
const stripTags = (text: string) => {
  if (!text) return text;
  return text.replace(/\[\/?f\d+\]/g, '').replace(/<\/?f\d+[^>]*>/g, '');
};

// ─── 語言代碼正規化 ────────────────────────────────────────────────────────
// [修正] App.tsx 傳進來的是 AVAILABLE_LANGUAGES 的 name(中文顯示名，例如 '越南文')，
// 不是 id。所以檔案裡原本所有 ['zh-TW','ja','ko'].includes(lang)、
// ['vi','th'].includes(lang)、lang === 'vi-VN'、lang.startsWith('en') 的判斷
// 全部永遠是 false —— 字型替換、越南文防斷字、語系標記等等從來沒有生效過。
// 這裡統一把「中文名 / 英文名 / ISO 代碼」都收斂成同一組 base code。
export type LangBase = 'zh' | 'ja' | 'ko' | 'th' | 'vi' | 'id' | 'en' | 'other';

const LANG_ALIASES: { base: LangBase; keys: string[] }[] = [
  { base: 'zh', keys: ['zh', 'zh-tw', 'zh-cn', 'zh-hant', 'zh-hans', 'chinese', 'traditional chinese', 'simplified chinese', '中文', '繁體中文', '简体中文', '簡體中文', '繁中', '簡中', '台灣', '國語'] },
  { base: 'ja', keys: ['ja', 'ja-jp', 'jp', 'japanese', '日文', '日語', '日本語'] },
  { base: 'ko', keys: ['ko', 'ko-kr', 'kr', 'korean', '韓文', '韓語', '한국어'] },
  { base: 'th', keys: ['th', 'th-th', 'thai', '泰文', '泰語', 'ภาษาไทย'] },
  { base: 'vi', keys: ['vi', 'vi-vn', 'vn', 'vietnamese', '越南文', '越南語', '越文', 'tiếng việt'] },
  { base: 'id', keys: ['id', 'id-id', 'ms', 'indonesian', 'malay', '印尼文', '印尼語', '馬來文', 'bahasa indonesia'] },
  { base: 'en', keys: ['en', 'en-us', 'en-gb', 'english', '英文', '英語', '美語'] },
];

export const langBase = (lang: string): LangBase => {
  const key = (lang || '').trim().toLowerCase();
  if (!key) return 'other';
  for (const entry of LANG_ALIASES) {
    if (entry.keys.includes(key)) return entry.base;
  }
  for (const entry of LANG_ALIASES) {
    if (entry.keys.some(k => key.includes(k))) return entry.base;
  }
  return 'other';
};

// ─── 判斷一段文字「是否已經含有某個目標語言」 ─────────────────────────────
// 用 Unicode 區段統計，不呼叫 API。
const VIET_CHARS = /[ăâđêôơưĂÂĐÊÔƠƯáàảãạắằẳẵặấầẩẫậéèẻẽẹếềểễệíìỉĩịóòỏõọốồổỗộớờởỡợúùủũụứừửữựýỳỷỹỵ]/i;

type ScriptCounts = { han: number; kana: number; hangul: number; thai: number; latin: number; viet: number; total: number };

const countScripts = (text: string): ScriptCounts => {
  const c: ScriptCounts = { han: 0, kana: 0, hangul: 0, thai: 0, latin: 0, viet: 0, total: 0 };
  for (const ch of (text || '').normalize('NFC')) {
    const cp = ch.codePointAt(0) as number;
    if ((cp >= 0x3400 && cp <= 0x4DBF) || (cp >= 0x4E00 && cp <= 0x9FFF) || (cp >= 0xF900 && cp <= 0xFAFF)) c.han++;
    else if (cp >= 0x3040 && cp <= 0x30FF) c.kana++;
    else if ((cp >= 0xAC00 && cp <= 0xD7AF) || (cp >= 0x1100 && cp <= 0x11FF) || (cp >= 0x3130 && cp <= 0x318F)) c.hangul++;
    else if (cp >= 0x0E00 && cp <= 0x0E7F) c.thai++;
    else if (/[A-Za-z\u00C0-\u024F\u1E00-\u1EFF]/.test(ch)) { c.latin++; if (VIET_CHARS.test(ch)) c.viet++; }
    else continue;
    c.total++;
  }
  return c;
};

// 「夠多」的定義：佔比 ≥ 30%，或絕對字數 ≥ 10。
const isSubstantial = (n: number, total: number) =>
  n > 0 && (n / total >= 0.3 || n >= 10);

// 印尼文與英文都使用拉丁字母，不能只靠字母比例辨識。
// 以下常見功能詞可排除 Interlock、LOTO、HMI 等英文技術詞造成的誤判。
const INDONESIAN_HINT_WORDS = new Set([
  'yang', 'dan', 'untuk', 'dengan', 'dari', 'pada', 'tidak', 'akan',
  'dalam', 'karena', 'jika', 'atau', 'sebagai', 'adalah', 'juga', 'ini',
  'itu', 'harus', 'dapat', 'saat', 'setelah', 'sebelum', 'agar', 'oleh',
  'kepada', 'ketika', 'semua', 'kami', 'anda', 'mereka', 'pekerja',
  'pekerjaan', 'keselamatan', 'kesehatan', 'mesin', 'bahaya', 'peralatan',
  'perlindungan', 'pelindung', 'karyawan', 'perusahaan', 'lingkungan',
  'melakukan', 'menggunakan', 'memastikan', 'terjadi', 'berada', 'secara'
]);

const ENGLISH_HINT_WORDS = new Set([
  'the', 'and', 'of', 'to', 'in', 'is', 'are', 'for', 'with', 'this',
  'that', 'from', 'by', 'as', 'on', 'be', 'must', 'should', 'can', 'will',
  'when', 'if', 'or', 'not', 'have', 'has', 'after', 'before', 'during',
  'into', 'your', 'you', 'workers', 'safety', 'machine', 'equipment',
  'protection', 'hazard'
]);

const getLatinWords = (text: string): string[] =>
  stripTags(text || '')
    .normalize('NFC')
    .toLowerCase()
    .match(/[a-z\u00c0-\u024f\u1e00-\u1eff]+/g) || [];

// 保守辨識：誤判成「已有譯文」會造成漏翻，因此不確定時寧可再翻一次。
const looksLikeLatinLanguage = (
  text: string,
  hintWords: Set<string>,
  minimumHits = 2
): boolean => {
  const plain = stripTags(text || '').trim();
  if (!plain) return false;

  const counts = countScripts(plain);
  const words = getLatinWords(plain);
  if (words.length < 2 || counts.latin === 0) return false;

  const hits = words.reduce((sum, word) => sum + (hintWords.has(word) ? 1 : 0), 0);
  if (hits < minimumHits) return false;

  const latinShare = counts.total > 0 ? counts.latin / counts.total : 0;
  if (latinShare < 0.35) return false;

  if (hits >= 4) return true;
  if (minimumHits === 1 && words.length >= 6 && latinShare >= 0.55) return true;
  return hits / words.length >= 0.12;
};

export const alreadyHasLanguage = (text: string, lang: string): boolean => {
  const plain = stripTags(text || '').trim();
  if (!plain) return true;
  const c = countScripts(plain);
  if (c.total === 0) return true;  // 純數字、符號、日期 → 不需要翻譯

  switch (langBase(lang)) {
    case 'zh': return isSubstantial(c.han, c.total) && c.kana === 0 && c.hangul === 0;
    case 'ja': return c.kana > 0 && isSubstantial(c.kana + c.han, c.total);
    case 'ko': return isSubstantial(c.hangul, c.total);
    case 'th': return isSubstantial(c.thai, c.total);
    case 'vi': return c.viet > 0 && isSubstantial(c.latin, c.total);
    case 'id': return c.viet === 0 && looksLikeLatinLanguage(plain, INDONESIAN_HINT_WORDS);
    case 'en': return c.viet === 0 && looksLikeLatinLanguage(plain, ENGLISH_HINT_WORDS, 1);
    default: return false;
  }
};

// 譯文和原文一模一樣（型號、代碼、數字、公司名，或 LLM 直接回傳原句）
// 就不要再貼一次 —— 這是舊版輸出裡 36 個段落被無意義複製的原因。
const normalizeForCompare = (t: string) =>
  stripTags(t || '').replace(/\s+/g, ' ').trim().toLowerCase();

export const isEchoTranslation = (source: string, translated: string) => {
  const b = normalizeForCompare(translated);
  return !b || b === normalizeForCompare(source);
};

// 純數字、代碼、符號（表格裡的 1、2、3、○、╳）本來就沒有東西可以翻。
// 這跟「已經是目標語言」是兩回事，不能混為一談。
export const hasNoTranslatableText = (text: string) => {
  const plain = stripTags(text || '').trim();
  if (!plain) return true;
  return countScripts(plain).total === 0;
};

// 這一段在「自己 + 相鄰段落」的範圍內還需不需要翻成 lang。
// 相鄰段落只有在「真的是目標語言的譯文」時才算數；隔壁是純數字（表格的
// 1、2、3）不能讓這一段被跳過。
export const stillNeedsLanguage = (ownText: string, scopes: string[], lang: string) => {
  if (alreadyHasLanguage(ownText, lang)) return false;
  const ownKey = normalizeForCompare(ownText);
  return !scopes.some(
    scope =>
      normalizeForCompare(scope) !== ownKey &&
      !hasNoTranslatableText(scope) &&
      alreadyHasLanguage(scope, lang)
  );
};

// Excel：每一格各自判斷要不要翻。
// 以前把「整列」串起來判斷，同一列只要有一格中泰雙語（例：檢查方法「目視 + การมองเห็น…」），
// 同列純中文的格子（檢查項目、檢點結果）就整列被當成「已經有泰文」而全部漏翻。
// 現在只看這一格自己；左右緊鄰的格子只有在「整格完全沒有中文」時，
// 才算是這一格的現成譯文（雙語表單常見 A 欄中文、B 欄越南文）。
export const excelCellScopes = (
  cells: { row: number; col: number; text: string }[]
): Map<string, string[]> => {
  const byRow = new Map<number, { col: number; text: string }[]>();
  for (const c of cells) {
    if (!byRow.has(c.row)) byRow.set(c.row, []);
    (byRow.get(c.row) as { col: number; text: string }[]).push({ col: c.col, text: c.text });
  }
  const out = new Map<string, string[]>();
  for (const [row, list] of byRow) {
    const sorted = [...list].sort((a, b) => a.col - b.col);
    sorted.forEach((cell, i) => {
      const scopes = [cell.text];
      for (const nb of [sorted[i - 1], sorted[i + 1]]) {
        if (!nb) continue;
        const plain = stripTags(nb.text || '');
        if (countScripts(plain).han === 0 && !hasNoTranslatableText(plain)) scopes.push(nb.text);
      }
      out.set(`${row}:${cell.col}`, scopes);
    });
  }
  return out;
};

// 這一項還缺哪些語言
export const neededLanguages = (text: string, targetLanguages: string[]) =>
  targetLanguages.filter(lang => !alreadyHasLanguage(text, lang));

// 翻譯函式可以帶一個 prepareDocument：開始分批翻譯前先把整份文件交給它，
// 整理人名與專有名詞的對照表（src/hooks/useTranslation.ts）。沒有就跳過。
export type TranslateBatchFn = ((texts: string[], targetLangs: string[], industry: string) => Promise<Record<string, string>[]>) & {
  prepareDocument?: (texts: string[], targetLangs: string[], industry: string) => Promise<void>;
  /** 舊版雙語輸出：每一組原文＋譯文還對不對得上（true＝原文改過、要重翻）。失敗回傳 null */
  checkPairs?: (pairs: { source: string; translation: string }[], industry: string) => Promise<boolean[] | null>;
};

/** Word「更新翻譯」的結果，給畫面顯示 */
export interface DocxUpdateReport {
  kind: 'marked' | 'legacy';   // marked：有書籤的新版輸出；legacy：舊版輸出（請模型比對過）
  unchanged: number;           // 保留原譯文的段落數
  changed: string[];           // 重翻的段落（原文開頭）
  checkFailed?: boolean;       // 舊版輸出比對失敗：沒有更新任何段落
}

// ─── 共用的分批翻譯 ────────────────────────────────────────────────────────
// 依「每一項還缺哪些語言」分組，只把真正需要的語言送去 API。
// 回傳以 id 為 key 的結果，取代原本用陣列位置對應 —— 位置對應只要 API 少回
// 一筆，後面所有段落都會錯位。
export const translateItemsByLanguage = async (
  items: {
    id: string;
    text: string;
    scopeText?: string;
    scopeTexts?: string[];
  }[],
  targetLanguages: string[],
  industry: string,
  translateBatch: (texts: string[], targetLangs: string[], industry: string) => Promise<Record<string, string>[]>,
  isCancelledRef: React.MutableRefObject<boolean>,
  onProgress?: (done: number, total: number) => void,
  /** 跨好幾次呼叫共用的翻譯記錄（例：Excel 每張工作表各呼叫一次，同一個詞在每張表都翻得一樣） */
  memo?: Map<string, Record<string, string>>
): Promise<Map<string, Record<string, string>>> => {
  const out = new Map<string, Record<string, string>>();
  const groups = new Map<string, { id: string; text: string }[]>();
  const toTranslate: string[] = [];   // 依文件順序，給對照表用

  for (const item of items) {
    out.set(item.id, {});
    // scopeTexts 會讓相鄰段落分開辨識，避免中文與英文技術詞串接後
    // 被誤認成印尼文；其他檔案格式仍可沿用單一 scopeText。
    const ownText = item.scopeText ?? item.text;
    const scopes = item.scopeTexts?.length ? item.scopeTexts : [ownText];
    const needed = targetLanguages.filter(lang => stillNeedsLanguage(ownText, scopes, lang));
    if (needed.length === 0) continue;   // 這個範圍已經有目標語言 → 完全不送 API
    toTranslate.push(item.text);
    const key = needed.join('\u0001');
    if (!groups.has(key)) groups.set(key, []);
    (groups.get(key) as { id: string; text: string }[]).push(item);
  }

  // 一模一樣的文字（空白多寡不算）只送一次，大家共用同一個譯文——
  // 表單裡重複好幾次的「廠商：」才不會一下翻 Supplier、一下翻 Manufacturer
  type Unique = { key: string; text: string; ids: string[] };
  const uniques = new Map<string, Unique[]>();
  for (const [langKey, group] of groups) {
    const list: Unique[] = [];
    const byKey = new Map<string, Unique>();
    for (const item of group) {
      const key = `${langKey}\u0002${dedupeKey(item.text)}`;
      const known = memo?.get(key);
      if (known) { out.set(item.id, { ...(out.get(item.id) || {}), ...known }); continue; }
      let u = byKey.get(key);
      if (!u) { u = { key, text: item.text, ids: [] }; byKey.set(key, u); list.push(u); }
      u.ids.push(item.id);
    }
    if (list.length) uniques.set(langKey, list);
  }

  const total = [...uniques.values()].reduce((s, g) => s + g.length, 0);
  let done = 0;
  if (total === 0) { onProgress?.(1, 1); return out; }

  // 先整理整份文件的人名與專有名詞對照表，每一批才會用同一個譯名
  await (translateBatch as TranslateBatchFn).prepareDocument?.(toTranslate, targetLanguages, industry);

  const batchSize = 10;
  const concurrency = 3;

  for (const [langKey, group] of uniques) {
    const langs = langKey.split('\u0001');

    for (let i = 0; i < group.length; i += batchSize * concurrency) {
      if (isCancelledRef.current) throw new Error('Cancelled');

      const slices: Unique[][] = [];
      const promises: Promise<Record<string, string>[]>[] = [];

      for (let j = 0; j < concurrency && i + j * batchSize < group.length; j++) {
        const slice = group.slice(i + j * batchSize, i + j * batchSize + batchSize);
        slices.push(slice);
        promises.push(
          translateBatch(slice.map(s => s.text), langs, industry).then(res => {
            if (res.length !== slice.length) {
              throw new Error(
                `翻譯回傳筆數不一致：送出 ${slice.length} 段，實際收到 ${res.length} 段`
              );
            }
            return res;
          })
        );
      }

      const results = await Promise.all(promises);
      results.forEach((res, k) => {
        slices[k].forEach((u, idx) => {
          const tr = res[idx] || {};
          for (const id of u.ids) out.set(id, { ...(out.get(id) || {}), ...tr });
          if (memo && langs.every(l => typeof tr[l] === 'string' && tr[l].trim())) memo.set(u.key, tr);
        });
        done += slices[k].length;
      });

      onProgress?.(done, total);
    }
  }

  return out;
};

/** 判斷「同一段文字」用：空白多寡不算 */
const dedupeKey = (text: string) => text.replace(/\s+/g, ' ').trim();

const isChineseFont = (fontName: string | undefined) => {
  if (!fontName) return false;
  if (/[\u4e00-\u9fff]/.test(fontName)) return true;
  const knownChineseFonts = [
    'mingliu', 'pmingliu', 'dfkai-sb', 'simsun', 'nsimsun', 'simhei', 
    'microsoft jhenghei', 'microsoft yahei', 'biaukai', 'kaiti', 'fangsong',
    'times new roman'
  ];
  const lowerName = fontName.toLowerCase();
  return knownChineseFonts.some(f => lowerName.includes(f));
};

const adjustFontForLanguage = (font: any, lang: string) => {
  const base = langBase(lang);
  const isAsianLang = base === 'zh' || base === 'ja' || base === 'ko';
  let newFont = font ? { ...font } : {};
  
  const needsStrongFontAdjustment = base === 'vi' || base === 'th';
  
  if (!isAsianLang) {
    if (needsStrongFontAdjustment || !newFont.name || isChineseFont(newFont.name)) {
      newFont.name = 'Arial';
      delete newFont.scheme;
      delete newFont.family;
      delete newFont.theme;
    }
  }
  
  if (!font && !newFont.name) return undefined;
  
  return newFont;
};

const normalizeDocxRPr = (rPr: string) => {
  if (!rPr) return '';
  return rPr.replace(/<w:rFonts[^>]*>/g, '').replace(/<w:lang[^>]*>/g, '').replace(/<w:hint[^>]*>/g, '');
};

const normalizePptxRPr = (rPr: string) => {
  if (!rPr) return '';
  return rPr.replace(/<a:latin\b[^>]*>/g, '').replace(/<a:ea\b[^>]*>/g, '').replace(/<a:cs\b[^>]*>/g, '').replace(/ lang="[^"]*"/g, '').replace(/ altLang="[^"]*"/g, '');
};

// ─── PPTX：OOXML 結構相關 helper ────────────────────────────────────────
//
// [修正] <a:t> 一定要吃屬性。PowerPoint 對任何含前後空白的文字都會寫成
// <a:t xml:space="preserve"> First </a:t>，原本的 /<a:t>/ 完全抓不到，
// 該 run 會被整段跳過，譯文就缺字。
const PPTX_T_RE = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/;
const PPTX_T_RE_SRC = '<a:t(?:\\s[^>]*)?>([\\s\\S]*?)<\\/a:t>';

// 注意：和 Word 的 <w:t> 不同，DrawingML 的 <a:t> 在 schema 裡是純 xsd:string，
// 不接受任何屬性 —— 寫 xml:space="preserve" 反而會違反 schema。
// xsd:string 的 whiteSpace facet 本來就是 preserve，前後空白會自動保留。
// (讀取時仍要容忍屬性，因為 LibreOffice / Google Slides 有時會多寫。)
const makePptxT = (escapedText: string) => `<a:t>${escapedText}</a:t>`;

// [修正] <a:br> 要帶 <a:rPr>，否則換行高度用預設字級，行距會突然變大
const makePptxBr = (rPr: string) =>
  `<a:br>${rPr && rPr.trim() ? rPr : '<a:rPr lang="en-US"/>'}</a:br>`;

// [修正／最關鍵] 譯文必須插在 <a:endParaRPr> 之前。
// OOXML 的 CT_TextParagraph 子元素順序是寫死的：
//     pPr? → (r | br | fld)* → endParaRPr?
// 原本用 pBlock.replace(/<\/a:p>$/, ...) 會把 <a:br/><a:r> 塞到 endParaRPr
// 後面，違反 schema。實測對 ISO-29500 XSD 會多出
//     Element 'br': This element is not expected.
// PowerPoint 遇到就跳「發現無法讀取的內容」，修復的做法是把該段砍掉。
const PPTX_END_PARA_RPR =
  /<a:endParaRPr\b[^>]*(?:\/>|>[\s\S]*?<\/a:endParaRPr>)(?=\s*<\/a:p>$)/;

const insertRunsIntoPptxParagraph = (pBlock: string, runsXml: string) => {
  if (!runsXml) return pBlock;
  return PPTX_END_PARA_RPR.test(pBlock)
    ? pBlock.replace(PPTX_END_PARA_RPR, (m) => runsXml + m)
    : pBlock.replace(/<\/a:p>$/, runsXml + '</a:p>');
};

// [修正] 重算 <a:normAutofit>。
// 原文＋譯文塞進同一個 <a:p>，文字量變 2~3 倍，但 fontScale 是 PowerPoint
// 「存檔當下」算好寫死的值 —— 程式改文字它不會重算，使用者開檔也不會，
// 要人工點進文字方塊才觸發。結果就是字爆出框，這是版面看起來壞掉最直接的原因。
// 文字面積大致與字級平方成正比，所以 fontScale 除以 sqrt(成長倍率)。
// dsp:txBody 是 SmartArt 快取繪圖(ppt/diagrams/drawingN.xml)用的
const PPTX_TXBODY_RE = /<(p:txBody|a:txBody|dsp:txBody)>[\s\S]*?<\/\1>/g;

const pptxTextLength = (xml: string) => {
  let n = 0;
  let m: RegExpExecArray | null;
  const re = new RegExp(PPTX_T_RE_SRC, 'g');
  while ((m = re.exec(xml)) !== null) n += m[1].length;
  return n;
};

const rescalePptxAutofit = (newContent: string, oldContent: string) => {
  const oldBodies = oldContent.match(PPTX_TXBODY_RE) || [];
  let i = 0;
  return newContent.replace(PPTX_TXBODY_RE, (body) => {
    const before = pptxTextLength(oldBodies[i++] || '');
    const after = pptxTextLength(body);
    if (!before || after <= before) return body;
    const growth = after / before;

    return body.replace(/<a:normAutofit([^>]*)\/>/, (_m, attrs: string) => {
      const fsRaw = (attrs.match(/fontScale="(\d+)"/) || [])[1];
      const lsRaw = (attrs.match(/lnSpcReduction="(\d+)"/) || [])[1];
      const fs = parseInt(fsRaw || '100000', 10);
      const ls = parseInt(lsRaw || '0', 10);
      const newFs = Math.max(25000, Math.round(fs / Math.sqrt(growth)));
      const newLs = Math.min(20000, ls + 10000);
      return `<a:normAutofit fontScale="${newFs}" lnSpcReduction="${newLs}"/>`;
    });
  });
};

// [修正] 處理範圍不只 ppt/slides/。
// SmartArt 的文字放在 ppt/diagrams/dataN.xml，但畫面上顯示的是
// ppt/diagrams/drawingN.xml 的快取版本 —— 兩邊都要改，只改 data 不會有變化。
const PPTX_TEXT_PART_RE =
  /^ppt\/(slides\/slide\d+\.xml|notesSlides\/notesSlide\d+\.xml|diagrams\/(?:data|drawing)\d+\.xml|charts\/chart\d+\.xml)$/;

// ─── PPTX 版面控制 ─────────────────────────────────────────────────────────
// 附加譯文等於把文字量變成 2 倍以上。實測這份簡報：93% 的 run 有明確 sz、
// 但 255 個 bodyPr 裡有 183 個「完全沒有 autofit 設定」——也就是說 PowerPoint
// 不會幫你縮，文字就直接爆出去；表格更是沒有 autofit 這種東西，列高一定被撐開。
// 所以最可靠的做法是「直接改 sz」，不要指望 autofit。
export type PptxLayoutMode = 'append' | 'duplicate-slide';

export const PPTX_LAYOUT = {
  // 'append'          = 譯文接在原文後面（同一頁雙語，預設）
  // 'duplicate-slide' = 原稿頁完全不動，後面插入一頁「只有譯文」的延伸頁。
  //                     版面 100% 不變形，代價是頁數變兩倍。
  mode: 'append' as PptxLayoutMode,

  translationFontScale: 0.9,   // 一般文字方塊：譯文字級縮放
  tableTranslationScale: 0.75, // 表格儲存格：譯文字級縮放
  tableOriginalScale: 0.85,    // 表格儲存格：原文也一起縮，列高才不會被撐高
  // 延伸頁模式下同一格只有譯文、沒有原文，不用縮這麼多
  duplicateTextScale: 1.0,
  duplicateTableScale: 0.85,

  minFontSize: 600,            // 字級下限（6pt，單位是 1/100 pt）
  autoFitOverflowingShapes: true, // 沒設 autofit 的文字方塊，補上 normAutofit 當保險
  // spAutoFit 是「方塊跟著文字長大」，加了譯文就會往下撐、壓到旁邊的表格或圖。
  // 開啟後改成 normAutofit：方塊維持原大小，改成把字縮小。
  convertGrowToShrink: true,
  // noAutofit 是「不要自動調整大小」。原檔設計時文字剛好塞滿，加了譯文一定爆框。
  // 這份簡報殘餘的溢出全部屬於這一類（含目錄頁 SmartArt 的 12 個方塊）。
  overrideNoAutofit: true,
};

// 只改 rPr 開頭標籤裡的 sz，不會動到子元素
const scaleRPrSize = (rPr: string, factor: number) => {
  if (!rPr || factor === 1) return rPr;
  const open = rPr.match(/^<a:(?:rPr|endParaRPr)\b[^>]*?\/?>/);
  if (!open) return rPr;
  const scaled = open[0].replace(/\ssz="(\d+)"/, (_m, sz: string) =>
    ` sz="${Math.max(PPTX_LAYOUT.minFontSize, Math.round(parseInt(sz, 10) * factor))}"`);
  return scaled + rPr.slice(open[0].length);
};

// 把整個段落（含原文 run 與 endParaRPr）的字級一起縮
const scaleParagraphFontSizes = (pBlock: string, factor: number) => {
  if (factor === 1) return pBlock;
  return pBlock.replace(/<a:(rPr|endParaRPr)\b[^>]*?\/?>/g, (tag) => scaleRPrSize(tag, factor));
};

// 幫沒有 autofit 設定的 bodyPr 補上 normAutofit。
// bodyPr 的子元素順序：prstTxWarp? → (noAutofit|normAutofit|spAutoFit)? → scene3d? …
const ensureNormAutofit = (body: string, fontScale: number) => {
  const fsAttr = Math.max(25000, Math.round(fontScale * 100000));

  // spAutoFit：方塊會跟著文字長大 → 改成維持大小、把字縮小
  if (/<a:spAutoFit\b[^>]*\/>/.test(body)) {
    return PPTX_LAYOUT.convertGrowToShrink
      ? body.replace(/<a:spAutoFit\b[^>]*\/>/,
          `<a:normAutofit fontScale="${fsAttr}" lnSpcReduction="10000"/>`)
      : body;
  }
  if (/<a:noAutofit\b[^>]*\/>/.test(body)) {
    return PPTX_LAYOUT.overrideNoAutofit
      ? body.replace(/<a:noAutofit\b[^>]*\/>/,
          `<a:normAutofit fontScale="${fsAttr}" lnSpcReduction="10000"/>`)
      : body;
  }
  if (/<a:normAutofit\b/.test(body)) return body;
  const fs = Math.max(25000, Math.round(fontScale * 100000));
  const tag = `<a:normAutofit fontScale="${fs}" lnSpcReduction="10000"/>`;

  // prstTxWarp 必須排在 autofit 之前
  const warp = body.match(/<a:prstTxWarp\b[^>]*?(?:\/>|>[\s\S]*?<\/a:prstTxWarp>)/);
  if (warp) return body.replace(warp[0], warp[0] + tag);

  return body.replace(/<a:bodyPr\b[^>]*?(\/?)>/, (m, selfClose: string) =>
    selfClose === '/'
      ? m.slice(0, -2) + '>' + tag + '</a:bodyPr>'
      : m + tag
  );
};

// 找出某個位置落在哪一個區段內
type Span = { start: number; end: number; text?: string };
const spansOf = (content: string, re: RegExp): Span[] => {
  const out: Span[] = [];
  let m: RegExpExecArray | null;
  const r = new RegExp(re.source, 'g');
  while ((m = r.exec(content)) !== null) out.push({ start: m.index, end: m.index + m[0].length, text: m[0] });
  return out;
};
const spanAt = (spans: Span[], pos: number) => spans.find(s => s.start <= pos && pos < s.end);

// ─── 延伸頁面：在原稿頁後面插入一頁「只有譯文」的投影片 ──────────────────
// 這是版面完全不變形的做法：原稿頁一個字都不動，譯文放到新的一頁，
// 沿用同一個版面配置、同樣的圖片與位置，只是把文字換成譯文。
//
// 要動到的封裝檔案：
//   ppt/slides/slideN.xml            新投影片本體
//   ppt/slides/_rels/slideN.xml.rels 沿用原頁的關聯（圖片等共用部件）
//   ppt/diagrams/*                   SmartArt 必須另外複製一份，
//                                    否則兩頁共用同一份資料會同時被改掉
//   [Content_Types].xml              註冊新部件
//   ppt/_rels/presentation.xml.rels  新投影片的關聯
//   ppt/presentation.xml             sldIdLst 決定頁序

const DIAGRAM_PART_RE = /^ppt\/diagrams\/(data|layout|quickStyle|colors|drawing)(\d+)\.xml$/;

export const insertTranslatedSlides = async (
  zipObj: any,
  slideOrder: string[],                       // 依 sldIdLst 順序的 ppt/slides/slideN.xml
  buildTranslatedOnly: (path: string) => string | null,
) => {
  const files: Record<string, any> = zipObj.files;

  const readText = async (p: string) => (files[p] ? await zipObj.file(p).async('text') : null);

  let contentTypes = await readText('[Content_Types].xml');
  let presRels = await readText('ppt/_rels/presentation.xml.rels');
  let presentation = await readText('ppt/presentation.xml');
  if (!contentTypes || !presRels || !presentation) return;   // 結構不如預期就放棄，不要弄壞檔案

  // 不要用動態組出來的 RegExp，樣板字串裡的反斜線很容易多跳脫一層
  const nextFreeIndex = (prefix: string, suffix: string) => {
    let max = 0;
    for (const name of Object.keys(files)) {
      if (!name.startsWith(prefix) || !name.endsWith(suffix)) continue;
      const mid = name.slice(prefix.length, name.length - suffix.length);
      if (/^\d+$/.test(mid)) max = Math.max(max, parseInt(mid, 10));
    }
    return max + 1;
  };

  let slideIdx = nextFreeIndex('ppt/slides/slide', '.xml');
  let diagramIdx = nextFreeIndex('ppt/diagrams/data', '.xml');
  let notesIdx = nextFreeIndex('ppt/notesSlides/notesSlide', '.xml');

  const relIds = [...presRels.matchAll(/Id="rId(\d+)"/g)].map(m => parseInt(m[1], 10));
  let nextRId = Math.max(0, ...relIds) + 1;

  const sldIds = [...presentation.matchAll(/<p:sldId id="(\d+)"/g)].map(m => parseInt(m[1], 10));
  let nextSldId = Math.max(255, ...sldIds) + 1;

  const slideCT = '<Override PartName="{P}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
  const addOverride = (partName: string, template: string) => {
    if (contentTypes!.includes(`PartName="${partName}"`)) return;
    contentTypes = contentTypes!.replace('</Types>', template.replace('{P}', partName) + '</Types>');
  };
  const copyOverrideFor = (fromPart: string, toPart: string) => {
    const m = contentTypes!.match(new RegExp(`<Override PartName="/${fromPart.replace(/[/.]/g, '\\$&')}"[^>]*/>`));
    if (m) addOverride('/' + toPart, m[0].replace(`/${fromPart}`, '{P}').replace('{P}', '{P}'));
  };

  for (const slidePath of slideOrder) {
    const translated = buildTranslatedOnly(slidePath);
    if (translated === null) continue;

    const n = slidePath.match(/slide(\d+)\.xml$/);
    if (!n) continue;
    const oldNum = n[1];
    const newNum = slideIdx++;
    const newPath = `ppt/slides/slide${newNum}.xml`;

    let content = translated;

    // 沿用原頁的關聯檔
    let rels = await readText(`ppt/slides/_rels/slide${oldNum}.xml.rels`);

    // SmartArt：複製一整組 diagram 部件，讓新頁有自己的資料
    if (rels && /\.\.\/diagrams\//.test(rels)) {
      const usedNums = new Set<string>();
      for (const m of rels.matchAll(/Target="\.\.\/diagrams\/(?:data|layout|quickStyle|colors|drawing)(\d+)\.xml"/g)) {
        usedNums.add(m[1]);
      }
      for (const num of usedNums) {
        const newDiagNum = diagramIdx++;
        for (const kind of ['data', 'layout', 'quickStyle', 'colors', 'drawing']) {
          const from = `ppt/diagrams/${kind}${num}.xml`;
          const to = `ppt/diagrams/${kind}${newDiagNum}.xml`;
          const body = await readText(from);
          if (body === null) continue;
          // data 與 drawing 兩份都存著文字，兩份都要換成譯文
          zipObj.file(to, kind === 'data' || kind === 'drawing' ? buildTranslatedOnly(from) ?? body : body);
          copyOverrideFor(from, to);
          const dRels = await readText(`ppt/diagrams/_rels/${kind}${num}.xml.rels`);
          if (dRels !== null) zipObj.file(`ppt/diagrams/_rels/${kind}${newDiagNum}.xml.rels`, dRels);
        }
        rels = rels.replace(
          new RegExp(`Target="\\.\\./diagrams/(data|layout|quickStyle|colors|drawing)${num}\\.xml"`, 'g'),
          `Target="../diagrams/$1${newDiagNum}.xml"`
        );
      }
    }

    // 備忘稿是 1:1 的關係：notesSlide 自己會回指它所屬的那一張投影片。
    // 直接沿用原頁的關聯會變成兩張投影片共用同一份備忘稿，而備忘稿只回指得到
    // 其中一張 —— PowerPoint 會判定檔案損毀並跳出「修復」對話框。
    // 所以備忘稿也要複製一份，並且把回指改成指向新頁。
    if (rels) {
      const noteMatch = rels.match(/Target="\.\.\/notesSlides\/notesSlide(\d+)\.xml"/);
      if (noteMatch) {
        const oldNoteNum = noteMatch[1];
        const newNoteNum = notesIdx++;
        const from = `ppt/notesSlides/notesSlide${oldNoteNum}.xml`;
        const to = `ppt/notesSlides/notesSlide${newNoteNum}.xml`;
        const noteBody = await readText(from);
        if (noteBody !== null) {
          zipObj.file(to, buildTranslatedOnly(from) ?? noteBody);
          copyOverrideFor(from, to);

          const noteRels = await readText(`ppt/notesSlides/_rels/notesSlide${oldNoteNum}.xml.rels`);
          if (noteRels !== null) {
            zipObj.file(
              `ppt/notesSlides/_rels/notesSlide${newNoteNum}.xml.rels`,
              noteRels.replace(
                new RegExp(`Target="\\.\\./slides/slide${oldNum}\\.xml"`, 'g'),
                `Target="../slides/slide${newNum}.xml"`
              )
            );
          }
          rels = rels.replace(noteMatch[0], `Target="../notesSlides/notesSlide${newNoteNum}.xml"`);
        } else {
          // 找不到備忘稿本體就乾脆拿掉這條關聯，不要留下壞掉的指向
          rels = rels.replace(/<Relationship[^>]*Target="\.\.\/notesSlides\/notesSlide\d+\.xml"[^>]*\/>/, '');
        }
      }
    }

    zipObj.file(newPath, content);
    if (rels !== null) zipObj.file(`ppt/slides/_rels/slide${newNum}.xml.rels`, rels);
    addOverride(`/${newPath}`, slideCT);

    // 掛到簡報上，並排在原稿頁的正後方
    const newRId = `rId${nextRId++}`;
    presRels = presRels.replace('</Relationships>',
      `<Relationship Id="${newRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${newNum}.xml"/></Relationships>`);

    const origRId = (presRels.match(
      new RegExp(`<Relationship Id="(rId\\d+)"[^>]*Target="slides/slide${oldNum}\\.xml"/>`)
    ) || [])[1];
    const newSldId = `<p:sldId id="${nextSldId++}" r:id="${newRId}"/>`;
    if (origRId && presentation.includes(`r:id="${origRId}"/>`)) {
      presentation = presentation.replace(
        new RegExp(`<p:sldId id="\\d+" r:id="${origRId}"/>`),
        (m) => m + newSldId
      );
    } else {
      presentation = presentation.replace('</p:sldIdLst>', newSldId + '</p:sldIdLst>');
    }
  }

  zipObj.file('[Content_Types].xml', contentTypes);
  zipObj.file('ppt/_rels/presentation.xml.rels', presRels);
  zipObj.file('ppt/presentation.xml', presentation);

  // docProps/app.xml 記著投影片張數與每一頁的標題。插入延伸頁之後這份統計就對不上
  // （29 張變 57 張，但 app.xml 還寫 29），PowerPoint 會判定檔案損毀。
  // HeadingPairs / TitlesOfParts 兩段是選用的，直接拿掉讓 PowerPoint 下次存檔時
  // 自己重建，比硬湊 vector size 可靠。
  const appXml = await readText('docProps/app.xml');
  if (appXml) {
    const count = (prefix: string) =>
      Object.keys(zipObj.files).filter(n => n.startsWith(prefix) && n.endsWith('.xml')).length;
    zipObj.file('docProps/app.xml', appXml
      .replace(/<HeadingPairs>[\s\S]*?<\/HeadingPairs>/, '')
      .replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/, '')
      .replace(/<Slides>\d+<\/Slides>/, `<Slides>${count('ppt/slides/slide')}</Slides>`)
      .replace(/<Notes>\d+<\/Notes>/, `<Notes>${count('ppt/notesSlides/notesSlide')}</Notes>`)
    );
  }
};

// JSZip 在寫入新路徑時會順手補上資料夾條目（ppt/、ppt/slides/_rels/ …）。
// OPC 封裝規定每個 zip 項目都必須是一個 part，結尾是 / 的資料夾條目並不合法，
// 原始的 pptx 一個都沒有。產生檔案之前清掉。
const stripZipFolderEntries = (zipObj: any) => {
  // 注意：不能用 zipObj.remove()，那會連同資料夾底下的所有檔案一起刪掉。
  // 直接把 files 這個索引裡的資料夾項目移除即可。
  for (const name of Object.keys(zipObj.files)) {
    if (zipObj.files[name]?.dir) delete zipObj.files[name];
  }
};

// 把段落裡原本的 run 換掉（而不是接在後面）
const replaceRunsInPptxParagraph = (pBlock: string, runsXml: string) => {
  const stripped = pBlock
    .replace(/<a:r\b[^>]*>[\s\S]*?<\/a:r>/g, '')
    .replace(/<a:br\b[^>]*(?:\/>|>[\s\S]*?<\/a:br>)/g, '');
  return insertRunsIntoPptxParagraph(stripped, runsXml);
};

const normalizeExcelFont = (font: any) => {
  if (!font) return '';
  const { name, family, scheme, charset, ...rest } = font;
  return JSON.stringify(rest);
};

// ─── PPTX 專用的 rPr 處理 ────────────────────────────────────────────────
// [修正] 原本的 pptx 分支是「整個重組 <a:rPr>」，只保留 solidFill 與 highlight，
// 等於把 <a:ln>(外框字)、<a:effectLst>(陰影/光暈)、<a:gradFill>(漸層字)、
// <a:uLn>/<a:uFill>(底線樣式)、<a:hlinkClick>(超連結)、
// 以及 spc(字距)、cap(全大寫)、kern(字距微調)全部丟掉 —— 視覺上就是格式跑掉。
// 改成「只動字型與語系，其餘原封不動」。
//
// 注意：DrawingML 的 CT_TextCharacterProperties 子元素順序是固定的，
// latin/ea/cs 必須排在 sym / hlinkClick / hlinkMouseOver / rtl / extLst 之前。
const PPTX_FONT_ANCHORS = /<a:sym\b|<a:hlinkClick\b|<a:hlinkMouseOver\b|<a:rtl\b|<a:extLst\b/;

// 想保留原本主題字型的話，把這個設成 null 即可
const PPTX_FORCE_LATIN_FONT: string | null = 'Arial';

const PPTX_LANG_CODES: Record<LangBase, string> = {
  zh: 'zh-TW', ja: 'ja-JP', ko: 'ko-KR',
  th: 'th-TH', vi: 'vi-VN', id: 'id-ID', en: 'en-US', other: 'en-US',
};

const pptxLangCode = (lang: string) => PPTX_LANG_CODES[langBase(lang)];

const isPptxAsianLang = (lang: string) => ['zh', 'ja', 'ko'].includes(langBase(lang));

const adjustPptxRPrForLanguage = (rPr: string | undefined, lang: string) => {
  const langCode = pptxLangCode(lang);

  // 決定要不要換字型：中日韓保留原字型；越南文/泰文，或原字型是中文字型時才換
  let typeface: string | null = null;
  if (!isPptxAsianLang(lang)) {
    if (['vi', 'th'].includes(langBase(lang))) {
      typeface = PPTX_FORCE_LATIN_FONT;
    } else if (rPr) {
      const fontRegex = /typeface="([^"]*)"/g;
      let m: RegExpExecArray | null;
      while ((m = fontRegex.exec(rPr)) !== null) {
        if (isChineseFont(m[1])) { typeface = PPTX_FORCE_LATIN_FONT; break; }
      }
    }
  }

  let out = rPr && rPr.trim() ? rPr : '<a:rPr lang="en-US"/>';

  if (typeface) {
    // 自閉合標籤先展開，才有地方放子元素
    if (/\/>\s*$/.test(out)) out = out.replace(/\/>\s*$/, '></a:rPr>');
    out = out
      .replace(/<a:latin\b[^>]*\/>/g, '')
      .replace(/<a:ea\b[^>]*\/>/g, '')
      .replace(/<a:cs\b[^>]*\/>/g, '');
    const fonts =
      `<a:latin typeface="${typeface}"/>` +
      `<a:ea typeface="${typeface}"/>` +
      `<a:cs typeface="${typeface}"/>`;
    out = PPTX_FONT_ANCHORS.test(out)
      ? out.replace(PPTX_FONT_ANCHORS, (m) => fonts + m)
      : out.replace(/<\/a:rPr>\s*$/, fonts + '</a:rPr>');
  }

  // 更新語系（原本中日韓路徑完全不改 lang，會導致字型後援選錯）
  out = /\slang="/.test(out)
    ? out.replace(/\slang="[^"]*"/, ` lang="${langCode}"`)
    : out.replace(/^<a:rPr/, `<a:rPr lang="${langCode}"`);

  // 關掉拼字檢查紅波浪線
  if (!/\snoProof="/.test(out)) out = out.replace(/^<a:rPr/, '<a:rPr noProof="1"');

  return out;
};

const adjustXmlRPrForLanguage = (rPr: string | undefined, lang: string, docType: 'docx' | 'pptx') => {
  if (docType === 'pptx') return adjustPptxRPrForLanguage(rPr, lang);

  const base = langBase(lang);
  const isAsianLang = base === 'zh' || base === 'ja' || base === 'ko';
  const needsStrongFontAdjustment = base === 'vi' || base === 'th';
  
  if (isAsianLang) return rPr || '';
  
  let newRPr = rPr || '';
  let shouldAdjust = needsStrongFontAdjustment;
  
  if (!shouldAdjust && newRPr) {
    const fontRegex = /(?:w:ascii|w:hAnsi|w:eastAsia|w:cs|typeface)="([^"]*)"/g;
    let match;
    while ((match = fontRegex.exec(newRPr)) !== null) {
      if (isChineseFont(match[1])) {
        shouldAdjust = true;
        break;
      }
    }
  }
  
  if (shouldAdjust) {
    const langCode = base === 'th' ? 'th-TH' : base === 'vi' ? 'vi-VN' : 'en-US';
    
    if (docType === 'docx') {
      const safeRegexMatch = (str: string, regex: RegExp) => (str.match(regex) || [])[0] || '';
      
      const rPrSafe = newRPr;
      
      const b = safeRegexMatch(rPrSafe, /<w:b(?:>|\/>| [^>]*>|<\/w:b>)/);
      const bCs = safeRegexMatch(rPrSafe, /<w:bCs(?:>|\/>| [^>]*>|<\/w:bCs>)/);
      const i = safeRegexMatch(rPrSafe, /<w:i(?:>|\/>| [^>]*>|<\/w:i>)/);
      const iCs = safeRegexMatch(rPrSafe, /<w:iCs(?:>|\/>| [^>]*>|<\/w:iCs>)/);
      const strike = safeRegexMatch(rPrSafe, /<w:strike(?:>|\/>| [^>]*>|<\/w:strike>)/);
      const color = safeRegexMatch(rPrSafe, /<w:color(?:>|\/>| [^>]*>|<\/w:color>)/);
      const sz = safeRegexMatch(rPrSafe, /<w:sz(?:>|\/>| [^>]*>|<\/w:sz>)/);
      const szCs = safeRegexMatch(rPrSafe, /<w:szCs(?:>|\/>| [^>]*>|<\/w:szCs>)/);
      const highlight = safeRegexMatch(rPrSafe, /<w:highlight(?:>|\/>| [^>]*>|<\/w:highlight>)/);
      const u = safeRegexMatch(rPrSafe, /<w:u(?:>|\/>| [^>]*>|<\/w:u>)/);
      
      const arialFonts = `<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:hint="default"/>`;
      const noProof = `<w:noProof/>`;
      const langTag = `<w:lang w:val="${langCode}" w:bidi="ar-SA"/>`;
      
      newRPr = `<w:rPr>${arialFonts}${b}${bCs}${i}${iCs}${strike}${noProof}${color}${sz}${szCs}${highlight}${u}${langTag}</w:rPr>`;
    }
  }
  
  return newRPr;
};

// 將段落的 <w:pPr> 中的對齊改為左對齊（覆蓋兩端對齊，避免翻譯後字間距過大）
const forceLeftAlignInPPr = (pBlock: string): string => {
  // 若段落有 <w:pPr>，在其中處理 <w:jc>
  if (/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.test(pBlock)) {
    return pBlock.replace(/(<w:pPr\b[^>]*>[\s\S]*?)(<\/w:pPr>)/, (match, pPrContent, closeTag) => {
      if (/<w:jc\b/.test(pPrContent)) {
        // 已有 <w:jc>，替換成 left
        return pPrContent.replace(/<w:jc\b[^>]*\/?>/, '<w:jc w:val="left"/>') + closeTag;
      } else {
        // 沒有 <w:jc>，在 </w:pPr> 前插入
        return pPrContent + '<w:jc w:val="left"/>' + closeTag;
      }
    });
  } else if (/<w:p\b[^>]*>/.test(pBlock)) {
    // 段落完全沒有 <w:pPr>，在 <w:p...> 後插入
    return pBlock.replace(/^(<w:p\b[^>]*>)/, '$1<w:pPr><w:jc w:val="left"/></w:pPr>');
  }
  return pBlock;
};

// 只留譯文用：置中、靠右這些對齊照舊，只有兩端對齊／分散對齊改成靠左
// （拼音文字套分散對齊會一個字母一個字母拉開；多語言用換行隔開時兩端對齊也會把行拉開）
export const relaxJustifyInPPr = (pBlock: string): string =>
  pBlock.replace(
    /(<w:pPr\b[^>]*>(?:(?!<\/w:pPr>)[\s\S])*?)<w:jc\b[^>]*w:val="(?:both|distribute|thaiDistribute|lowKashida|mediumKashida|highKashida)"[^>]*\/?>/,
    (_m, before) => before + '<w:jc w:val="left"/>'
  );

// ─── XML 合法字元過濾 ──────────────────────────────────────────────────────
// XML 1.0 只允許 #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]。
// 翻譯 API 偶爾會回傳控制字元（\u000B、\u0001…）或截斷造成的落單代理對，
// 這些字元 escapeXml 不會處理，寫進 <a:t> 之後整份 XML 就解析不了 ——
// PowerPoint / Word 開檔時會直接跳「需要修復」。
export const stripInvalidXmlChars = (text: string) => {
  if (!text) return text;
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c >= 0xD800 && c <= 0xDBFF) {
      const next = text.charCodeAt(i + 1);
      if (next >= 0xDC00 && next <= 0xDFFF) { out += text[i] + text[i + 1]; i++; }
      continue;                                  // 落單的高位代理 → 丟掉
    }
    if (c >= 0xDC00 && c <= 0xDFFF) continue;    // 落單的低位代理 → 丟掉
    if (c === 0x9 || c === 0xA || c === 0xD) { out += text[i]; continue; }
    if (c < 0x20 || c === 0xFFFE || c === 0xFFFF) continue;
    out += text[i];
  }
  return out;
};

// 最後一道保險：寫回壓縮檔之前確認產出的 XML 真的解析得動。
// 萬一還有沒想到的狀況，寧可那一頁沒有譯文，也不要整份檔案打不開。
export const isWellFormedXml = (xml: string) => {
  if (typeof DOMParser === 'undefined') return true;   // 非瀏覽器環境略過
  try {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    return doc.getElementsByTagName('parsererror').length === 0;
  } catch {
    return false;
  }
};

export const sanitizeOutputText = (text: string, lang: string, preserveTagIds?: Set<number>) => {
  let cleaned = stripInvalidXmlChars(text).normalize('NFC').replace(/[·‧•]/g, ' ').replace(/\u00A0/g, ' ');
  const base = langBase(lang);
  if (base === 'vi' || base === 'th' || base === 'en' || base === 'id') {
    // 空標籤通常是模型留下的垃圾，但「排版空白」的標籤要留著，
    // 否則表頭右邊的「年　月」會黏到句尾
    cleaned = cleaned.replace(/\[f(\d+)\]\s*\[\/f\d+\]/g, (m, id) =>
      preserveTagIds?.has(parseInt(id, 10)) ? m : ''
    );
    
    if (base === 'vi') {
       const VOWELS = /[aAáÁàÀãÃảẢạẠăĂắẮằẰẵẴẳẲặẶâÂấẤầẦẫẪẩẨậẬeEéÉèÈẽẼẻẺẹẸêÊếẾềỀễỄểỂệỆiIíÍìÌĩĨỉỈịỊoOóÓòÒõÕỏỎọỌôÔốỐồỒỗỖổỔộỘơƠớỚờỜỡỠởỞợỢuUúÚùÙũŨủỦụỤưƯứỨừỪữỮửỬựỰyYýÝỳỲỹỸỷỶỵỴ]/;
       const CONSONANTS = /[bBcCdDđĐgGhHkKlLmMnNpPqQrRsStTvVxX]/;
       const TONES = /[áÁàÀãÃảẢạẠắẮằẰẵẴẳẲặẶấẤầẦẫẪẩẨậẬéÉèÈẽẼẻẺẹẸếẾềỀễỄểỂệỆíÍìÌĩĨỉỈịỊóÓòÒõÕỏỎọỌốỐồỒỗỖổỔộỘớỚờỜỡỠởỞợỢúÚùÙũŨủỦụỤứỨừỪữỮửỬựỰýÝỳỲỹỸỷỶỵỴ]/;
       
       let prevCleaned;
       do {
         prevCleaned = cleaned;
         cleaned = cleaned.replace(/([a-zA-ZÀ-ỹ]+[,\.:\?!]?)(\[\/f\d+\])(\[f\d+\])([a-zA-ZÀ-ỹ]+)/g, (match, p1, closeTag, openTag, p2) => {
             const cleanP1 = p1.replace(/[,\.:\?!]/g, '');
             const combined = cleanP1 + p2;
             
             let shouldSeparate = false;
             
             const vcv = new RegExp(VOWELS.source + '+' + CONSONANTS.source + '+' + VOWELS.source + '+');
             if (vcv.test(combined)) shouldSeparate = true;
             
             const toneMatch = combined.match(new RegExp(TONES.source, 'g'));
             if (toneMatch && toneMatch.length >= 2) shouldSeparate = true;
             
             if (combined.length >= 8) shouldSeparate = true;
             
             if (/[,\.:\?!]$/.test(p1)) shouldSeparate = true;
             
             if (shouldSeparate) {
                 return p1 + closeTag + ' ' + openTag + p2;
             }
             return match;
         });
       } while (prevCleaned !== cleaned);
    } else if (base === 'en' || base === 'id') {
       let prevCleaned;
       do {
         prevCleaned = cleaned;
         cleaned = cleaned.replace(/([a-zA-Z]{3,}[,\.:\?!]?)(\[\/f\d+\])(\[f\d+\])([a-zA-Z]{3,})/g, '$1$2 $3$4');
       } while (prevCleaned !== cleaned);
    }
  }
  return cleaned;
};

// ─── 統一的段落 run 解析器 ──────────────────────────────────────────────────
// 將一個 <w:p> 區塊解析成「文字區段」陣列。
//
// 關鍵規則：<w:br/> 幾乎永遠包在 <w:r> 內部，例如：
//   <w:r><w:rPr>...</w:rPr><w:br/></w:r>
//   <w:r><w:br/></w:r>
//
// 正確做法：解析每個 <w:r> 時，先看它是否含有 <w:br/>：
//   1. 若 <w:r> 同時有 <w:t> 和 <w:br/>，先輸出文字 run，再輸出 br run。
//   2. 若 <w:r> 只有 <w:br/> 沒有 <w:t>，輸出 br run。
//   3. 若 <w:r> 只有 <w:t>，正常輸出文字 run。
//
// 這樣提取文字和回寫時的 run index 才會完全對應。
type DocxRun = { rPr: string; normRPr: string; text: string; isBr?: boolean };

function parseDocxParagraphRuns(pBlock: string, unescapeXml: (s: string) => string): DocxRun[] {
  const runs: DocxRun[] = [];

  // 只抓 <w:r ...>...</w:r>，不再單獨抓頂層 <w:br/>（因為 br 幾乎都在 w:r 內）
  const rRegex = /<w:r\b[^>]*>[\s\S]*?<\/w:r>/g;
  let match: RegExpExecArray | null;

  while ((match = rRegex.exec(pBlock)) !== null) {
    const rToken = match[0];

    // 取出此 run 的 rPr
    const rPrMatch = rToken.match(/<w:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/w:rPr>)/);
    const rPr = rPrMatch ? rPrMatch[0] : '';
    const normRPr = normalizeDocxRPr(rPr);

    // 取出文字（可能有多個 <w:t>）
    const tMatches = rToken.match(/<w:t\b[^>]*>[\s\S]*?<\/w:t>/g);
    let runText = '';
    if (tMatches) {
      for (const tTag of tMatches) {
        const inner = tTag.match(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/);
        if (inner && inner[1]) runText += unescapeXml(inner[1]);
      }
    }

    // 偵測此 run 是否含有 <w:br/>
    const hasBr = /<w:br\b[^>]*\/?>/.test(rToken);

    // 先輸出文字部分（若有）
    if (runText) {
      const last = runs.length > 0 ? runs[runs.length - 1] : null;
      if (last && !last.isBr && last.normRPr === normRPr) {
        last.text += runText;
      } else {
        runs.push({ rPr, normRPr, text: runText });
      }
    }

    // 再輸出 br 佔位（若有）
    if (hasBr) {
      const prevRPr = runs.length > 0 ? runs[runs.length - 1].rPr : rPr;
      const prevNormRPr = runs.length > 0 ? runs[runs.length - 1].normRPr : normRPr;
      runs.push({ rPr: prevRPr, normRPr: prevNormRPr, text: '\n', isBr: true });
    }
  }

  return splitLayoutSpaceRuns(runs);
}

// 表單用來把右邊欄位推過去的大片空白，獨立成自己的 run（也就是自己的 [f] 標籤），
// 這樣譯文才有辦法把它原樣還原 —— 混在文字裡的話模型一定會壓成一個空格，
// 「年　月」就會黏到句尾去。
const LAYOUT_GAP_SPLIT = /([ \u3000]{3,})/;

function splitLayoutSpaceRuns(runs: DocxRun[]): DocxRun[] {
  const out: DocxRun[] = [];
  for (const run of runs) {
    if (run.isBr || !LAYOUT_GAP_SPLIT.test(run.text)) {
      out.push(run);
      continue;
    }
    for (const part of run.text.split(LAYOUT_GAP_SPLIT)) {
      if (part === '') continue;
      out.push({ rPr: run.rPr, normRPr: run.normRPr, text: part });
    }
  }
  return out;
}

// 將 runs 陣列轉成帶 [f0]...[/f0] tag 的字串
function runsToTaggedText(runs: DocxRun[]): string {
  let tagged = '';
  let fIdx = 0;
  for (const run of runs) {
    if (run.isBr) {
      // br 本身不參與翻譯，但要佔一個 slot 讓 index 對得上
      tagged += `[f${fIdx}]\n[/f${fIdx}]`;
    } else {
      tagged += `[f${fIdx}]${run.text}[/f${fIdx}]`;
    }
    fIdx++;
  }
  return tagged;
}


// ─── 輸出內容：原文＋譯文，或只留譯文 ────────────────────────────────
// bilingual        = 譯文接在原文下方（原本的做法）
// translation-only = 原文換成譯文，格式、版面、圖片都不動；
//                    原本就已經是目標語言、或翻不出東西的段落／儲存格保持原樣
export type ContentMode = 'bilingual' | 'translation-only';

// 這些 run 不是單純的文字：圖片、文字方塊、欄位碼、註腳、分頁符號……
// 只留譯文時只拿掉它們裡面的文字，run 本身要留著
const DOCX_KEEP_RUN = /<w:drawing\b|<w:pict\b|<w:object\b|<mc:AlternateContent\b|<w:fldChar\b|<w:instrText\b|<w:footnoteReference\b|<w:endnoteReference\b|<w:commentReference\b|<w:sym\b|<w:ruby\b|<w:br\b[^>]*w:type="(?:page|column)"/;
const DOCX_TEXT_RUN = /<w:t\b|<w:br\b|<w:tab\b|<w:cr\b/;

/**
 * 只留譯文用：把段落裡原文的文字 run 拿掉，譯文放在第一段原文的位置。
 * 段落屬性、書籤、超連結、圖片這些都留著。段落裡沒有可拿掉的文字 run 時，
 * 譯文接在段落最後（跟雙語模式一樣的位置）。
 */
export const replaceDocxParagraphText = (pBlock: string, translatedRuns: string): string => {
  const SLOT = '\u0000DOCX_SLOT\u0000';
  let placed = false;
  let out = pBlock.replace(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g, run => {
    if (DOCX_KEEP_RUN.test(run)) {
      return run
        .replace(/<w:t\b[^>]*\/>/g, '')
        .replace(/<w:t\b[^>]*>[\s\S]*?<\/w:t>/g, '');
    }
    if (!DOCX_TEXT_RUN.test(run)) return run;
    if (placed) return '';
    placed = true;
    return SLOT;
  });
  if (placed) return out.replace(SLOT, () => translatedRuns);
  const closeTag = '</w:p>';
  const insertPos = out.lastIndexOf(closeTag);
  if (insertPos === -1) return out;
  return out.slice(0, insertPos) + translatedRuns + out.slice(insertPos);
};


// ─── DOCX 表格：太窄的欄位自動加寬 ──────────────────────────────────────
// 點檢表左側那種「一個字寬」的直欄，附上譯文後會被切成一個音節一行
// （Trư / ớc / khi / là / m / việ）。這裡把有譯文的窄欄加寬，寬度從同一個
// 表格其他較寬的欄位按比例借，表格總寬維持不變。
export const DOCX_LAYOUT = {
  widenNarrowColumns: false,
  narrowColumnMax: 900,      // 欄寬(twips) <= 這個值又有譯文 → 視為太窄
  narrowColumnTarget: 1300,  // 想加寬到多少
  donorColumnMin: 420,       // 被借寬度的欄位不能低於這個寬度
  // 窄欄裡的譯文自動縮小字級，這樣才會「一個字一行」而不是「一個音節切兩半」
  narrowCellFontScale: 0.5,
  narrowCellMinHalfPoints: 12,   // 6pt（half-points）
  defaultHalfPoints: 24,         // 原檔沒寫 sz 時視為 12pt
};

// 把 docx 的 rPr 字級縮小；原本沒有 sz 就補上（插在符合 schema 順序的位置）
const shrinkDocxRPrFontSize = (rPr: string): string => {
  const scale = DOCX_LAYOUT.narrowCellFontScale;
  const min = DOCX_LAYOUT.narrowCellMinHalfPoints;
  const shrink = (v: number) => Math.max(min, Math.round(v * scale));

  if (rPr && /<w:sz\b[^>]*w:val="\d+"/.test(rPr)) {
    return rPr
      .replace(/(<w:sz\b[^>]*w:val=")(\d+)(")/, (_m, a, v, b) => a + shrink(parseInt(v, 10)) + b)
      .replace(/(<w:szCs\b[^>]*w:val=")(\d+)(")/, (_m, a, v, b) => a + shrink(parseInt(v, 10)) + b);
  }

  const size = shrink(DOCX_LAYOUT.defaultHalfPoints);
  const szXml = `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`;
  if (!rPr) return `<w:rPr>${szXml}</w:rPr>`;
  // sz 必須排在 highlight / u / lang 之前
  for (const tag of ['<w:highlight', '<w:u ', '<w:u/', '<w:lang']) {
    const at = rPr.indexOf(tag);
    if (at !== -1) return rPr.slice(0, at) + szXml + rPr.slice(at);
  }
  return rPr.replace('</w:rPr>', szXml + '</w:rPr>');
};

const TWIPS_TC_W = /(<w:tcW\b[^>]*?w:w=")\d+(")/;

const cellGridSpan = (cell: string) => {
  const m = cell.match(/<w:gridSpan w:val="(\d+)"/);
  return m ? Math.max(1, parseInt(m[1], 10)) : 1;
};

const widenOneTable = (tbl: string): string => {
  // 巢狀表格的 <w:tr> 會互相干擾，遇到就原樣跳過
  if (tbl.indexOf('<w:tbl>', 1) !== -1) return tbl;

  const gridMatch = tbl.match(/<w:tblGrid>[\s\S]*?<\/w:tblGrid>/);
  if (!gridMatch) return tbl;
  const cols = [...gridMatch[0].matchAll(/<w:gridCol\b[^>]*w:w="(\d+)"[^>]*\/>/g)]
    .map(m => parseInt(m[1], 10));
  if (cols.length === 0) return tbl;

  const rows = tbl.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g) || [];
  const narrow = new Set<number>();
  for (const row of rows) {
    let ci = 0;
    const cells = row.match(/<w:tc>[\s\S]*?<\/w:tc>/g) || [];
    for (const cell of cells) {
      const gs = cellGridSpan(cell);
      const width = cols.slice(ci, ci + gs).reduce((a, b) => a + b, 0);
      if (gs === 1 && width > 0 && width <= DOCX_LAYOUT.narrowColumnMax && /data-tr="1"/.test(cell)) {
        narrow.add(ci);
      }
      ci += gs;
    }
  }
  if (narrow.size === 0) return tbl;

  const narrowCols = [...narrow];
  const want = narrowCols.map(i => Math.max(0, DOCX_LAYOUT.narrowColumnTarget - cols[i]));
  const extra = want.reduce((a, b) => a + b, 0);
  if (extra <= 0) return tbl;

  const donors = cols
    .map((w, i) => ({ w, i }))
    .filter(d => !narrow.has(d.i) && d.w > DOCX_LAYOUT.donorColumnMin);
  const surplus = donors.reduce((s, d) => s + (d.w - DOCX_LAYOUT.donorColumnMin), 0);
  if (surplus <= 0) return tbl;

  const take = Math.min(extra, surplus);
  const next = cols.slice();

  let taken = 0;
  donors.forEach((d, idx) => {
    const share = idx === donors.length - 1
      ? take - taken
      : Math.round((take * (d.w - DOCX_LAYOUT.donorColumnMin)) / surplus);
    next[d.i] = d.w - share;
    taken += share;
  });

  let given = 0;
  narrowCols.forEach((colIdx, idx) => {
    const share = idx === narrowCols.length - 1
      ? take - given
      : Math.round((take * want[idx]) / extra);
    next[colIdx] = cols[colIdx] + share;
    given += share;
  });

  let out = tbl.replace(
    gridMatch[0],
    '<w:tblGrid>' + next.map(w => `<w:gridCol w:w="${w}"/>`).join('') + '</w:tblGrid>'
  );

  out = out.replace(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g, row => {
    let ci = 0;
    return row.replace(/<w:tc>[\s\S]*?<\/w:tc>/g, cell => {
      const gs = cellGridSpan(cell);
      const start = ci;
      ci += gs;
      const width = next.slice(start, start + gs).reduce((a, b) => a + b, 0);
      if (!width || !TWIPS_TC_W.test(cell)) return cell;
      return cell.replace(TWIPS_TC_W, `$1${width}$2`);
    });
  });

  return out;
};

export const widenNarrowTranslatedColumns = (content: string): string => {
  if (!DOCX_LAYOUT.widenNarrowColumns) return content;
  const OPEN = '<w:tbl>';
  const CLOSE = '</w:tbl>';
  let out = '';
  let pos = 0;
  for (;;) {
    const start = content.indexOf(OPEN, pos);
    if (start === -1) { out += content.slice(pos); break; }
    // 找出配對的 </w:tbl>（表格可以巢狀）
    let depth = 0;
    let i = start;
    let end = -1;
    for (;;) {
      const nextOpen = content.indexOf(OPEN, i + 1);
      const nextClose = content.indexOf(CLOSE, i + 1);
      if (nextClose === -1) break;
      if (nextOpen !== -1 && nextOpen < nextClose) { depth++; i = nextOpen; }
      else if (depth > 0) { depth--; i = nextClose; }
      else { end = nextClose + CLOSE.length; break; }
    }
    if (end === -1) { out += content.slice(pos); break; }
    out += content.slice(pos, start) + widenOneTable(content.slice(start, end));
    pos = end;
  }
  return out;
};


// ── 直書標題欄：把「每個字一個段落」的窄欄合併成一段 ──────────────────
// 點檢表左邊的「作業前」其實是三個段落（作 / 業 / 前）排出來的直書效果。
// 不合併的話會被當成三段各自翻譯，輸出變成「作 / VI:作 / 業 / VI:業…」。
// 這裡把它們併成同一段（字與字之間用 <w:br/>，外觀完全不變），
// 並標上 data-vcell，之後整格只會翻一次、譯文只附一次。
const VERTICAL_CELL_MAX_CHARS = 2;

const plainTextOfPBlock = (pBlock: string) =>
  (pBlock.match(/<w:t(?: [^>]*)?>[\s\S]*?<\/w:t>/g) || [])
    .map(t => t.replace(/<[^>]+>/g, ''))
    .join('')
    .trim();

export const mergeVerticalLabelCells = (content: string): string =>
  content.replace(/<w:tc>[\s\S]*?<\/w:tc>/g, cell => {
    if (cell.indexOf('<w:tbl>') !== -1) return cell;
    const wMatch = cell.match(/<w:tcW\b[^>]*?w:w="(\d+)"/);
    if (!wMatch || parseInt(wMatch[1], 10) > DOCX_LAYOUT.narrowColumnMax) return cell;

    // 這一格很窄 → 裡面的段落都標記起來，附譯文時字級要縮小
    cell = cell.replace(/<w:p\b/g, '<w:p data-narrow="1"');

    const pBlocks = cell.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) || [];
    const texted = pBlocks.filter(pb => plainTextOfPBlock(pb).length > 0);
    if (texted.length < 2) return cell;
    if (!texted.every(pb => plainTextOfPBlock(pb).length <= VERTICAL_CELL_MAX_CHARS)) return cell;

    const first = texted[0];
    const openTag = (first.match(/^<w:p\b[^>]*>/) || ['<w:p>'])[0];
    const pPr = (first.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0];
    const body = texted
      .map(pb =>
        pb
          .replace(/^<w:p\b[^>]*>/, '')
          .replace(/<\/w:p>$/, '')
          .replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '')
      )
      .join('<w:r><w:br/></w:r>');
    const merged = openTag.replace(/^<w:p\b/, '<w:p data-vcell="1"') + pPr + body + '</w:p>';

    let used = false;
    let out = cell;
    for (const pb of texted) {
      const replacement = used ? '' : merged;
      used = true;
      out = out.replace(pb, () => replacement);
    }
    return out;
  });


// ── 表單排版用的大片空白 ────────────────────────────────────────────────
// 「使用單位: 生產部    設備名稱: …            年    月」這種表頭是用一長串
// 空白把右邊的欄位推過去的。模型幾乎一定會把它壓成一個空格，譯文的「年 月」
// 就會黏在句尾。這裡改成照原文的空白貼回去，並依譯文變長的幅度等比縮短，
// 讓右邊的欄位大致回到原位又不會撐破那一行。
const displayWidth = (text: string) =>
  [...(text || '')].reduce(
    (w, ch) => w + (/[\u1100-\u115f\u2e80-\u303e\u3041-\u33ff\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uff60]/.test(ch) ? 2 : 1),
    0
  );

const isLayoutSpaceRun = (text: string) => /^[ \u3000]{2,}$/.test(text || '');

// 譯文比原文長多少，就從排版空白裡扣掉多少（最少留一個空白）
const layoutSpaceShrinkRatio = (originalPlain: string, translatedPlain: string, runs: { isBr?: boolean; text: string }[]) => {
  const spaceWidth = runs
    .filter(r => !r.isBr && isLayoutSpaceRun(r.text))
    .reduce((sum, r) => sum + r.text.length, 0);
  if (spaceWidth === 0) return 1;
  const extra = displayWidth(translatedPlain) - displayWidth(originalPlain);
  if (extra <= 0) return 1;
  return Math.max(0, (spaceWidth - extra) / spaceWidth);
};

export const processDocx = async (
  file: File, 
  targetLanguages: string[],
  industry: string,
  translateBatch: (texts: string[], targetLangs: string[], industry: string) => Promise<Record<string, string>[]>,
  updateProgress: (p: number, status?: TranslationStatus) => void,
  isCancelledRef: React.MutableRefObject<boolean>,
  outputMode: 'combined' | 'separate' = 'combined',
  // 輸出內容：原文＋譯文（預設），或只留譯文
  contentMode: ContentMode = 'bilingual',
  // 這份是移件翻翻過的檔案（客戶改了中文再上傳）：回報哪些段落重翻了
  onUpdate?: (report: DocxUpdateReport) => void
) => {
  updateProgress(10, 'processing');
  const translationOnly = contentMode === 'translation-only';
  
  const JSZip = (await import('jszip')).default;
  const zip = new JSZip();
  const loadedZip = await zip.loadAsync(file);
  
  const docFiles = Object.keys(loadedZip.files).filter(name => 
    name.startsWith('word/') && 
    name.endsWith('.xml') && 
    !name.includes('_rels') && 
    !name.includes('theme') && 
    !name.includes('styles') &&
    !name.includes('settings') &&
    !name.includes('webSettings') &&
    !name.includes('fontTable') &&
    !name.includes('header') &&
    !name.includes('footer')
  );
  
  const unescapeXml = (text: string) => text.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'");
  const escapeXml = (text: string) => stripInvalidXmlChars(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');

  type DocxItem = {
    file: string;
    markerId: string;
    text: string;
    pBlock: string;
    runs: DocxRun[];
  };
  const textsToTranslate: DocxItem[] = [];
  const fileContents: Record<string, string> = {};
  let globalMarkerCounter = 0;

  // ── 先讀進每個部件，認出「移件翻翻過、客戶改了中文」的段落 ──
  const preContents: Record<string, string> = {};
  const legacyPairs: LegacyPair[] = [];
  let anyMarks = false;
  const markedReport: DocxUpdateReport = { kind: 'marked', unchanged: 0, changed: [] };
  for (const docFile of docFiles) {
    if (isCancelledRef.current) throw new Error('Cancelled');
    let content = await loadedZip.file(docFile)?.async('text');
    if (!content) continue;
    const isTargetAsian = targetLanguages.some(l => ['zh', 'ja', 'ko'].includes(langBase(l)));
    if (!isTargetAsian) {
      content = content.replace(/\s+w:eastAsia="[^"]+"/g, '');
      content = content.replace(/\s+w:eastAsiaTheme="[^"]+"/g, '');
      content = content.replace(/\s+w:hint="eastAsia"/g, '');
      content = content.replace(/<w:eastAsianLayout\b[^>]*\/>/g, '');
    }

    // 直書標題欄先合併成一段，否則每個字都會被當成獨立段落各翻一次
    content = mergeVerticalLabelCells(content);

    // 有書籤的段落：中文沒改就保留原譯文；改過就拿掉舊譯文、重翻
    const upd = refreshMarkedParagraphs(content);
    content = upd.xml;
    if (upd.hasMarks) {
      anyMarks = true;
      markedReport.unchanged += upd.unchanged;
      markedReport.changed.push(...upd.changed);
    } else {
      const lg = findLegacyPairs(content, `${docFile}#`);
      content = lg.xml;
      legacyPairs.push(...lg.pairs);
    }
    preContents[docFile] = content;
  }

  // 舊版輸出（沒有書籤）：請模型比對每一段譯文還對不對得上中文，對不上的才重翻
  let changedLegacy = new Set<string>();
  const useLegacy = !anyMarks && legacyPairs.length >= 3;
  let legacyReport: DocxUpdateReport | null = null;
  if (useLegacy) {
    const check = (translateBatch as TranslateBatchFn).checkPairs;
    const verdict = check ? await check(legacyPairs.map(p => ({ source: p.source, translation: p.translation })), industry) : null;
    if (verdict) changedLegacy = new Set(legacyPairs.filter((_, i) => verdict[i]).map(p => p.key));
    legacyReport = {
      kind: 'legacy',
      unchanged: legacyPairs.length - changedLegacy.size,
      changed: legacyPairs.filter(p => changedLegacy.has(p.key)).map(p => p.source.slice(0, 60)),
      ...(verdict ? {} : { checkFailed: true }),
    };
  }
  const updateMode = anyMarks || useLegacy;
  if (anyMarks) onUpdate?.(markedReport);
  else if (legacyReport) onUpdate?.(legacyReport);

  for (const docFile of docFiles) {
    if (isCancelledRef.current) throw new Error('Cancelled');
    let content: string | undefined = preContents[docFile];
    if (content !== undefined) content = applyLegacyChanges(content, changedLegacy);
    if (content) {
      // ── 第一步：掃描每個 <w:p>，若含可翻譯文字則加 data-mid ──
      content = content.replace(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g, (pBlock) => {
        const runs = parseDocxParagraphRuns(pBlock, unescapeXml);
        const hasText = runs.some(r => !r.isBr && r.text.trim().length > 0);
        if (!hasText) return pBlock;
        const mid = `docx_p_${globalMarkerCounter++}`;
        return pBlock.replace(/^(<w:p\b)/, `$1 data-mid="${mid}"`);
      });

      fileContents[docFile] = content;

      // ── 第二步：用同一套 parseDocxParagraphRuns 提取文字 ──
      const pMatches = content.match(/<w:p\b[^>]*data-mid="[^"]+"[^>]*>[\s\S]*?<\/w:p>/g);
      if (pMatches) {
        for (const pBlock of pMatches) {
          const midMatch = pBlock.match(/data-mid="([^"]+)"/);
          if (!midMatch) continue;
          const markerId = midMatch[1];

          const runs = parseDocxParagraphRuns(pBlock, unescapeXml);
          const taggedText = runsToTaggedText(runs);
          const isVerticalCell = /data-vcell="1"/.test(pBlock);
          // 直書欄：送出「作業前」這種完整詞，不要帶標籤，
          // 否則譯文會照標籤被拆回一行一個音節
          const itemText = isVerticalCell
            ? stripTags(taggedText).replace(/\s+/g, '')
            : taggedText;

          if (itemText.replace(/\[f\d+\][\s\n]*\[\/f\d+\]/g, '').trim().length > 0) {
            textsToTranslate.push({ file: docFile, markerId, text: itemText, pBlock, runs });
          }
        }
      }
    }
  }

  updateProgress(30, 'translating');

  // DOCX 的相鄰段落要分開判斷，不能先串成同一段。
  // 只檢查本段與下一段：原檔常見「中文 → 譯文」排列；不看上一段可避免
  // 「上一題的印尼文」讓下一題尚未翻譯的中文被錯誤跳過。
  // 移件翻翻過的檔案（更新翻譯）：譯文都在同一段裡，只看本段，
  // 客戶新加的中文段落才不會因為下一段已有譯文而被跳過
  const docxScopeTexts = (i: number): string[] => {
    const cur = textsToTranslate[i];
    if (updateMode || /data-yct="changed"/.test(cur.pBlock)) return [stripTags(cur.text)].filter(Boolean);
    return [cur, textsToTranslate[i + 1]]
      .filter((t): t is typeof cur => !!t && t.file === cur.file)
      .map(t => stripTags(t.text))
      .filter(Boolean);
  };

  // 已經含有目標語言的段落不會送 API，結果以 markerId 對應而非陣列位置
  const translationsById = await translateItemsByLanguage(
    textsToTranslate.map((t, i) => ({ id: t.markerId, text: t.text, scopeTexts: docxScopeTexts(i) })),
    targetLanguages, industry, translateBatch, isCancelledRef,
    (done, total) => updateProgress(30 + (done / total) * 50)
  );

  updateProgress(80, 'generating');

  const generatedFiles: { blob: Blob, name: string }[] = [];
  const langGroups = outputMode === 'separate' ? targetLanguages.map(l => [l]) : [targetLanguages];

  for (const langs of langGroups) {
    const zip = new JSZip();
    const loadedZip = await zip.loadAsync(file);

    const isTargetAsian = langs.some(l => ['zh', 'ja', 'ko'].includes(langBase(l)));

    if (!isTargetAsian) {
      const styleFiles = ['word/styles.xml', 'word/settings.xml', 'word/theme/theme1.xml'];
      for (const sf of styleFiles) {
        if (loadedZip.files[sf]) {
          let sContent = await loadedZip.file(sf)?.async('text');
          if (sContent) {
            sContent = sContent.replace(/\s+w:eastAsia="[^"]+"/g, '');
            sContent = sContent.replace(/\s+w:eastAsiaTheme="[^"]+"/g, '');
            sContent = sContent.replace(/\s+w:hint="eastAsia"/g, '');
            sContent = sContent.replace(/<w:eastAsianLayout\b[^>]*\/>/g, '');
            loadedZip.file(sf, sContent);
          }
        }
      }
    }

    for (const docFile of docFiles) {
      let content = fileContents[docFile];
      if (content === undefined) continue;
      const fileTexts = textsToTranslate.filter(t => t.file === docFile);
      // 譯文外面包一組隱藏書籤（名稱裡有原文指紋），之後客戶改了中文再上傳，才認得出哪一段要重翻
      let nextBookmarkId = Math.max(maxBookmarkId(content), 880000) + 1;
      
      content = content.replace(/<w:p\b[^>]*data-mid="([^"]+)"[^>]*>[\s\S]*?<\/w:p>/g, (pBlock, markerId) => {
        const currentItem = fileTexts.find(t => t.markerId === markerId);
        
        if (currentItem) {
          const itemTranslations = translationsById.get(markerId) || {};
          
          // 找最長 run 作為 fallback 格式
          let longestRun = currentItem.runs.find(r => !r.isBr) || currentItem.runs[0];
          for (const run of currentItem.runs) {
            if (!run.isBr && run.text.length > longestRun.text.length) {
              longestRun = run;
            }
          }

          // 每個語言一組譯文 run；雙語模式每組前面換行接在原文後，
          // 只留譯文時各組之間換行、整組取代原文
          const langRunGroups: { lang: string; runs: string }[] = [];
          const currentScopes = docxScopeTexts(textsToTranslate.indexOf(currentItem));
          langs.forEach(lang => {
            // 本段或緊接的下一段已有該語言 → 不重複附加
            if (!stillNeedsLanguage(stripTags(currentItem.text), currentScopes, lang)) return;
            const rawTranslatedText = itemTranslations[lang] || '(翻譯失敗)';
            const layoutSpaceTagIds = new Set(
              currentItem.runs
                .map((run, index) => (!run.isBr && isLayoutSpaceRun(run.text) ? index : -1))
                .filter(index => index >= 0)
            );
            const translatedText = sanitizeOutputText(rawTranslatedText, lang, layoutSpaceTagIds);
            if (isEchoTranslation(currentItem.text, translatedText)) return;
            
            let appendedRuns = '';
            const isNarrowCell = /data-narrow="1"/.test(pBlock);
            const fitRPr = (r: string) => (isNarrowCell ? shrinkDocxRPrFontSize(r) : r);
            const defaultRPr = fitRPr(adjustXmlRPrForLanguage(longestRun.rPr, lang, 'docx'));
            const spaceRatio = layoutSpaceShrinkRatio(
              stripTags(currentItem.text),
              stripTags(translatedText),
              currentItem.runs
            );
            const fRegex = /\[f(\d+)\]([\s\S]*?)\[\/f\1\]/g;
            let fMatch: RegExpExecArray | null;
            let lastIndex = 0;
            let hasTags = false;
            
            while ((fMatch = fRegex.exec(translatedText)) !== null) {
              hasTags = true;
              const id = parseInt(fMatch[1], 10);
              const text = fMatch[2];

              // 對應原始 run
              const originalRun = currentItem.runs[id];

              if (fMatch.index > lastIndex) {
                const betweenText = translatedText.substring(lastIndex, fMatch.index);
                const cleanBetween = stripTags(betweenText);
                if (cleanBetween) {
                  appendedRuns += `<w:r>${defaultRPr}<w:t xml:space="preserve">${escapeXml(cleanBetween)}</w:t></w:r>`;
                }
              }

              if (originalRun?.isBr) {
                // 原始是 br，翻譯後若遇到 \n 就插 br，否則略過
                if (text === '\n' || text.includes('\n')) {
                  appendedRuns += `<w:r><w:br/></w:r>`;
                }
              } else if (originalRun && isLayoutSpaceRun(originalRun.text)) {
                // 排版用的空白：用原文的空白（依譯文長度縮短），不要用模型回傳的
                const keep = Math.max(1, Math.round(originalRun.text.length * spaceRatio));
                const rPr = fitRPr(adjustXmlRPrForLanguage(originalRun.rPr, lang, 'docx'));
                appendedRuns += `<w:r>${rPr}<w:t xml:space="preserve">${' '.repeat(keep)}</w:t></w:r>`;
              } else if (text && text !== '\n') {
                const rPr = fitRPr(adjustXmlRPrForLanguage(originalRun ? originalRun.rPr : longestRun.rPr, lang, 'docx'));
                const finalText = stripTags(text);
                appendedRuns += `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(finalText)}</w:t></w:r>`;
              }

              lastIndex = fRegex.lastIndex;
            }
            
            if (!hasTags) {
              const cleanText = stripTags(translatedText);
              if (cleanText) {
                appendedRuns += `<w:r>${defaultRPr}<w:t xml:space="preserve">${escapeXml(cleanText)}</w:t></w:r>`;
              }
            } else if (lastIndex < translatedText.length) {
              const remainingText = stripTags(translatedText.substring(lastIndex));
              if (remainingText) {
                appendedRuns += `<w:r>${defaultRPr}<w:t xml:space="preserve">${escapeXml(remainingText)}</w:t></w:r>`;
              }
            }
            if (appendedRuns) langRunGroups.push({ lang, runs: appendedRuns });
          });

          // 換行前留一個空白：Word 裡看不出來，但複製文字或給其他程式讀時，
          // 原文和譯文才不會黏成「工號Mã số nhân viên」
          const lineBreak = `<w:r><w:t xml:space="preserve"> </w:t><w:br/></w:r>`;
          const fingerprint = sourceFingerprint(docxSourceText(pBlock));
          const appendedRuns = translationOnly
            ? langRunGroups.map(g => g.runs).join(lineBreak)
            : langRunGroups.map(g => markDocxTranslation(lineBreak + g.runs, g.lang, fingerprint, nextBookmarkId++)).join('');
          
          // 移除 data-mid 屬性，並強制段落左對齊（避免兩端對齊造成翻譯文字字間距過大）
          // 只留譯文時置中、靠右照舊，只把兩端／分散對齊改成靠左；沒有譯文的段落完全不動
          let cleanedPBlock = pBlock.replace(/ data-mid="[^"]+"/, '');
          if (!translationOnly) cleanedPBlock = forceLeftAlignInPPr(cleanedPBlock);
          else if (appendedRuns) cleanedPBlock = relaxJustifyInPPr(cleanedPBlock);
          // 標記這一段真的有附上譯文，後面才知道哪些窄欄需要加寬
          if (appendedRuns) {
            cleanedPBlock = cleanedPBlock.replace(/^(<w:p\b)/, '$1 data-tr="1"');
          }
          
          // 只留譯文：原文的文字 run 換成譯文（沒有譯文的段落保持原樣）
          if (translationOnly && appendedRuns) {
            return replaceDocxParagraphText(cleanedPBlock, appendedRuns);
          }

          const closeTag = '</w:p>';
          const insertPos = cleanedPBlock.lastIndexOf(closeTag);
          if (insertPos === -1) return cleanedPBlock;
          return cleanedPBlock.slice(0, insertPos) + appendedRuns + closeTag;
        }
        
        // 沒有翻譯結果的段落：同樣移除 data-mid 並強制左對齊（只留譯文時不動）
        let cleanedPBlock = pBlock.replace(/ data-mid="[^"]+"/, '');
        if (!translationOnly) cleanedPBlock = forceLeftAlignInPPr(cleanedPBlock);
        return cleanedPBlock;
      });

      content = content.replace(/ data-mid="[^"]+"/g, '');

      // 有譯文的窄欄先加寬（寬度從同表格其他欄位借），再把標記清掉
      content = widenNarrowTranslatedColumns(content);
      content = content.replace(/ data-tr="1"/g, '');
      content = content.replace(/ data-vcell="1"/g, '');
      content = content.replace(/ data-narrow="1"/g, '');

      // 強制表格 fixed layout，防止翻譯後欄寬撐開
      content = content.replace(/(<w:tbl\b[^>]*>)(\s*<w:tblPr\b[^>]*>[\s\S]*?<\/w:tblPr>)/g, (match, tblOpen, tblPr) => {
        if (/<w:tblLayout\b/.test(tblPr)) {
          return tblOpen + tblPr.replace(/<w:tblLayout\b[^>]*\/?>/g, '<w:tblLayout w:type="fixed"/>');
        }
        return tblOpen + tblPr.replace(/<\/w:tblPr>/, '<w:tblLayout w:type="fixed"/></w:tblPr>');
      });

      content = content.replace(/(<w:tbl\b[^>]*>)(?!\s*<w:tblPr\b)/g, '$1<w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>');
      content = stripYctAttrs(content);
      
      if (!isWellFormedXml(content)) {
        console.error(`[docx] ${docFile} 產出的 XML 不合法，已略過這個部件的譯文`);
        continue;
      }
      loadedZip.file(docFile, content);
    }

    const blob = await loadedZip.generateAsync({ type: 'blob' });
    const prefix = outputMode === 'separate' ? `${langs[0]}_` : 'translated_';
    generatedFiles.push({ blob, name: `${prefix}${file.name}` });
  }

  updateProgress(100, 'completed');
  return generatedFiles;
};

// Excel 撐開表格用：用瀏覽器量字寬（盡量用儲存格本來的字型，沒有的話用相近的中文字型）
const excelMeasureCache = new Map<string, number>();
let excelMeasureCtx: CanvasRenderingContext2D | null = null;
/**
 * 活頁簿預設字型的數字寬（像素，Excel 換算欄寬的單位）。
 * 明體、楷體、宋體這類中文字型的數字固定是半個字寬（新細明體 12pt → 8px）；其他字型用量的。
 */
const excelDigitPx = (font: { name?: string; size?: number } | null): number | undefined => {
  if (!font?.size) return undefined;
  const emPx = (font.size * 96) / 72;
  if (/明體|明体|細明|楷體|楷体|宋體|宋体|MingLiU|DFKai|BiauKai|SimSun|KaiTi|FangSong|仿宋/i.test(font.name || '')) {
    return Math.round(emPx / 2);
  }
  try {
    const pt = Math.max(...'0123456789'.split('').map(d => measureExcelText(d, font.size!, font.name)));
    const px = Math.round((pt * 96) / 72);
    return px >= 4 && px <= 40 ? px : undefined;
  } catch {
    return undefined;
  }
};

const measureExcelText: MeasureText = (text, size, font, bold) => {
  const key = `${font || ''}|${bold ? 1 : 0}|${text}`;
  let w100 = excelMeasureCache.get(key);
  if (w100 === undefined) {
    if (!excelMeasureCtx && typeof document !== 'undefined') {
      excelMeasureCtx = document.createElement('canvas').getContext('2d');
    }
    if (excelMeasureCtx) {
      const family = [font ? `"${font}"` : '', '"PMingLiU"', '"新細明體"', '"Microsoft JhengHei"', '"Noto Sans TC"', '"Noto Sans Thai"', 'Arial', 'sans-serif']
        .filter(Boolean).join(', ');
      excelMeasureCtx.font = `${bold ? 'bold ' : ''}100px ${family}`;
      w100 = excelMeasureCtx.measureText(text).width;
    } else {
      // 沒有畫布（測試環境）：中文一個字一個字寬，其他半個字寬
      w100 = Array.from(text).reduce((a, ch) => a + (/[\u2e80-\u9fff\uff00-\uffef]/.test(ch) ? 100 : 55), 0);
    }
    excelMeasureCache.set(key, w100);
  }
  return (w100 / 100) * size;
};

// ─── Excel 更新翻譯 ─────────────────────────────────────────────────────────
/** 一格的文字（字串、多格式文字、公式結果） */
const excelCellText = (value: any): string => {
  if (typeof value === 'string') return value;
  if (value && typeof value === 'object') {
    if (Array.isArray(value.richText)) return value.richText.map((r: any) => r.text || '').join('');
    if (typeof value.result === 'string') return value.result;
  }
  return '';
};

/** 舊版輸出：多格式文字裡，從某一段「換行開頭」的文字起是外文、前面是中文 → 拆開 */
const excelLegacySplit = (value: any): { source: string; translation: string; sourceLen: number } | null => {
  if (!value || typeof value !== 'object' || !Array.isArray(value.richText)) return null;
  let offset = 0;
  const starts = new Set<number>();
  for (const r of value.richText) {
    const t = normNewlines(r.text || '');
    if (t.startsWith('\n')) starts.add(offset);
    offset += t.length;
  }
  const text = normNewlines(excelCellText(value));
  for (const i of [...starts].sort((a, b) => a - b)) {
    if (i === 0) continue;
    const p = splitLegacy(text.slice(0, i) + text.slice(i));   // 從這個位置拆
    if (p && normNewlines(text.slice(0, i)).trim() === p.source) return { ...p, sourceLen: i };
  }
  return null;
};

type ExcelStrip = Map<string, Map<string, number>>;   // 工作表 → 格子 → 原文留幾個字

export interface ExcelUpdatePlan {
  updateMode: boolean;
  strip: ExcelStrip;              // 要拿掉舊譯文的格子
  carried: [string, string][];    // 沒改的格子，紀錄沿用
  report: DocxUpdateReport | null;
}

export async function planExcelUpdate(workbook: any, translateBatch: TranslateBatchFn, industry: string): Promise<ExcelUpdatePlan> {
  const strip: ExcelStrip = new Map();
  const carried: [string, string][] = [];
  const storeSheet = workbook.getWorksheet(XLSX_STORE_SHEET);
  let store: UpdateStore | null = null;
  if (storeSheet) {
    const entries: [string, string][] = [];
    storeSheet.eachRow((row: any) => {
      const fp = excelCellText(row.getCell(1).value) || String(row.getCell(1).value ?? '');
      const tail = excelCellText(row.getCell(2).value);
      if (fp && tail) entries.push([fp, tail]);
    });
    store = storeFromEntries(entries);
  }
  const addStrip = (sheet: string, address: string, n: number) => {
    if (!strip.has(sheet)) strip.set(sheet, new Map());
    strip.get(sheet)!.set(address, n);
  };

  const changed: string[] = [];
  let unchanged = 0;
  type Pair = { sheet: string; address: string; source: string; translation: string; sourceLen: number };
  const pairs: Pair[] = [];
  for (const ws of workbook.worksheets) {
    if (ws.name === XLSX_STORE_SHEET) continue;
    ws.eachRow((row: any) => row.eachCell((cell: any) => {
      const text = excelCellText(cell.value);
      if (!text.includes('\n')) return;
      const m = matchTail(text, store);
      if (m) {
        if (m.same) { unchanged++; carried.push([sourceFingerprint(m.source), m.tail]); }
        else { addStrip(ws.name, cell.address, m.source.length); if (m.source.trim()) changed.push(m.source.trim().slice(0, 60)); }
        return;
      }
      if (store) return;   // 有紀錄的檔案：對不上紀錄的格子當成一般格子
      const lp = excelLegacySplit(cell.value);
      if (lp) pairs.push({ sheet: ws.name, address: cell.address, ...lp });
    }));
  }
  if (unchanged || changed.length) {
    return { updateMode: true, strip, carried, report: { kind: 'marked', unchanged, changed } };
  }
  if (pairs.length < 3) return { updateMode: false, strip, carried, report: null };
  // 舊版輸出：請模型比對
  const verdict = translateBatch.checkPairs
    ? await translateBatch.checkPairs(pairs.map(p => ({ source: p.source, translation: p.translation })), industry)
    : null;
  const changedPairs = verdict ? pairs.filter((_, i) => verdict[i]) : [];
  for (const p of changedPairs) addStrip(p.sheet, p.address, p.sourceLen);
  return {
    updateMode: true, strip, carried,
    report: {
      kind: 'legacy',
      unchanged: pairs.length - changedPairs.length,
      changed: changedPairs.map(p => p.source.slice(0, 60)),
      ...(verdict ? {} : { checkFailed: true }),
    },
  };
}

/** 拿掉這些格子的舊譯文，只留前面的原文（原文的格式照舊） */
export function applyExcelUpdate(workbook: any, strip: ExcelStrip) {
  if (!strip.size) return;
  for (const ws of workbook.worksheets) {
    const cells = strip.get(ws.name);
    if (!cells) continue;
    for (const [address, keep] of cells) {
      const cell = ws.getCell(address);
      const value = cell.value;
      if (value && typeof value === 'object' && Array.isArray(value.richText)) {
        const runs: any[] = [];
        let left = keep;
        for (const r of value.richText) {
          if (left <= 0) break;
          const t = normNewlines(r.text || '');
          runs.push({ ...r, text: t.slice(0, left) });
          left -= t.length;
        }
        cell.value = runs.length ? { richText: runs.filter(r => r.text) } : '';
      } else {
        cell.value = normNewlines(excelCellText(value)).slice(0, keep);
      }
    }
  }
}

export const processExcel = async (
  file: File, 
  targetLanguages: string[],
  industry: string,
  translateBatch: (texts: string[], targetLangs: string[], industry: string) => Promise<Record<string, string>[]>,
  updateProgress: (p: number, status?: TranslationStatus) => void,
  isCancelledRef: React.MutableRefObject<boolean>,
  outputMode: 'combined' | 'separate' = 'combined',
  // 輸出內容：原文＋譯文（預設），或只留譯文
  contentMode: ContentMode = 'bilingual',
  // 這份是移件翻翻過的檔案（客戶改了中文再上傳）：回報哪些格子重翻了
  onUpdate?: (report: DocxUpdateReport) => void
) => {
  updateProgress(10, 'processing');
  const translationOnly = contentMode === 'translation-only';
  const ExcelJS = (await import('exceljs')).default;
  const JSZip = (await import('jszip')).default;
  const originalBuffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(originalBuffer.slice(0));

  // exceljs 讀不到的東西直接從原檔讀：
  //   表頭斜線 → 撐開表格時把斜線兩邊的字推到角落
  //   預設字型 → 欄寬的單位（數字寬），算一欄有多寬要用
  let diagonals = new Map<string, CellBox[]>();
  let digitPx: number | undefined;
  try {
    const originalZip = await JSZip.loadAsync(originalBuffer.slice(0));
    diagonals = await readDiagonals(originalZip);
    digitPx = excelDigitPx(await defaultFontOf(originalZip));
  } catch (e) {
    console.warn('讀取 Excel 原檔資訊失敗，略過表頭斜線調整', e);
  }
  // 同一段文字在整個活頁簿只翻一次，譯法一致
  const translationMemo = new Map<string, Record<string, string>>();

  // ── 更新翻譯：認出「移件翻翻過、客戶改了中文」的格子（src/utils/updatePlan.ts）──
  const xu = await planExcelUpdate(workbook, translateBatch as TranslateBatchFn, industry);
  if (xu.report) onUpdate?.(xu.report);
  applyExcelUpdate(workbook, xu.strip);
  
  const totalWorksheets = workbook.worksheets.length;
  let processedWorksheets = 0;
  
  const allTranslations: {
    sheet: string;
    row: number;
    col: number;
    original: string;
    translations: Record<string, string>;
    mergedRichText?: any[];
    isFormula?: boolean;
  }[] = [];

  // 翻譯前每一格有沒有開「自動換行」——從還沒動過的活頁簿記下來
  // （寫譯文時每一格都會開換行，exceljs 又讓同格式的格子共用樣式，之後再讀就不準了）
  const originalWrap: Record<string, Map<string, boolean>> = {};

  for (const worksheet of workbook.worksheets) {
    if (isCancelledRef.current) throw new Error('Cancelled');
    if (worksheet.name === XLSX_STORE_SHEET) { processedWorksheets++; continue; }
    const sheetWrap = new Map<string, boolean>();
    originalWrap[worksheet.name] = sheetWrap;
    
    const textsToTranslate: {
      row: number;
      col: number;
      text: string;
      type: 'string' | 'richText' | 'formula';
      richText?: any[];
      mergedRichText?: any[];
    }[] = [];
    
    worksheet.eachRow((row, rowNumber) => {
      row.eachCell((cell, colNumber) => {
        if (cell.type === 1) return;
        sheetWrap.set(cell.address, !!cell.alignment?.wrapText);
        
        if (cell.value) {
          if (typeof cell.value === 'string' && cell.value.trim().length > 0) {
            textsToTranslate.push({ row: rowNumber, col: colNumber, text: cell.value, type: 'string' });
          } else if (typeof cell.value === 'object' && (cell.value as any).richText) {
            const richTextArr = (cell.value as any).richText;
            
            const mergedRichText: any[] = [];
            richTextArr.forEach((rt: any) => {
              if (!rt.text) return;
              const normFont = normalizeExcelFont(rt.font);
              const last = mergedRichText.length > 0 ? mergedRichText[mergedRichText.length - 1] : null;
              if (last && last.normFont === normFont) {
                last.text += rt.text;
              } else {
                mergedRichText.push({ ...rt, normFont });
              }
            });
            
            let taggedText = '';
            mergedRichText.forEach((rt: any, idx: number) => {
              taggedText += `[f${idx}]${rt.text}[/f${idx}]`;
            });
            if (taggedText.trim().length > 0) {
              textsToTranslate.push({
                row: rowNumber,
                col: colNumber,
                text: taggedText,
                type: 'richText',
                richText: richTextArr,
                mergedRichText
              });
            }
          } else if (
            typeof cell.value === 'object' &&
            (cell.value as any).formula &&
            typeof (cell.value as any).result === 'string' &&
            (cell.value as any).result.trim().length > 0
          ) {
            textsToTranslate.push({
              row: rowNumber,
              col: colNumber,
              text: (cell.value as any).result,
              type: 'formula'
            });
          }
        }
      });
    });

    updateProgress(10 + (processedWorksheets / totalWorksheets) * 20, 'translating');

    // 已經含有目標語言的儲存格不會送 API，結果以 儲存格座標 對應而非陣列位置
    // 以「這一格」為準；左右緊鄰、整格沒有中文的格子才算它的譯文（見 excelCellScopes）
    const cellScopes = excelCellScopes(textsToTranslate);
    // 更新翻譯：譯文都在同一格裡，只看這一格（改過的格子不會因為隔壁有外文就被跳過）
    const scopesOf = (t: { row: number; col: number; text: string }) =>
      xu.updateMode ? [t.text] : cellScopes.get(`${t.row}:${t.col}`) || [t.text];

    const translationsById = await translateItemsByLanguage(
      textsToTranslate.map(t => ({ id: `${t.row}:${t.col}`, text: t.text, scopeTexts: scopesOf(t) })),
      targetLanguages, industry, translateBatch, isCancelledRef,
      (done, total) => {
        const sheetProgress = (done / total) * (60 / totalWorksheets);
        updateProgress(30 + (processedWorksheets * (60 / totalWorksheets)) + sheetProgress);
      },
      translationMemo
    );

    updateProgress(30 + ((processedWorksheets + 1) / totalWorksheets) * 60, 'generating');

    textsToTranslate.forEach((item) => {
      const raw = translationsById.get(`${item.row}:${item.col}`) || {};
      // 原文本來就已經是該語言的，直接不列入，後面就不會附加
      const translations: Record<string, string> = {};
      targetLanguages.forEach(lang => {
        if (stillNeedsLanguage(item.text, scopesOf(item), lang)) {
          translations[lang] = raw[lang] || '(翻譯失敗)';
        }
      });
      allTranslations.push({
        sheet: worksheet.name,
        row: item.row,
        col: item.col,
        original: item.text,
        translations,
        mergedRichText: item.mergedRichText,
        isFormula: item.type === 'formula'
      });
    });
    
    processedWorksheets++;
  }

  updateProgress(90, 'generating');
  
  const generatedFiles: { blob: Blob, name: string }[] = [];
  const langGroups = outputMode === 'separate' ? targetLanguages.map(l => [l]) : [targetLanguages];

  for (const langs of langGroups) {
    const newWorkbook = new ExcelJS.Workbook();
    await newWorkbook.xlsx.load(originalBuffer.slice(0));
    applyExcelUpdate(newWorkbook, xu.strip);

    const translatedCells: Record<string, Set<string>> = {};
    const translatedFrom: Record<string, Map<string, number>> = {};
    // 這次輸出的更新紀錄：沒改的格子沿用，重翻的格子記新的
    const storeEntries: [string, string][] = [...xu.carried];

    for (const worksheet of newWorkbook.worksheets) {
      if (worksheet.name === XLSX_STORE_SHEET) continue;
      worksheet.eachRow((row, rowNumber) => {
        row.eachCell((cell, colNumber) => {
          if (cell.type === 1) return;
          
          const translationItem = allTranslations.find(
            t => t.sheet === worksheet.name && t.row === rowNumber && t.col === colNumber
          );
          if (translationItem) {
            // 沒有自己字型的那一段文字，Excel 是用儲存格的字型顯示——
            // 譯文也要用儲存格字型（不然字級會掉回預設值，變得忽大忽小）
            const cellFont: any = cell.font || {};
            const withCellFont = (font: any) => font || cellFont;
            let defaultFont: any = cellFont;
            if (typeof cell.value === 'object' && (cell.value as any).richText && (cell.value as any).richText.length > 0) {
              defaultFont = withCellFont((cell.value as any).richText[0].font);
            }

            const newRichText: any[] = [];
            let originalRunCount = 0;
            const symbolChars = symbolCharsOf(
              typeof cell.value === 'object' ? (cell.value as any)?.richText : undefined
            );
            const plainDefaultFont = isSymbolFont(defaultFont) ? {} : defaultFont;

            if (translationItem.isFormula) {
              newRichText.push({ text: String((cell.value as any).result || ''), font: defaultFont });
            } else if (typeof cell.value === 'object' && (cell.value as any).richText) {
              const originalRichText = (cell.value as any).richText;
              originalRichText.forEach((rt: any) => {
                // 原文照原樣：沒有字型的段落就讓它繼續用儲存格字型
                newRichText.push({ text: rt.text, font: rt.font });
              });
            } else {
              newRichText.push({ text: String(cell.value), font: defaultFont });
            }

            // 只留譯文：原文不放進去，直接從譯文開始
            if (translationOnly) newRichText.length = 0;
            originalRunCount = newRichText.length;

            langs.forEach(lang => {
              // 原文本來就已經是這個語言 → 不重複附加
              if (!(lang in translationItem.translations)) return;
              const rawTranslatedText = translationItem.translations[lang] || '(翻譯失敗)';
              const translatedText = sanitizeOutputText(rawTranslatedText, lang);
              if (isEchoTranslation(translationItem.original, translatedText)) return;
              const adjustedDefaultFont = adjustFontForLanguage(plainDefaultFont, lang);
              const pushTranslated = (text: string, font: any) => {
                for (const run of splitSymbolRuns(text, font, adjustedDefaultFont, symbolChars)) newRichText.push(run);
              };

              const hasMergedRichText = !!(translationItem.mergedRichText && translationItem.mergedRichText.length > 0);
              // 前面已經有字（原文或前一個語言的譯文）才需要換行
              const needsBreak = newRichText.length > 0;

              if (hasMergedRichText && translationItem.original.includes('[f0]')) {
                if (needsBreak) newRichText.push({ text: '\n', font: adjustedDefaultFont });
                
                const fRegex = /\[f(\d+)\]([\s\S]*?)\[\/f\1\]/g;
                let match;
                let lastIndex = 0;
                let hasTagsInTranslation = false;
                
                while ((match = fRegex.exec(translatedText)) !== null) {
                  hasTagsInTranslation = true;
                  const id = parseInt(match[1], 10);
                  const text = match[2];
                  
                  let originalFont = defaultFont;
                  if (translationItem.mergedRichText && translationItem.mergedRichText[id]) {
                    originalFont = withCellFont(translationItem.mergedRichText[id].font);
                  }
                  const adjustedOriginalFont = adjustFontForLanguage(originalFont, lang);
                  
                  if (match.index > lastIndex) {
                    const betweenText = translatedText.substring(lastIndex, match.index);
                    if (betweenText) {
                      const cleanBetween = stripTags(betweenText);
                      pushTranslated(cleanBetween, adjustedDefaultFont);
                    }
                  }
                  
                  if (text) {
                    const finalText = stripTags(text);
                    pushTranslated(finalText, adjustedOriginalFont);
                  }
                  lastIndex = fRegex.lastIndex;
                }
                
                if (!hasTagsInTranslation) {
                  const cleanText = stripTags(translatedText);
                  pushTranslated(cleanText, adjustedDefaultFont);
                } else if (lastIndex < translatedText.length) {
                  const remainingText = translatedText.substring(lastIndex);
                  if (remainingText) {
                    const cleanText = stripTags(remainingText);
                    pushTranslated(cleanText, adjustedDefaultFont);
                  }
                }
              } else {
                pushTranslated((needsBreak ? '\n' : '') + stripTags(translatedText), adjustedDefaultFont);
              }
            });

            // 只留譯文但這一格沒有任何譯文（本來就是目標語言、或翻出來跟原文一樣）→ 內容原樣保留
            if (!(translationOnly && newRichText.length === 0)) {
              const cleanedRichText = newRichText.map(rt => {
                if (rt.font === undefined) {
                  return { text: rt.text };
                }
                return rt;
              });
              cell.value = { richText: cleanedRichText };
              // 記下這一格的原文指紋和譯文，之後客戶改了中文再上傳才認得出來
              if (!translationOnly && cleanedRichText.length > originalRunCount) {
                const source = cleanedRichText.slice(0, originalRunCount).map(r => r.text).join('');
                const tail = normNewlines(cleanedRichText.slice(originalRunCount).map(r => r.text).join(''));
                if (source.trim() && tail.startsWith('\n')) storeEntries.push([sourceFingerprint(source), tail]);
              }

              if (!translatedCells[worksheet.name]) translatedCells[worksheet.name] = new Set();
              translatedCells[worksheet.name].add(cell.address);
              // 只留譯文時整格都是譯文，撐表格時把譯文當成「這一格原本的字」來看
              // （原本往右延伸顯示的照樣往右延伸、一行放得下的就不換行）
              if (!translationOnly) {
                if (!translatedFrom[worksheet.name]) translatedFrom[worksheet.name] = new Map();
                translatedFrom[worksheet.name].set(cell.address, originalRunCount);
              }
            }
          }
          // 每一格用自己的樣式物件（exceljs 讓同格式的格子共用樣式，不先分開的話改一格會動到別格）
          setCellAlignment(cell, { wrapText: true });
        });
      });

      // 譯文加進去之後把表格撐開（列高、太窄的欄），不用再手動拉
      const sheetCells = translatedCells[worksheet.name];
      if (sheetCells?.size) {
        try {
          fitWorksheet(worksheet, sheetCells, measureExcelText, {
            originalWrap: originalWrap[worksheet.name],
            translatedFrom: translatedFrom[worksheet.name],
            diagonals: diagonals.get(worksheet.name),
            digitPx,
          });
        } catch (fitErr) {
          console.warn(`工作表「${worksheet.name}」自動調整列高失敗，保留原本大小`, fitErr);
        }
      }
    }

    // 更新紀錄放在隱藏的工作表（Excel、LibreOffice 存檔都會保留）
    const oldStore = newWorkbook.getWorksheet(XLSX_STORE_SHEET);
    if (oldStore) newWorkbook.removeWorksheet(oldStore.id);
    const entries = uniqueEntries(storeEntries);
    if (entries.length) {
      const ws = newWorkbook.addWorksheet(XLSX_STORE_SHEET, { state: 'veryHidden' });
      entries.forEach(([fp, tail], i) => {
        ws.getCell(i + 1, 1).value = fp;
        ws.getCell(i + 1, 2).value = tail;
      });
    }

    let buffer: ArrayBuffer | Uint8Array = await newWorkbook.xlsx.writeBuffer() as ArrayBuffer;
    // exceljs 會把預設字型換成 Calibri（每一欄都變窄）、把線條／形狀／圖表丟掉（例：表頭斜線），
    // 從原檔補回去
    try {
      buffer = (await repairExcelPackage(JSZip, originalBuffer.slice(0), buffer)).data;
    } catch (repairErr) {
      console.warn('修補 Excel 輸出失敗，使用 exceljs 原本的輸出', repairErr);
    }
    const blob = new Blob([buffer as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const prefix = outputMode === 'separate' ? `${langs[0]}_` : 'translated_';
    generatedFiles.push({ blob, name: `${prefix}${file.name}` });
  }

  updateProgress(100, 'completed');
  return generatedFiles;
};

// ─────────────────────────────────────────────────────────────
// PDF 版面：一頁原檔、一頁翻譯
//   'duplicate-page' = 原稿頁原樣轉成圖片，
//                      後面插入一頁「原稿上直接換成譯文」的翻譯頁（表格線、圖片都保留）。
//   怎麼切格子、接段落、算譯文範圍在 ./pdfLayout.ts
// ─────────────────────────────────────────────────────────────
// （原本還有「對照條列」，2026-12-31 依使用者要求拿掉）
export type PdfLayoutMode = 'duplicate-page';

/** 語言在譯文頁上的名稱：用那個語言自己的寫法，外籍讀者才看得懂 */
const NATIVE_LANGUAGE_NAMES: Record<string, string> = {
  繁體中文: '繁體中文', 泰文: 'ภาษาไทย', 印尼文: 'Bahasa Indonesia', 越南文: 'Tiếng Việt', 英文: 'English',
};
export const nativeLanguageName = (lang: string) => NATIVE_LANGUAGE_NAMES[lang] ?? lang;

export const PDF_LAYOUT = {
  mode: 'duplicate-page' as PdfLayoutMode,
  pageImageScale: 2,        // 原稿頁轉圖的解析度倍率（越大越清楚、檔案越大）
  pageImageQuality: 0.82,   // 原稿頁 JPEG 品質
  textCanvasScale: 2,       // 譯文頁畫布倍率
  translatedPageQuality: 0.9, // 譯文頁 JPEG 品質（字要清楚，所以比原稿頁高一點）
  minFontSize: 4.5,         // 譯文最小字級 (pt)，再小就印不清楚
  lineHeightRatio: 1.15,    // 譯文換行行高
  // ── OCR（沒有文字層的掃描檔／簡報圖）────────────────────
  // 跑哪幾種辨識、雜訊怎麼判斷，在 ./pdfOcr.ts（OCR_PASSES、OCR_RULES）
  ocrDarkPageLuma: 110,     // 頁面平均亮度低於此值 → 深色底，OCR 前先反相
};

export const processPdf = async (
  file: File,
  targetLanguages: string[],
  industry: string,
  translateBatch: (texts: string[], targetLangs: string[], industry: string) => Promise<Record<string, string>[]>,
  updateProgress: (p: number, status?: TranslationStatus) => void,
  isCancelledRef: React.MutableRefObject<boolean>,
  outputMode: 'combined' | 'separate' = 'combined',
  // 版面模式：由畫面上的選項傳入，沒傳就沿用 PDF_LAYOUT.mode
  layoutMode: PdfLayoutMode = PDF_LAYOUT.mode
): Promise<{ blob: Blob; name: string }[]> => {
  updateProgress(5, 'processing');

  const pdfjsLib = await import('pdfjs-dist');
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/build/pdf.worker.min.mjs`;

  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({
    data: arrayBuffer,
    cMapUrl: `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/cmaps/`,
    cMapPacked: true,
    standardFontDataUrl: `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/standard_fonts/`,
  }).promise;

  const totalPages = pdf.numPages;

  interface PageData {
    pdfWidth: number;
    pdfHeight: number;
    blocks: LayoutBlock[];
    /** 原稿頁畫面（JPEG），「一頁原檔一頁翻譯」要用 */
    image?: string;
  }

  // 把頁面算成圖：找表格線、當原稿頁、當譯文頁的底圖都用這一張
  const renderPage = async (page: any, scale: number) => {
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const ctx = canvas.getContext('2d', { willReadFrequently: true })!;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvas, canvasContext: ctx, viewport }).promise;
    return { canvas, ctx };
  };

  const pages: PageData[] = [];

  // OCR 引擎整份文件共用一個（每頁重新載入中文字庫很慢）
  let ocrWorker: any = null;
  const getOcrWorker = async () => {
    if (!ocrWorker) {
      const { createWorker } = await import('tesseract.js');
      ocrWorker = await createWorker('chi_tra+eng');
    }
    return ocrWorker;
  };

  try {
  for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
    if (isCancelledRef.current) throw new Error('Cancelled');
    updateProgress(5 + (pageNum / totalPages) * 15, 'processing');

    const page = await pdf.getPage(pageNum);
    const origVp = page.getViewport({ scale: 1 });
    const PW = origVp.width;
    const PH = origVp.height;

    const textContent = await page.getTextContent();
    // 文字位置統一換算到「畫面上看到的頁面」：頁面有旋轉（掃描的橫式頁）、
    // 或頁框原點不在 (0,0) 的檔案，位置才會跟算出來的頁面圖片對得上
    const vt = origVp.transform;
    const items = (textContent.items as any[])
      .filter(i => typeof i?.str === 'string' && Array.isArray(i.transform))
      .map(i => {
        const t = pdfjsLib.Util.transform(vt, i.transform);
        return { str: i.str, width: i.width, transform: [t[0], -t[1], -t[2], -t[3], t[4], PH - t[5]] };
      }) as RawTextItem[];
    const textLength = items.map(i => i.str).join('').trim().length;

    const IMG_SCALE = PDF_LAYOUT.pageImageScale;
    const { canvas: pageCanvas, ctx: pageCtx } = await renderPage(page, IMG_SCALE);
    const pagePixels = () => pageCtx.getImageData(0, 0, pageCanvas.width, pageCanvas.height).data;

    let blocks: LayoutBlock[] = [];

    if (textLength >= 20) {
      // 有文字層：依表格線把文字切成一格一格、一段一段
      let grid: GridLines | undefined;
      try {
        grid = detectGridLines(pagePixels(), pageCanvas.width, pageCanvas.height, IMG_SCALE, textItemBoxes(items, PH));
      } catch (gridErr) {
        console.warn('表格線偵測失敗，改用文字位置判斷', gridErr);
      }
      blocks = layoutTextItems(items, PW, PH, grid);
    } else {
      console.log(`Page ${pageNum}: 文字稀少，改用 OCR`);
      const ocrScale = Math.max(...OCR_PASSES.map(p => p.scale));
      const { canvas, ctx } = await renderPage(page, ocrScale);

      // 深色底的投影片（白字黑底）直接丟給 OCR 幾乎都會變雜訊，先反相
      let ocrSource: HTMLCanvasElement = canvas;
      try {
        const sample = ctx.getImageData(0, 0, canvas.width, canvas.height);
        let sum = 0;
        let count = 0;
        for (let i = 0; i < sample.data.length; i += 4 * 16) {
          sum += 0.299 * sample.data[i] + 0.587 * sample.data[i + 1] + 0.114 * sample.data[i + 2];
          count++;
        }
        const luma = count ? sum / count : 255;
        if (luma < PDF_LAYOUT.ocrDarkPageLuma) {
          console.log(`Page ${pageNum}: 深色底 (亮度 ${Math.round(luma)})，OCR 前先反相`);
          const inverted = document.createElement('canvas');
          inverted.width = canvas.width;
          inverted.height = canvas.height;
          const ictx = inverted.getContext('2d')!;
          ictx.filter = 'invert(1) grayscale(1)';
          ictx.drawImage(canvas, 0, 0);
          ocrSource = inverted;
        }
      } catch (lumaErr) {
        console.warn('亮度偵測失敗，直接送原圖給 OCR', lumaErr);
      }

      // 每一種辨識方式要用的圖：解析度不同的縮小圖、只留綠色通道的圖
      const passImage = (pass: OcrPass): HTMLCanvasElement => {
        if (pass.scale === ocrScale && pass.channel === 'rgb') return ocrSource;
        const c = document.createElement('canvas');
        c.width = Math.max(1, Math.round(ocrSource.width * pass.scale / ocrScale));
        c.height = Math.max(1, Math.round(ocrSource.height * pass.scale / ocrScale));
        const cctx = c.getContext('2d', { willReadFrequently: true })!;
        (cctx as any).imageSmoothingQuality = 'high';
        cctx.drawImage(ocrSource, 0, 0, c.width, c.height);
        if (pass.channel === 'green') {
          const img = cctx.getImageData(0, 0, c.width, c.height);
          const d = img.data;
          for (let i = 0; i < d.length; i += 4) { d[i] = d[i + 1]; d[i + 2] = d[i + 1]; }
          cctx.putImageData(img, 0, 0);
        }
        return c;
      };

      // 同一頁用幾種方式辨識，每一行都當成候選，最後同一個位置只留最好的
      const candidates: OcrCandidate[] = [];
      let fallbackText = '';
      const worker = await getOcrWorker();
      const recognize = async (img: HTMLCanvasElement, pass: OcrPass, origin = { x: 0, y: 0 }, raw = false): Promise<OcrCandidate[]> => {
        // PSM 3 = 自動分析版面（文件）；11 = 稀疏文字（海報、圖卡上散落的字）
        await (worker as any).setParameters({
          tessedit_pageseg_mode: pass.psm,
          preserve_interword_spaces: '1',
        });
        const { data } = await worker.recognize(img as any, {}, { blocks: true, text: true });
        if (!fallbackText) fallbackText = data.text || '';
        const toPt = (b: any) => ({ left: origin.x + b.x0 / pass.scale, top: origin.y + b.y0 / pass.scale, right: origin.x + b.x1 / pass.scale, bottom: origin.y + b.y1 / pass.scale });
        const found: OcrCandidate[] = [];
        for (const block of (data as any).blocks || []) {
          for (const paragraph of block.paragraphs || []) {
            for (const line of paragraph.lines || []) {
              if (!line.bbox) continue;
              const ocrLine: OcrLine = {
                text: line.text,
                confidence: line.confidence ?? 0,
                box: toPt(line.bbox),
                words: (line.words || [])
                  .filter((w: any) => w.bbox && (w.text || '').trim())
                  .map((w: any) => ({ text: w.text, confidence: w.confidence ?? 0, box: toPt(w.bbox) })),
              };
              // raw：不篩（低信心的也留著），給「幾種方式認出一樣的字」投票用
              if (raw) { if ((line.text || '').trim()) found.push({ text: line.text.trim(), confidence: ocrLine.confidence, box: ocrLine.box }); }
              else found.push(...ocrLineCandidates(ocrLine, PW));
            }
          }
        }
        return found;
      };
      for (const pass of OCR_PASSES) {
        if (isCancelledRef.current) throw new Error('Cancelled');
        const img = passImage(pass);
        try {
          candidates.push(...await recognize(img, pass));
        } catch (passErr) {
          console.warn(`Page ${pageNum}: 有一種 OCR 方式失敗，略過`, pass, passErr);
        } finally {
          if (img !== ocrSource) { img.width = 0; img.height = 0; }
        }
      }

      // 再補一次：把已經認到的字塗白，剩下的再認一遍。
      // 海報上旁邊字多、底色花的時候，有些行（例：第 3 點的「遭受處罰」）每一種方式都會漏掉，
      // 譯文頁上就留著沒翻、也沒擦掉的中文。字少了之後 OCR 比較容易認出這些漏掉的行。
      try {
        const firstPick = pickOcrLines(candidates);
        if (firstPick.length && !isCancelledRef.current) {
          const masked = document.createElement('canvas');
          masked.width = ocrSource.width;
          masked.height = ocrSource.height;
          const mctx = masked.getContext('2d')!;
          mctx.drawImage(ocrSource, 0, 0);
          mctx.fillStyle = '#ffffff';
          for (const c of firstPick) {
            const pad = (c.box.bottom - c.box.top) * 0.15;
            mctx.fillRect((c.box.left - pad) * ocrScale, (c.box.top - pad) * ocrScale,
              (c.box.right - c.box.left + pad * 2) * ocrScale, (c.box.bottom - c.box.top + pad * 2) * ocrScale);
          }
          const residualPass = OCR_RESIDUAL_PASS(ocrScale);
          const extra = await recognize(masked, residualPass);
          masked.width = 0;
          masked.height = 0;
          candidates.push(...extra.filter(e => !firstPick.some(k => overlapsLine(k, e))));
        }
      } catch (residualErr) {
        console.warn(`Page ${pageNum}: 補認漏掉的字失敗，略過`, residualErr);
      }

      // 從圖上切一塊出來單獨認：放大縮小成幾種字高、用單行／整塊兩種模式各認一次。
      // 短短兩三個字 Tesseract 給的信心常常很低（「貼心」只有 20 幾分），不能只看信心：
      // 幾種方式認出一樣的字（至少兩次）就算數，雜訊每次認出來都不一樣。box 是 src 上的像素座標
      const cropRecognize = async (src: HTMLCanvasElement, b: Box): Promise<{ best: OcrCandidate[]; agreed: OcrCandidate | null; readings: OcrCandidate[] }> => {
        const bh = b.bottom - b.top;
        const pad = Math.round(bh * 0.4);
        const sx = Math.max(0, Math.floor(b.left - pad)), sy = Math.max(0, Math.floor(b.top - pad));
        const sw = Math.min(src.width, Math.ceil(b.right + pad)) - sx, sh = Math.min(src.height, Math.ceil(b.bottom + pad)) - sy;
        if (sw < 4 || sh < 4 || bh < 4) return { best: [], agreed: null, readings: [] };
        let best: OcrCandidate[] = [];
        const top = (a: OcrCandidate[]) => Math.max(-1, ...a.map(g => g.confidence));
        const votes = new Map<string, { n: number; c: OcrCandidate }>();
        const readings: OcrCandidate[] = [];
        for (const target of OCR_BAND_PASS.textHeights) {
          const k = Math.min(3, Math.max(0.25, target / bh));
          const crop = document.createElement('canvas');
          crop.width = Math.max(1, Math.round(sw * k));
          crop.height = Math.max(1, Math.round(sh * k));
          const cc = crop.getContext('2d')!;
          (cc as any).imageSmoothingQuality = 'high';
          cc.drawImage(src, sx, sy, sw, sh, 0, 0, crop.width, crop.height);
          try {
            for (const psm of OCR_BAND_PASS.psms) {
              const rawGot = await recognize(crop, { scale: ocrScale * k, psm, channel: 'rgb' }, { x: sx / ocrScale, y: sy / ocrScale }, true);
              const got = rawGot.filter(g => isUsableOcrText(g.text, g.confidence));
              if (top(got) > top(best)) best = got;
              // 這一次認出來的整段字（去掉空白、標點）
              const merged = mergeLineFragments(rawGot.filter(g => readingKey(g.text)));
              const key = merged.map(g => readingKey(g.text)).join('|');
              if (!key) continue;
              const v = votes.get(key);
              const whole = merged.length === 1 ? merged[0] : { text: merged.map(g => g.text).join(' '), confidence: Math.min(...merged.map(g => g.confidence)), box: merged.reduce((u, g) => ({ left: Math.min(u.left, g.box.left), top: Math.min(u.top, g.box.top), right: Math.max(u.right, g.box.right), bottom: Math.max(u.bottom, g.box.bottom) }), merged[0].box) };
              readings.push(whole);
              if (v) { v.n++; if (whole.confidence > v.c.confidence) v.c = whole; } else votes.set(key, { n: 1, c: whole });
            }
          } finally {
            crop.width = 0;
            crop.height = 0;
          }
        }
        const winner = [...votes.values()].filter(v => v.n >= 2).sort((p, q) => q.n - p.n || q.c.confidence - p.c.confidence)[0];
        return { best, agreed: winner ? { ...winner.c, confidence: Math.max(winner.c.confidence, OCR_BAND_PASS.minConfidence) } : null, readings };
      };
      // 認得出來的：信心夠，或幾種方式都認出同樣的字
      const readOk = (r: { best: OcrCandidate[]; agreed: OcrCandidate | null }, ok: (g: OcrCandidate) => boolean) => {
        const sure = r.best.filter(g => g.confidence >= OCR_BAND_PASS.minConfidence && ok(g));
        if (sure.length) return sure;
        return r.agreed && ok(r.agreed) ? [r.agreed] : [];
      };
      const toPx = (bx: Box): Box => ({ left: bx.left * ocrScale, top: bx.top * ocrScale, right: bx.right * ocrScale, bottom: bx.bottom * ocrScale });
      const charCount = (t: string) => (t.match(/[\u3400-\u9fff\uf900-\ufaffA-Za-z0-9\u0e00-\u0e7f]/g) || []).length;

      // 最後幾道：直接看圖（辨識結果會因瀏覽器、裝置而不同，這幾道不靠整頁辨識，換了裝置也抓得到）
      // 1) 認到的行正下方／正上方還有一條字、卻沒有任何一行蓋到（段落第二行整行漏掉）→ 切出來單獨認
      // 2) 同一行左右緊接著還有字沒認到（「貼心提醒」只認到「提醒」）→ 那一行連同這一段一起重認
      try {
        const picks = pickOcrLines(candidates);
        if (picks.length && !isCancelledRef.current) {
          const mk = document.createElement('canvas');
          mk.width = ocrSource.width;
          mk.height = ocrSource.height;
          const mc = mk.getContext('2d', { willReadFrequently: true })!;
          mc.drawImage(ocrSource, 0, 0);
          mc.fillStyle = '#ffffff';
          for (const c of picks) {
            const pad = (c.box.bottom - c.box.top) * 0.15;
            mc.fillRect((c.box.left - pad) * ocrScale, (c.box.top - pad) * ocrScale,
              (c.box.right - c.box.left + pad * 2) * ocrScale, (c.box.bottom - c.box.top + pad * 2) * ocrScale);
          }
          const maskedPx = mc.getImageData(0, 0, mk.width, mk.height).data;
          const srcPx = ocrSource.getContext('2d', { willReadFrequently: true })!.getImageData(0, 0, ocrSource.width, ocrSource.height).data;
          const pickPx = picks.map(c => toPx(c.box));
          for (const b of missedTextBands(maskedPx, mk.width, mk.height, pickPx).slice(0, 12)) {
            if (isCancelledRef.current) break;
            candidates.push(...readOk(await cropRecognize(mk, b), g => !picks.some(k2 => overlapsLine(k2, g))));
          }
          for (const { box: b, line, punct } of missedSideBands(maskedPx, mk.width, mk.height, pickPx, srcPx).slice(0, 16)) {
            if (isCancelledRef.current) break;
            const lp = pickPx[line];
            if (punct) {
              // 句尾標點：同一行的框放寬，把它一起擦掉（不用再認）
              const k0 = picks[line];
              candidates.push({ ...k0, confidence: k0.confidence + 0.5, box: { left: Math.min(k0.box.left, b.left / ocrScale), top: k0.box.top, right: Math.max(k0.box.right, b.right / ocrScale), bottom: k0.box.bottom } });
              continue;
            }
            const union = { left: Math.min(b.left, lp.left), top: Math.min(b.top, lp.top), right: Math.max(b.right, lp.right), bottom: Math.max(b.bottom, lp.bottom) };
            const r = await cropRecognize(ocrSource, union);
            // 連同那一行一起認：要包含原本那一行的字，多出來的字數要跟那一段的寬度對得上，
            // 而且至少兩種方式認出一樣的結果（不然常是標號圓圈、圖示被認成字）
            const glyphH = (lp.bottom - lp.top) * 0.8;
            const extra = extendedReading(picks[line].text, r.readings, (b.right - b.left) / (glyphH * 0.75));
            if (extra) candidates.push({ ...extra, confidence: Math.max(extra.confidence, picks[line].confidence) });
          }
          // 3) 框的寬度放得下的字比認到的多（「遭受處罰」的框只認出「遭受處」）：整行重認，補上少的字
          for (const c of picks) {
            if (isCancelledRef.current) break;
            const chars = readingKey(c.text);
            if (!/^[\u3400-\u9fff]+$/.test(chars)) continue;
            const h = c.box.bottom - c.box.top;
            const room = (c.box.right - c.box.left) / (h * 1.1);
            const missing = room - [...chars].length;
            if (missing < 0.8) continue;
            const r = await cropRecognize(ocrSource, toPx(c.box));
            const extra = extendedReading(c.text, r.readings, missing + 0.5);
            if (extra) candidates.push({ ...extra, confidence: Math.max(extra.confidence, c.confidence) + 0.5 });
          }
          mk.width = 0;
          mk.height = 0;
        }
      } catch (bandErr) {
        console.warn(`Page ${pageNum}: 檢查漏掉的字失敗，略過`, bandErr);
      }

      // 3) 很短的、或中文頁上一小段英文（標誌、插圖常被認成「deen,」「日一」這種字）：單獨再認一次，
      //    兩次認出來不一樣就當雜訊不要，原圖留著，不擦也不翻
      let finalPicks = mergeLineFragments(pickOcrLines(candidates));
      try {
        const all = finalPicks.map(c => c.text).join('');
        const cjk = (all.match(/[\u3400-\u9fff\uf900-\ufaff]/g) || []).length;
        const cjkPage = cjk >= charCount(all) * 0.6;
        const keep: OcrCandidate[] = [];
        for (const c of finalPicks) {
          if (isCancelledRef.current || !needsRecheck(c, cjkPage)) { keep.push(c); continue; }
          const r = await cropRecognize(ocrSource, toPx(c.box));
          // 純中文的短字（「貼心」）信心常常很低：幾種方式認出一樣就算；
          // 夾英文字母的、中文頁上的英文（多半是插圖、標誌）要信心夠高才算
          const pureCjk = /[\u3400-\u9fff]/.test(c.text) && !/[A-Za-z]{2,}/.test(c.text);
          const got = [...r.best, ...(r.agreed && pureCjk ? [r.agreed] : [])];
          const need = pureCjk ? OCR_BAND_PASS.recheckConfidence : OCR_BAND_PASS.junkConfidence;
          // 中文字信心很高的照樣留（漏翻留在頁面上比多翻一個雜訊糟）
          const sure = pureCjk && c.confidence >= OCR_BAND_PASS.sureConfidence;
          if (sure || got.some(g => g.confidence >= need && sameReading(c.text, g.text))) keep.push(c);
          else console.log(`Page ${pageNum}: 「${c.text}」單獨再認對不上，當雜訊略過`);
        }
        finalPicks = keep;
      } catch (recheckErr) {
        console.warn(`Page ${pageNum}: 再確認短字失敗，略過`, recheckErr);
      }

      // 4) 自動檢查：照譯文頁的做法把認到的字擦掉，整頁再認一次；
      //    擦完還認得出中文的地方，就是前面每一道都漏掉的，補進來一起翻
      try {
        if (finalPicks.length && !isCancelledRef.current) {
          const chk = document.createElement('canvas');
          chk.width = ocrSource.width;
          chk.height = ocrSource.height;
          const cctx = chk.getContext('2d', { willReadFrequently: true })!;
          cctx.drawImage(ocrSource, 0, 0);
          const img = cctx.getImageData(0, 0, chk.width, chk.height);
          inpaintTexts(img.data, chk.width, chk.height, finalPicks.map(c => {
            const pad = (c.box.bottom - c.box.top) * 0.12;
            return { left: (c.box.left - pad) * ocrScale, top: (c.box.top - pad) * ocrScale, right: (c.box.right + pad) * ocrScale, bottom: (c.box.bottom + pad) * ocrScale };
          }));
          cctx.putImageData(img, 0, 0);
          const left = await recognize(chk, OCR_RESIDUAL_PASS(ocrScale));
          chk.width = 0;
          chk.height = 0;
          const leftovers = left.filter(g =>
            (g.text.match(/[\u3400-\u9fff]/g) || []).length >= 2 &&
            g.confidence >= OCR_BAND_PASS.leftoverConfidence &&
            scriptOf(g.text) === 'cjk' &&
            !finalPicks.some(k => overlapsLine(k, g)));
          if (leftovers.length) {
            console.log(`Page ${pageNum}: 擦完還有沒翻到的字，補上：${leftovers.map(g => g.text).join('、')}`);
            finalPicks = mergeLineFragments([...finalPicks, ...leftovers]);
          }
        }
      } catch (leftErr) {
        console.warn(`Page ${pageNum}: 擦完再檢查失敗，略過`, leftErr);
      }
      if (ocrSource !== canvas) { ocrSource.width = 0; ocrSource.height = 0; }
      canvas.width = 0;
      canvas.height = 0;

      // OCR 的框常常包進底線、圖示：用頁面圖片縮到真正有字的地方，字級才不會算得太大
      let pixels: Uint8ClampedArray | null = null;
      try {
        pixels = pagePixels();
      } catch {
        pixels = null;
      }
      const ocrSegments: Segment[] = finalPicks.map(c => {
        const measured = inkBounds(pixels, pageCanvas.width, pageCanvas.height, IMG_SCALE, c.box);
        const ink: Box = measured
          ? { left: measured.left, top: measured.top, right: measured.right, bottom: measured.bottom }
          : c.box;
        const inkCover = measured?.cover ?? c.box;
        const h = ink.bottom - ink.top;
        // 中文字的字面大約是字級的 0.92；蓋原文時多蓋一點（反鋸齒、外框字）
        const fontSize = Math.max(6, Math.min(60, h / 0.92));
        const pad = Math.max(1, Math.min(3, fontSize * 0.08));
        const cover = { left: inkCover.left - pad, top: inkCover.top - pad, right: inkCover.right + pad, bottom: inkCover.bottom + pad };
        return { ...ink, text: c.text, fontSize, glyphs: [cover] };
      });

      if (ocrSegments.length > 0) {
        let grid: GridLines | undefined;
        try {
          grid = cleanOcrGrid(
            detectGridLines(pixels || pagePixels(), pageCanvas.width, pageCanvas.height, IMG_SCALE, ocrSegments),
            ocrSegments, PW);
        } catch {
          grid = undefined;
        }
        blocks = layoutSegments(ocrSegments, PW, PH, grid, { looseParagraphs: true });
        // 圖片頁：譯文只寫在跟底色一樣的空白處，不寫到插圖、底線、別的色塊上
        if (pixels) {
          for (const b of blocks) {
            if (b.vertical) continue;
            const { background } = sampleBlockColors(pixels, pageCanvas.width, pageCanvas.height, IMG_SCALE, b);
            b.box = freeTextBox(pixels, pageCanvas.width, pageCanvas.height, IMG_SCALE, b, background);
          }
        }
        for (const b of blocks) b.inpaint = true;
      } else {
        // 沒有位置資訊：從上往下排
        const lines = fallbackText
          .split('\n')
          .map((t: string) => t.replace(/\s+/g, ' ').trim())
          .filter((t: string) => isUsableOcrText(t, 100));
        blocks = lines.map((t: string, i: number) => {
          const top = 20 + i * 16;
          const box = { left: 20, top, right: PW - 20, bottom: top + 14 };
          return { text: t, fontSize: 12, glyphs: [], source: box, box, vertical: false };
        });
      }
    }

    const image = pageCanvas.toDataURL('image/jpeg', PDF_LAYOUT.pageImageQuality);
    pageCanvas.width = 0;
    pageCanvas.height = 0;
    (page as any).cleanup?.();

    pages.push({ pdfWidth: PW, pdfHeight: PH, blocks, image });
  }
  } finally {
    if (ocrWorker) await ocrWorker.terminate().catch(() => {});
  }

  if (pages.every(p => p.blocks.length === 0)) {
    throw new Error('無法從 PDF 中提取任何文字，即使嘗試了 OCR 辨識。');
  }

  updateProgress(20, 'translating');

  const allLineTexts: string[] = [];
  // 每一頁自己的區塊清單（保留原始座標），「一頁原檔一頁翻譯」模式要靠它排版
  const pageBlocks: { block: LayoutBlock; gi: number }[][] = pages.map(() => []);

  for (let pi = 0; pi < pages.length; pi++) {
    for (const block of pages[pi].blocks) {
      if (block.text.trim()) {
        pageBlocks[pi].push({ block, gi: allLineTexts.length });
        allLineTexts.push(block.text);
      }
    }
  }

  const batchSize = 15;
  const concurrency = 3;
  const translatedLines: Record<string, string>[] = new Array(allLineTexts.length);

  // 先整理整份文件的人名與專有名詞對照表，每一批才會用同一個譯名
  await (translateBatch as TranslateBatchFn).prepareDocument?.(allLineTexts, targetLanguages, industry);

  for (let i = 0; i < allLineTexts.length; i += batchSize * concurrency) {
    if (isCancelledRef.current) throw new Error('Cancelled');
    const promises: Promise<Record<string, string>[]>[] = [];
    for (let j = 0; j < concurrency; j++) {
      const start = i + j * batchSize;
      if (start >= allLineTexts.length) break;
      const end = Math.min(start + batchSize, allLineTexts.length);
      promises.push(translateBatch(allLineTexts.slice(start, end), targetLanguages, industry));
    }
    const results = await Promise.all(promises);
    let fillIdx = i;
    for (const r of results) {
      for (const item of r) {
        translatedLines[fillIdx++] = item;
      }
    }
    const done = Math.min(i + batchSize * concurrency, allLineTexts.length);
    updateProgress(20 + (done / allLineTexts.length) * 50);
  }

  updateProgress(70, 'generating');

  const TRANS_COLORS = ['#1e3a8a', '#5b21b6', '#065f46', '#7c2d12'];

  const { jsPDF } = await import('jspdf');

  const langGroups = outputMode === 'separate'
    ? targetLanguages.map(l => [l])
    : [targetLanguages];

  const generatedFiles: { blob: Blob; name: string }[] = [];

  // 泰文：Windows 用 Leelawadee UI／Tahoma、Mac 用 Thonburi，都沒有才用 Noto Sans Thai
  const CJK_FONT_STACK = 'Arial, "Noto Sans TC", "Microsoft JhengHei", "Leelawadee UI", Tahoma, Thonburi, "Noto Sans Thai", sans-serif';
  const fontFor = (size: number, bold = false) =>
    `${bold ? 'bold ' : ''}${size}pt ${CJK_FONT_STACK}`;

  // ── 「依原位置排版」的譯文頁 ───────────────────────────────
  // 原稿頁完整保留（表格線、圖片、勾選框都在），只把原文的位置蓋掉、寫上譯文。
  const loadImage = (src: string) => new Promise<HTMLImageElement>((resolve, reject) => {
    const im = new Image();
    im.onload = () => resolve(im);
    im.onerror = reject;
    im.src = src;
  });

  /** 譯文頁頁尾要不要寫出語言（同一個檔案裡有好幾種語言的譯文頁時） */
  let pageLangTag = false;
  const drawTranslatedPage = (
    pageIdx: number,
    langs: string[],
    pageImage: HTMLImageElement | null
  ): HTMLCanvasElement => {
    const { pdfWidth: PW, pdfHeight: PH } = pages[pageIdx];
    const S = PDF_LAYOUT.textCanvasScale;
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(PW * S));
    canvas.height = Math.max(1, Math.round(PH * S));
    const ctx = canvas.getContext('2d', { willReadFrequently: true })!;
    ctx.scale(S, S);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, PW, PH);
    if (pageImage) ctx.drawImage(pageImage, 0, 0, PW, PH);

    const blocks = pageBlocks[pageIdx].filter(({ gi }) =>
      langs.some(l => (translatedLines[gi]?.[l] || '').trim())
    );

    const measure = (text: string, size: number) => {
      ctx.font = fontFor(size);
      return ctx.measureText(text).width;
    };

    // 1) 先記下每一段原本的底色和字的顏色（紅字照樣用紅字）
    let pixels: Uint8ClampedArray | null = null;
    try {
      pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
    } catch {
      pixels = null;
    }
    const colors = blocks.map(({ block }) => sampleBlockColors(pixels, canvas.width, canvas.height, S, block));

    // 2) 蓋掉原文（只蓋字的位置，而且不超出格子，表格線才不會被蓋掉）
    //    圖片頁（掃描檔、海報）只擦掉字的筆畫，背景圖案留著；其他的整塊塗底色
    let painted: ImageData | null = null;
    if (blocks.some(b => b.block.inpaint)) {
      try {
        painted = ctx.getImageData(0, 0, canvas.width, canvas.height);
      } catch {
        painted = null;
      }
    }
    const inpaintRects: { left: number; top: number; right: number; bottom: number }[] = [];
    blocks.forEach(({ block }, k) => {
      ctx.fillStyle = colors[k].background;
      for (const g of block.glyphs) {
        let l = g.left - 0.6, t = g.top - 0.4, r = g.right + 0.6, b = g.bottom + 0.4;
        const c = block.cell;
        if (c) {
          if (c.hasLeft) l = Math.max(l, c.left + 0.9);
          if (c.hasRight) r = Math.min(r, c.right - 0.9);
          if (c.hasTop) t = Math.max(t, c.top + 0.9);
          if (c.hasBottom) b = Math.min(b, c.bottom - 0.9);
        }
        if (!(r > l && b > t)) continue;
        if (block.inpaint && painted) inpaintRects.push({ left: l * S, top: t * S, right: r * S, bottom: b * S });
        else ctx.fillRect(l, t, r - l, b - t);
      }
    });
    if (painted && inpaintRects.length) inpaintTexts(painted.data, canvas.width, canvas.height, inpaintRects);
    // 底是花的（插圖、漸層）譯文加一圈邊，才看得清楚
    const halo = blocks.map(({ block }) => !!painted && !!block.inpaint &&
      isBusyBackground(painted.data, canvas.width, canvas.height,
        { left: block.box.left * S, top: block.box.top * S, right: block.box.right * S, bottom: block.box.bottom * S }));
    if (painted) {
      // putImageData 用的是畫布像素；有的畫布實作會套用 scale，先還原再放回去
      ctx.save();
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.putImageData(painted, 0, 0);
      ctx.restore();
    }
    const paintLine = (k: number, line: string, x: number, y: number) => {
      if (halo[k]) {
        const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(ctx.fillStyle));
        const lum = m ? 0.299 * parseInt(m[1], 16) + 0.587 * parseInt(m[2], 16) + 0.114 * parseInt(m[3], 16) : 0;
        const size = parseFloat(String(ctx.font)) || 10;
        const fill = ctx.fillStyle;
        ctx.save();
        ctx.lineJoin = 'round';
        ctx.lineWidth = Math.max(1.2, size * 0.22);
        ctx.strokeStyle = lum < 140 ? 'rgba(255,255,255,0.9)' : 'rgba(0,0,0,0.65)';
        ctx.strokeText(line, x, y);
        ctx.restore();
        ctx.fillStyle = fill;
      }
      ctx.fillText(line, x, y);
    };

    // 3) 寫上譯文
    //    先算每一段自己放得下的最大字級，再讓同一格、同一排的用同一個（取最小的），
    //    不然短的標籤字很大、長的句子字很小，擠在同一格裡忽大忽小
    const minFont = PDF_LAYOUT.minFontSize;
    // 行高跟著語言調整（泰文、越南文要比較寬）
    const pageLang = langs.length === 1 ? langs[0] : undefined;
    const lhOf = (text: string) => scriptMetrics(text, PDF_LAYOUT.lineHeightRatio, pageLang).lineHeight;
    const ascentOf = (text: string) => scriptMetrics(text, PDF_LAYOUT.lineHeightRatio, pageLang).ascent;
    const fittedSize = blocks.map(({ block, gi }) => {
      if (block.vertical) return Infinity;
      const texts = langs
        .map(lang => ({ lang, text: (translatedLines[gi]?.[lang] || '').trim() }))
        .filter(t => t.text);
      if (!texts.length) return Infinity;
      const width = block.box.right - block.box.left;
      const slotH = (block.box.bottom - block.box.top) / texts.length;
      const maxFont = Math.max(minFont, block.maxFont ?? block.fontSize);
      return Math.min(...texts.map(t =>
        fitText(langs.length > 1 ? `[${t.lang}] ${t.text}` : t.text, width, slotH, maxFont, minFont, measure, lhOf(t.text)).fontSize
      ));
    });
    // 同一格的清單（□1～□5）整格一起重排：從上往下接著排，短的省下來的空間給長的用
    const itemTexts = (gi: number) => langs
      .map((lang, li) => ({ li, text: (translatedLines[gi]?.[lang] || '').trim(), lang }))
      .filter(t => t.text)
      .map(t => ({ li: t.li, text: langs.length > 1 ? `[${t.lang}] ${t.text}` : t.text }));
    const stackLines = (k: number, size: number) => {
      const { block, gi } = blocks[k];
      const width = block.stack!.region.right - block.box.left;
      return itemTexts(gi).flatMap(t => wrapText(t.text, width, size, measure).map(line => ({ line, li: t.li })));
    };
    const stackGap = (size: number) => size * 0.35;
    const stackText = (members: number[]) => members.map(k => itemTexts(blocks[k].gi).map(t => t.text).join('\n')).join('\n');
    const stackHeight = (members: number[], size: number) => {
      const lh = lhOf(stackText(members));
      return members.reduce((h, k) => h + stackLines(k, size).length * size * lh, 0) + stackGap(size) * (members.length - 1);
    };
    const stackMembers = new Map<number, number[]>();
    blocks.forEach(({ block }, k) => {
      if (!block.stack || !itemTexts(blocks[k].gi).length) return;
      if (!stackMembers.has(block.stack.id)) stackMembers.set(block.stack.id, []);
      stackMembers.get(block.stack.id)!.push(k);
    });
    const preferred = [...fittedSize];
    for (const members of stackMembers.values()) {
      if (members.length < 2) continue;
      const region = blocks[members[0]].block.stack!.region;
      const top = Math.max(minFont, Math.min(...members.map(k => blocks[k].block.maxFont ?? blocks[k].block.fontSize)));
      const longWords = members.flatMap(k => itemTexts(blocks[k].gi)
        .flatMap(t => t.text.split('\n').flatMap(lineTokens))
        .filter(w => /[A-Za-z0-9\u00c0-\u024f\u1e00-\u1eff]{2,}/.test(w) || /[\u0E00-\u0EFF\u1000-\u109F\u1780-\u17FF]{2,}/.test(w))
        .map(w => ({ w: w.trim(), width: region.right - blocks[k].block.box.left })));
      let size = top;
      while (size > minFont) {
        const wordsFit = longWords.every(x => measure(x.w, size) <= x.width + 0.5);
        if (wordsFit && stackHeight(members, size) <= region.bottom - region.top + size * 0.25) break;
        size = Math.max(minFont, size - (size > 8 ? 0.5 : 0.25));
      }
      // 整格重排比各自排還小的話就不用重排（一樣大就重排：從上往下接著排，間距比較平均）
      const separately = Math.min(...members.map(k => fittedSize[k]));
      if (size >= separately - 0.01) for (const k of members) preferred[k] = size;
      else stackMembers.delete(blocks[members[0]].block.stack!.id);
    }

    const sharedSize = groupFontSizes(blocks.map(b => b.block), preferred);

    // 整頁統一：一般文字（大標題、直排標籤除外）不超過「大部分文字」用的字級
    // （依字數加權的中位數）。不然空間大的短標籤、簽名欄會比塞得緊的內文大一大截，整頁忽大忽小。
    const pageCap = pageTextSize(blocks.map((b, k) => ({
      size: sharedSize.get(k) ?? preferred[k],
      sourceSize: b.block.fontSize,
      vertical: b.block.vertical,
      chars: itemTexts(b.gi).reduce((n, t) => n + t.text.length, 0),
    })));
    if (pageCap) {
      blocks.forEach((b, k) => {
        if (!pageCap.applies[k]) return;
        const size = sharedSize.get(k) ?? preferred[k];
        if (Number.isFinite(size) && size > pageCap.size) sharedSize.set(k, pageCap.size);
      });
    }

    // 重排的清單：照原本位置放，放不下才往下推；推到超出格子就改成從上往下緊接著排
    const stackDrawn = new Set<number>();
    for (const members of stackMembers.values()) {
      if (members.length < 2) continue;
      const region = blocks[members[0]].block.stack!.region;
      const size = Math.min(...members.map(k => sharedSize.get(k) ?? preferred[k]));
      const ordered = [...members].sort((a, b) => blocks[a].block.source.top - blocks[b].block.source.top);
      const lh = lhOf(stackText(members));
      const ascent = ascentOf(stackText(members));
      const place = (keepOriginal: boolean, extraGap = 0) => {
        let y = region.top;
        const tops: number[] = [];
        for (const k of ordered) {
          const t = keepOriginal ? Math.max(y, blocks[k].block.box.top) : y;
          tops.push(t);
          y = t + stackLines(k, size).length * size * lh + stackGap(size) + extraGap;
        }
        return { tops, end: y - stackGap(size) - extraGap };
      };
      let plan = place(true);
      // 照原位置排的間距忽大忽小（譯文有長有短：前面幾項中間空一大塊、後面擠在一起）
      // → 改成從上往下排，剩下的空間平均分給每個間隔。
      // 旁邊有並排的清單（例：檢附書據三欄）就不改，各欄的項目才會對齊同一列。
      const gaps = ordered.slice(1).map((k, idx) => {
        const prev = ordered[idx];
        return plan.tops[idx + 1] - (plan.tops[idx] + stackLines(prev, size).length * size * lh);
      });
      const uneven = gaps.length >= 2 && Math.max(...gaps) - Math.min(...gaps) > size * 0.8;
      const hasParallel = [...stackMembers.values()].some(other => other !== members && other.length >= 2 &&
        Math.abs(blocks[other[0]].block.stack!.region.top - region.top) < 2);
      const pushed = ordered.some((k, idx) => plan.tops[idx] > blocks[k].block.box.top + 0.5);
      if ((uneven || pushed) && !hasParallel || plan.end > region.bottom + size * 0.25) {
        const packed = place(false);
        const spare = region.bottom - packed.end;
        const extra = ordered.length > 1 ? Math.max(0, Math.min(size * 0.8, spare / (ordered.length - 1))) : 0;
        plan = place(false, extra);
      }
      ordered.forEach((k, idx) => {
        const { block } = blocks[k];
        let baseline = plan.tops[idx] + size * ascent;
        ctx.font = fontFor(size);
        for (const { line, li } of stackLines(k, size)) {
          ctx.fillStyle = langs.length > 1 ? TRANS_COLORS[li % TRANS_COLORS.length] : colors[k].ink;
          paintLine(k, line, block.box.left, baseline);
          baseline += size * lh;
        }
        stackDrawn.add(k);
      });
    }

    blocks.forEach(({ block, gi }, k) => {
      if (stackDrawn.has(k)) return;
      const translations = translatedLines[gi] || {};
      const texts = langs
        .map((lang, li) => ({ lang, li, text: (translations[lang] || '').trim() }))
        .filter(t => t.text);
      if (!texts.length) return;

      const box = block.box;
      const multi = langs.length > 1;
      const maxFont = Math.max(minFont, Math.min(block.maxFont ?? block.fontSize, sharedSize.get(k) ?? Infinity));
      const inkFor = (li: number) => (multi ? TRANS_COLORS[li % TRANS_COLORS.length] : colors[k].ink);

      if (block.vertical) {
        // 直排標籤：整段轉 90 度，由下往上讀
        const length = box.bottom - box.top;
        const thickness = box.right - box.left;
        const joined = texts.map(t => (multi ? `[${t.lang}] ${t.text}` : t.text)).join('\n');
        const fit = fitText(joined, length - 2, thickness, maxFont, minFont, measure, lhOf(joined));
        ctx.save();
        ctx.translate(box.left, box.bottom);
        ctx.rotate(-Math.PI / 2);
        ctx.font = fontFor(fit.fontSize);
        ctx.fillStyle = inkFor(texts[0].li);
        const lh = fit.fontSize * lhOf(joined);
        const totalH = fit.lines.length * lh;
        let baseline = Math.max(0, (thickness - totalH) / 2) + fit.fontSize * 0.9;
        for (const line of fit.lines) {
          const w = ctx.measureText(line).width;
          ctx.fillText(line, Math.max(1, (length - w) / 2), baseline);
          baseline += lh;
        }
        ctx.restore();
        return;
      }

      const width = box.right - box.left;
      const slotH = (box.bottom - box.top) / texts.length;
      // 原文在格子裡置中的（例如表頭），譯文也置中
      const c = block.cell;
      const centered = !!c && isCenteredIn(block.source, c);

      // 字級被壓到跟同一排、同一頁一致的：排成一行時不要再比那個字級小太多
      const capped = (sharedSize.get(k) ?? Infinity) < (block.maxFont ?? block.fontSize) - 0.01;
      texts.forEach((t, slot) => {
        const text = multi ? `[${t.lang}] ${t.text}` : t.text;
        const fit = fitText(text, width, slotH, maxFont, minFont, measure, lhOf(text), capped ? 0.92 : 0.8);
        ctx.font = fontFor(fit.fontSize);
        ctx.fillStyle = inkFor(t.li);
        const lh = fit.fontSize * lhOf(text);
        const slotTop = box.top + slot * slotH;
        // 只有一行的：對齊原文的基準線，看起來跟原本排在同一個位置
        let baseline = slotTop + fit.fontSize * ascentOf(text);
        if (texts.length === 1 && fit.lines.length === 1) {
          const origBaseline = block.source.top + block.fontSize * 0.9;
          baseline = Math.max(baseline, Math.min(origBaseline, box.bottom - fit.fontSize * 0.15));
        }
        for (const line of fit.lines) {
          let x = box.left;
          if (centered) {
            const cellCenter = (c!.left + c!.right) / 2;
            x = Math.max(box.left, cellCenter - ctx.measureText(line).width / 2);
          } else if (block.alignCenter) {
            x = Math.max(box.left, (box.left + box.right) / 2 - ctx.measureText(line).width / 2);
          } else if (block.alignRight) {
            x = Math.max(box.left, box.right - ctx.measureText(line).width);
          }
          paintLine(k, line, x, baseline);
          baseline += lh;
        }
      });
    });

    // 頁尾標記，方便對照
    ctx.font = fontFor(7);
    // 頁碼給外籍讀者看：不寫中文，好幾種語言的譯文頁放在同一個檔案時加上該語言自己的名稱
    const tag = `${langs.length === 1 && pageLangTag ? `${nativeLanguageName(langs[0])} · ` : ''}${pageIdx + 1} / ${pages.length}`;
    const tagW = ctx.measureText(tag).width;
    ctx.fillStyle = 'rgba(255,255,255,0.75)';
    ctx.fillRect(PW - tagW - 19, PH - 14, tagW + 6, 11);
    ctx.fillStyle = '#6b7280';
    ctx.fillText(tag, PW - tagW - 16, PH - 6);

    return canvas;
  };

  // ── 一頁原檔、一頁翻譯（好幾種語言就一頁原檔、每種語言各一頁） ─────────
  const docs: any[] = langGroups.map(() => null);

  for (let pi = 0; pi < pages.length; pi++) {
    if (isCancelledRef.current) throw new Error('Cancelled');

    const { pdfWidth: PW, pdfHeight: PH, image } = pages[pi];
    const orient: 'landscape' | 'portrait' = PW > PH ? 'landscape' : 'portrait';

    let pageImage: HTMLImageElement | null = null;
    if (image) {
      try {
        pageImage = await loadImage(image);
      } catch {
        pageImage = null;
      }
    }

    for (let g = 0; g < langGroups.length; g++) {
      if (!docs[g]) {
        docs[g] = new jsPDF({ orientation: orient, unit: 'pt', format: [PW, PH] });
      } else {
        docs[g].addPage([PW, PH], orient);
      }
      // 1) 原稿頁
      if (image) docs[g].addImage(image, 'JPEG', 0, 0, PW, PH);

      // 2) 譯文頁：選了好幾種語言時每種語言各一頁——好幾種語言塞進原本的格子裡，字會小到看不清楚
      pageLangTag = langGroups[g].length > 1;
      for (const lang of langGroups[g]) {
        docs[g].addPage([PW, PH], orient);
        const tCanvas = drawTranslatedPage(pi, [lang], pageImage);
        docs[g].addImage(tCanvas.toDataURL('image/jpeg', PDF_LAYOUT.translatedPageQuality), 'JPEG', 0, 0, PW, PH);
        tCanvas.width = 0;
        tCanvas.height = 0;
      }
    }

    pages[pi].image = undefined;   // 用完就放掉，大檔案比較不會吃光記憶體
    updateProgress(70 + ((pi + 1) / pages.length) * 30);
  }

  for (let g = 0; g < langGroups.length; g++) {
    const prefix = outputMode === 'separate' ? `${langGroups[g][0]}_` : 'translated_';
    generatedFiles.push({ blob: docs[g].output('blob'), name: `${prefix}${file.name}` });
  }

  updateProgress(100, 'completed');
  return generatedFiles;
};
export const processPptx = async (
  file: File, 
  targetLanguages: string[],
  industry: string,
  translateBatch: (texts: string[], targetLangs: string[], industry: string) => Promise<Record<string, string>[]>,
  updateProgress: (p: number, status?: TranslationStatus) => void,
  isCancelledRef: React.MutableRefObject<boolean>,
  outputMode: 'combined' | 'separate' = 'combined',
  // 版面模式：由畫面上的選項傳入，沒傳就沿用 PPTX_LAYOUT.mode
  layoutMode: PptxLayoutMode = PPTX_LAYOUT.mode,
  // 這份是移件翻翻過的檔案（客戶改了中文再上傳）：回報哪些段落重翻了
  onUpdate?: (report: DocxUpdateReport) => void
) => {
  updateProgress(10, 'processing');
  
  const JSZip = (await import('jszip')).default;
  const zip = new JSZip();
  const loadedZip = await zip.loadAsync(file);
  
  // 除了投影片，備忘稿、SmartArt(data + drawing 兩份)、圖表也要一起翻
  const slideFiles = Object.keys(loadedZip.files)
    .filter(name => PPTX_TEXT_PART_RE.test(name))
    .sort();
  
  type PptxItem = {
    slide: string;
    id: string;
    text: string;
    scopeText: string;   // 同一個文字方塊的全部文字 → 用來判斷「這裡是不是已經有譯文了」
    inTable: boolean;
    runs: { rPr: string, normRPr?: string, text: string }[];
  };
  const textsToTranslate: PptxItem[] = [];
  const slideContents: Record<string, string> = {};
  const itemById = new Map<string, PptxItem>();

  const unescapeXml = (text: string) => text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const escapeXml = (text: string) => stripInvalidXmlChars(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');

  const plainTextOf = (xml: string) => {
    let out = '';
    let m: RegExpExecArray | null;
    const re = new RegExp(PPTX_T_RE_SRC, 'g');
    while ((m = re.exec(xml)) !== null) out += unescapeXml(m[1]) + '\n';
    return out;
  };

  const P_RE = /<a:p\b[^>]*>[\s\S]*?<\/a:p>/;

  // ── 更新翻譯：認出「移件翻翻過、客戶改了中文」的段落（src/utils/updatePlan.ts）──
  const prepared: Record<string, string> = {};
  for (const slideFile of slideFiles) {
    const content = await loadedZip.file(slideFile)?.async('text');
    if (!content) continue;
    if (/^ppt\/slides\//.test(slideFile) && content.includes(`name="${PPTX_TRANSLATED_SLIDE_NAME}"`)) {
      throw new Error('這份簡報是用「另加譯文頁」翻出來的，目前還不能只更新改過的地方。請用改好的中文原檔重新翻譯。');
    }
    prepared[slideFile] = content;
  }
  const storeEntries = await readPptxStore(loadedZip);
  const store: UpdateStore | null = storeEntries ? storeFromEntries(storeEntries) : null;
  const carried: [string, string][] = [];
  const updatedIds = new Set<string>();      // 拿掉舊譯文、要重翻的段落
  const touchedByUpdate = new Set<string>(); // 有段落被拿掉舊譯文的部件
  const markedReport: DocxUpdateReport = { kind: 'marked', unchanged: 0, changed: [] };
  type PptxPair = { slide: string; index: number; source: string; translation: string; offset: number };
  const legacyPairs: PptxPair[] = [];
  for (const slideFile of Object.keys(prepared)) {
    let index = 0;
    prepared[slideFile] = prepared[slideFile].replace(new RegExp(P_RE.source, 'g'), (pBlock) => {
      const i = index++;
      if (!pBlock.includes('<a:br')) return pBlock;
      const { text } = pptxParagraphText(pBlock);
      const m = matchTail(text, store);
      if (m) {
        if (m.same) { markedReport.unchanged++; carried.push([sourceFingerprint(m.source), m.tail]); return pBlock; }
        if (m.source.trim()) markedReport.changed.push(m.source.trim().slice(0, 60));
        updatedIds.add(`${slideFile}_${i}`);
        touchedByUpdate.add(slideFile);
        return stripPptxTail(pBlock, m.source.length);
      }
      if (!store) {
        const lp = pptxLegacySplit(pBlock);
        if (lp) legacyPairs.push({ slide: slideFile, index: i, ...lp });
      }
      return pBlock;
    });
  }
  let updateMode = markedReport.unchanged > 0 || markedReport.changed.length > 0;
  if (updateMode) onUpdate?.(markedReport);
  else if (legacyPairs.length >= 3) {
    // 舊版輸出（或用 LibreOffice 存過、紀錄不見了）：請模型比對，對不上的才重翻
    updateMode = true;
    const check = (translateBatch as TranslateBatchFn).checkPairs;
    const verdict = check ? await check(legacyPairs.map(p => ({ source: p.source, translation: p.translation })), industry) : null;
    const changedPairs = verdict ? legacyPairs.filter((_, k) => verdict[k]) : [];
    const bySlide = new Map<string, Map<number, number>>();
    for (const p of changedPairs) {
      if (!bySlide.has(p.slide)) bySlide.set(p.slide, new Map());
      bySlide.get(p.slide)!.set(p.index, p.offset);
    }
    for (const [slideFile, idx] of bySlide) {
      let index = 0;
      prepared[slideFile] = prepared[slideFile].replace(new RegExp(P_RE.source, 'g'), (pBlock) => {
        const i = index++;
        const offset = idx.get(i);
        if (offset === undefined) return pBlock;
        updatedIds.add(`${slideFile}_${i}`);
        touchedByUpdate.add(slideFile);
        return stripPptxTail(pBlock, offset);
      });
    }
    onUpdate?.({
      kind: 'legacy',
      unchanged: legacyPairs.length - changedPairs.length,
      changed: changedPairs.map(p => p.source.slice(0, 60)),
      ...(verdict ? {} : { checkFailed: true }),
    });
  }

  for (const slideFile of slideFiles) {
    if (isCancelledRef.current) throw new Error('Cancelled');
    const content = prepared[slideFile];
    if (!content) continue;
    slideContents[slideFile] = content;

    // 文字方塊 / 表格的範圍，用來決定每個段落的判斷範圍與是否在表格內
    const bodySpans = spansOf(content, PPTX_TXBODY_RE).map(s => ({ ...s, text: plainTextOf(s.text || '') }));
    const tableSpans = spansOf(content, /<a:tbl>[\s\S]*?<\/a:tbl>/);

    let pIndex = 0;
    let m: RegExpExecArray | null;
    const pRe = new RegExp(P_RE.source, 'g');

    while ((m = pRe.exec(content)) !== null) {
      const pBlock = m[0];
      const index = pIndex++;
      const rMatches = pBlock.match(/<a:r\b[^>]*>[\s\S]*?<\/a:r>/g);
      if (!rMatches) continue;

      const runs: { rPr: string, normRPr?: string, text: string }[] = [];
      rMatches.forEach((rBlock) => {
        const tMatch = rBlock.match(PPTX_T_RE);
        if (!tMatch || !tMatch[1]) return;
        const text = unescapeXml(tMatch[1]);
        if (!text) return;
        const rPrMatch = rBlock.match(/<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/);
        const rPr = rPrMatch ? rPrMatch[0] : '';
        const normRPr = normalizePptxRPr(rPr);
        const lastRun = runs.length > 0 ? runs[runs.length - 1] : null;
        if (lastRun && lastRun.normRPr === normRPr) lastRun.text += text;
        else runs.push({ rPr, normRPr, text });
      });

      let taggedText = '';
      runs.forEach((run, idx) => { taggedText += `[f${idx}]${run.text}[/f${idx}]`; });
      if (taggedText.trim().length === 0) continue;

      const item: PptxItem = {
        slide: slideFile,
        id: `${slideFile}_${index}`,
        text: taggedText,
        // 更新翻譯：譯文都在同一段裡，只看這一段（同一個方塊裡別段有譯文也不影響）
        scopeText: updateMode
          ? runs.map(r => r.text).join('')
          : spanAt(bodySpans, m.index)?.text || runs.map(r => r.text).join(''),
        inTable: !!spanAt(tableSpans, m.index),
        runs,
      };
      textsToTranslate.push(item);
      itemById.set(item.id, item);
    }
  }

  updateProgress(30, 'translating');

  // 同一個文字方塊裡已經有目標語言的，整個方塊都不送 API
  const translationsById = await translateItemsByLanguage(
    textsToTranslate.map(t => ({ id: t.id, text: t.text, scopeText: t.scopeText })),
    targetLanguages, industry, translateBatch, isCancelledRef,
    (done, total) => updateProgress(30 + (done / total) * 50)
  );

  updateProgress(80, 'generating');

  const generatedFiles: { blob: Blob, name: string }[] = [];
  const langGroups = outputMode === 'separate' ? targetLanguages.map(l => [l]) : [targetLanguages];

  for (const langs of langGroups) {
    const zip = new JSZip();
    const loadedZip = await zip.loadAsync(file);

    const duplicateMode = layoutMode === 'duplicate-slide';
    // 這次輸出的更新紀錄：沒改的段落沿用，重翻的段落記新的（只有同頁對照才有）
    const outEntries: [string, string][] = [...carried];

    // 依 slideFile 產生譯文版內容；replaceMode=true 代表「取代原文」（延伸頁用）
    const buildContent = (slideFile: string, replaceMode: boolean): string | null => {
      const originalContent = slideContents[slideFile];
      if (!originalContent) return null;
      
      let pIndex = 0;
      let touched = false;
      let content = originalContent.replace(new RegExp(P_RE.source, 'g'), (pBlock) => {
        const currentItem = itemById.get(`${slideFile}_${pIndex++}`);
        if (!currentItem) return pBlock;

        // 這個文字方塊本來就已經有這些語言 → 一個字都不加
        const todo = langs.filter(lang => !alreadyHasLanguage(currentItem.scopeText, lang));
        if (todo.length === 0) return pBlock;

        const itemTranslations = translationsById.get(currentItem.id) || {};
        const transScale = replaceMode
          ? (currentItem.inTable ? PPTX_LAYOUT.duplicateTableScale : PPTX_LAYOUT.duplicateTextScale)
          : (currentItem.inTable ? PPTX_LAYOUT.tableTranslationScale : PPTX_LAYOUT.translationFontScale);

        let appendedRuns = '';
        todo.forEach(lang => {
          const rawTranslatedText = itemTranslations[lang] || '(翻譯失敗)';
          const translatedText = sanitizeOutputText(rawTranslatedText, lang);
          if (isEchoTranslation(currentItem.text, translatedText)) return;
          
          const runs = currentItem.runs;
          let longestRun = runs[0] || { rPr: '', text: '' };
          for (const run of runs) {
            if (run.text.length > longestRun.text.length) longestRun = run;
          }
          const defaultRPr = scaleRPrSize(adjustXmlRPrForLanguage(longestRun.rPr, lang, 'pptx'), transScale);

          // 取代模式下不需要換行分隔（整段就是譯文）
          if (!replaceMode || appendedRuns) appendedRuns += makePptxBr(defaultRPr);

          const fRegex = /\[f(\d+)\]([\s\S]*?)\[\/f\1\]/g;
          let match;
          let lastIndex = 0;
          let hasTags = false;
          
          while ((match = fRegex.exec(translatedText)) !== null) {
            hasTags = true;
            const id = parseInt(match[1], 10);
            const originalRPr = runs[id] ? runs[id].rPr : longestRun.rPr;
            const rPr = scaleRPrSize(adjustXmlRPrForLanguage(originalRPr, lang, 'pptx'), transScale);
            
            if (match.index > lastIndex) {
               const betweenText = stripTags(translatedText.substring(lastIndex, match.index));
               if (betweenText) appendedRuns += `<a:r>${defaultRPr}${makePptxT(escapeXml(betweenText))}</a:r>`;
            }
            
            let finalText = stripTags(match[2]);
            if (finalText) {
              const originalText = runs[id]?.text || '';
              if (originalText.endsWith(' ') && !finalText.endsWith(' ')) finalText += ' ';
              if (originalText.startsWith(' ') && !finalText.startsWith(' ')) finalText = ' ' + finalText;
              appendedRuns += `<a:r>${rPr}${makePptxT(escapeXml(finalText))}</a:r>`;
            }
            lastIndex = fRegex.lastIndex;
          }
          
          const tail = hasTags ? translatedText.substring(lastIndex) : translatedText;
          const cleanTail = stripTags(tail);
          if (cleanTail) appendedRuns += `<a:r>${defaultRPr}${makePptxT(escapeXml(cleanTail))}</a:r>`;
        });

        if (!appendedRuns) return pBlock;
        touched = true;

        if (replaceMode) return replaceRunsInPptxParagraph(pBlock, appendedRuns);

        // 表格列高是被文字撐開的，沒有 autofit 可用，所以原文也要一起縮
        // （更新翻譯重翻的段落，原文上次已經縮過，不要再縮一次）
        const base = currentItem.inTable && !updatedIds.has(currentItem.id)
          ? scaleParagraphFontSizes(pBlock, PPTX_LAYOUT.tableOriginalScale)
          : pBlock;

        // 記下這一段的原文指紋和譯文，之後客戶改了中文再上傳才認得出來
        const source = pptxParagraphText(pBlock).text;
        const tail = pptxParagraphText(`<a:p>${appendedRuns}</a:p>`).text;
        if (source.trim() && tail.startsWith('\n')) outEntries.push([sourceFingerprint(source), tail]);

        return insertRunsIntoPptxParagraph(base, appendedRuns);
      });
      
      if (!touched) return null;   // 這一頁沒有任何譯文 → 不用產生延伸頁

      content = rescalePptxAutofit(content, originalContent);
      
      // 沒設 autofit / 設成 noAutofit 或 spAutoFit 的文字方塊：
      // 文字變多時改成 normAutofit，避免直接爆出框
      if (PPTX_LAYOUT.autoFitOverflowingShapes) {
        const oldBodies = originalContent.match(PPTX_TXBODY_RE) || [];
        let bi = 0;
        content = content.replace(PPTX_TXBODY_RE, (body) => {
          const before = pptxTextLength(oldBodies[bi++] || '');
          const after = pptxTextLength(body);
          if (!before || after <= before) return body;
          return ensureNormAutofit(body, 1 / Math.sqrt(after / before));
        });
      }
      
      return content;
    };

    if (duplicateMode) {
      // 原稿頁完全不動，只在後面插入譯文頁
      const slidesInOrder = slideFiles.filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f));
      await insertTranslatedSlides(loadedZip, slidesInOrder, (path) => {
        let built = buildContent(path, true);
        if (built !== null && !isWellFormedXml(built)) {
          console.error(`[pptx] ${path} 產出的 XML 不合法，已略過這一頁的延伸頁`);
          return null;
        }
        // 譯文頁標上名稱：之後這份再上傳時認得出來
        if (built !== null && /^ppt\/slides\//.test(path)) {
          built = built.replace(/<p:cSld\b([^>]*)>/, (_m, attrs: string) =>
            `<p:cSld${attrs.replace(/\s+name="[^"]*"/, '')} name="${PPTX_TRANSLATED_SLIDE_NAME}">`);
        }
        return built;
      });
    } else {
      for (const slideFile of slideFiles) {
        const content = buildContent(slideFile, false) ?? (touchedByUpdate.has(slideFile) ? slideContents[slideFile] : null);
        if (content === null) continue;
        if (!isWellFormedXml(content)) {
          // 保住整份檔案：這一頁維持原樣，不要寫入壞掉的 XML
          console.error(`[pptx] ${slideFile} 產出的 XML 不合法，已略過這一頁的譯文`);
          continue;
        }
        loadedZip.file(slideFile, content);
      }
    }

    // 更新紀錄放在檔案裡的自訂 XML 部件（只有同頁對照；另加譯文頁的原稿頁不動，沒有要比對的）
    if (!duplicateMode) {
      try { await writePptxStore(loadedZip, uniqueEntries(outEntries)); }
      catch (e) { console.warn('寫入更新紀錄失敗，之後再上傳會改用 AI 比對', e); }
    }

    stripZipFolderEntries(loadedZip);

    const blob = await loadedZip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    });
    const prefix = outputMode === 'separate' ? `${langs[0]}_` : 'translated_';
    generatedFiles.push({ blob, name: `${prefix}${file.name}` });
  }

  updateProgress(100, 'completed');
  return generatedFiles;
};
