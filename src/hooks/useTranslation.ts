import React, { useState, useRef } from 'react';
import { User } from 'firebase/auth';
import { doc, setDoc, collection, Timestamp } from 'firebase/firestore';
import { db, auth } from '../firebase';
import { jsonrepair } from 'jsonrepair';
import { langBase } from '../utils/documentProcessors';

type TranslationStatus = 'idle' | 'processing' | 'translating' | 'generating' | 'completed' | 'error';

const TRANSLATE_API_URL = '/api/translate';   // 後端：functions/api/translate.ts

import { TranslateApiError, retryPlan } from '../utils/retryPlan';

// 目前這份檔案的工作單（開始翻譯每份檔案時由 /api/jobs 發出，後端靠它確認已扣過額度）
let currentJobId: string | null = null;
export const setTranslationJob = (jobId: string | null) => { currentJobId = jobId; };

// 「翻完再校對」開關（畫面 STEP 3 的選項，App.tsx 開始翻譯時設定）
let reviewEnabled = true;
export const setTranslationReview = (on: boolean) => { reviewEnabled = on; };

const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

const extractTagIds = (text: string): number[] => {
  const ids = new Set<number>();
  const regex = /\[f(\d+)\]([\s\S]*?)\[\/f\1\]/g;
  let match;
  while ((match = regex.exec(text)) !== null) {
    ids.add(parseInt(match[1], 10));
  }
  return [...ids].sort((a, b) => a - b);
};

const hasTagMarkup = (text: string) => /\[f\d+\][\s\S]*?\[\/f\d+\]/.test(text);

const hasExactSameTags = (source: string, target: string) => {
  const sourceIds = extractTagIds(source);
  const targetIds = extractTagIds(target);
  return sourceIds.length === targetIds.length && sourceIds.every((id, index) => id === targetIds[index]);
};

const stripAllTags = (text: string) => text.replace(/\[f\d+\]/g, '').replace(/\[\/f\d+\]/g, '');

const HAN_RE = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]/;
const HAN_RE_G = /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]/g;
const LATIN_RE = /[A-Za-z]/;
const THAI_RE = /[\u0e00-\u0e7f]/;

const containsHan = (text: string) => HAN_RE.test(stripAllTags(text || ''));

const countHan = (text: string) => (text.match(HAN_RE_G) || []).length;
const countVisible = (text: string) => text.replace(/\s/g, '').length;
const hanRatio = (text: string) => countHan(text) / (countVisible(text) || 1);

// 譯文裡允許殘留多少比例的漢字。人名、品牌、料號、分機號碼本來就不該翻，
// 例如「Wakil Manajer 阮敬喬 5116」漢字只佔 15%，屬於正常結果。
const MAX_TARGET_HAN_RATIO = 0.4;

// 譯文若保留了原文八成以上的漢字，代表這段其實沒翻（或只翻了一半）
const MAX_RETAINED_HAN_RATIO = 0.8;

// 譯文裡連續漢字最多允許幾個。人名、品牌通常 2～5 字，
// 連續 6 字以上多半是整句沒翻到。
const MAX_HAN_RUN = 5;

const longestHanRun = (text: string) => {
  const runs: string[] = text.match(/[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]+/g) ?? [];
  return runs.reduce((max: number, run: string) => Math.max(max, run.length), 0);
};

// 譯文裡有沒有出現目標語言該有的字母（拉丁字母／泰文字）
const hasTargetScript = (text: string, base: string) => {
  if (base === 'th') return THAI_RE.test(text);
  if (['id', 'en', 'vi'].includes(base)) return LATIN_RE.test(text);
  return true;
};

// 越南文專用字母（ă â đ ê ô ơ ư 與各種聲調），印尼文、英文不會用到
const VI_ONLY_RE = /[\u0103\u0111\u01a1\u01b0\u1ea0-\u1ef9]/i;

// 譯文裡混進「別的目標語言」的文字，例如印尼文裡夾泰文。
// 多種語言放在同一個請求裡翻時偶爾會發生；原文本來就有的文字（例如中泰對照的原文）不算。
export const hasMixedLanguage = (source: string, translated: string, targetLang: string): boolean => {
  const src = stripAllTags(source || '');
  const tgt = stripAllTags(translated || '');
  const base = langBase(targetLang);
  if (base !== 'th' && THAI_RE.test(tgt) && !THAI_RE.test(src)) return true;
  if (base !== 'vi' && VI_ONLY_RE.test(tgt) && !VI_ONLY_RE.test(src)) return true;
  return false;
};

// 譯名後面附的原文中文，例如「Khang Tài Hoa (康財華)」：是故意留的，不算漏翻
const NAME_NOTE_RE = /\s?[（(][\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff·・\s]{1,12}[)）]/g;
export const stripNameNotes = (text: string) => text.replace(NAME_NOTE_RE, '');

export const translationNeedsQualityRetry = (
  source: string,
  translated: string,
  targetLang: string
): boolean => {
  const cleanSource = stripAllTags(source || '').trim();
  if (!stripAllTags(translated || '').trim()) return true;
  const cleanTarget = stripNameNotes(stripAllTags(translated || '')).trim();
  if (!cleanTarget) return false;   // 只剩附註的原文（例如只有人名的格子）

  if (hasMixedLanguage(cleanSource, cleanTarget, targetLang)) return true;

  // 原文本來就沒有中文（已經是外文、或純數字符號）→ 沒有漏翻的問題
  if (!containsHan(cleanSource)) return false;

  const normalizedSource = cleanSource.replace(/\s+/g, ' ').toLowerCase();
  const normalizedTarget = cleanTarget.replace(/\s+/g, ' ').toLowerCase();

  // 原封不動退回原文：只有在原文「以中文為主」時才算漏翻。
  // 像「• 林逸軒　5102」這種只有姓名和分機的行，照抄回來才是正確結果。
  if (normalizedSource === normalizedTarget) {
    return hanRatio(cleanSource) > MAX_TARGET_HAN_RATIO;
  }

  const base = langBase(targetLang);
  if (!['id', 'en', 'vi', 'th'].includes(base)) return false;

  const sourceHanCount = countHan(cleanSource);
  const targetHanCount = countHan(cleanTarget);
  if (targetHanCount === 0) return false;

  // 原文的漢字幾乎原封不動留在譯文裡 → 這段根本沒翻（或只翻了一半）
  if (sourceHanCount > 0 && targetHanCount / sourceHanCount >= MAX_RETAINED_HAN_RATIO) {
    return true;
  }

  // 譯文裡有一整串沒斷過的中文 → 多半是整句沒翻到
  if (longestHanRun(cleanTarget) > MAX_HAN_RUN) return true;

  // 譯文已經寫成目標語言，只是夾了少量漢字（人名／品牌／料號）→ 視為正常
  if (hasTargetScript(cleanTarget, base) && hanRatio(cleanTarget) <= MAX_TARGET_HAN_RATIO) {
    return false;
  }

  return true;
};

export interface QualityIssue {
  lang: string;
  source: string;
}

export const rebuildWithSourceTags = (source: string, translated: string) => {
  const srcMatches = [...source.matchAll(/\[f(\d+)\]([\s\S]*?)\[\/f\1\]/g)];
  if (srcMatches.length === 0) return translated;

  const emptyTags = () => srcMatches.map(m => `[f${m[1]}][/f${m[1]}]`).join('');

  const cleanTranslated = stripAllTags(translated).trim();
  // 譯文是空的就回傳空標籤。絕對不能退回原文 —— 那會讓中文直接混進泰文／越南文裡。
  if (!cleanTranslated) return emptyTags();

  // 只有「真的有文字」的標籤要分譯文。純空白的標籤是排版用的，
  // 分字給它只會被輸出端丟掉（輸出端會照原文重建空白）。
  const contentIdx = srcMatches
    .map((m, i) => ((m[2] || '').trim().length > 0 ? i : -1))
    .filter(i => i >= 0);

  const assigned: string[] = new Array(srcMatches.length).fill('');

  if (contentIdx.length <= 1) {
    assigned[contentIdx.length === 1 ? contentIdx[0] : 0] = cleanTranslated;
    return srcMatches.map((m, i) => `[f${m[1]}]${assigned[i]}[/f${m[1]}]`).join('');
  }

  const parts = cleanTranslated.split(/\s+/).filter(Boolean);

  if (parts.length < contentIdx.length) {
    // 泰文、日文、中文不用空白分詞，整句切出來往往只有一兩個「詞」。
    // 硬分配會讓後面的標籤分不到字（舊版會因此退回原文，泰文裡才會冒出中文）。
    // 這種情況整句放進第一個有文字的標籤，其餘留空。
    assigned[contentIdx[0]] = cleanTranslated;
  } else {
    const totalSourceChars =
      contentIdx.reduce((sum, i) => sum + (srcMatches[i][2]?.length || 0), 0) || contentIdx.length;
    let cursor = 0;
    contentIdx.forEach((srcIndex, k) => {
      const srcLen = srcMatches[srcIndex][2]?.length || 1;
      let takeCount = Math.round(parts.length * (srcLen / totalSourceChars));
      if (k === contentIdx.length - 1) {
        takeCount = parts.length - cursor;
      } else {
        const remainingSlots = contentIdx.length - k - 1;
        takeCount = Math.max(1, Math.min(takeCount, parts.length - cursor - remainingSlots));
      }
      assigned[srcIndex] = parts.slice(cursor, cursor + takeCount).join(' ');
      cursor += takeCount;
    });
  }

  return srcMatches.map((m, i) => `[f${m[1]}]${assigned[i]}[/f${m[1]}]`).join('');
};

export const repairTranslationTags = (sourceText: string, translatedText: string) => {
  if (!hasTagMarkup(sourceText)) return translatedText || '';
  if (hasExactSameTags(sourceText, translatedText || '')) return translatedText || '';
  return rebuildWithSourceTags(sourceText, translatedText || '');
};

// ─── 整份文件的對照表（人名、專有名詞、反覆出現的用語）──────────────────
// 翻譯前先把整份文件送一次（mode: 'glossary'），每個人名、專有名詞定一個譯名；
// 之後每一批翻譯和校對都帶著這一批用得到的那幾條，同一個人整份文件只會有一種寫法。
// 人名第一次出現的那一段，譯名後面附上原文中文，例如「Khang Tài Hoa (康財華)」，方便對照。

export interface DocTerm {
  zh: string;
  type: string;                     // 人名、公司、地名、用語
  tr: Record<string, string>;       // 語言 → 譯名
  firstSource?: string;             // 第一次出現的那一段（去掉標籤、空白統一）
}

let docTerms: DocTerm[] = [];
let docAddress: Record<string, string> = {};
let docTexts: string[] = [];        // 已經整理過的段落（依文件順序）
const docTextSet = new Set<string>();

const MAX_DOC_TERMS = 150;
const MAX_GUIDE_ENTRIES = 60;       // 後端一次最多收 60 條
export const GLOSSARY_MAX_CHARS = 30_000;
export const GLOSSARY_MAX_TEXTS = 400;

const normText = (t: string) => stripAllTags(t || '').replace(/\s+/g, ' ').trim();

/** 每份檔案開始翻譯前清空（App.tsx 呼叫） */
export const startDocumentGlossary = () => {
  docTerms = [];
  docAddress = {};
  docTexts = [];
  docTextSet.clear();
};

export const getDocumentGlossary = () => ({ terms: docTerms.map(t => ({ ...t, tr: { ...t.tr } })), address: { ...docAddress } });

// 譯名要是目標語言看得懂的文字：泰文要有泰文字母，越南文、印尼文、英文要有拉丁字母；都不能有中文
const validTermTranslation = (value: string, lang: string) => {
  const v = (value || '').trim();
  if (!v || v.length > 80 || HAN_RE.test(v) || /[\n\r]/.test(v)) return false;
  const base = langBase(lang);
  if (base === 'th') return THAI_RE.test(v);
  if (['vi', 'id', 'en'].includes(base)) return LATIN_RE.test(v) && !THAI_RE.test(v);
  return true;
};

/**
 * 把模型回的對照表併進這份文件的對照表。已經有的詞保留原本的譯名（只補缺的語言），
 * 原文沒出現、太短（一個字）、譯名不合格的都不收。回傳實際收下幾條。
 */
export const mergeDocGlossary = (content: string, languages: string[], texts: string[]): number => {
  const text = String(content || '').trim();
  const first = text.indexOf('{');
  const last = text.lastIndexOf('}');
  if (first < 0 || last <= first) return 0;
  let parsed: any;
  const raw = text.slice(first, last + 1);
  try { parsed = JSON.parse(raw); }
  catch {
    try { parsed = JSON.parse(jsonrepair(raw)); } catch { return 0; }
  }
  let added = 0;
  const terms = Array.isArray(parsed?.terms) ? parsed.terms : [];
  for (const t of terms) {
    const zh = typeof t?.zh === 'string' ? t.zh.trim() : '';
    if (countHan(zh) < 2 || zh.length > 40) continue;
    const firstSource = docTexts.find(s => s.includes(zh)) ?? texts.map(normText).find(s => s.includes(zh));
    if (!firstSource) continue;   // 原文裡找不到：模型自己編的，不收
    const tr: Record<string, string> = {};
    for (const lang of languages) {
      const v = typeof t?.tr?.[lang] === 'string' ? t.tr[lang].trim() : '';
      if (validTermTranslation(v, lang)) tr[lang] = v;
    }
    if (!Object.keys(tr).length) continue;
    const known = docTerms.find(d => d.zh === zh);
    if (known) {
      for (const [lang, v] of Object.entries(tr)) if (!known.tr[lang]) known.tr[lang] = v;
      continue;
    }
    if (docTerms.length >= MAX_DOC_TERMS) break;
    docTerms.push({ zh, type: typeof t?.type === 'string' ? t.type.slice(0, 10) : '用語', tr, firstSource });
    added++;
  }
  const address = parsed?.address;
  if (address && typeof address === 'object') {
    for (const lang of languages) {
      const v = typeof address[lang] === 'string' ? address[lang].trim() : '';
      if (!docAddress[lang] && v && v.length <= 20 && !HAN_RE.test(v)) docAddress[lang] = v;
    }
  }
  return added;
};

/** 這一批文字用得到的對照表與稱呼（要送給後端的部分）。沒有就回傳空物件 */
export const docGuideFor = (texts: string[], languages: string[]) => {
  const plain = texts.map(normText).join('\n');
  const glossary = docTerms
    .filter(t => plain.includes(t.zh) && languages.some(l => t.tr[l]))
    .sort((a, b) => b.zh.length - a.zh.length)
    .slice(0, MAX_GUIDE_ENTRIES)
    .map(t => ({ zh: t.zh, tr: Object.fromEntries(languages.filter(l => t.tr[l]).map(l => [l, t.tr[l]])) }));
  const address = Object.fromEntries(languages.filter(l => docAddress[l]).map(l => [l, docAddress[l]]));
  return {
    ...(glossary.length ? { glossary } : {}),
    ...(Object.keys(address).length ? { address } : {}),
  };
};

/**
 * 人名第一次出現的那一段：譯名後面附上原文中文，例如「Khang Tài Hoa (康財華)」。
 * 只在譯文真的用了對照表的譯名時才加，已經附過的不重複加。
 */
export const annotateFirstMentions = (sources: string[], translations: string[], lang: string): string[] =>
  translations.map((translated, i) => {
    const src = normText(sources[i] || '');
    let out = translated || '';
    for (const term of docTerms) {
      if (term.type !== '人名' || term.firstSource !== src) continue;
      const name = term.tr[lang];
      if (!name) continue;
      const at = out.indexOf(name);
      if (at < 0) continue;
      const after = out.slice(at + name.length);
      if (/^\s?[（(]/.test(after) && after.includes(term.zh)) continue;
      out = out.slice(0, at + name.length) + ` (${term.zh})` + after;
    }
    return out;
  });

/** 比對結果：{"changed":[0,3]} → [0,3]；格式不對回傳 null */
export const parseChangedIndices = (content: string): number[] | null => {
  const text = String(content || '').trim();
  const first = text.indexOf('{');
  const last = text.lastIndexOf('}');
  if (first < 0 || last <= first) return null;
  let parsed: any;
  const raw = text.slice(first, last + 1);
  try { parsed = JSON.parse(raw); }
  catch {
    try { parsed = JSON.parse(jsonrepair(raw)); } catch { return null; }
  }
  if (!Array.isArray(parsed?.changed)) return null;
  return parsed.changed.map(Number).filter((n: number) => Number.isInteger(n));
};

// ─── 第二輪校對 ──────────────────────────────────────────────────────────
// 翻完一批之後，把「原文＋譯文」送回後端（mode: 'review'），模型只回要修正的那幾筆。
// 修正不會照單全收：標籤對不上會先修，數字被改壞、中文殘留、譯文被砍掉大半的修正一律不採用。

export interface ReviewFix {
  lang: string;
  type: string;      // 漏譯、譯錯、數字、語言、用詞、拼字、其他
  source: string;    // 原文（去掉標籤，最多 60 字）
  before: string;    // 原本的譯文（去掉標籤，最多 80 字）
  after: string;     // 修正後的譯文（去掉標籤，最多 80 字）
}

export interface RawReviewFix { i: number; type?: string; fixed: string }

const REVIEW_TYPE_NAMES = ['漏譯', '譯錯', '數字', '語言', '用詞', '拼字'];

// 一次校對最多送幾個字（原文＋譯文），後端上限是 40000，留一點給指令
export const REVIEW_MAX_CHARS = 30_000;
export const REVIEW_MAX_ITEMS = 50;

/** 這一段值不值得校對：譯文是空的、跟原文一模一樣（本來就是外文、純數字）就不送 */
export const shouldReview = (source: string, translation: string) => {
  const src = stripAllTags(source || '').trim();
  const tgt = stripAllTags(translation || '').trim();
  if (!src || !tgt) return false;
  if (src.replace(/\s+/g, ' ') === tgt.replace(/\s+/g, ' ')) return false;
  return /[\p{L}]/u.test(src);   // 只有數字、符號的段落不用校對
};

/** 依字數與筆數把要校對的段落切成幾批（保持原本順序） */
export const chunkForReview = <T extends { source: string; translation: string }>(items: T[], maxChars = REVIEW_MAX_CHARS, maxItems = REVIEW_MAX_ITEMS): T[][] => {
  const out: T[][] = [];
  let cur: T[] = [];
  let chars = 0;
  for (const it of items) {
    const n = it.source.length + it.translation.length;
    if (cur.length && (chars + n > maxChars || cur.length >= maxItems)) { out.push(cur); cur = []; chars = 0; }
    if (n > maxChars) continue;   // 單段就超過上限：不校對，維持原譯文
    cur.push(it);
    chars += n;
  }
  if (cur.length) out.push(cur);
  return out;
};

/** 解析模型回的校對結果：{"fixes":[{"i":0,"type":"數字","fixed":"..."}]}，格式不對就當作沒有修正 */
export const parseReviewFixes = (content: string): RawReviewFix[] => {
  const text = String(content || '').trim();
  const first = text.indexOf('{');
  const last = text.lastIndexOf('}');
  if (first < 0 || last <= first) return [];
  let parsed: any;
  const raw = text.slice(first, last + 1);
  try { parsed = JSON.parse(raw); }
  catch {
    try { parsed = JSON.parse(jsonrepair(raw)); } catch { return []; }
  }
  const fixes = Array.isArray(parsed?.fixes) ? parsed.fixes : [];
  return fixes
    .filter((f: any) => f && Number.isInteger(Number(f.i)) && typeof f.fixed === 'string')
    .map((f: any) => ({ i: Number(f.i), type: typeof f.type === 'string' ? f.type : undefined, fixed: f.fixed }));
};

// 文字裡的數字，統一寫法後比對用：千分位（1,500／1.500）去掉、小數點統一成「.」、去掉前面的 0
const normNumber = (n: string) => {
  if (/^\d{1,3}(?:[.,]\d{3})+$/.test(n)) return String(Number(n.replace(/[.,]/g, '')));
  if (/^\d+[.,]\d+$/.test(n)) return n.replace(',', '.');
  if (/^\d+$/.test(n)) return String(Number(n));
  return n.split(/[.,:]/).map(x => String(Number(x))).join(':');
};
export const numberList = (text: string) =>
  (stripAllTags(text).match(/\d+(?:[.,:]\d+)*/g) || []).map(normNumber);

// 原文的民國年（例：115年）換成西元年（2026），日期改寫時允許出現
const rocYearsAsGregorian = (text: string) =>
  [...stripAllTags(text).matchAll(/(?:民國\s*)?(\d{2,3})\s*年/g)]
    .map(m => Number(m[1]))
    .filter(y => y >= 1 && y <= 200)
    .map(y => String(y + 1911));

/**
 * 把校對結果套回譯文。回傳新的譯文陣列與實際採用的修正。
 * 不採用的情況：編號不在這一批、修正是空的或跟原本一樣、
 * 原譯文的數字跟原文對得上但修正後對不上、修正後品質檢查沒過、修正後的長度不到原本三成（被砍掉）。
 */
export const applyReviewFixes = (
  sources: string[],
  translations: string[],
  fixes: RawReviewFix[],
  lang: string
): { translations: string[]; applied: ReviewFix[] } => {
  const out = [...translations];
  const applied: ReviewFix[] = [];
  const used = new Set<number>();
  for (const f of fixes) {
    const i = f.i;
    if (i < 0 || i >= sources.length || used.has(i)) continue;
    const source = sources[i] || '';
    const before = out[i] || '';
    const fixed = repairTranslationTags(source, (f.fixed || '').trim());
    const cleanFixed = stripAllTags(fixed).trim();
    const cleanBefore = stripAllTags(before).trim();
    if (!cleanFixed || cleanFixed === cleanBefore) continue;
    if (translationNeedsQualityRetry(source, fixed, lang)) continue;
    // 修正裡冒出原文、原譯文都沒有的數字（例：6 bar 改成 8 bar）：不採用。民國年換成西元年可以
    const allowedNums = new Set([...numberList(source), ...rocYearsAsGregorian(source), ...numberList(before)]);
    if (numberList(fixed).some(n => !allowedNums.has(n))) continue;
    if (countVisible(cleanFixed) < countVisible(cleanBefore) * 0.3) continue;
    out[i] = fixed;
    used.add(i);
    applied.push({
      lang,
      type: f.type && REVIEW_TYPE_NAMES.includes(f.type) ? f.type : '其他',
      source: stripAllTags(source).trim().slice(0, 60),
      before: cleanBefore.slice(0, 80),
      after: cleanFixed.slice(0, 80),
    });
  }
  return { translations: out, applied };
};

export const useTranslation = (
  user: User | null
) => {
  const [status, setStatus] = useState<TranslationStatus>('idle');
  const [statusMessage, setStatusMessage] = useState('');
  const [progress, setProgress] = useState(0);
  const [fileProgress, setFileProgress] = useState<Record<string, number>>({});
  const [error, setError] = useState<string | null>(null);
  // 品質檢查沒過的段落：不再中斷整份翻譯，改成收集起來讓畫面提示人工確認
  const [qualityIssues, setQualityIssues] = useState<QualityIssue[]>([]);
  const qualityIssuesRef = useRef<QualityIssue[]>([]);
  const isCancelledRef = useRef(false);
  // 自動校對改過的地方（給畫面顯示「校對修正了幾處」）
  const [reviewFixes, setReviewFixes] = useState<ReviewFix[]>([]);
  const reviewFixesRef = useRef<ReviewFix[]>([]);
  const reviewCountRef = useRef(0);
  const [reviewCount, setReviewCount] = useState(0);

  const clearQualityIssues = () => {
    qualityIssuesRef.current = [];
    setQualityIssues([]);
  };

  const clearReviewFixes = () => {
    reviewFixesRef.current = [];
    reviewCountRef.current = 0;
    setReviewFixes([]);
    setReviewCount(0);
  };

  const reportReviewFixes = (fixes: ReviewFix[]) => {
    if (fixes.length === 0) return;
    reviewCountRef.current += fixes.length;
    setReviewCount(reviewCountRef.current);
    reviewFixesRef.current = [...reviewFixesRef.current, ...fixes].slice(0, 200);
    setReviewFixes(reviewFixesRef.current);
  };

  const reportQualityIssues = (issues: QualityIssue[]) => {
    if (issues.length === 0) return;
    const seen = new Set(qualityIssuesRef.current.map(i => `${i.lang}||${i.source}`));
    const added = issues.filter(i => {
      const key = `${i.lang}||${i.source}`;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    if (added.length === 0) return;
    qualityIssuesRef.current = [...qualityIssuesRef.current, ...added].slice(0, 200);
    setQualityIssues(qualityIssuesRef.current);
  };

  const saveToFirestore = async (fileName: string, translatedName: string, type: string, targetLanguages: string[], industry: string) => {
    if (!user) return;
    try {
      const historyRef = doc(collection(db, 'users', user.uid, 'history'));
      const newRecord = {
        userId: user.uid,
        fileName,
        translatedFileName: translatedName,
        fileType: type,
        targetLanguages,
        industry,
        timestamp: Timestamp.now(),
        status: 'completed'
      };
      await setDoc(historyRef, newRecord);
    } catch (err) {
      console.error('Error saving to Firestore:', err);
    }
  };

  // 呼叫 /api/translate，回傳模型的文字內容。出錯時丟 TranslateApiError（由 retryPlan 決定要不要重試）
  const callTranslateApi = async (body: Record<string, unknown>): Promise<string> => {
    const controller = new AbortController();
    // 5 分鐘：大批內容加上後端重試需要時間
    const timeoutId = setTimeout(() => controller.abort(), 300000);
    try {
      // 後端會驗這個 token；沒有它，任何人都能拿這個端點當免費翻譯 proxy
      const idToken = await auth.currentUser?.getIdToken();
      if (!idToken) throw new Error('登入狀態已失效，請重新登入後再試。');

      const response = await fetch(TRANSLATE_API_URL, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${idToken}`,
          ...(currentJobId ? { 'X-Job-Id': currentJobId } : {}),
        },
        body: JSON.stringify(body),
        signal: controller.signal
      });

      if (!response.ok) {
        let errorMessage = `HTTP error! status: ${response.status}`;
        let code: string | undefined;
        const errorText = await response.text();
        try {
          const errorData = JSON.parse(errorText);
          errorMessage = errorData.error?.message || errorMessage;
          code = errorData.error?.code;
        } catch (e) {
          errorMessage = errorText || errorMessage;
        }
        const retryAfter = Number(response.headers.get('Retry-After'));
        throw new TranslateApiError(errorMessage, response.status, code, Number.isFinite(retryAfter) ? retryAfter : undefined);
      }

      const responseText = await response.text();
      let data;
      try {
        data = JSON.parse(responseText);
      } catch (e) {
        throw new Error(`Invalid JSON from server: ${responseText.substring(0, 200)}`);
      }
      return String(data?.choices?.[0]?.message?.content ?? '').trim();
    } finally {
      clearTimeout(timeoutId);
    }
  };

  // 翻譯前：整理整份文件的對照表（人名、專有名詞、稱呼）。失敗就照常翻譯，不讓整份檔案失敗。
  const prepareDocument = async (texts: string[], targetLangs: string[], industry: string): Promise<void> => {
    const langs = targetLangs.filter(l => langBase(l) !== 'zh');
    if (!langs.length) return;
    const fresh: string[] = [];
    for (const t of texts) {
      const n = normText(t);
      if (!n || docTextSet.has(n)) continue;
      docTextSet.add(n);
      docTexts.push(n);
      if (HAN_RE.test(n) && n.length <= GLOSSARY_MAX_CHARS) fresh.push(n);
    }
    if (!fresh.length) return;

    const chunks: string[][] = [];
    let cur: string[] = [];
    let chars = 0;
    for (const t of fresh) {
      if (cur.length && (chars + t.length > GLOSSARY_MAX_CHARS || cur.length >= GLOSSARY_MAX_TEXTS)) { chunks.push(cur); cur = []; chars = 0; }
      cur.push(t);
      chars += t.length;
    }
    if (cur.length) chunks.push(cur);

    for (const chunk of chunks) {
      if (isCancelledRef.current) throw new Error('Cancelled');
      for (let attempt = 0; ; attempt++) {
        try {
          const content = await callTranslateApi({ mode: 'glossary', texts: chunk, languages: langs, industry });
          const added = mergeDocGlossary(content, langs, chunk);
          console.log(`[Glossary] 收下 ${added} 條，共 ${docTerms.length} 條`, getDocumentGlossary());
          break;
        } catch (err) {
          const plan = attempt < 3 ? retryPlan(err, attempt) : null;
          if (!plan || isCancelledRef.current) {
            console.warn('[Glossary] 整理對照表失敗，照常翻譯：', (err as Error)?.message);
            break;
          }
          await sleep(plan.waitMs);
        }
      }
    }
  };

  // 更新翻譯（舊版輸出）：比對每一組原文＋譯文，回傳哪幾組的中文改過、要重翻。
  // 任何一批比對失敗就回傳 null（不知道哪裡改過，畫面會提醒，不會亂改）。
  const checkPairs = async (pairs: { source: string; translation: string }[], industry: string): Promise<boolean[] | null> => {
    const result = pairs.map(() => false);
    const items = pairs.map((p, idx) => ({ idx, source: p.source, translation: p.translation }));
    for (const chunk of chunkForReview(items)) {
      if (isCancelledRef.current) throw new Error('Cancelled');
      let content = '';
      for (let attempt = 0; ; attempt++) {
        try {
          content = await callTranslateApi({ mode: 'match', items: chunk.map(it => ({ source: it.source, translation: it.translation })), industry });
          break;
        } catch (err) {
          const plan = attempt < 3 ? retryPlan(err, attempt) : null;
          if (!plan || isCancelledRef.current) {
            console.warn('[Update] 比對失敗：', (err as Error)?.message);
            return null;
          }
          await sleep(plan.waitMs);
        }
      }
      const changed = parseChangedIndices(content);
      if (!changed) return null;
      for (const i of changed) if (i >= 0 && i < chunk.length) result[chunk[i].idx] = true;
    }
    return result;
  };

  // 第二輪校對：對照原文檢查這一批譯文（單一語言），回傳修正後的譯文。
  // 校對失敗（忙線重試後仍失敗、格式不對）就維持原譯文，不讓整份檔案失敗。
  const reviewTranslations = async (
    sources: string[],
    translations: string[],
    lang: string,
    industry: string
  ): Promise<string[]> => {
    const items = sources
      .map((source, idx) => ({ idx, source, translation: translations[idx] || '' }))
      .filter(it => shouldReview(it.source, it.translation));
    if (items.length === 0) return translations;

    let out = [...translations];
    for (const chunk of chunkForReview(items)) {
      if (isCancelledRef.current) throw new Error('Cancelled');
      let content = '';
      for (let attempt = 0; ; attempt++) {
        try {
          content = await callTranslateApi({
            mode: 'review',
            items: chunk.map(it => ({ source: it.source, translation: it.translation })),
            languages: [lang],
            industry,
            ...docGuideFor(chunk.map(it => it.source), [lang]),
          });
          break;
        } catch (err) {
          const plan = attempt < 3 ? retryPlan(err, attempt) : null;
          if (!plan || isCancelledRef.current) {
            console.warn('[Review] 校對失敗，維持原譯文：', (err as Error)?.message);
            content = '';
            break;
          }
          await sleep(plan.waitMs);
        }
      }
      if (!content) continue;
      const fixes = parseReviewFixes(content);
      if (fixes.length === 0) continue;
      const { translations: fixed, applied } = applyReviewFixes(
        chunk.map(it => it.source),
        chunk.map(it => out[it.idx] || ''),
        fixes,
        lang
      );
      chunk.forEach((it, k) => { out[it.idx] = fixed[k]; });
      if (applied.length) {
        console.log(`[Review] ${lang} 校對修正 ${applied.length} 處`, applied);
        reportReviewFixes(applied);
      }
    }
    return out;
  };

  // 把一批文字拆成兩半分別翻，再接回來（順序不變）
  const splitAndTranslate = async (
    texts: string[],
    targetLangs: string[],
    industry: string,
    qualityRetryCount: number
  ): Promise<Record<string, string>[]> => {
    const mid = Math.ceil(texts.length / 2);
    const [head, tail] = await Promise.all([
      translateBatch(texts.slice(0, mid), targetLangs, industry, 0, qualityRetryCount),
      translateBatch(texts.slice(mid), targetLangs, industry, 0, qualityRetryCount),
    ]);
    return [...head, ...tail];
  };

  const translateBatch = async (
    texts: string[],
    targetLangs: string[],
    industry: string,
    retryCount = 0,
    qualityRetryCount = 0
  ): Promise<Record<string, string>[]> => {
    if (texts.length === 0 || targetLangs.length === 0) return texts.map(() => ({}));

    // 一次只翻一種語言：多種語言放在同一個請求裡，模型偶爾會把別的語言混進來
    // （例如印尼文裡夾泰文）。各語言同時送出，所以總時間差不多。
    if (targetLangs.length > 1) {
      const perLang = await Promise.all(
        targetLangs.map(lang => translateBatch(texts, [lang], industry, retryCount, qualityRetryCount))
      );
      return texts.map((_, i) =>
        Object.fromEntries(targetLangs.map((lang, k) => [lang, perLang[k][i]?.[lang] ?? ''])) as Record<string, string>
      );
    }

    try {
      // 翻譯指令由後端組：functions/_lib/prompt.ts
      const resultText = await callTranslateApi({ texts, languages: targetLangs, industry, ...docGuideFor(texts, targetLangs) });

      // Extremely robust JSON extraction: find the first { and the last }
      // This bypasses any markdown blocks (```json) or conversational chatter entirely.
      let cleanJson = resultText;
      const firstBrace = cleanJson.indexOf('{');
      const lastBrace = cleanJson.lastIndexOf('}');
      if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
        cleanJson = cleanJson.substring(firstBrace, lastBrace + 1);
      }

      let parsed;
      try {
        parsed = JSON.parse(cleanJson);
      } catch (e) {
        console.error('JSON Parse Error. Raw text:', resultText);
        try {
          const repairedJson = jsonrepair(cleanJson);
          parsed = JSON.parse(repairedJson);
        } catch (repairError) {
          console.error('JSON Repair Error:', repairError);
          const jsonMatch = resultText.match(/\{[\s\S]*\}/);
          if (jsonMatch) {
            try {
              const repairedMatch = jsonrepair(jsonMatch[0]);
              parsed = JSON.parse(repairedMatch);
            } catch (matchRepairError) {
              throw new Error('無法解析 API 回傳的 JSON 格式');
            }
          } else {
            throw new Error('無法解析 API 回傳的 JSON 格式');
          }
        }
      }

      if (!parsed.translations || !Array.isArray(parsed.translations)) {
        throw new Error('API 回傳格式不正確 (缺少 translations 陣列)');
      }

      if (parsed.translations.length !== texts.length) {
        // 模型偶爾會漏掉（或多回）一筆，整批重送通常還是會漏在同一個地方。
        // 改成拆成兩半分別翻，拆到最後一筆時就不可能對不齊。
        if (texts.length > 1) {
          console.warn(
            `[Translation] 回傳筆數不一致：要求 ${texts.length} 筆、收到 ${parsed.translations.length} 筆，改成拆半重翻`
          );
          return await splitAndTranslate(texts, targetLangs, industry, qualityRetryCount);
        }
        throw new Error(
          `API 回傳筆數不一致：要求 ${texts.length} 筆，實際收到 ${parsed.translations.length} 筆`
        );
      }

      console.log('=== API RAW JSON OUTPUT ===');
      console.log(JSON.stringify(parsed.translations, null, 2));
      console.log('===========================');

      const normalizedTranslations = parsed.translations.map((item: any, index: number) => {
        const newItem: Record<string, string> = {};
        targetLangs.forEach(lang => {
          let value = '';

          if (item[lang]) {
            value = item[lang];
          } else {
            const keys = Object.keys(item);
            const fuzzyKey = keys.find(k => k.toLowerCase().includes(lang.toLowerCase()) || lang.toLowerCase().includes(k.toLowerCase()));
            if (fuzzyKey) {
              value = item[fuzzyKey];
            } else if (keys.length === 1 && targetLangs.length === 1) {
              value = item[keys[0]];   // 原本是 item[keys]，把陣列當成 key 用
            }
          }

          const sourceText = texts[index] || '';
          newItem[lang] = repairTranslationTags(sourceText, value || '');
        });
        return newItem;
      });

      // 中文殘留、混到別的語言、空白譯文：只重翻有問題的段落（只翻這一種語言），最多兩次。
      const MAX_QUALITY_RETRIES = 2;
      if (qualityRetryCount < MAX_QUALITY_RETRIES) {
        for (const lang of targetLangs) {
          const badIndices = normalizedTranslations
            .map((item, index) =>
              translationNeedsQualityRetry(texts[index] || '', item[lang] || '', lang)
                ? index
                : -1
            )
            .filter(index => index >= 0);

          if (badIndices.length === 0) continue;

          console.warn(
            `[Translation QA] ${lang} 有 ${badIndices.length} 段不完整，進行第 ${qualityRetryCount + 1} 次重翻：`,
            badIndices
          );

          const retried = await translateBatch(
            badIndices.map(index => texts[index]),
            [lang],
            industry,
            0,
            qualityRetryCount + 1
          );

          badIndices.forEach((originalIndex, retryIndex) => {
            const retryValue = retried[retryIndex]?.[lang];
            if (retryValue) normalizedTranslations[originalIndex][lang] = retryValue;
          });
        }
      }

      // 翻完再校對（畫面上可以關掉）：只在最外層做，重翻用的內層呼叫不重複校對
      if (reviewEnabled && qualityRetryCount === 0) {
        for (const lang of targetLangs) {
          const reviewed = await reviewTranslations(
            texts,
            normalizedTranslations.map(item => item[lang] || ''),
            lang,
            industry
          );
          reviewed.forEach((value, index) => { normalizedTranslations[index][lang] = value; });
        }
      }

      // 人名第一次出現的那一段，譯名後面附上原文中文（只在最外層做一次）
      if (qualityRetryCount === 0 && docTerms.length) {
        for (const lang of targetLangs) {
          const annotated = annotateFirstMentions(texts, normalizedTranslations.map(item => item[lang] || ''), lang);
          annotated.forEach((value, index) => { normalizedTranslations[index][lang] = value; });
        }
      }

      // 兩次重翻之後還是沒過的段落：保留現有內容（空白就退回原文），
      // 並記錄下來讓畫面提示，不再整份中斷。
      const unresolved: QualityIssue[] = [];
      normalizedTranslations.forEach((item, index) => {
        const sourceText = texts[index] || '';
        targetLangs.forEach(lang => {
          if (translationNeedsQualityRetry(sourceText, item[lang] || '', lang)) {
            if (!stripAllTags(item[lang] || '').trim()) {
              item[lang] = sourceText;
            }
            unresolved.push({ lang, source: stripAllTags(sourceText).trim().slice(0, 60) });
          }
        });
      });

      if (unresolved.length > 0) {
        console.warn('[Translation QA] 以下段落品質檢查未通過，已保留現有內容：', unresolved);
        reportQualityIssues(unresolved);
      }

      return normalizedTranslations;
    } catch (err: any) {
      const isJsonError = err?.message?.includes('無法解析 API 回傳的 JSON 格式') || err?.message?.includes('API 回傳格式不正確') || err?.message?.includes('API 回傳筆數不一致') || err?.message?.includes('翻譯回傳筆數不一致') || err?.message?.includes('Invalid JSON from server');
      const isAuthError = err?.message?.includes('Authentication') || err?.message?.includes('API key') || err?.message?.includes('401') || err?.message?.includes('配置');

      // 這一批字數超過後端單次上限：拆半再送
      if (err?.message?.includes('過長') && texts.length > 1) {
        return await splitAndTranslate(texts, targetLangs, industry, qualityRetryCount);
      }

      // 每日上限、服務商額度用完：直接讓使用者看到原因，不要白等
      const plan = retryPlan(err, retryCount);
      if (plan) {
        if (isCancelledRef.current) throw new Error('Cancelled');
        console.warn(`Translate API ${plan.reason}. Waiting ${Math.round(plan.waitMs / 1000)}s... (Attempt ${retryCount + 1})`);
        await sleep(plan.waitMs);
        return translateBatch(texts, targetLangs, industry, retryCount + 1, qualityRetryCount);
      }

      if (isJsonError) {
        // 結構不完整時，先拆半再試一次；真的只剩一筆還是壞的，
        // 就保留原文並列入「建議人工確認」，不要讓整份檔案直接失敗。
        if (texts.length > 1) {
          console.warn('[Translation] 結構持續異常，改成拆半重翻');
          return await splitAndTranslate(texts, targetLangs, industry, qualityRetryCount);
        }
        console.warn('[Translation] 單筆結構持續異常，保留原文：', texts[0]);
        reportQualityIssues(
          targetLangs.map(lang => ({
            lang,
            source: stripAllTags(texts[0] || '').trim().slice(0, 60),
          }))
        );
        return [Object.fromEntries(targetLangs.map(lang => [lang, texts[0] || ''])) as Record<string, string>];
      }

      if (isAuthError) {
        throw new Error(err.message || '翻譯服務金鑰驗證失敗，請檢查設定是否正確。');
      }

      console.error(`Batch translation error:`, err);
      throw err instanceof Error ? err : new Error(err?.message || '翻譯服務發生未知錯誤');
    }
  };

  const cancelTranslation = () => {
    isCancelledRef.current = true;
    setStatus('idle');
    setStatusMessage('翻譯已取消');
    setProgress(0);
    setFileProgress({});
  };

  // The actual processing functions (processDocx, processExcel, processPdf, processPptx)
  // will be defined here or imported.
  // For brevity, I'll export an object that contains the state and functions.

  // 文件處理程式（documentProcessors.ts）開始翻譯前會呼叫 translateBatch.prepareDocument 整理對照表
  const translateBatchWithGlossary = Object.assign(translateBatch, { prepareDocument, checkPairs });

  return {
    status,
    setStatus,
    statusMessage,
    setStatusMessage,
    progress,
    setProgress,
    fileProgress,
    setFileProgress,
    error,
    setError,
    isCancelledRef,
    saveToFirestore,
    translateBatch: translateBatchWithGlossary,
    cancelTranslation,
    qualityIssues,
    clearQualityIssues,
    reviewFixes,
    reviewCount,
    clearReviewFixes
  };
};
