// 放進檔案時先檢查：打得開嗎？算出檔案指紋（SHA-256）和大約要翻幾個字。
//
// - 打不開的檔案（壞掉、副檔名改過、PDF 有密碼）當場擋下，不會等到按「開始翻譯」扣完額度才失敗。
// - 檔案指紋送給後端（/api/jobs）：同一份檔案 12 小時內重試沿用同一張工作單，不再扣額度。
// - 字數是估計值，給後端先擋掉太大的免費試用檔案（真正的上限後端每次呼叫都會再算）。
import JSZip from 'jszip';
import { planDocxUpdate, type DocxUpdatePlan } from './docxUpdate';
import { parsePptxStoreXml, planTextsUpdate, pptxParagraphText, PPTX_STORE_NS, storeFromEntries, XLSX_STORE_SHEET } from './updatePlan';

export type Preflight =
  | { ok: true; hash: string; chars: number; update?: DocxUpdatePlan }
  | { ok: false; message: string };

// 掃描的 PDF 頁面沒有文字層，要靠 OCR；用這個字數估計一頁
export const SCANNED_PAGE_CHARS = 800;

const KIND: Record<string, string> = { docx: 'Word', xlsx: 'Excel', pptx: 'PowerPoint', pdf: 'PDF' };
const REQUIRED_PART: Record<string, string> = {
  docx: 'word/document.xml',
  xlsx: 'xl/workbook.xml',
  pptx: 'ppt/presentation.xml',
};
// 要翻譯的文字在哪些 XML 檔、哪個標籤裡
const TEXT_PARTS: Record<string, { file: RegExp; tag: RegExp }> = {
  docx: { file: /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/, tag: /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g },
  xlsx: { file: /^xl\/(sharedStrings\.xml|worksheets\/[^/]+\.xml)$/, tag: /<t(?:\s[^>]*)?>([^<]*)<\/t>/g },
  pptx: { file: /^ppt\/slides\/slide\d+\.xml$/, tag: /<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g },
};

const extOf = (name: string) => name.split('.').pop()?.toLowerCase() || '';

const brokenMessage = (name: string, ext: string) =>
  ext === 'pdf'
    ? `「${name}」打不開，可能已損壞或設有密碼。請確認用電腦打得開，再重新放進來。`
    : `「${name}」打不開，可能已損壞，或不是真的 ${KIND[ext] || ''} 檔。請用 Office 重新存檔後再放進來。`;

export async function sha256Hex(data: ArrayBuffer): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', data);
  return [...new Uint8Array(digest)].map(b => b.toString(16).padStart(2, '0')).join('');
}

const decodeXml = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
  .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
  .replace(/&amp;/g, '&');

// 一段 XML 裡要翻的字數（不算空白）
export function xmlTextChars(xml: string, tag: RegExp): number {
  let n = 0;
  for (const m of xml.matchAll(tag)) n += decodeXml(m[1]).replace(/\s+/g, '').length;
  return n;
}

async function inspectOffice(data: ArrayBuffer, ext: string): Promise<{ chars: number; update?: DocxUpdatePlan } | null> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    return null;
  }
  if (!zip.file(REQUIRED_PART[ext])) return null;
  const { file, tag } = TEXT_PARTS[ext];
  let chars = 0;
  let update: DocxUpdatePlan | undefined;
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !file.test(entry.name)) continue;
    const xml = await entry.async('string');
    chars += xmlTextChars(xml, tag);
    // 移件翻翻過的 Word（客戶改了中文再上傳）：算出要重翻的字數
    if (ext === 'docx' && entry.name === 'word/document.xml') update = planDocxUpdate(xml) ?? undefined;
  }
  // 移件翻翻過的 Excel、簡報：一樣先算出要重翻的字數（src/utils/updatePlan.ts）
  if (ext === 'xlsx') update = await planXlsxFile(zip);
  if (ext === 'pptx') update = await planPptxFile(zip);
  return { chars, ...(update ? { update } : {}) };
}

const readZipText = async (zip: JSZip, name: string) => (zip.file(name) ? await zip.file(name)!.async('string') : null);

// Excel：共用字串表裡每一筆就是一格的文字；紀錄在隱藏的「_YCT」工作表
async function planXlsxFile(zip: JSZip): Promise<DocxUpdatePlan | undefined> {
  const shared = await readZipText(zip, 'xl/sharedStrings.xml');
  const strings = shared
    ? [...shared.matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => [...m[1].matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(t => decodeXml(t[1])).join(''))
    : [];
  const inline = [];
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/^xl\/worksheets\/[^/]+\.xml$/.test(entry.name)) continue;
    const xml = await entry.async('string');
    for (const m of xml.matchAll(/<is>([\s\S]*?)<\/is>/g)) inline.push([...m[1].matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(t => decodeXml(t[1])).join(''));
  }
  // 找紀錄表
  let entries: [string, string][] = [];
  const book = await readZipText(zip, 'xl/workbook.xml');
  const rels = await readZipText(zip, 'xl/_rels/workbook.xml.rels');
  const sheet = book?.match(new RegExp(`<sheet\\b[^>]*name="${XLSX_STORE_SHEET}"[^>]*/>`))?.[0];
  const rid = sheet?.match(/r:id="([^"]+)"/)?.[1];
  const target = rid && rels?.match(new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*/>`))?.[0]?.match(/Target="([^"]+)"/)?.[1];
  if (target) {
    const path = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
    const xml = await readZipText(zip, path);
    if (xml) {
      const cellText = (c: string) => {
        const v = c.match(/<v>([^<]*)<\/v>/)?.[1];
        if (/t="s"/.test(c) && v !== undefined) return strings[Number(v)] ?? '';
        const is = c.match(/<is>([\s\S]*?)<\/is>/)?.[1];
        if (is) return [...is.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(t => decodeXml(t[1])).join('');
        return v !== undefined ? decodeXml(v) : '';
      };
      for (const row of xml.matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)) {
        const cells = [...row[1].matchAll(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)].map(c => c[0]);
        const a = cells.find(c => /r="A\d+"/.test(c));
        const b = cells.find(c => /r="B\d+"/.test(c));
        if (a && b) entries.push([cellText(a), cellText(b)]);
      }
    }
  }
  const plan = planTextsUpdate([...strings, ...inline], entries.length ? storeFromEntries(entries) : null);
  return plan ? { marked: plan.marked, changedChars: plan.changedChars, checkChars: plan.checkChars } : undefined;
}

// 簡報：每一段的文字；紀錄在自訂 XML 部件
async function planPptxFile(zip: JSZip): Promise<DocxUpdatePlan | undefined> {
  const texts: string[] = [];
  let entries: [string, string][] = [];
  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
    if (/^customXml\/item\d+\.xml$/.test(entry.name)) {
      const xml = await entry.async('string');
      if (xml.includes(PPTX_STORE_NS)) entries = parsePptxStoreXml(xml);
      continue;
    }
    if (!/^ppt\/(slides\/slide\d+|notesSlides\/notesSlide\d+|diagrams\/data\d+|charts\/chart\d+)\.xml$/.test(entry.name)) continue;
    const xml = await entry.async('string');
    for (const p of xml.match(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g) || []) {
      const t = pptxParagraphText(p).text;
      if (t.trim()) texts.push(t);
    }
  }
  const plan = planTextsUpdate(texts, entries.length ? storeFromEntries(entries) : null);
  return plan ? { marked: plan.marked, changedChars: plan.changedChars, checkChars: plan.checkChars } : undefined;
}

// PDF 用 pdf.js 讀（可換成假的，給測試用）
export interface PdfLike {
  numPages: number;
  getPage(n: number): Promise<{ getTextContent(): Promise<{ items: Array<{ str?: string }> }> }>;
}
export type PdfLoader = (data: ArrayBuffer) => Promise<PdfLike>;

const defaultPdfLoader: PdfLoader = async (data) => {
  const pdfjsLib = await import('pdfjs-dist');
  pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/build/pdf.worker.min.mjs`;
  return pdfjsLib.getDocument({
    data,
    cMapUrl: `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/cmaps/`,
    cMapPacked: true,
    standardFontDataUrl: `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/standard_fonts/`,
  }).promise as unknown as Promise<PdfLike>;
};

async function inspectPdf(data: ArrayBuffer, loadPdf: PdfLoader): Promise<number | null> {
  const head = new TextDecoder('latin1').decode(new Uint8Array(data, 0, Math.min(1024, data.byteLength)));
  if (!head.includes('%PDF-')) return null;
  try {
    const pdf = await loadPdf(data.slice(0));   // pdf.js 會拿走 ArrayBuffer，給它一份複本
    let chars = 0;
    for (let i = 1; i <= pdf.numPages; i++) {
      const content = await (await pdf.getPage(i)).getTextContent();
      const n = content.items.reduce((sum, it) => sum + String(it.str ?? '').replace(/\s+/g, '').length, 0);
      chars += n >= 30 ? n : SCANNED_PAGE_CHARS;   // 幾乎沒有文字層：當成掃描頁，之後要 OCR
    }
    return chars;
  } catch {
    return null;
  }
}

export async function inspectFile(file: File, loadPdf: PdfLoader = defaultPdfLoader): Promise<Preflight> {
  const ext = extOf(file.name);
  let data: ArrayBuffer;
  try {
    data = await file.arrayBuffer();
  } catch {
    return { ok: false, message: `「${file.name}」讀不到，請重新選一次檔案。` };
  }
  if (!data.byteLength) return { ok: false, message: `「${file.name}」是空的檔案。` };

  let info: { chars: number; update?: DocxUpdatePlan } | null;
  if (ext === 'pdf') { const n = await inspectPdf(data, loadPdf); info = n === null ? null : { chars: n }; }
  else if (REQUIRED_PART[ext]) info = await inspectOffice(data, ext);
  else return { ok: false, message: `「${file.name}」的格式不支援。` };

  if (info === null) return { ok: false, message: brokenMessage(file.name, ext) };
  return { ok: true, hash: await sha256Hex(data), ...info };
}
