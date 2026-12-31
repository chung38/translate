// ─────────────────────────────────────────────────────────────
// 掃描檔／海報的 OCR 整理（沒有文字層的 PDF 頁面）
//
// 為什麼需要：彩色海報（大標題有外框、色塊底、插圖）只跑一次 Tesseract，
// 常常整塊漏掉（例：藍底的第 3 點、提醒框裡的內文），或一行裡混進圖形雜訊，
// 整行信心被拉低而被丟掉（例：大標題旁邊的大聲公圖示）。
// 這裡做的事：
//   1. 同一頁用幾種不同的方式辨識（不同解析度、不同版面模式、只看綠色通道讓紅字變黑），
//      每種方式的結果都當成「候選行」
//   2. 每一行把頭尾的雜訊字（信心低的符號、單一字母）切掉，再判斷能不能用
//   3. 同一個位置有好幾個候選時，留信心高、字數多的那一個
//   4. 用頁面圖片把每一行的框縮到「真的有字的地方」（Tesseract 的框常常把底線、圖示也包進去，
//      字級就會算得太大，譯文超出範圍、壓到下一行）
//   5. 譯文可以往右、往下延伸的範圍，只到「跟底色一樣的空白處」為止，不會寫到插圖、底線上
//
// 座標一律用「左上角為原點、往下為正」的 pt。這個檔案不碰 DOM，方便寫測試。
// ─────────────────────────────────────────────────────────────

import type { Box, GridLines, LayoutBlock } from './pdfLayout';

/** 每一頁跑的辨識方式（順序不影響結果，都會一起比較） */
export interface OcrPass {
  /** 相對於 PDF pt 的解析度倍率 */
  scale: number;
  /** Tesseract 版面模式：3 = 自動分析版面（文件），11 = 稀疏文字（海報、圖卡） */
  psm: '3' | '6' | '7' | '11';
  /** 'green' = 只用綠色通道（紅字、橘字會變成深色，比較好認） */
  channel: 'rgb' | 'green';
}

export const OCR_PASSES: OcrPass[] = [
  { scale: 2.5, psm: '3', channel: 'rgb' },
  { scale: 2.5, psm: '11', channel: 'rgb' },
  { scale: 1.5, psm: '3', channel: 'rgb' },
  { scale: 1.5, psm: '3', channel: 'green' },
];

/** 把認到的字塗白之後再認一次（補漏掉的行）：稀疏文字模式，用最高解析度 */
export const OCR_RESIDUAL_PASS = (scale: number): OcrPass => ({ scale, psm: '11', channel: 'rgb' });

export const OCR_RULES = {
  /** 低於這個信心的行不要（多半是圖形雜訊） */
  minConfidence: 55,
  /** 頭尾的字信心低於這個就當雜訊切掉 */
  edgeWordConfidence: 60,
  /** 太短的行不要（單一符號多半是雜訊） */
  minChars: 2,
  /** 同一行中字距超過頁寬的幾成就視為另一欄，切開來 */
  columnGapRatio: 0.06,
  /** 兩個候選重疊超過小的那個的幾成，就算同一行，只留一個 */
  overlapRatio: 0.3,
  /** 跟底色差多少算「有東西」（0～255，每個顏色通道） */
  inkThreshold: 60,
};

const CJK_RE = /[\u3400-\u9fff\uf900-\ufaff]/;
const THAI_RE = /[\u0e00-\u0e7f]/;
const MEANINGFUL_RE = /[\u3400-\u9fff\uf900-\ufaff\u0e00-\u0e7fA-Za-z0-9]/g;
const PUNCT_RE = /^[!！?？,，.。:：;；、]+$/;

const visible = (s: string) => s.replace(/\s/g, '');

/**
 * OCR 常常把線條、圖示辨識成「( / oN / A > / WY」或「一一一一一」這種碎片。
 * 只留下「看得懂的字元佔多數」而且信心夠高的行。
 */
export function isUsableOcrText(text: string, confidence: number): boolean {
  const clean = (text || '').trim();
  const vis = visible(clean);
  if (vis.length < OCR_RULES.minChars) return false;
  if (confidence < OCR_RULES.minConfidence) return false;

  const meaningful = (clean.match(MEANINGFUL_RE) || []).length;
  if (meaningful / (vis.length || 1) < 0.6) return false;

  // 沒有中文／泰文時，至少要有一個 3 個字母以上的字或 3 位以上數字，
  // 否則像「ZZ 7」「A >」「| ve」這種圖形碎片會被當成文字
  if (!CJK_RE.test(clean) && !THAI_RE.test(clean) && !/[A-Za-z]{3,}/.test(clean) && !/\d{3,}/.test(clean)) {
    return false;
  }

  // 同一個字重複一大串（虛線框被認成「一一一一一」、窗戶被認成「圖還圖」）
  if (vis.length >= 3) {
    const freq = new Map<string, number>();
    for (const ch of vis) freq.set(ch, (freq.get(ch) || 0) + 1);
    const top = Math.max(...freq.values());
    if (top >= 2 && top / vis.length >= 0.5) return false;
  }
  return true;
}

// 把 OCR 的幾個字合併成一段文字：中文字之間不要補空白，英數字之間才要
const CJK_EDGE_RE = /[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]/;
export const joinOcrWords = (words: { text: string }[]) =>
  words.reduce((acc: string, word, index: number) => {
    const text = word.text || '';
    if (index === 0) return text;
    const needSpace = !CJK_EDGE_RE.test(acc.slice(-1)) && !CJK_EDGE_RE.test(text.charAt(0));
    return acc + (needSpace ? ' ' : '') + text;
  }, '');

export interface OcrWord { text: string; confidence: number; box: Box }
export interface OcrLine { words: OcrWord[]; confidence: number; box: Box; text?: string }
export interface OcrCandidate { text: string; confidence: number; box: Box }

const unionBox = (boxes: Box[]): Box => ({
  left: Math.min(...boxes.map(b => b.left)),
  top: Math.min(...boxes.map(b => b.top)),
  right: Math.max(...boxes.map(b => b.right)),
  bottom: Math.max(...boxes.map(b => b.bottom)),
});

/**
 * 一行的框：左右用所有字的範圍；上下用每個字上緣、下緣的中位數（依字數加權）。
 * Tesseract 常把底線、旁邊的圖示算進某一兩個字的框，直接取聯集整行就會高一大截。
 */
function lineBox(words: OcrWord[]): Box {
  // 偶數個時取「比較緊」的那一個中位數（上緣取偏下、下緣取偏上）；真的少算了，後面量字框時會補回來
  const weighted = (pick: (w: OcrWord) => number, upper: boolean) => {
    const list: number[] = [];
    for (const w of words) {
      const n = Math.max(1, visible(w.text).length);
      for (let k = 0; k < n; k++) list.push(pick(w));
    }
    list.sort((a, b) => a - b);
    return list[upper ? Math.floor(list.length / 2) : Math.floor((list.length - 1) / 2)];
  };
  const top = weighted(w => w.box.top, true);
  const bottom = weighted(w => w.box.bottom, false);
  return {
    left: Math.min(...words.map(w => w.box.left)),
    right: Math.max(...words.map(w => w.box.right)),
    top,
    bottom: bottom > top ? bottom : Math.max(...words.map(w => w.box.bottom)),
  };
}

/** 頭尾的雜訊字：信心低，或不是中文／泰文、也不是 2 個字母以上的英文或數字（標點例外） */
const isEdgeJunk = (w: OcrWord) => {
  const t = visible(w.text);
  if (!t) return true;
  if (w.confidence < OCR_RULES.edgeWordConfidence) return true;
  if (PUNCT_RE.test(t)) return false;
  if (CJK_RE.test(t) || THAI_RE.test(t)) return false;
  return !/[A-Za-z]{2,}|\d{2,}/.test(t);
};

/**
 * 一行 OCR 結果 → 可以用的候選（可能 0 個、也可能因為中間空太大切成好幾個）。
 * 座標要先換算成 pt。
 */
export function ocrLineCandidates(line: OcrLine, pageW: number): OcrCandidate[] {
  const words = (line.words || []).filter(w => visible(w.text || ''));
  if (!words.length) {
    const text = (line.text || '').replace(/\s+/g, ' ').trim();
    return isUsableOcrText(text, line.confidence) ? [{ text, confidence: line.confidence, box: line.box }] : [];
  }
  // 投影片常常左右兩欄在同一個水平線上，OCR 會併成一行。字距太大就切開。
  const columnGap = pageW * OCR_RULES.columnGapRatio;
  const parts: OcrWord[][] = [[words[0]]];
  for (let i = 1; i < words.length; i++) {
    if (words[i].box.left - words[i - 1].box.right > columnGap) parts.push([words[i]]);
    else parts[parts.length - 1].push(words[i]);
  }
  const out: OcrCandidate[] = [];
  for (let part of parts) {
    while (part.length && isEdgeJunk(part[0])) part = part.slice(1);
    while (part.length && isEdgeJunk(part[part.length - 1])) part = part.slice(0, -1);
    if (!part.length) continue;
    // 「|」幾乎都是框線、欄線被認成字
    const text = joinOcrWords(part).replace(/[|｜]/g, ' ').replace(/\s+/g, ' ').trim();
    // 信心：依字數加權（長的字比一個標點重要）
    let sum = 0, n = 0;
    for (const w of part) {
      const len = Math.max(1, visible(w.text).length);
      sum += w.confidence * len;
      n += len;
    }
    const confidence = n ? sum / n : 0;
    if (!isUsableOcrText(text, confidence)) continue;
    out.push({ text, confidence, box: lineBox(part) });
  }
  return out;
}

const area = (b: Box) => Math.max(0, b.right - b.left) * Math.max(0, b.bottom - b.top);
const overlapArea = (a: Box, b: Box) =>
  Math.max(0, Math.min(a.right, b.right) - Math.max(a.left, b.left)) *
  Math.max(0, Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top));

/** 候選的分數：信心高、看得懂的字多的優先 */
const scoreOf = (c: OcrCandidate) => {
  const chars = (c.text.match(MEANINGFUL_RE) || []).length;
  return c.confidence * Math.sqrt(Math.max(1, chars));
};

const meaningfulChars = (t: string) => t.match(MEANINGFUL_RE) || [];

/**
 * 兩個候選是不是「同一行字」：框重疊得夠多，而且是同一行（上下重疊一半以上）或字差不多。
 * 只看框重疊會出事：某一種辨識方式把兩行字框成一大塊，下面那一行（例：「遭受處罰」）
 * 就被當成重複而丟掉，譯文頁上留下沒翻、也沒擦掉的中文。
 */
/** 補認出來的字如果跟已經有的行重疊（塗白的邊緣殘字），就不要 */
export function overlapsLine(kept: OcrCandidate, extra: OcrCandidate): boolean {
  const ov = overlapArea(kept.box, extra.box);
  return ov > 0 && ov / Math.max(1e-6, area(extra.box)) > 0.2;
}

function sameSpot(a: OcrCandidate, b: OcrCandidate): boolean {
  const ov = overlapArea(a.box, b.box);
  if (!(ov > 0 && ov / Math.max(1e-6, Math.min(area(a.box), area(b.box))) > OCR_RULES.overlapRatio)) return false;
  const ha = a.box.bottom - a.box.top, hb = b.box.bottom - b.box.top;
  const vOverlap = Math.min(a.box.bottom, b.box.bottom) - Math.max(a.box.top, b.box.top);
  if (vOverlap >= Math.min(ha, hb) * 0.5 && Math.abs(ha - hb) < Math.max(ha, hb) * 0.6) return true;
  // 高度差很多（一個框包了兩行）：字大部分一樣才算同一行
  const [small, big] = meaningfulChars(a.text).length <= meaningfulChars(b.text).length ? [a, b] : [b, a];
  const bigChars = new Set(meaningfulChars(big.text));
  const sc = meaningfulChars(small.text);
  return sc.length > 0 && sc.filter(ch => bigChars.has(ch)).length / sc.length >= 0.6;
}

/**
 * 好幾種辨識方式的候選合在一起：同一個位置只留分數最高的一個。
 * 回傳時由上往下、由左往右排好。
 */
export function pickOcrLines(candidates: OcrCandidate[]): OcrCandidate[] {
  const sorted = [...candidates].sort((a, b) => scoreOf(b) - scoreOf(a));
  const kept: OcrCandidate[] = [];
  const dropped: { c: OcrCandidate; by: OcrCandidate }[] = [];
  for (const c of sorted) {
    const by = kept.find(k => sameSpot(k, c));
    if (by) dropped.push({ c, by });
    else kept.push({ ...c, box: { ...c.box } });
  }

  // 同一行另一種辨識方式認出比較長的（例：一個認成「外籍朋友請」、另一個認成「外和朋友請注意」）：
  // 至少多一個字寬、信心也還可以 → 用長的那個，免得後面幾個字沒翻、也沒蓋掉。
  // 信心不夠就只把框放寬，原文至少會被蓋掉。
  for (const { c, by } of dropped) {
    const k = kept.find(x => x === by || (x.text === by.text && x.box.top === by.box.top));
    if (!k) continue;
    const h = Math.min(k.box.bottom - k.box.top, c.box.bottom - c.box.top);
    const vOverlap = Math.min(k.box.bottom, c.box.bottom) - Math.max(k.box.top, c.box.top);
    if (h <= 0 || vOverlap < h * 0.5) continue;
    const extra = Math.max(0, k.box.left - c.box.left) + Math.max(0, c.box.right - k.box.right);
    if (extra < h * 0.8) continue;
    const kChars = (k.text.match(MEANINGFUL_RE) || []).length;
    const cChars = (c.text.match(MEANINGFUL_RE) || []).length;
    if (cChars > kChars && c.confidence >= OCR_RULES.minConfidence + 10) {
      k.text = c.text;
      k.confidence = c.confidence;
    }
    k.box.left = Math.min(k.box.left, c.box.left);
    k.box.right = Math.max(k.box.right, c.box.right);
  }
  return kept.sort((a, b) => a.box.top - b.box.top || a.box.left - b.box.left);
}

/** 單獨再認一條漏掉的字：Tesseract「單行」模式 */
export const OCR_BAND_PASS = {
  psms: ['7', '6'] as ('6' | '7')[],
  minConfidence: 60, recheckConfidence: 60, junkConfidence: 78, sureConfidence: 88,
  /** 擦完再認一次還認得出來的中文：信心要這麼高才補（太低的多半是擦過的痕跡） */
  leftoverConfidence: 70,
  /** 切出來的字縮放到這幾種字高各認一次 */
  textHeights: [24, 32, 48],
};

/** 比對兩次辨識結果用：只留看得懂的字（中文、泰文、英文字母、數字），英文不分大小寫 */
export const readingKey = (t: string) => (t.match(MEANINGFUL_RE) || []).join('').toLowerCase();

/**
 * 找「認到的行旁邊還有字、卻沒有任何一行蓋到」的地方（像素座標）。
 * 段落第二行常常整行被每一種辨識方式漏掉（例：第 3 點的「遭受處罰」），
 * 譯文頁上就留著沒翻、也沒擦掉的中文。這裡直接看圖：每一行的正下方（和正上方）
 * 同一個左右範圍內，如果有一條高度跟字差不多的深色筆畫，就是漏掉的那一行。
 * rgba 是已經把認到的行塗白的圖。
 */
export function missedTextBands(rgba: Pixels, W: number, H: number, lines: Box[]): Box[] {
  const found: Box[] = [];
  const covered = (b: Box) => lines.some(l => overlapArea(l, b) > area(b) * 0.3)
    || found.some(f => overlapArea(f, b) > Math.min(area(f), area(b)) * 0.3);
  for (const l of lines) {
    const lh = l.bottom - l.top;
    if (lh < 8) continue;
    for (const dir of [1, -1] as const) {
      const x0 = Math.max(0, Math.floor(l.left - lh * 0.2));
      const x1 = Math.min(W - 1, Math.ceil(l.right));
      const y0 = Math.max(0, Math.floor(dir > 0 ? l.bottom + lh * 0.1 : l.top - lh * 2));
      const y1 = Math.min(H - 1, Math.ceil(dir > 0 ? l.bottom + lh * 2 : l.top - lh * 0.1));
      if (x1 - x0 < lh * 2 || y1 - y0 < lh * 0.8) continue;
      // 這一帶的底色：各通道中位數
      const rs: number[] = [], gs: number[] = [], bs: number[] = [];
      const step = Math.max(1, Math.floor(Math.sqrt(((x1 - x0) * (y1 - y0)) / 3000)));
      for (let y = y0; y <= y1; y += step) for (let x = x0; x <= x1; x += step) {
        const i = (y * W + x) * 4;
        rs.push(rgba[i]); gs.push(rgba[i + 1]); bs.push(rgba[i + 2]);
      }
      const med = (a: number[]) => a.sort((p, q) => p - q)[Math.floor(a.length / 2)];
      const bg = [med(rs), med(gs), med(bs)];
      const bgLuma = 0.299 * bg[0] + 0.587 * bg[1] + 0.114 * bg[2];
      const isInk = (i: number) => {
        const d = Math.max(Math.abs(rgba[i] - bg[0]), Math.abs(rgba[i + 1] - bg[1]), Math.abs(rgba[i + 2] - bg[2]));
        const luma = 0.299 * rgba[i] + 0.587 * rgba[i + 1] + 0.114 * rgba[i + 2];
        return d > OCR_RULES.inkThreshold + 20 && Math.abs(luma - bgLuma) > 70;
      };
      // 一列一列數有幾個筆畫像素，連續有字的列就是一條字
      const minRowInk = Math.max(3, Math.round(lh * 0.15));
      const rowInk: number[] = [];
      for (let y = y0; y <= y1; y++) {
        let n = 0;
        for (let x = x0; x <= x1; x++) if (isInk((y * W + x) * 4)) n++;
        rowInk.push(n);
      }
      let y = 0;
      while (y < rowInk.length) {
        if (rowInk[y] < minRowInk) { y++; continue; }
        let e = y;
        while (e + 1 < rowInk.length && rowInk[e + 1] >= minRowInk) e++;
        const top = y0 + y, bottom = y0 + e + 1, h = bottom - top;
        y = e + 1;
        // 高度要像一行字：太扁是底線、太高是插圖
        if (h < lh * 0.45 || h > lh * 1.8) continue;
        // 碰到這一帶的上下邊緣：可能只截到圖形的一部分
        if (top <= y0 + 1 || bottom >= y1) continue;
        let left = Infinity, right = -Infinity, ink = 0, cols = 0;
        for (let x = x0; x <= x1; x++) {
          let has = false;
          for (let yy = top; yy < bottom; yy++) if (isInk((yy * W + x) * 4)) { has = true; ink++; }
          if (has) { cols++; left = Math.min(left, x); right = Math.max(right, x + 1); }
        }
        const w = right - left;
        if (!(w >= h * 1.5)) continue;
        // 字的筆畫：有字的直行要夠多（不是一兩條線）、框裡不能整塊都是色塊
        const density = ink / (w * h);
        if (cols < w * 0.3 || density < 0.08 || density > 0.6) continue;
        const band = { left, top, right, bottom };
        if (covered(band)) continue;
        found.push(band);
      }
    }
  }
  return found;
}

/**
 * 同一行左右兩邊緊接著還有字、卻沒被認到（例：「貼心提醒」只認到「提醒」、「遭受處罰」只認到「遭受處」）。
 * 回傳那一段字的範圍和它屬於哪一行（像素座標），呼叫的地方把「那一行＋這一段」一起切出來重認。
 * rgba 是已經把認到的行塗白的圖。
 */
export function missedSideBands(rgba: Pixels, W: number, H: number, lines: Box[], orig?: Pixels): { box: Box; line: number; punct?: boolean }[] {
  const found: { box: Box; line: number; punct?: boolean }[] = [];
  lines.forEach((l, li) => {
    const lh = l.bottom - l.top;
    if (lh < 8) return;
    const y0 = Math.max(0, Math.floor(l.top + lh * 0.1)), y1 = Math.min(H - 1, Math.ceil(l.bottom - lh * 0.1));
    // 這一行上下邊緣的底色
    const rs: number[] = [], gs: number[] = [], bs: number[] = [];
    for (let x = Math.max(0, Math.floor(l.left - lh * 3)); x <= Math.min(W - 1, Math.ceil(l.right + lh * 3)); x += 2) {
      for (const y of [Math.floor(l.top - lh * 0.3), Math.ceil(l.bottom + lh * 0.3)]) {
        if (y < 0 || y >= H) continue;
        const i = (y * W + x) * 4;
        rs.push(rgba[i]); gs.push(rgba[i + 1]); bs.push(rgba[i + 2]);
      }
    }
    if (!rs.length) return;
    const med = (a: number[]) => a.sort((p, q) => p - q)[Math.floor(a.length / 2)];
    const bg = [med(rs), med(gs), med(bs)];
    const colInk = (x: number) => {
      let n = 0;
      for (let y = y0; y <= y1; y++) {
        const i = (y * W + x) * 4;
        if (Math.max(Math.abs(rgba[i] - bg[0]), Math.abs(rgba[i + 1] - bg[1]), Math.abs(rgba[i + 2] - bg[2])) > OCR_RULES.inkThreshold + 20) n++;
      }
      return n;
    };
    // 這一行字本身的顏色（原圖上跟底色差很多的像素）：旁邊那一段要是同一種顏色的字才算
    const inkColor = (px: Pixels, bx: Box): number[] | null => {
      const r: number[] = [], g: number[] = [], b: number[] = [];
      const step = Math.max(1, Math.floor(Math.sqrt(((bx.right - bx.left) * (bx.bottom - bx.top)) / 4000)));
      for (let y = Math.max(0, Math.floor(bx.top)); y < Math.min(H, bx.bottom); y += step) {
        for (let x = Math.max(0, Math.floor(bx.left)); x < Math.min(W, bx.right); x += step) {
          const i = (y * W + x) * 4;
          if (Math.max(Math.abs(px[i] - bg[0]), Math.abs(px[i + 1] - bg[1]), Math.abs(px[i + 2] - bg[2])) <= OCR_RULES.inkThreshold + 20) continue;
          r.push(px[i]); g.push(px[i + 1]); b.push(px[i + 2]);
        }
      }
      return r.length >= 8 ? [med(r), med(g), med(b)] : null;
    };
    const lineInk = orig ? inkColor(orig, l) : null;
    for (const dir of [-1, 1] as const) {
      // 從這一行的邊往外走：先碰到的那一團字（中間空白超過 0.8 個字高就停）
      const start = Math.round(dir < 0 ? l.left - 2 : l.right + 2);
      const limit = Math.round(lh * 5);
      let first = -1, last = -1, blank = 0, ink = 0, cols = 0;
      for (let k = 0; k < limit; k++) {
        const x = start + dir * k;
        if (x < 0 || x >= W) break;
        const n = colInk(x);
        if (n >= 2) {
          if (first < 0) { if (k > lh * 0.8) break; first = x; }
          last = x; blank = 0; ink += n; cols++;
        } else if (first >= 0 && ++blank > lh * 0.8) break;
      }
      if (first < 0) continue;
      const left = Math.min(first, last), right = Math.max(first, last) + 1;
      const w = right - left;
      const box = { left, top: l.top, right, bottom: l.bottom };
      if (lines.some((o, oi) => oi !== li && overlapArea(o, box) > area(box) * 0.3)) continue;
      const bandInk = lineInk ? inkColor(rgba, box) : null;
      const sameInk = !!lineInk && !!bandInk && Math.max(...bandInk.map((c, j) => Math.abs(c - lineInk[j]))) <= 80;
      // 窄窄一點、跟字同色：句尾的「！」「：」沒被框進去，譯文頁上會留一個孤零零的驚嘆號 → 一起擦掉
      if (w < lh * 0.5) {
        if (sameInk && w >= lh * 0.08) found.push({ box, line: li, punct: true });
        continue;
      }
      const density = ink / (w * (y1 - y0 + 1));
      // 實心圖示、色塊不算字
      if (density < 0.06 || density > 0.55 || cols < w * 0.3) continue;
      if (lineInk && bandInk && !sameInk) continue;
      found.push({ box, line: li });
    }
  });
  return found;
}

/**
 * 同一行被認成好幾段的（「外籍朋友請」＋「注意！」、「請向監理機關辦理」＋「報廢」）接回一段：
 * 分開送去翻，每一段都只剩半句話，譯文會怪（例：大標題翻成「登記的朋友」）。
 */
/** 一段字主要是哪一種：cjk（中文過半）、latin（英文字母過半）、other */
export function scriptOf(t: string): 'cjk' | 'latin' | 'other' {
  const chars = t.match(MEANINGFUL_RE) || [];
  if (!chars.length) return 'other';
  const cjk = chars.filter(c => CJK_RE.test(c)).length, latin = chars.filter(c => /[A-Za-z]/.test(c)).length;
  return cjk > chars.length * 0.5 ? 'cjk' : latin > chars.length * 0.5 ? 'latin' : 'other';
}

export function mergeLineFragments(picks: OcrCandidate[]): OcrCandidate[] {
  const out = picks.map(c => ({ ...c, box: { ...c.box } }));
  let merged = true;
  while (merged) {
    merged = false;
    out.sort((a, b) => a.box.left - b.box.left);
    outer: for (let i = 0; i < out.length; i++) {
      for (let j = 0; j < out.length; j++) {
        if (i === j) continue;
        const a = out[i], b = out[j];
        if (b.box.left < a.box.left) continue;
        const ha = a.box.bottom - a.box.top, hb = b.box.bottom - b.box.top;
        const h = Math.min(ha, hb);
        if (h <= 0 || Math.max(ha, hb) > h * 1.45) continue;
        const vOverlap = Math.min(a.box.bottom, b.box.bottom) - Math.max(a.box.top, b.box.top);
        if (vOverlap < h * 0.6) continue;
        const gap = b.box.left - a.box.right;
        if (gap < -h * 0.3 || gap > h * 0.9) continue;
        // 一段是中文、另一段大半是英文字母（插圖、標誌被認成「CONTE 崗誠」）：不接
        if (scriptOf(a.text) !== scriptOf(b.text)) continue;
        const cjkJoin = CJK_EDGE_RE.test(a.text.trim().slice(-1)) || CJK_EDGE_RE.test(b.text.trim().slice(0, 1));
        a.text = a.text.trim() + (cjkJoin ? '' : ' ') + b.text.trim();
        a.confidence = Math.min(a.confidence, b.confidence);
        a.box = unionBox([a.box, b.box]);
        out.splice(j, 1);
        merged = true;
        break outer;
      }
    }
  }
  return out.sort((a, b) => a.box.top - b.box.top || a.box.left - b.box.left);
}

/**
 * 一行連同旁邊漏掉的那一段一起重認的幾次結果裡，挑出「包含原本那一行、多出幾個字」而且至少兩次一樣的。
 * maxExtra：旁邊那一段最多放得下幾個字。
 */
export function extendedReading(lineText: string, readings: OcrCandidate[], maxExtra: number): OcrCandidate | null {
  const base = readingKey(lineText);
  if (!base) return null;
  const baseChars = [...base];
  const votes = new Map<string, { n: number; c: OcrCandidate }>();
  for (const r of readings) {
    const key = readingKey(r.text);
    const extra = [...key].length - baseChars.length;
    if (extra < 1 || extra > Math.ceil(maxExtra) + 1) continue;
    // 原本那一行的字要差不多都在
    const pool = [...key];
    // 多出來的字要跟原本那一行同一種字（中文行多出「0」「/」多半是旁邊的圖示、標號）
    const leftover = [...key].filter(ch => !baseChars.includes(ch));
    if (CJK_RE.test(base) && leftover.some(ch => !CJK_RE.test(ch))) continue;
    let hit = 0;
    for (const ch of baseChars) { const k = pool.indexOf(ch); if (k >= 0) { hit++; pool.splice(k, 1); } }
    if (hit < baseChars.length * 0.8) continue;
    const v = votes.get(key);
    if (v) { v.n++; if (r.confidence > v.c.confidence) v.c = r; } else votes.set(key, { n: 1, c: r });
  }
  const best = [...votes.values()].filter(v => v.n >= 2).sort((p, q) => q.n - p.n || q.c.confidence - p.c.confidence)[0];
  return best ? best.c : null;
}

/** 一個候選需不需要再確認：很短（三個字以內），或是中文頁上的一小段英文（常是標誌、插圖認錯） */
export function needsRecheck(c: OcrCandidate, cjkPage: boolean): boolean {
  const chars = (c.text.match(MEANINGFUL_RE) || []).length;
  if (chars <= 3) return true;
  const latinOnly = !CJK_RE.test(c.text) && /[A-Za-z]/.test(c.text);
  if (cjkPage && latinOnly && c.text.trim().split(/\s+/).length <= 2 && !/\d/.test(c.text)) return true;
  // 中文頁上信心不高的英文（插圖、城市剪影被認成「Rae oa 100 LER」）
  if (cjkPage && latinOnly && c.confidence < OCR_BAND_PASS.junkConfidence + 7) return true;
  // 中文頁上中文夾一串英文字母（「CONTE 崗誠」）：多半是插圖認錯
  const letters = (c.text.match(/[A-Za-z]/g) || []).length;
  return cjkPage && CJK_RE.test(c.text) && letters >= 3 && letters >= chars * 0.3;
}

/** 單獨重認的結果跟原本的一樣嗎（一半以上的字相同） */
export function sameReading(a: string, b: string): boolean {
  const ca = a.match(MEANINGFUL_RE) || [], cb = new Set((b.match(MEANINGFUL_RE) || []).map(x => x.toLowerCase()));
  if (!ca.length || !cb.size) return false;
  return ca.filter(x => cb.has(x.toLowerCase())).length / ca.length >= 0.5;
}

// ── 用頁面圖片量出真正的字框 ────────────────────────────────

type Pixels = Uint8ClampedArray | Uint8Array;

/** 一個矩形外圍一圈的顏色，各通道取中位數 → 底色 */
function borderColor(rgba: Pixels, W: number, x0: number, y0: number, x1: number, y1: number): number[] {
  const rs: number[] = [], gs: number[] = [], bs: number[] = [];
  const push = (x: number, y: number) => {
    const i = (y * W + x) * 4;
    rs.push(rgba[i]); gs.push(rgba[i + 1]); bs.push(rgba[i + 2]);
  };
  const stepX = Math.max(1, Math.floor((x1 - x0) / 60));
  const stepY = Math.max(1, Math.floor((y1 - y0) / 20));
  for (let x = x0; x <= x1; x += stepX) { push(x, y0); push(x, y1); }
  for (let y = y0; y <= y1; y += stepY) { push(x0, y); push(x1, y); }
  const med = (a: number[]) => a.sort((p, q) => p - q)[Math.floor(a.length / 2)] ?? 255;
  return [med(rs), med(gs), med(bs)];
}

const parseHex = (hex: string): number[] | null => {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex || '');
  return m ? [parseInt(m[1], 16), parseInt(m[2], 16), parseInt(m[3], 16)] : null;
};

const differs = (rgba: Pixels, i: number, bg: number[]) =>
  Math.max(Math.abs(rgba[i] - bg[0]), Math.abs(rgba[i + 1] - bg[1]), Math.abs(rgba[i + 2] - bg[2])) > OCR_RULES.inkThreshold;

/**
 * 在 OCR 給的框裡找出真正有字的範圍。
 * 框裡常常混進底線、圖示：取「字最多的那一條水平帶」當作這一行；
 * 框外緊接著的筆畫（OCR 少算的半個字、行尾標點）也算進來，最多延伸半個到一個字。
 * 量不出來就回傳 null（沿用原本的框）。
 */
export function inkBounds(rgba: Pixels | null, W: number, H: number, scale: number, box: Box): (Box & { cover: Box }) | null {
  if (!rgba) return null;
  const x0 = Math.max(0, Math.floor(box.left * scale) - 2);
  const y0 = Math.max(0, Math.floor(box.top * scale) - 2);
  const x1 = Math.min(W - 1, Math.ceil(box.right * scale) + 2);
  const y1 = Math.min(H - 1, Math.ceil(box.bottom * scale) + 2);
  if (x1 - x0 < 3 || y1 - y0 < 3) return null;
  const bg = borderColor(rgba, W, x0, y0, x1, y1);

  const rows = new Array(y1 - y0 + 1).fill(0);
  for (let y = y0; y <= y1; y++) {
    let n = 0;
    for (let x = x0; x <= x1; x++) if (differs(rgba, (y * W + x) * 4, bg)) n++;
    rows[y - y0] = n;
  }
  const maxRow = Math.max(...rows);
  if (maxRow < 2) return null;
  const rowMin = Math.max(2, maxRow * 0.08);
  const maxGap = Math.max(2, Math.round((y1 - y0) * 0.08));

  // 連續有字的水平帶（中間小縫隙不算斷開），取總量最多的一條
  let best: { a: number; b: number; sum: number } | null = null;
  let cur: { a: number; b: number; sum: number } | null = null;
  let gap = 0;
  for (let k = 0; k < rows.length; k++) {
    if (rows[k] >= rowMin) {
      if (cur && gap <= maxGap) { cur.b = k; cur.sum += rows[k]; }
      else { cur = { a: k, b: k, sum: rows[k] }; }
      gap = 0;
      if (!best || cur.sum > best.sum) best = cur;
    } else if (cur) {
      gap++;
      if (gap > maxGap) cur = null;
    }
  }
  if (!best || best.b - best.a < 2) return null;

  const by0 = y0 + best.a, by1 = y0 + best.b;
  const bandH = by1 - by0 + 1;
  const colMin = Math.max(1, bandH * 0.04);
  const colBusy = (x: number) => {
    let n = 0;
    for (let y = by0; y <= by1; y++) if (differs(rgba, (y * W + x) * 4, bg)) n++;
    return n >= colMin;
  };
  let cx0 = -1, cx1 = -1;
  for (let x = x0; x <= x1; x++) {
    if (colBusy(x)) { if (cx0 < 0) cx0 = x; cx1 = x; }
  }
  if (cx0 < 0) return null;
  // OCR 的框有時少算了頭尾半個字：緊接著的筆畫（中間沒有空一個字距）也算進來，最多半個字寬
  // 往右可以多找一點：行尾的全形標點（「：」「，」）只畫在字框的一半，離前一個字比較遠
  const grow = (from: number, dir: 1 | -1) => {
    const reach = Math.round(bandH * (dir > 0 ? 0.9 : 0.5));
    const growGap = Math.max(2, Math.round(bandH * (dir > 0 ? 0.45 : 0.2)));
    let edge = from, gap = 0;
    for (let x = from + dir; Math.abs(x - from) <= reach && x >= 0 && x < W; x += dir) {
      if (colBusy(x)) { edge = x; gap = 0; }
      else if (++gap > growGap) break;
    }
    return edge;
  };
  const gx0 = grow(cx0, -1);
  const gx1 = grow(cx1, 1);
  // 上下也一樣：OCR 的框（取中位數後）可能比大標題的字矮一點，緊接著的筆畫算進來
  const rowBusy = (y: number) => {
    let n = 0;
    for (let x = gx0; x <= gx1; x++) if (differs(rgba, (y * W + x) * 4, bg)) n++;
    return n >= Math.max(2, (gx1 - gx0 + 1) * 0.02);
  };
  const growY = (from: number, dir: 1 | -1) => {
    const reach = Math.round(bandH * 0.15);
    const gapMax = Math.max(1, Math.round(bandH * 0.05));
    let edge = from, gap = 0;
    for (let y = from + dir; Math.abs(y - from) <= reach && y >= 0 && y < H; y += dir) {
      if (rowBusy(y)) { edge = y; gap = 0; }
      else if (++gap > gapMax) break;
    }
    return edge;
  };
  const gy0 = growY(by0, -1);
  const gy1 = growY(by1, 1);
  const left = Math.min(gx0 / scale, Math.max(box.left, cx0 / scale));
  const right = Math.max((gx1 + 1) / scale, Math.min(box.right, (cx1 + 1) / scale));
  const out = {
    left,
    right,
    top: Math.max(box.top, by0 / scale),
    bottom: Math.min(box.bottom, (by1 + 1) / scale),
    // 要蓋掉的範圍：上下多找一點點（大標題的筆畫常常比 OCR 的框高），字級還是照上面的範圍算
    cover: { left, right, top: gy0 / scale, bottom: (gy1 + 1) / scale },
  };
  return out.right - out.left > 1 && out.bottom - out.top > 1 ? out : null;
}

/**
 * 圖片頁（海報、掃描檔）上譯文能寫的範圍：從原文的位置往外，
 * 只延伸到「跟這段的底色一樣」的空白處為止，不會寫到插圖、底線、別的色塊上。
 * 版面分析算出的 box 是上限；原文的範圍一定保留。
 */
export function freeTextBox(
  rgba: Pixels | null,
  W: number,
  H: number,
  scale: number,
  block: Pick<LayoutBlock, 'box' | 'source'>,
  background: string,
): Box {
  const { box, source } = block;
  const bg = parseHex(background);
  if (!rgba || !bg) return box;
  const px = (v: number) => Math.round(v * scale);
  const busyFrac = 0.04;
  const run = 2; // 連續幾條有東西才算碰到（掃描檔的雜點不算）

  const colBusy = (x: number, ya: number, yb: number) => {
    if (x < 0 || x >= W) return true;
    let n = 0, t = 0;
    for (let y = Math.max(0, ya); y <= Math.min(H - 1, yb); y++, t++) if (differs(rgba, (y * W + x) * 4, bg)) n++;
    return t > 0 && n / t > busyFrac;
  };
  const rowBusy = (y: number, xa: number, xb: number) => {
    if (y < 0 || y >= H) return true;
    let n = 0, t = 0;
    for (let x = Math.max(0, xa); x <= Math.min(W - 1, xb); x++, t++) if (differs(rgba, (y * W + x) * 4, bg)) n++;
    return t > 0 && n / t > busyFrac;
  };

  const sy0 = px(source.top), sy1 = px(source.bottom);
  // 往右
  let right = box.right;
  if (box.right > source.right) {
    let hits = 0;
    for (let x = px(source.right) + 1; x <= px(box.right); x++) {
      hits = colBusy(x, sy0, sy1) ? hits + 1 : 0;
      if (hits >= run) { right = Math.max(source.right, (x - run) / scale - 1); break; }
    }
  }
  // 往左（置中、靠右對齊的標題會往左延伸）
  let left = box.left;
  if (box.left < source.left) {
    let hits = 0;
    for (let x = px(source.left) - 1; x >= px(box.left); x--) {
      hits = colBusy(x, sy0, sy1) ? hits + 1 : 0;
      if (hits >= run) { left = Math.min(source.left, (x + run) / scale + 1); break; }
    }
  }
  // 往下
  let bottom = box.bottom;
  if (box.bottom > source.bottom) {
    let hits = 0;
    const xa = px(left), xb = px(right);
    for (let y = sy1 + 1; y <= px(box.bottom); y++) {
      hits = rowBusy(y, xa, xb) ? hits + 1 : 0;
      if (hits >= run) { bottom = Math.max(source.bottom, (y - run) / scale - 1); break; }
    }
  }
  return {
    left: Math.min(left, source.left),
    right: Math.max(right, source.right),
    top: box.top,
    bottom: Math.max(bottom, source.bottom),
  };
}

/**
 * 圖片頁找到的「表格線」只留可信的：
 * 海報上的插圖、窗戶、雲朵常被當成一堆短線，甚至有一條直線從整行字中間穿過，
 * 段落就被切斷、譯文範圍也被切得很窄。真正的表格線不會穿過一行字的中間，而且有一定長度。
 */
export function cleanOcrGrid(grid: GridLines | undefined, segments: Box[], pageW: number): GridLines | undefined {
  if (!grid) return grid;
  const minH = pageW * 0.1;
  const minV = 18;
  // 貼著字框邊緣的「線」多半是字本身的筆畫（「用」最右邊那一豎），也不算
  const h = grid.h.filter(l => l.x1 - l.x0 >= minH && !segments.some(s =>
    l.y > s.top - 1 && l.y < s.bottom + 1 && Math.min(l.x1, s.right) - Math.max(l.x0, s.left) > 2));
  const v = grid.v.filter(l => l.y1 - l.y0 >= minV && !segments.some(s =>
    l.x > s.left - 1 && l.x < s.right + 1 && Math.min(l.y1, s.bottom) - Math.max(l.y0, s.top) > 2));
  return { h, v };
}

/**
 * 把原文「擦掉」，背景圖案留著（海報的橫幅、漸層、色塊）。
 * 原本是整塊塗一個顏色，大標題就變成一大條白底、藍底，把橫幅圖案蓋掉一截。
 * 做法：每一直行用範圍上方、下方（避開別段原文）的顏色上下漸變當作「原本的背景」，
 * 只把跟背景差很多的像素（字、字的外框、陰影）換成背景，其他像素不動。
 * rgba 是整張畫布的像素（會直接改），rects 用畫布像素座標；同一頁的範圍要一起給，
 * 取背景時才會避開旁邊另一段字（例：大標題下面緊接著副標題）。
 */
export function inpaintTexts(
  rgba: Uint8ClampedArray,
  W: number,
  H: number,
  rects: { left: number; top: number; right: number; bottom: number }[],
): void {
  const boxes = rects.map(r => ({
    x0: Math.max(0, Math.floor(r.left)), x1: Math.min(W - 1, Math.ceil(r.right)),
    y0: Math.max(0, Math.floor(r.top)), y1: Math.min(H - 1, Math.ceil(r.bottom)),
  })).filter(b => b.x1 - b.x0 >= 2 && b.y1 - b.y0 >= 2);
  // 由上往下一塊一塊擦：已經擦好的可以當參考，還沒擦的（上面還有字）不行
  boxes.sort((p, q) => p.y0 - q.y0 || p.x0 - q.x0);
  const done = new Set<object>();
  const covered = (x: number, y: number, except?: object) =>
    boxes.some(b => b !== except && !done.has(b) && x >= b.x0 && x <= b.x1 && y >= b.y0 && y <= b.y1);
  const med = (a: number[]) => a.sort((p, q) => p - q)[Math.floor(a.length / 2)];
  // 原圖先留一份：判斷哪些像素是字，要看原本的樣子
  const src = rgba.slice();

  for (const box of boxes) {
    const { x0, x1, y0, y1 } = box;
    const w = x1 - x0 + 1, h = y1 - y0 + 1;
    // 大標題外面常有一圈白邊、陰影：跳過緊貼著的幾列，再往外取一段的中位數
    const gap = Math.max(2, Math.round(h * 0.12));
    const edge = Math.max(3, Math.round(h * 0.15));
    const reach = Math.max(8, h);
    // 這行字左右兩側（同一高度）的底色：上下取到的顏色要跟它差不多才算數。
    // 標題正下方常有一條底線、段落最後一行下面就是色塊的邊，只看上下會取到那些顏色，
    // 擦掉的地方就變成一塊比旁邊深（或發白）的糊塊
    const sideMed = (xa: number, xb: number): number[] | null => {
      const rs: number[] = [], gs: number[] = [], bs: number[] = [];
      for (let y = y0; y <= y1; y += Math.max(1, Math.floor(h / 12))) {
        for (let x = Math.max(0, xa); x <= Math.min(W - 1, xb); x++) {
          if (covered(x, y, box)) continue;
          const i = (y * W + x) * 4;
          rs.push(rgba[i]); gs.push(rgba[i + 1]); bs.push(rgba[i + 2]);
        }
      }
      return rs.length >= 6 ? [med(rs), med(gs), med(bs)] : null;
    };
    const dist = (p: number[], q: number[]) => Math.max(Math.abs(p[0] - q[0]), Math.abs(p[1] - q[1]), Math.abs(p[2] - q[2]));
    // 離字遠一點再取：大標題的白色外框會超出字框
    const off = Math.max(gap, Math.round(h * 0.35));
    const leftSide = sideMed(x0 - off - edge, x0 - off), rightSide = sideMed(x1 + off, x1 + off + edge);
    // 上下緊鄰幾列的顏色（還沒挑過）：用來確認左右取到的真的是底色，不是插圖、樹叢
    const aroundPx: number[][] = [];
    for (let x = x0; x <= x1; x += Math.max(1, Math.floor(w / 60))) {
      for (const [from, dir] of [[y0 - 1, -1], [y1 + 1, 1]] as const) {
        for (let y = from + dir * gap, k = 0; k < edge && y >= 0 && y < H; y += dir, k++) {
          if (covered(x, y, box)) continue;
          const i = (y * W + x) * 4;
          aroundPx.push([rgba[i], rgba[i + 1], rgba[i + 2]]);
        }
      }
    }
    const support = (c: number[]) => aroundPx.length ? aroundPx.filter(p => dist(p, c) <= 40).length / aroundPx.length : 0;
    let expected: number[] | null = null;
    for (const c of [leftSide, rightSide]) {
      if (c && support(c) >= 0.25 && (!expected || support(c) > support(expected))) expected = c;
    }
    const near = (r: number, g: number, b: number) =>
      !expected || Math.max(Math.abs(r - expected[0]), Math.abs(g - expected[1]), Math.abs(b - expected[2])) <= 40;
    // 每一直行往上（往下）找沒有被別段字佔住、顏色像底色的幾列，取中位數
    const sampleSide = (x: number, from: number, dir: 1 | -1): number[] | null => {
      const rs: number[] = [], gs: number[] = [], bs: number[] = [];
      for (let y = from + dir * gap, k = 0; k < reach && y >= 0 && y < H && rs.length < edge; y += dir, k++) {
        if (covered(x, y, box)) continue;
        const i = (y * W + x) * 4;
        if (!near(rgba[i], rgba[i + 1], rgba[i + 2])) continue;
        rs.push(rgba[i]); gs.push(rgba[i + 1]); bs.push(rgba[i + 2]);
      }
      return rs.length ? [med(rs), med(gs), med(bs)] : null;
    };
    const topRaw: (number[] | null)[] = [], botRaw: (number[] | null)[] = [];
    for (let x = x0; x <= x1; x++) {
      topRaw.push(sampleSide(x, y0 - 1, -1));
      botRaw.push(sampleSide(x, y1 + 1, 1));
    }
    const fallback = [...topRaw, ...botRaw].find(Boolean) || expected || [255, 255, 255];
    const fill = (arr: (number[] | null)[], other: (number[] | null)[]) =>
      arr.map((c, k) => c || other[k] || fallback);
    const topFilled = fill(topRaw, botRaw), botFilled = fill(botRaw, topRaw);
    // 左右平滑一下，掃描檔的雜點才不會變成一條條直紋
    const smooth = (arr: number[][]) => {
      const r = Math.max(2, Math.round(h * 0.4));
      return arr.map((_, k) => {
        const acc = [0, 0, 0];
        let n = 0;
        for (let j = Math.max(0, k - r); j <= Math.min(arr.length - 1, k + r); j++) {
          acc[0] += arr[j][0]; acc[1] += arr[j][1]; acc[2] += arr[j][2]; n++;
        }
        return acc.map(v => v / n);
      });
    };
    const top = smooth(topFilled), bot = smooth(botFilled);
    const bgAt = (k: number, y: number) => {
      const t = h > 1 ? (y - y0) / (h - 1) : 0;
      return [top[k][0] + (bot[k][0] - top[k][0]) * t, top[k][1] + (bot[k][1] - top[k][1]) * t, top[k][2] + (bot[k][2] - top[k][2]) * t];
    };

    // 跟背景差很多的就是字；往外多擴幾個像素，字的白色外框、陰影也一起擦掉
    const mask = new Uint8Array(w * h);
    for (let y = y0; y <= y1; y++) {
      for (let x = x0; x <= x1; x++) {
        const i = (y * W + x) * 4;
        const bg = bgAt(x - x0, y);
        const d = Math.max(Math.abs(src[i] - bg[0]), Math.abs(src[i + 1] - bg[1]), Math.abs(src[i + 2] - bg[2]));
        if (d > 45) mask[(y - y0) * w + (x - x0)] = 1;
      }
    }
    const r = Math.max(1, Math.round(h * 0.08));
    const tmp = new Uint8Array(w * h);
    for (let y = 0; y < h; y++) {
      let last = -Infinity;
      for (let x = 0; x < w; x++) { if (mask[y * w + x]) last = x; if (x - last <= r) tmp[y * w + x] = 1; }
      last = Infinity;
      for (let x = w - 1; x >= 0; x--) { if (mask[y * w + x]) last = x; if (last - x <= r) tmp[y * w + x] = 1; }
    }
    const grown = new Uint8Array(w * h);
    for (let x = 0; x < w; x++) {
      let last = -Infinity;
      for (let y = 0; y < h; y++) { if (tmp[y * w + x]) last = y; if (y - last <= r) grown[y * w + x] = 1; }
      last = Infinity;
      for (let y = h - 1; y >= 0; y--) { if (tmp[y * w + x]) last = y; if (last - y <= r) grown[y * w + x] = 1; }
    }
    // 擦掉的地方先用上下漸變填，再跟四周（包括左右兩側、沒擦掉的背景）反覆取平均，
    // 邊緣才會跟旁邊的圖案自然接起來，不會留下一塊方方正正的色塊
    // 外圍一圈若是別段字的範圍（還沒擦），不拿來當參考
    const pw = w + 2, ph = h + 2;
    const chans = [0, 1, 2].map(() => new Float32Array(pw * ph));
    const ref = new Uint8Array(pw * ph);
    for (let yy = 0; yy < ph; yy++) {
      const y = Math.min(H - 1, Math.max(0, y0 - 1 + yy));
      for (let xx = 0; xx < pw; xx++) {
        const x = Math.min(W - 1, Math.max(0, x0 - 1 + xx));
        const inside = xx >= 1 && xx <= w && yy >= 1 && yy <= h;
        ref[yy * pw + xx] = inside || !covered(x, y, box) ? 1 : 0;
        const masked = inside && grown[(yy - 1) * w + (xx - 1)];
        const i = (y * W + x) * 4;
        const v = masked ? bgAt(xx - 1, y) : [rgba[i], rgba[i + 1], rgba[i + 2]];
        for (let c = 0; c < 3; c++) chans[c][yy * pw + xx] = v[c];
      }
    }
    const iterations = Math.min(120, Math.max(20, Math.round(Math.min(w, h) * 0.8)));
    for (let it = 0; it < iterations; it++) {
      for (let yy = 1; yy <= h; yy++) {
        for (let xx = 1; xx <= w; xx++) {
          if (!grown[(yy - 1) * w + (xx - 1)]) continue;
          const k = yy * pw + xx;
          const n = ref[k - 1] + ref[k + 1] + ref[k - pw] + ref[k + pw];
          if (!n) continue;
          for (let c = 0; c < 3; c++) {
            const a = chans[c];
            a[k] = (a[k - 1] * ref[k - 1] + a[k + 1] * ref[k + 1] + a[k - pw] * ref[k - pw] + a[k + pw] * ref[k + pw]) / n;
          }
        }
      }
    }
    for (let yy = 1; yy <= h; yy++) {
      for (let xx = 1; xx <= w; xx++) {
        if (!grown[(yy - 1) * w + (xx - 1)]) continue;
        const i = ((y0 + yy - 1) * W + (x0 + xx - 1)) * 4;
        const k = yy * pw + xx;
        rgba[i] = chans[0][k]; rgba[i + 1] = chans[1][k]; rgba[i + 2] = chans[2][k]; rgba[i + 3] = 255;
      }
    }
    done.add(box);
  }
}

/** 一塊範圍的底是不是花的（插圖、漸層）：是的話譯文加一圈白邊（或黑邊）才看得清楚 */
export function isBusyBackground(rgba: Uint8ClampedArray, W: number, H: number, rect: { left: number; top: number; right: number; bottom: number }): boolean {
  const x0 = Math.max(0, Math.floor(rect.left)), x1 = Math.min(W - 1, Math.ceil(rect.right));
  const y0 = Math.max(0, Math.floor(rect.top)), y1 = Math.min(H - 1, Math.ceil(rect.bottom));
  if (x1 <= x0 || y1 <= y0) return false;
  let n = 0, sum = 0, sum2 = 0;
  const step = Math.max(1, Math.floor(Math.sqrt(((x1 - x0) * (y1 - y0)) / 4000)));
  for (let y = y0; y <= y1; y += step) for (let x = x0; x <= x1; x += step) {
    const i = (y * W + x) * 4;
    const l = 0.299 * rgba[i] + 0.587 * rgba[i + 1] + 0.114 * rgba[i + 2];
    sum += l; sum2 += l * l; n++;
  }
  const mean = sum / n;
  return Math.sqrt(Math.max(0, sum2 / n - mean * mean)) > 32;
}
