import { describe, it, expect } from 'vitest';
import fs from 'fs';
import path from 'path';
import {
  missedTextBands, missedSideBands, mergeLineFragments, extendedReading, needsRecheck,
  isUsableOcrText, ocrLineCandidates, pickOcrLines, inkBounds, freeTextBox, cleanOcrGrid, inpaintTexts, isBusyBackground, overlapsLine,
  type OcrLine, type OcrCandidate,
} from '../src/utils/pdfOcr';
import { layoutSegments, type Box, type Segment } from '../src/utils/pdfLayout';

const box = (left: number, top: number, right: number, bottom: number): Box => ({ left, top, right, bottom });
const word = (text: string, confidence: number, b: Box) => ({ text, confidence, box: b });

// 彰化縣地方稅務局「外籍朋友請注意」海報：四種 OCR 方式的原始結果（掃描檔，沒有文字層）
const poster = JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures/tax-poster-ocr.json'), 'utf8'));
const posterLines: OcrLine[] = poster.lines.map((l: any) => ({
  confidence: l.c,
  box: box(l.b[0], l.b[1], l.b[2], l.b[3]),
  words: l.w.map((w: any[]) => word(w[0], w[1], box(w[2], w[3], w[4], w[5]))),
}));
const posterPicks = () => pickOcrLines(posterLines.flatMap(l => ocrLineCandidates(l, poster.pageW)));

describe('isUsableOcrText', () => {
  it('一般的中文句子、電話可以用', () => {
    expect(isUsableOcrText('不要把自己的名義借給他人登記車輛', 92)).toBe(true);
    expect(isUsableOcrText('洽詢專線:0800-476969', 88)).toBe(true);
  });
  it('虛線框、窗戶這種同一個字重複的雜訊不要', () => {
    expect(isUsableOcrText('二一一一一一一一一一一一', 91)).toBe(false);
    expect(isUsableOcrText('圖還圖', 80)).toBe(false);
  });
  it('信心太低、沒有看得懂的字的不要', () => {
    expect(isUsableOcrText('離境前如忘', 40)).toBe(false);
    expect(isUsableOcrText('A >', 90)).toBe(false);
  });
});

describe('ocrLineCandidates', () => {
  it('大標題旁邊的圖示被認成雜訊字：頭尾切掉，標題本身留下來', () => {
    // 原本整行信心被「AQ」「7」拉低而整行丟掉（標題沒翻）
    const line: OcrLine = {
      confidence: 50,
      box: box(6, 33, 590, 140),
      words: [
        word('AQ', 10, box(6, 33, 112, 140)),
        word('外籍', 68, box(140, 71, 240, 126)),
        word('朋', 93, box(245, 72, 300, 126)),
        word('友', 92, box(305, 71, 360, 126)),
        word('請', 96, box(365, 72, 420, 127)),
        word('注意', 94, box(425, 72, 540, 127)),
        word('7', 0, box(545, 80, 590, 126)),
      ],
    };
    const [c] = ocrLineCandidates(line, 595);
    expect(c.text).toBe('外籍朋友請注意');
    expect(c.confidence).toBeGreaterThan(85);
    expect(c.box.left).toBe(140);
    expect(c.box.right).toBe(540);
  });

  it('上下用每個字的中位數：一兩個字的框把底線包進去也不會整行變高', () => {
    const line: OcrLine = {
      confidence: 95,
      box: box(107, 273, 308, 326),
      words: [
        word('車', 93, box(107, 275, 138, 313)),
        word('輛', 92, box(155, 275, 192, 314)),
        word('不', 96, box(192, 273, 225, 326)),   // 框包到下面的底線
        word('再', 96, box(228, 274, 262, 310)),
        word('使用', 95, box(262, 273, 308, 326)),
      ],
    };
    const [c] = ocrLineCandidates(line, 595);
    expect(c.box.top).toBeGreaterThanOrEqual(273);
    expect(c.box.bottom).toBeLessThanOrEqual(314);
  });

  it('「|」是框線，不放進譯文', () => {
    const line: OcrLine = {
      confidence: 80,
      box: box(10, 10, 200, 30),
      words: [word('避免稅款逾期', 90, box(10, 10, 120, 30)), word('|', 70, box(125, 10, 128, 30)), word('未繳', 90, box(130, 10, 170, 30))],
    };
    expect(ocrLineCandidates(line, 595)[0].text).toBe('避免稅款逾期 未繳');
  });
});

describe('pickOcrLines', () => {
  it('同一個位置只留信心高的', () => {
    const a: OcrCandidate = { text: '離境前務必辦及車籍手續', confidence: 64, box: box(64, 142, 590, 218) };
    const b: OcrCandidate = { text: '離境前務必辦妥車籍手續', confidence: 92, box: box(64, 143, 553, 184) };
    const picked = pickOcrLines([a, b]);
    expect(picked).toHaveLength(1);
    expect(picked[0].text).toBe('離境前務必辦妥車籍手續');
  });

  it('另一種方式認出同一行比較長的：用長的（後面幾個字才不會沒翻、沒蓋掉）', () => {
    const short: OcrCandidate = { text: '外籍朋友請', confidence: 93, box: box(140, 71, 437, 127) };
    const long: OcrCandidate = { text: '外和朋友請注意', confidence: 70, box: box(140, 71, 560, 127) };
    const [p] = pickOcrLines([short, long]);
    expect(p.text).toBe('外和朋友請注意');
    expect(p.box.right).toBe(560);
  });

  it('長的那個信心太低：文字用信心高的，但框放寬，原文至少會被蓋掉', () => {
    const short: OcrCandidate = { text: '外籍朋友請', confidence: 93, box: box(140, 71, 437, 127) };
    const long: OcrCandidate = { text: '外和朋友請注意', confidence: 58, box: box(140, 71, 560, 127) };
    const [p] = pickOcrLines([short, long]);
    expect(p.text).toBe('外籍朋友請');
    expect(p.box.right).toBe(560);
  });

  it('某一種方式把兩行框成一大塊：下面那一行不會被當成重複丟掉（譯文頁才不會留下「遭受處罰」）', () => {
    const twoLines: OcrCandidate = { text: '避免稅款逾期未繳或違規使用', confidence: 90, box: box(100, 650, 372, 700) };
    const below: OcrCandidate = { text: '遭受處罰', confidence: 88, box: box(100, 679, 181, 697) };
    const texts = pickOcrLines([twoLines, below]).map(p => p.text);
    expect(texts).toEqual(['避免稅款逾期未繳或違規使用', '遭受處罰']);
  });

  it('同一行、字也一樣的還是只留一個', () => {
    const a: OcrCandidate = { text: '遭受處罰', confidence: 92, box: box(100, 678, 181, 697) };
    const b: OcrCandidate = { text: '遭受處六', confidence: 80, box: box(100, 677, 182, 698) };
    expect(pickOcrLines([a, b])).toHaveLength(1);
  });

  it('稅務局海報：每一段都找得到（原本第 3 點、貼心提醒的內文、大標題整段漏掉）', () => {
    const texts = posterPicks().map(p => p.text).join('\n');
    for (const piece of ['朋友請注意', '離境前務必辦妥車籍手續', '車輛不再使用', '車輛已移轉', '過戶手續',
      '不要把自己的名義借給他人登記車輛', '避免稅款逾期', '貼心提醒', '離境前如忘記辦理車籍手續', '相關稅費及違章罰鍰', '0800-476969']) {
      expect(texts).toContain(piece);
    }
    // 窗戶、虛線框這種雜訊不會被拿去翻
    expect(texts).not.toMatch(/一一一|圖/);
  });

  it('稅務局海報：挑出來的行彼此不重疊', () => {
    const picks = posterPicks();
    for (let i = 0; i < picks.length; i++) {
      for (let j = i + 1; j < picks.length; j++) {
        const a = picks[i].box, b = picks[j].box;
        const ov = Math.max(0, Math.min(a.right, b.right) - Math.max(a.left, b.left)) *
          Math.max(0, Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top));
        const small = Math.min((a.right - a.left) * (a.bottom - a.top), (b.right - b.left) * (b.bottom - b.top));
        expect(ov / small, `${picks[i].text} / ${picks[j].text}`).toBeLessThan(0.3);
      }
    }
  });
});

// 小小的合成圖：淺黃底、黑字一行、下面一條橘色底線、右邊一個藍色插圖
const W = 400, H = 200, S = 2;   // 200 × 100 pt，解析度 2 倍
const makePage = () => {
  const px = new Uint8ClampedArray(W * H * 4);
  const fill = (x0: number, y0: number, x1: number, y1: number, c: number[]) => {
    for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) {
      const i = (y * W + x) * 4;
      px[i] = c[0]; px[i + 1] = c[1]; px[i + 2] = c[2]; px[i + 3] = 255;
    }
  };
  fill(0, 0, W, H, [250, 240, 200]);                  // 底色
  for (let k = 0; k < 6; k++) fill(40 + k * 30, 40, 40 + k * 30 + 22, 80, [20, 20, 20]); // 6 個「字」：x 20~106pt、y 20~40pt
  fill(40, 92, 220, 96, [230, 160, 30]);              // 底線：y 46~48pt（6 個字在 x 20~106pt）
  fill(300, 20, 380, 120, [40, 90, 200]);             // 插圖：x 150~190pt
  return px;
};

describe('inkBounds', () => {
  it('OCR 的框包到底線：縮回真正有字的那一行', () => {
    const b = inkBounds(makePage(), W, H, S, box(18, 16, 110, 50))!;
    expect(b.top).toBeCloseTo(20, 0);
    expect(b.bottom).toBeCloseTo(40, 0);
  });

  it('OCR 的框少算了最後半個字：緊接著的筆畫也算進來（才蓋得掉）', () => {
    const b = inkBounds(makePage(), W, H, S, box(18, 18, 100, 42))!;
    expect(b.right).toBeGreaterThanOrEqual(106);
    expect(b.right).toBeLessThan(110);
    expect(b.cover.right).toBeGreaterThanOrEqual(106);
  });

  it('沒有圖片就不動', () => {
    expect(inkBounds(null, W, H, S, box(0, 0, 10, 10))).toBeNull();
  });
});

describe('freeTextBox', () => {
  it('往右只到插圖前、往下只到底線前', () => {
    const block = { source: box(20, 20, 106, 40), box: box(20, 20, 195, 95) };
    const b = freeTextBox(makePage(), W, H, S, block, '#faf0c8');
    expect(b.right).toBeLessThan(150);
    expect(b.right).toBeGreaterThan(140);
    expect(b.bottom).toBeLessThan(46);
    expect(b.bottom).toBeGreaterThanOrEqual(40);
  });

  it('原文的範圍一定保留', () => {
    const block = { source: box(20, 20, 106, 40), box: box(20, 20, 106, 40) };
    expect(freeTextBox(makePage(), W, H, S, block, '#faf0c8')).toEqual(box(20, 20, 106, 40));
  });
});

describe('cleanOcrGrid', () => {
  it('穿過一行字、貼著字邊的直線（插圖邊、字的筆畫）不算表格線，太短的也不算', () => {
    const segs = [box(107, 276, 308, 308)];
    const grid = {
      h: [{ y: 218, x0: 0, x1: 332 }, { y: 354, x0: 296, x1: 310 }],
      v: [{ x: 300, y0: 0, y1: 674 }, { x: 308, y0: 278, y1: 306 }, { x: 57, y0: 284, y1: 347 }],
    };
    const g = cleanOcrGrid(grid, segs, 595)!;
    expect(g.h).toEqual([{ y: 218, x0: 0, x1: 332 }]);
    expect(g.v).toEqual([{ x: 57, y0: 284, y1: 347 }]);
  });
});

describe('layoutSegments looseParagraphs（海報上句子中間換行）', () => {
  const seg = (text: string, left: number, top: number, right: number, bottom: number): Segment => ({
    text, left, top, right, bottom, fontSize: (bottom - top) / 0.92, glyphs: [box(left, top, right, bottom)],
  });
  it('「請向監理機關辦理／報廢」接成一句', () => {
    // 同一頁有一行很寬的字：一般規則要寫到接近那麼寬才算「這一行寫滿、下一行接續」
    const segs = [seg('離境前務必辦妥車籍手續', 42, 143, 553, 184), seg('請向監理機關辦理', 106, 332, 310, 355), seg('報廢', 106, 365, 154, 389)];
    expect(layoutSegments(segs, 595, 842).map(b => b.text)).toContain('報廢');
    expect(layoutSegments(segs, 595, 842, undefined, { looseParagraphs: true }).map(b => b.text))
      .toEqual(['離境前務必辦妥車籍手續', '請向監理機關辦理報廢']);
  });
  it('「貼心提醒：」是標題，不跟下面的內文接在一起', () => {
    const segs = [seg('貼心提醒：', 190, 741, 282, 760), seg('離境前如忘記辦理車籍手續，', 190, 771, 409, 788)];
    expect(layoutSegments(segs, 595, 842, undefined, { looseParagraphs: true })).toHaveLength(2);
  });
  it('大字的小標題不跟下面小字的說明接在一起', () => {
    const segs = [seg('車輛不再使用', 107, 276, 308, 306), seg('請向監理機關辦理', 106, 332, 310, 355)];
    expect(layoutSegments(segs, 595, 842, undefined, { looseParagraphs: true })).toHaveLength(2);
  });
});

describe('inpaintTexts（擦掉原文、背景圖案留著）', () => {
  // 120 × 60 像素：上到下藍→白的漸層，中間一行深紅的字，旁邊一個綠色插圖
  const makeBanner = () => {
    const w = 120, h = 60;
    const px = new Uint8ClampedArray(w * h * 4);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4;
      const t = y / (h - 1);
      px[i] = 80 + 170 * t; px[i + 1] = 150 + 100 * t; px[i + 2] = 240 + 10 * t; px[i + 3] = 255;
    }
    const fill = (x0: number, y0: number, x1: number, y1: number, c: number[]) => {
      for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) {
        const i = (y * w + x) * 4; px[i] = c[0]; px[i + 1] = c[1]; px[i + 2] = c[2];
      }
    };
    for (let k = 0; k < 5; k++) fill(12 + k * 14, 24, 22 + k * 14, 36, [150, 20, 30]);   // 字
    fill(100, 10, 115, 50, [30, 140, 60]);                                               // 插圖
    return { px, w, h };
  };
  const at = (px: Uint8ClampedArray, w: number, x: number, y: number) => [...px.slice((y * w + x) * 4, (y * w + x) * 4 + 3)];

  it('字擦掉後變回漸層的顏色，不是一整塊單色', () => {
    const { px, w, h } = makeBanner();
    inpaintTexts(px, w, h, [{ left: 8, top: 20, right: 86, bottom: 40 }]);
    const mid = at(px, w, 40, 30);
    const expected = [80 + 170 * (30 / 59), 150 + 100 * (30 / 59), 240 + 10 * (30 / 59)];
    mid.forEach((v, c) => expect(Math.abs(v - expected[c])).toBeLessThan(25));
    // 字的上下兩列顏色不一樣（保留漸層）
    expect(at(px, w, 40, 21)[0]).toBeLessThan(at(px, w, 40, 39)[0]);
  });

  it('範圍外的插圖、背景一個像素都不動', () => {
    const { px, w, h } = makeBanner();
    const before = px.slice();
    inpaintTexts(px, w, h, [{ left: 8, top: 20, right: 86, bottom: 40 }]);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      if (x >= 8 && x <= 86 && y >= 20 && y <= 40) continue;
      const i = (y * w + x) * 4;
      expect(px[i]).toBe(before[i]);
    }
  });

  it('上下緊鄰的兩段字（大標題接副標題）都擦得掉', () => {
    const { px, w, h } = makeBanner();
    const fill = (y0: number, y1: number) => {
      for (let y = y0; y < y1; y++) for (let x = 12; x < 80; x++) { const i = (y * w + x) * 4; px[i] = 20; px[i + 1] = 20; px[i + 2] = 60; }
    };
    fill(40, 48);
    inpaintTexts(px, w, h, [{ left: 8, top: 20, right: 86, bottom: 38 }, { left: 8, top: 38, right: 86, bottom: 52 }]);
    expect(at(px, w, 40, 30)[0]).toBeGreaterThan(120);
    expect(at(px, w, 40, 44)[0]).toBeGreaterThan(120);
  });

  it('標題正下方有一條深色底線：擦掉的地方不會被染成底線的顏色', () => {
    // 淺綠底、深色字、字下面緊貼一條深綠底線
    const w = 160, h = 70;
    const px = new Uint8ClampedArray(w * h * 4);
    for (let i = 0; i < w * h; i++) { px[i * 4] = 210; px[i * 4 + 1] = 230; px[i * 4 + 2] = 180; px[i * 4 + 3] = 255; }
    const fill = (x0: number, y0: number, x1: number, y1: number, c: number[]) => {
      for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) { const i = (y * w + x) * 4; px[i] = c[0]; px[i + 1] = c[1]; px[i + 2] = c[2]; }
    };
    for (let k = 0; k < 6; k++) fill(30 + k * 16, 20, 40 + k * 16, 38, [20, 20, 20]);
    fill(20, 42, 140, 50, [60, 140, 50]);
    inpaintTexts(px, w, h, [{ left: 26, top: 16, right: 130, bottom: 40 }]);
    for (const y of [24, 30, 36]) {
      const c = at(px, w, 70, y);
      expect(Math.max(Math.abs(c[0] - 210), Math.abs(c[1] - 230), Math.abs(c[2] - 180))).toBeLessThan(30);
    }
  });
});

describe('isBusyBackground', () => {
  it('單色底不算花，條紋算', () => {
    const w = 40, h = 20;
    const flat = new Uint8ClampedArray(w * h * 4).fill(230);
    expect(isBusyBackground(flat, w, h, { left: 0, top: 0, right: 39, bottom: 19 })).toBe(false);
    const stripes = new Uint8ClampedArray(w * h * 4);
    for (let i = 0; i < w * h; i++) stripes.fill((i % w) % 4 < 2 ? 20 : 240, i * 4, i * 4 + 3);
    expect(isBusyBackground(stripes, w, h, { left: 0, top: 0, right: 39, bottom: 19 })).toBe(true);
  });
});

describe('overlapsLine（補認時塗白邊緣的殘字不要）', () => {
  it('大部分落在已有的行裡就不要，另外一行就要', () => {
    const kept: OcrCandidate = { text: '車輛已移轉', confidence: 90, box: box(119, 449, 273, 479) };
    expect(overlapsLine(kept, { text: '車輛', confidence: 70, box: box(105, 449, 140, 479) })).toBe(true);
    expect(overlapsLine(kept, { text: '遭受處罰', confidence: 88, box: box(100, 679, 181, 697) })).toBe(false);
  });
});

describe('missedTextBands', () => {
  // 白底圖：畫幾塊深色方塊當「字」
  const W = 300, H = 140;
  const blank = () => { const a = new Uint8ClampedArray(W * H * 4).fill(255); return a; };
  const rect = (a: Uint8ClampedArray, x0: number, y0: number, x1: number, y1: number, v = 20) => {
    for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) { const i = (y * W + x) * 4; a[i] = a[i + 1] = a[i + 2] = v; }
  };
  // 一行字：一個個字（中間有空隙，字裡有空白）
  const chars = (a: Uint8ClampedArray, x0: number, y0: number, n: number, size = 20) => {
    for (let k = 0; k < n; k++) {
      const x = x0 + k * (size + 4);
      rect(a, x, y0, x + size, y0 + 4); rect(a, x, y0 + 8, x + size, y0 + 11); rect(a, x + 8, y0, x + 11, y0 + size);
    }
  };
  const line1 = { left: 20, top: 30, right: 260, bottom: 50 };

  it('認到的行正下方還有一行沒被蓋到 → 找出那一行', () => {
    const a = blank();
    // 第一行已經塗白（認到了），第二行「遭受處罰」沒認到
    chars(a, 20, 58, 4);
    const bands = missedTextBands(a, W, H, [line1]);
    expect(bands).toHaveLength(1);
    expect(bands[0].top).toBeGreaterThanOrEqual(56);
    expect(bands[0].bottom).toBeLessThanOrEqual(80);
    expect(bands[0].left).toBeLessThanOrEqual(22);
  });

  it('底線、整塊色塊不算漏掉的字', () => {
    const a = blank();
    rect(a, 20, 54, 260, 57);     // 標題底線（太扁）
    rect(a, 20, 62, 120, 80);     // 實心色塊（太滿）
    expect(missedTextBands(a, W, H, [line1])).toEqual([]);
  });

  it('下面那行已經認到（有框）就不再找', () => {
    const a = blank();
    chars(a, 20, 58, 4);
    expect(missedTextBands(a, W, H, [line1, { left: 20, top: 58, right: 114, bottom: 78 }])).toEqual([]);
  });
});

describe('漏字補認的判斷', () => {
  const c = (text: string, left: number, right: number, top = 10, bottom = 30, confidence = 90) => ({ text, confidence, box: { left, top, right, bottom } });

  it('同一行被切成兩段的接回一句（大標題「外籍朋友請」＋「注意！」）', () => {
    const out = mergeLineFragments([c('外籍朋友請', 10, 110), c('注意！', 114, 170), c('離境前務必', 10, 110, 40, 60)]);
    expect(out.map(o => o.text)).toEqual(['外籍朋友請注意！', '離境前務必']);
    expect(out[0].box.right).toBe(170);
  });

  it('中文跟插圖認成的英文亂碼不接在一起', () => {
    const out = mergeLineFragments([c('外籍朋友請注意', 10, 150), c('CONTE 崗誠', 155, 260)]);
    expect(out).toHaveLength(2);
  });

  it('連同旁邊一起重認：包含原本那一行、多出的字對得上、至少兩次一樣才算', () => {
    const r = (text: string) => c(text, 0, 100);
    expect(extendedReading('提醒:', [r('貼心提醒二'), r('貼心提醒'), r('貼心提醒'), r('貼心提醒二'), r('貼心提醒')], 2)?.text).toBe('貼心提醒');
    // 多出來的是數字、符號（旁邊的圖示）→ 不算
    expect(extendedReading('外籍朋友請注意', [r('0外籍朋友請注意/'), r('0外籍朋友請注意/')], 2)).toBeNull();
    // 只出現一次 → 不算
    expect(extendedReading('遭受處', [r('遭受處罰'), r('遭受處及'), r('遭受處六')], 1.5)).toBeNull();
    expect(extendedReading('遭受處', [r('遭受處罰'), r('遭受處罰'), r('遭受處六')], 1.5)?.text).toBe('遭受處罰');
  });

  it('短字、中文頁上的英文亂碼要再確認一次', () => {
    expect(needsRecheck(c('貼心', 0, 40), true)).toBe(true);
    expect(needsRecheck(c('deen,', 0, 80), true)).toBe(true);
    expect(needsRecheck(c('CONTE 崗誠', 0, 200), true)).toBe(true);
    expect(needsRecheck(c('Rae oa 100 LER', 0, 200, 10, 30, 60), true)).toBe(true);
    expect(needsRecheck(c('請向監理機關辦理報廢', 0, 200), true)).toBe(false);
    expect(needsRecheck(c('Local Tax Bureau, Changhua County', 0, 300, 10, 30, 92), true)).toBe(false);
  });

  it('同一行旁邊同色的字找得到；句尾的驚嘆號另外標成標點', () => {
    const W = 400, H = 60;
    const a = new Uint8ClampedArray(W * H * 4).fill(255);
    const rect = (px: Uint8ClampedArray, x0: number, y0: number, x1: number, y1: number) => {
      for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) { const i = (y * W + x) * 4; px[i] = 200; px[i + 1] = 30; px[i + 2] = 40; }
    };
    const orig = a.slice();
    // 原本那一行（在原圖上），已經塗白的圖上看不到
    for (let k = 0; k < 4; k++) { rect(orig, 150 + k * 24, 20, 150 + k * 24 + 20, 24); rect(orig, 158 + k * 24, 20, 161 + k * 24, 40); }
    // 左邊漏掉的兩個字（兩張圖都有）
    for (const px of [a, orig]) for (let k = 0; k < 2; k++) { rect(px, 100 + k * 24, 20, 100 + k * 24 + 20, 24); rect(px, 100 + k * 24, 30, 100 + k * 24 + 20, 33); rect(px, 108 + k * 24, 20, 111 + k * 24, 40); }
    // 右邊句尾的「！」
    for (const px of [a, orig]) { rect(px, 252, 20, 256, 33); rect(px, 252, 36, 256, 40); }
    const found = missedSideBands(a, W, H, [{ left: 148, top: 18, right: 246, bottom: 42 }], orig);
    const text = found.find(f => !f.punct), punct = found.find(f => f.punct);
    expect(text?.box.left).toBeLessThanOrEqual(101);
    expect(text?.box.right).toBeGreaterThanOrEqual(140);
    expect(punct?.box.left).toBeGreaterThanOrEqual(250);
  });
});
