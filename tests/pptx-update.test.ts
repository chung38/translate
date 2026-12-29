// PowerPoint「更新翻譯」：客戶改了移件翻翻好的雙語簡報裡某幾段中文，再上傳時只重翻那幾段
// 測試檔 tests/fixtures/update-sample.pptx 的內容是編的（python-pptx 產生）
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { processPptx, isWellFormedXml, type DocxUpdateReport, type TranslateBatchFn } from '../src/utils/documentProcessors';
import { inspectFile } from '../src/utils/filePreflight';
import { pptxLegacySplit, pptxParagraphText, PPTX_STORE_NS, PPTX_TRANSLATED_SLIDE_NAME, readPptxStore, stripPptxTail } from '../src/utils/updatePlan';

const VI: Record<string, string> = {
  '宿舍守則': 'Nội quy ký túc xá',
  '晚上十點後保持安靜': 'Giữ yên lặng sau 10 giờ tối',
  '晚上十一點後保持安靜': 'Giữ yên lặng sau 11 giờ tối',
  '垃圾分類後再丟': 'Phân loại rác trước khi vứt',
  '禁止在房間煮食': 'Cấm nấu ăn trong phòng',
  '訪客規定': 'Quy định khách thăm',
  '訪客要登記': 'Khách đến thăm phải đăng ký',
  '晚上九點前離開': 'Rời đi trước 9 giờ tối',
  '晚上八點前離開': 'Rời đi trước 8 giờ tối',
  '不可過夜': 'Không được ở qua đêm',
};

function fakeTranslator() {
  const sent: string[] = [];
  const fn = (async (texts: string[], langs: string[]) => texts.map(t => {
    const plain = t.replace(/\[\/?f\d+\]/g, '');
    sent.push(plain);
    const tr = VI[plain] ?? `VI(${plain})`;
    return Object.fromEntries(langs.map(l => [l, `[f0]${tr}[/f0]`]));
  })) as TranslateBatchFn;
  return { fn, sent };
}

const sample = () => readFileSync(new URL('./fixtures/update-sample.pptx', import.meta.url));
const asFile = (buf: ArrayBuffer | Uint8Array, name = '守則.pptx') => Object.assign(new Uint8Array(buf), { name }) as unknown as File;
const noop = () => {};
const notCancelled = { current: false } as any;

async function run(buf: ArrayBuffer | Uint8Array, batch: TranslateBatchFn, layout: 'append' | 'duplicate-slide' = 'append') {
  const reports: DocxUpdateReport[] = [];
  const [out] = await processPptx(asFile(buf), ['越南文'], '', batch, noop, notCancelled, 'combined', layout, r => reports.push(r));
  const outBuf = await out.blob.arrayBuffer();
  const zip = await JSZip.loadAsync(outBuf);
  const slide = async (n: number) => zip.file(`ppt/slides/slide${n}.xml`)!.async('text');
  const paras = async (n: number) => ((await slide(n)).match(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g) || []).map(p => pptxParagraphText(p).text).filter(Boolean);
  return { zip, buf: outBuf, slide, paras, reports };
}

async function editSlide(buf: ArrayBuffer, n: number, edit: (xml: string) => string): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(buf);
  const path = `ppt/slides/slide${n}.xml`;
  zip.file(path, edit(await zip.file(path)!.async('text')));
  return zip.generateAsync({ type: 'arraybuffer' });
}

describe('段落文字與拆開', () => {
  it('<a:br> 算換行；從換行起拿掉，保留段落結尾設定', () => {
    const p = '<a:p><a:r><a:t>甲乙</a:t></a:r><a:br><a:rPr lang="vi-VN"/></a:br><a:r><a:rPr lang="vi-VN"/><a:t>A B</a:t></a:r><a:endParaRPr lang="zh-TW"/></a:p>';
    expect(pptxParagraphText(p).text).toBe('甲乙\nA B');
    expect(stripPptxTail(p, 2)).toBe('<a:p><a:r><a:t>甲乙</a:t></a:r><a:endParaRPr lang="zh-TW"/></a:p>');
    expect(pptxLegacySplit(p)).toEqual({ source: '甲乙', translation: 'A B', offset: 2 });
    // 換行沒有帶外文語言：不是移件翻的格式
    expect(pptxLegacySplit(p.replace('<a:br><a:rPr lang="vi-VN"/></a:br>', '<a:br/>'))).toBeNull();
  });
});

describe('簡報更新翻譯（同頁對照）', () => {
  it('第一次翻譯：紀錄寫進自訂 XML 部件，檔案結構正確', async () => {
    const out = await run(sample(), fakeTranslator().fn);
    expect(await out.paras(1)).toContain('晚上十點後保持安靜\nGiữ yên lặng sau 10 giờ tối');
    const store = await readPptxStore(out.zip);
    expect(store?.length).toBe(8);   // 8 段中文（表格裡的 2026 不用翻）
    const rels = await out.zip.file('ppt/_rels/presentation.xml.rels')!.async('text');
    expect(rels).toMatch(/relationships\/customXml" Target="\.\.\/customXml\/item\d+\.xml"/);
    const types = await out.zip.file('[Content_Types].xml')!.async('text');
    expect(types).toContain('customXmlProperties+xml');
    const item = Object.keys(out.zip.files).find(n => /^customXml\/item\d+\.xml$/.test(n))!;
    const xml = await out.zip.file(item)!.async('text');
    expect(xml).toContain(PPTX_STORE_NS);
    expect(isWellFormedXml(xml)).toBe(true);
    expect(out.reports).toEqual([]);
  });

  it('原封不動再上傳：一段都不送、譯文不重複，紀錄只有一份', async () => {
    const first = await run(sample(), fakeTranslator().fn);
    const t = fakeTranslator();
    const again = await run(first.buf, t.fn);
    expect(t.sent).toEqual([]);
    expect((await again.slide(1)).split('Giữ yên lặng sau 10 giờ tối').length - 1).toBe(1);
    expect(again.reports).toEqual([{ kind: 'marked', unchanged: 8, changed: [] }]);
    expect(Object.keys(again.zip.files).filter(n => /^customXml\/item\d+\.xml$/.test(n))).toHaveLength(1);
  });

  it('改了內文和表格各一段：只重翻這兩段，其他段落不動；之後再上傳也認得', async () => {
    const first = await run(sample(), fakeTranslator().fn);
    let edited = await editSlide(first.buf, 1, x => x.replace('晚上十點後保持安靜', '晚上十一點後保持安靜'));
    edited = await editSlide(edited, 2, x => x.replace('晚上九點前離開', '晚上八點前離開'));
    const pre: any = await inspectFile(new File([edited], '守則.pptx'));
    expect(pre.update).toEqual({ marked: true, changedChars: '晚上十一點後保持安靜'.length + '晚上八點前離開'.length, checkChars: 0 });
    const t = fakeTranslator();
    const out = await run(edited, t.fn);
    expect(t.sent.sort()).toEqual(['晚上十一點後保持安靜', '晚上八點前離開'].sort());
    expect(await out.paras(1)).toContain('晚上十一點後保持安靜\nGiữ yên lặng sau 11 giờ tối');
    expect((await out.slide(1))).not.toContain('sau 10 giờ');
    expect(await out.paras(2)).toContain('晚上八點前離開\nRời đi trước 8 giờ tối');
    expect(await out.paras(1)).toContain('禁止在房間煮食\nCấm nấu ăn trong phòng');
    expect(out.reports[0]).toMatchObject({ kind: 'marked', unchanged: 6 });
    expect(out.reports[0].changed.sort()).toEqual(['晚上十一點後保持安靜', '晚上八點前離開'].sort());
    for (const n of [1, 2]) expect(isWellFormedXml(await out.slide(n))).toBe(true);
    const t3 = fakeTranslator();
    await run(out.buf, t3.fn);
    expect(t3.sent).toEqual([]);
  });

  it('紀錄不見了（例如用 LibreOffice 存過）：請模型比對，對不上的才重翻；比對失敗就不動', async () => {
    const first = await run(sample(), fakeTranslator().fn);
    const zip = await JSZip.loadAsync(first.buf);
    for (const n of Object.keys(zip.files)) if (n.startsWith('customXml/')) zip.remove(n);
    const noStore = await zip.generateAsync({ type: 'arraybuffer' });
    const edited = await editSlide(noStore, 1, x => x.replace('晚上十點後保持安靜', '晚上十一點後保持安靜'));
    const pre: any = await inspectFile(new File([edited], '守則.pptx'));
    expect(pre.update.marked).toBe(false);
    expect(pre.update.checkChars).toBeGreaterThan(0);
    const t = fakeTranslator();
    t.fn.checkPairs = async (pairs) => pairs.map(p => p.source.includes('十一點'));
    const out = await run(edited, t.fn);
    expect(t.sent).toEqual(['晚上十一點後保持安靜']);
    expect(await out.paras(1)).toContain('晚上十一點後保持安靜\nGiữ yên lặng sau 11 giờ tối');
    expect(out.reports[0]).toMatchObject({ kind: 'legacy', unchanged: 7, changed: ['晚上十一點後保持安靜'] });

    const t2 = fakeTranslator();
    t2.fn.checkPairs = async () => null;
    const failed = await run(edited, t2.fn);
    expect(t2.sent).toEqual([]);
    expect(failed.reports[0]).toMatchObject({ kind: 'legacy', checkFailed: true });
  });

  it('「另加譯文頁」的輸出：譯文頁標上名稱；再上傳時清楚告知還不能只更新', async () => {
    const dup = await run(sample(), fakeTranslator().fn, 'duplicate-slide');
    const names = await Promise.all(Object.keys(dup.zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n)).map(n => dup.zip.file(n)!.async('text')));
    expect(names.filter(x => x.includes(`name="${PPTX_TRANSLATED_SLIDE_NAME}"`))).toHaveLength(2);
    await expect(run(dup.buf, fakeTranslator().fn)).rejects.toThrow('另加譯文頁');
  });
});
