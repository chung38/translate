// Excel「更新翻譯」：客戶改了移件翻翻好的雙語 Excel 裡某幾格的中文，再上傳時只重翻那幾格
// 測試內容都是編的
import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import { processExcel, type DocxUpdateReport, type TranslateBatchFn } from '../src/utils/documentProcessors';
import { XLSX_STORE_SHEET } from '../src/utils/updatePlan';
import { inspectFile } from '../src/utils/filePreflight';

const VI: Record<string, string> = {
  '宿舍守則': 'Nội quy ký túc xá',
  '晚上十點後保持安靜': 'Giữ yên lặng sau 10 giờ tối',
  '晚上十一點後保持安靜': 'Giữ yên lặng sau 11 giờ tối',
  '垃圾分類後再丟': 'Phân loại rác trước khi vứt',
  '禁止在房間煮食': 'Cấm nấu ăn trong phòng',
  '訪客要登記': 'Khách đến thăm phải đăng ký',
};

function fakeTranslator() {
  const sent: string[] = [];
  const fn = (async (texts: string[], langs: string[]) => texts.map(t => {
    const plain = t.replace(/\[\/?f\d+\]/g, '');
    sent.push(plain);
    const tr = VI[plain] ?? `VI(${plain})`;
    return Object.fromEntries(langs.map(l => [l, tr]));
  })) as TranslateBatchFn;
  return { fn, sent };
}

const noop = () => {};
const notCancelled = { current: false } as any;

async function buildXlsx(): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('守則');
  ws.getCell('A1').value = '宿舍守則';
  ws.getCell('A2').value = '晚上十點後保持安靜';
  ws.getCell('A3').value = { richText: [{ text: '垃圾分類', font: { bold: true } }, { text: '後再丟' }] };
  ws.getCell('B3').value = '禁止在房間煮食';
  ws.getCell('C1').value = 2026;
  return wb.xlsx.writeBuffer() as Promise<ArrayBuffer>;
}

async function run(buf: ArrayBuffer, batch: TranslateBatchFn) {
  const reports: DocxUpdateReport[] = [];
  const file = new File([buf], '守則.xlsx');
  const [out] = await processExcel(file, ['越南文'], '', batch, noop, notCancelled, 'combined', 'bilingual', r => reports.push(r));
  const outBuf = await out.blob.arrayBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(outBuf);
  const ws = wb.getWorksheet('守則')!;
  const text = (addr: string) => {
    const v: any = ws.getCell(addr).value;
    if (v && typeof v === 'object' && Array.isArray(v.richText)) return v.richText.map((r: any) => r.text).join('');
    return v;
  };
  return { wb, text, buf: outBuf, reports };
}

async function edit(buf: ArrayBuffer, change: (ws: ExcelJS.Worksheet) => void): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  change(wb.getWorksheet('守則')!);
  return wb.xlsx.writeBuffer() as Promise<ArrayBuffer>;
}

// 客戶在 Excel 裡改中文：整格重打，中文換掉、換行後的越南文留著
const retype = (ws: ExcelJS.Worksheet, addr: string, from: string, to: string) => {
  const v: any = ws.getCell(addr).value;
  const text = Array.isArray(v?.richText) ? v.richText.map((r: any) => r.text).join('') : String(v);
  ws.getCell(addr).value = text.replace(from, to);
};

describe('Excel 更新翻譯', () => {
  it('第一次翻譯：隱藏的紀錄表記下每一格的原文指紋和譯文', async () => {
    const out = await run(await buildXlsx(), fakeTranslator().fn);
    const store = out.wb.getWorksheet(XLSX_STORE_SHEET)!;
    expect(store.state).toBe('veryHidden');
    expect(store.rowCount).toBe(4);
    expect(out.text('A2')).toBe('晚上十點後保持安靜\nGiữ yên lặng sau 10 giờ tối');
    expect(out.reports).toEqual([]);
  });

  it('原封不動再上傳：一格都不送、譯文不重複', async () => {
    const first = await run(await buildXlsx(), fakeTranslator().fn);
    const t = fakeTranslator();
    const again = await run(first.buf, t.fn);
    expect(t.sent).toEqual([]);
    expect(again.text('A2')).toBe('晚上十點後保持安靜\nGiữ yên lặng sau 10 giờ tối');
    expect(again.reports).toEqual([{ kind: 'marked', unchanged: 4, changed: [] }]);
    expect(again.wb.getWorksheet(XLSX_STORE_SHEET)!.rowCount).toBe(4);
  });

  it('改了一格的中文、加了一格新的：只重翻這兩格，其他格不動；之後再上傳也認得', async () => {
    const first = await run(await buildXlsx(), fakeTranslator().fn);
    const edited = await edit(first.buf, ws => {
      retype(ws, 'A2', '晚上十點', '晚上十一點');
      ws.getCell('A5').value = '訪客要登記';
    });
    // 放檔案時就估得出要重翻多少字（給額度判斷用）
    const pre: any = await inspectFile(new File([edited], '守則.xlsx'));
    expect(pre.update).toEqual({ marked: true, changedChars: '晚上十一點後保持安靜'.length + '訪客要登記'.length, checkChars: 0 });
    expect(((await inspectFile(new File([first.buf], '守則.xlsx'))) as any).update).toEqual({ marked: true, changedChars: 0, checkChars: 0 });
    const t = fakeTranslator();
    const out = await run(edited, t.fn);
    expect(t.sent.sort()).toEqual(['晚上十一點後保持安靜', '訪客要登記'].sort());
    expect(out.text('A2')).toBe('晚上十一點後保持安靜\nGiữ yên lặng sau 11 giờ tối');
    expect(out.text('A5')).toBe('訪客要登記\nKhách đến thăm phải đăng ký');
    expect(out.text('B3')).toBe('禁止在房間煮食\nCấm nấu ăn trong phòng');
    expect(out.reports).toEqual([{ kind: 'marked', unchanged: 3, changed: ['晚上十一點後保持安靜'] }]);
    const t3 = fakeTranslator();
    await run(out.buf, t3.fn);
    expect(t3.sent).toEqual([]);
  });

  it('多格式文字的格子改了中文：原文格式留著，舊譯文換掉', async () => {
    const first = await run(await buildXlsx(), fakeTranslator().fn);
    const edited = await edit(first.buf, ws => {
      const v: any = ws.getCell('A3').value;
      v.richText[1].text = v.richText[1].text.replace('後再丟', '後再丟到回收區');
      ws.getCell('A3').value = { richText: v.richText };
    });
    const t = fakeTranslator();
    const out = await run(edited, t.fn);
    expect(t.sent).toEqual(['垃圾分類後再丟到回收區']);
    expect(out.text('A3')).toBe('垃圾分類後再丟到回收區\nVI(垃圾分類後再丟到回收區)');
    const runs: any[] = (out.wb.getWorksheet('守則')!.getCell('A3').value as any).richText;
    expect(runs[0]).toMatchObject({ text: '垃圾分類', font: { bold: true } });
  });

  it('舊版輸出（沒有紀錄表）：請模型比對，對不上的才重翻；比對失敗就不動', async () => {
    const first = await run(await buildXlsx(), fakeTranslator().fn);
    const legacy = await edit(first.buf, ws => {
      const wb = ws.workbook;
      wb.removeWorksheet(wb.getWorksheet(XLSX_STORE_SHEET)!.id);
      const v: any = ws.getCell('A2').value;
      v.richText[0].text = '晚上十一點後保持安靜';
      ws.getCell('A2').value = { richText: v.richText };
    });
    const t = fakeTranslator();
    t.fn.checkPairs = async (pairs) => pairs.map(p => p.source.includes('十一點'));
    const out = await run(legacy, t.fn);
    expect(t.sent).toEqual(['晚上十一點後保持安靜']);
    expect(out.text('A2')).toBe('晚上十一點後保持安靜\nGiữ yên lặng sau 11 giờ tối');
    expect(out.text('B3')).toBe('禁止在房間煮食\nCấm nấu ăn trong phòng');
    expect(out.reports[0]).toMatchObject({ kind: 'legacy', unchanged: 3, changed: ['晚上十一點後保持安靜'] });

    const t2 = fakeTranslator();
    t2.fn.checkPairs = async () => null;
    const failed = await run(legacy, t2.fn);
    expect(t2.sent).toEqual([]);
    expect(failed.reports[0]).toMatchObject({ kind: 'legacy', checkFailed: true });
  });

  it('只留譯文的輸出沒有中文可比，不寫紀錄', async () => {
    const file = new File([await buildXlsx()], '守則.xlsx');
    const [out] = await processExcel(file, ['越南文'], '', fakeTranslator().fn, noop, notCancelled, 'combined', 'translation-only');
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await out.blob.arrayBuffer());
    expect(wb.getWorksheet(XLSX_STORE_SHEET)).toBeUndefined();
  });
});
