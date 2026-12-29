// Word「更新翻譯」：客戶改了移件翻翻好的雙語檔裡某一段中文，再上傳時只重翻那一段（src/utils/docxUpdate.ts、processDocx）
// 測試內容都是編的
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { processDocx, type DocxUpdateReport, type TranslateBatchFn } from '../src/utils/documentProcessors';
import {
  applyLegacyChanges, docxSourceText, findLegacyPairs, planDocxUpdate, refreshMarkedParagraphs, sourceFingerprint, stripYctRanges,
} from '../src/utils/docxUpdate';

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const VI: Record<string, string> = {
  '宿舍守則': 'Nội quy ký túc xá',
  '晚上十點後保持安靜': 'Giữ yên lặng sau 10 giờ tối',
  '晚上十一點後保持安靜': 'Giữ yên lặng sau 11 giờ tối',
  '垃圾分類後再丟': 'Phân loại rác trước khi vứt',
  '禁止在房間煮食': 'Cấm nấu ăn trong phòng',
  '新增：訪客要登記': 'Bổ sung: khách đến thăm phải đăng ký',
};

/** 假的翻譯：記下送了哪些文字 */
function fakeTranslator() {
  const sent: string[] = [];
  const fn = async (texts: string[], langs: string[]) => texts.map(t => {
    const plain = t.replace(/\[\/?f\d+\]/g, '');
    sent.push(plain);
    const tr = VI[plain] ?? `VI(${plain})`;
    return Object.fromEntries(langs.map(l => [l, /\[f\d+\]/.test(t) ? t.replace(/\[f(\d+)\][\s\S]*?\[\/f\1\]/, `[f$1]${tr}[/f$1]`).replace(/\[f(\d+)\][^\[]*\[\/f\1\]/g, (m, id) => (m.includes(tr) ? m : `[f${id}][/f${id}]`)) : tr]));
  });
  return { fn: fn as TranslateBatchFn, sent };
}

const para = (t: string) => `<w:p><w:r><w:rPr><w:rFonts w:ascii="標楷體" w:hAnsi="標楷體"/></w:rPr><w:t>${t}</w:t></w:r></w:p>`;

async function buildDocx(paras: string[]): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${paras.join('')}<w:sectPr/></w:body></w:document>`);
  return zip.generateAsync({ type: 'arraybuffer' });
}
const asFile = (buf: ArrayBuffer, name: string) => Object.assign(new Uint8Array(buf), { name }) as unknown as File;
const noop = () => {};
const notCancelled = { current: false } as any;

async function run(buf: ArrayBuffer, batch: TranslateBatchFn) {
  const reports: DocxUpdateReport[] = [];
  const [out] = await processDocx(asFile(buf, '守則.docx'), ['越南文'], '', batch, noop, notCancelled, 'combined', 'bilingual', r => reports.push(r));
  const outBuf = await out.blob.arrayBuffer();
  const xml = await (await JSZip.loadAsync(outBuf)).file('word/document.xml')!.async('text');
  return { xml, buf: outBuf, reports };
}
async function editXml(buf: ArrayBuffer, edit: (xml: string) => string): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(buf);
  zip.file('word/document.xml', edit(await zip.file('word/document.xml')!.async('text')));
  return zip.generateAsync({ type: 'arraybuffer' });
}
const count = (s: string, sub: string) => s.split(sub).length - 1;

const ORIGINAL = ['宿舍守則', '晚上十點後保持安靜', '垃圾分類後再丟', '禁止在房間煮食'].map(para);

describe('指紋與書籤', () => {
  it('指紋不管空白；書籤外面才算原文', () => {
    expect(sourceFingerprint('晚上 十點')).toBe(sourceFingerprint('晚上十點'));
    expect(sourceFingerprint('晚上十點')).not.toBe(sourceFingerprint('晚上十一點'));
    const p = '<w:p><w:r><w:t>甲乙</w:t></w:r><w:bookmarkStart w:id="9" w:name="_YCT_vi_x"/><w:r><w:t>A B</w:t></w:r><w:bookmarkEnd w:id="9"/></w:p>';
    expect(docxSourceText(p)).toBe('甲乙');
    expect(stripYctRanges(p)).toBe('<w:p><w:r><w:t>甲乙</w:t></w:r></w:p>');
  });
});

describe('新版輸出（有書籤）', () => {
  it('第一次翻譯：每段譯文都包在書籤裡', async () => {
    const t = fakeTranslator();
    const { xml, reports } = await run(await buildDocx(ORIGINAL), t.fn);
    expect(count(xml, 'w:name="_YCT_vi_')).toBe(4);
    expect(xml).toContain('Giữ yên lặng sau 10 giờ tối');
    expect(reports).toEqual([]);   // 一般檔案：沒有更新報告
    expect(planDocxUpdate(xml)).toEqual({ marked: true, changedChars: 0, checkChars: 0 });
  });

  it('原封不動再上傳：一段都不送、譯文不重複', async () => {
    const first = await run(await buildDocx(ORIGINAL), fakeTranslator().fn);
    const t = fakeTranslator();
    const again = await run(first.buf, t.fn);
    expect(t.sent).toEqual([]);
    expect(count(again.xml, 'Giữ yên lặng sau 10 giờ tối')).toBe(1);
    expect(again.reports).toEqual([{ kind: 'marked', unchanged: 4, changed: [] }]);
  });

  it('客戶改了一段中文、加了一段新的：只重翻這兩段，舊譯文換掉，其他段落不動', async () => {
    const first = await run(await buildDocx(ORIGINAL), fakeTranslator().fn);
    const edited = await editXml(first.buf, xml => xml
      .replace('<w:t>晚上十點後保持安靜</w:t>', '<w:t>晚上十一點後保持安靜</w:t>')
      // 新段落放在一段雙語段落前面：不能因為下一段有越南文就被跳過
      .replace(/(<w:p\b[^>]*>(?:(?!<w:p\b)[\s\S])*?禁止在房間煮食)/, `${para('新增：訪客要登記')}$1`));
    expect(planDocxUpdate(await (await JSZip.loadAsync(edited)).file('word/document.xml')!.async('text')))
      .toEqual({ marked: true, changedChars: '晚上十一點後保持安靜'.length + '新增：訪客要登記'.length, checkChars: 0 });

    const t = fakeTranslator();
    const out = await run(edited, t.fn);
    expect(t.sent.sort()).toEqual(['新增：訪客要登記', '晚上十一點後保持安靜'].sort());
    expect(out.xml).not.toContain('Giữ yên lặng sau 10 giờ tối');
    expect(out.xml).toContain('Giữ yên lặng sau 11 giờ tối');
    expect(out.xml).toContain('Bổ sung: khách đến thăm phải đăng ký');
    expect(count(out.xml, 'Cấm nấu ăn trong phòng')).toBe(1);
    expect(out.reports).toEqual([{ kind: 'marked', unchanged: 3, changed: ['晚上十一點後保持安靜'] }]);
    expect(out.xml).not.toContain('data-yct');
    // 第三次上傳：剛改的段落也有新指紋，不會再重翻
    const t3 = fakeTranslator();
    await run(out.buf, t3.fn);
    expect(t3.sent).toEqual([]);
  });

  it('客戶自己改了譯文、中文沒動：保留客戶的譯文', async () => {
    const first = await run(await buildDocx(ORIGINAL), fakeTranslator().fn);
    const edited = await editXml(first.buf, xml => xml.replace('Phân loại rác trước khi vứt', 'Phân loại rác trước khi bỏ'));
    const t = fakeTranslator();
    const out = await run(edited, t.fn);
    expect(t.sent).toEqual([]);
    expect(out.xml).toContain('Phân loại rác trước khi bỏ');
  });

  it('客戶把一段中文刪光：舊譯文也拿掉', () => {
    const p = '<w:p><w:bookmarkStart w:id="880001" w:name="_YCT_vi_abc"/><w:r><w:t>Old</w:t></w:r><w:bookmarkEnd w:id="880001"/></w:p>';
    const r = refreshMarkedParagraphs(p);
    expect(r.xml).not.toContain('Old');
    expect(r.changed).toEqual([]);
  });
});

describe('舊版輸出（沒有書籤）', () => {
  // 用新版輸出改回舊版的樣子：拿掉書籤，換行前沒有空白
  const toLegacy = (xml: string) => xml
    .replace(/<w:bookmark(?:Start|End)\b[^>]*\/>/g, '')
    .replace(/<w:r><w:t xml:space="preserve"> <\/w:t><w:br\/><\/w:r>/g, '<w:r><w:br/></w:r>');

  it('認得出舊版的雙語段落；客戶自己做的雙語文件不算', async () => {
    const first = await run(await buildDocx(ORIGINAL), fakeTranslator().fn);
    const legacy = toLegacy(first.xml);
    const found = findLegacyPairs(legacy, 'k');
    expect(found.pairs.map(p => [p.source, p.translation])).toEqual([
      ['宿舍守則', 'Nội quy ký túc xá'],
      ['晚上十點後保持安靜', 'Giữ yên lặng sau 10 giờ tối'],
      ['垃圾分類後再丟', 'Phân loại rác trước khi vứt'],
      ['禁止在房間煮食', 'Cấm nấu ăn trong phòng'],
    ]);
    expect(planDocxUpdate(legacy)?.marked).toBe(false);
    expect(planDocxUpdate(legacy)?.checkChars).toBeGreaterThan(0);
    const homemade = '<w:p><w:r><w:t>宿舍守則</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>Nội quy</w:t></w:r></w:p>';
    expect(findLegacyPairs(homemade.repeat(5), 'k').pairs).toEqual([]);
    expect(applyLegacyChanges(found.xml, new Set())).toBe(legacy);
  });

  it('請模型比對，對不上的才重翻；比對失敗就一段都不動', async () => {
    const first = await run(await buildDocx(ORIGINAL), fakeTranslator().fn);
    const legacyBuf = await editXml(first.buf, xml => toLegacy(xml).replace('<w:t>晚上十點後保持安靜</w:t>', '<w:t>晚上十一點後保持安靜</w:t>'));

    const t = fakeTranslator();
    const checked: { source: string; translation: string }[][] = [];
    t.fn.checkPairs = async (pairs) => { checked.push(pairs); return pairs.map(p => p.source.includes('十一點')); };
    const out = await run(legacyBuf, t.fn);
    expect(checked[0]).toHaveLength(4);
    expect(t.sent).toEqual(['晚上十一點後保持安靜']);
    expect(out.xml).not.toContain('sau 10 giờ');
    expect(out.xml).toContain('Giữ yên lặng sau 11 giờ tối');
    expect(count(out.xml, 'Cấm nấu ăn trong phòng')).toBe(1);
    expect(out.reports).toEqual([{ kind: 'legacy', unchanged: 3, changed: ['晚上十一點後保持安靜'] }]);
    expect(count(out.xml, 'w:name="_YCT_vi_')).toBe(1);   // 重翻的那段換成新版書籤

    const t2 = fakeTranslator();
    t2.fn.checkPairs = async () => null;
    const failed = await run(legacyBuf, t2.fn);
    expect(t2.sent).toEqual([]);
    expect(failed.reports[0]).toMatchObject({ kind: 'legacy', checkFailed: true, changed: [] });
    expect(failed.xml).toContain('sau 10 giờ');
  });
});
