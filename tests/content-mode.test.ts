import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  processDocx,
  processExcel,
  replaceDocxParagraphText,
  isWellFormedXml,
  type ContentMode,
} from '../src/utils/documentProcessors';

// 「只輸出譯文」：Word、Excel 的原文換成譯文，格式和版面不動；
// 原本就已經是目標語言的段落／儲存格保持原樣。預設仍是原文＋譯文。

const VI: Record<string, string> = {
  '品質政策': 'Chính sách chất lượng',
  '重要：': 'Quan trọng: ',
  '請戴安全帽': 'Vui lòng đội mũ bảo hiểm',
  '廠商': 'Nhà cung cấp',
  '作業前': 'Trước khi làm việc',
  '作業後': 'Sau khi làm việc',
};

/** 假的翻譯 API：[fN] 標籤照樣保留，標籤裡的中文照表換成越南文 */
const fakeTranslate = async (texts: string[], langs: string[]) =>
  texts.map(t => {
    const one = (s: string) => VI[s.trim()] ?? s;
    const translated = /\[f\d+\]/.test(t)
      ? t.replace(/\[f(\d+)\]([\s\S]*?)\[\/f\1\]/g, (_m, id, inner) => `[f${id}]${one(inner)}[/f${id}]`)
      : one(t);
    const r: Record<string, string> = {};
    for (const l of langs) r[l] = translated;
    return r;
  });

const noop = () => {};
// Node 的 File 不是 JSZip 認得的 Blob（瀏覽器才是）；processDocx 直接把 file 丟給 JSZip，
// 所以測試用帶檔名的 Uint8Array 代替
const docxFile = (buf: ArrayBuffer, name: string) => Object.assign(new Uint8Array(buf), { name }) as unknown as File;
const notCancelled = { current: false } as any;

// ─── replaceDocxParagraphText ───────────────────────────────────────────

describe('replaceDocxParagraphText — 只留譯文時怎麼換掉段落裡的原文', () => {
  const NEW = '<w:r><w:t xml:space="preserve">XIN CHAO</w:t></w:r>';

  it('段落屬性留著，原文 run 全部拿掉，譯文放在原文的位置', () => {
    const p = '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:bookmarkStart w:id="0" w:name="a"/>'
      + '<w:r><w:rPr><w:b/></w:rPr><w:t>品質</w:t></w:r><w:r><w:t>政策</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>';
    const out = replaceDocxParagraphText(p, NEW);
    expect(out).toBe('<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:bookmarkStart w:id="0" w:name="a"/>'
      + NEW + '<w:bookmarkEnd w:id="0"/></w:p>');
    expect(out).not.toContain('品質');
  });

  it('圖片、分頁符號的 run 留著，只拿掉文字', () => {
    const p = '<w:p><w:r><w:drawing><wp:inline/></w:drawing></w:r>'
      + '<w:r><w:t>說明文字</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>';
    const out = replaceDocxParagraphText(p, NEW);
    expect(out).toContain('<w:drawing><wp:inline/></w:drawing>');
    expect(out).toContain('<w:br w:type="page"/>');
    expect(out).toContain('XIN CHAO');
    expect(out).not.toContain('說明文字');
    // 譯文在圖片後面、分頁符號前面，順序跟原文一樣
    expect(out.indexOf('drawing')).toBeLessThan(out.indexOf('XIN CHAO'));
    expect(out.indexOf('XIN CHAO')).toBeLessThan(out.indexOf('w:type="page"'));
  });

  it('沒有可拿掉的文字 run 時，譯文接在段落最後', () => {
    const p = '<w:p><w:r><w:drawing/></w:r></w:p>';
    expect(replaceDocxParagraphText(p, NEW)).toBe('<w:p><w:r><w:drawing/></w:r>' + NEW + '</w:p>');
  });

  it('超連結裡的文字：譯文留在超連結裡', () => {
    const p = '<w:p><w:hyperlink r:id="rId5"><w:r><w:t>官網</w:t></w:r></w:hyperlink></w:p>';
    expect(replaceDocxParagraphText(p, NEW)).toBe('<w:p><w:hyperlink r:id="rId5">' + NEW + '</w:hyperlink></w:p>');
  });
});

// ─── processDocx ────────────────────────────────────────────────────────

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

async function buildDocx(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '</Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    + '</Relationships>');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>`
    // 1) 原本就是越南文、置中 → 不動
    + '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>An toàn là trên hết</w:t></w:r></w:p>'
    // 2) 一般中文段落（置中、粗體）
    + '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>品質政策</w:t></w:r></w:p>'
    // 3) 兩種格式的 run、兩端對齊
    + '<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>重要：</w:t></w:r><w:r><w:t>請戴安全帽</w:t></w:r></w:p>'
    // 4) 表格裡的格子
    + '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>'
    + '<w:p><w:r><w:t>廠商</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    + '<w:sectPr/></w:body></w:document>');
  return zip.generateAsync({ type: 'arraybuffer' });
}

async function runDocx(mode?: ContentMode) {
  const file = docxFile(await buildDocx(), '說明.docx');
  const [out] = await processDocx(file, ['越南文'], '', fakeTranslate, noop, notCancelled, 'combined', mode);
  const zip = await JSZip.loadAsync(await out.blob.arrayBuffer());
  return { name: out.name, xml: (await zip.file('word/document.xml')!.async('text')) };
}

describe('processDocx：原文與譯文之間、對照表', () => {
  it('換行前留一個空白，複製文字時原文和譯文不會黏在一起', async () => {
    const { xml } = await runDocx();
    expect(xml).toMatch(/<w:t>廠商<\/w:t><\/w:r><w:bookmarkStart [^>]*\/><w:r><w:t xml:space="preserve"> <\/w:t><w:br\/><\/w:r>/);
    expect(xml).not.toMatch(/廠商<\/w:t><\/w:r><w:r><w:br\/>/);
  });

  it('開始翻譯前把整份文件（依順序、只有要翻的段落）交給 prepareDocument 一次', async () => {
    const seen: string[][] = [];
    const batch = Object.assign((texts: string[], langs: string[]) => fakeTranslate(texts, langs), {
      prepareDocument: async (texts: string[]) => { seen.push(texts.map(t => t.replace(/\[\/?f\d+\]/g, ''))); },
    });
    const file = docxFile(await buildDocx(), '說明.docx');
    await processDocx(file, ['越南文'], '', batch, noop, notCancelled, 'combined');
    expect(seen).toHaveLength(1);
    expect(seen[0]).toEqual(['品質政策', '重要：請戴安全帽', '廠商']);
  });
});

describe('processDocx：原文＋譯文 / 只留譯文', () => {
  it('沒指定時維持原本的雙語輸出', async () => {
    const { xml } = await runDocx();
    expect(xml).toContain('品質政策');
    expect(xml).toContain('Chính sách chất lượng');
    expect(xml).toContain('請戴安全帽');
    expect(xml).toContain('Vui lòng đội mũ bảo hiểm');
    expect(xml).toContain('<w:br/>');
  });

  it('只留譯文：中文都換成越南文，格式和段落屬性保留', async () => {
    const { xml, name } = await runDocx('translation-only');
    expect(isWellFormedXml(xml)).toBe(true);
    expect(name).toBe('translated_說明.docx');
    for (const zh of ['品質政策', '重要：', '請戴安全帽', '廠商']) expect(xml).not.toContain(zh);
    expect(xml).toContain('Chính sách chất lượng');
    expect(xml).toContain('Vui lòng đội mũ bảo hiểm');
    expect(xml).toContain('Nhà cung cấp');
    // 不用再換行接在原文後面
    expect(xml).not.toContain('<w:br/>');

    const first = xml.match(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*Chính sách chất lượng[\s\S]*?<\/w:p>/)![0];
    expect(first).toContain('<w:jc w:val="center"/>');   // 段落置中留著
    expect(first).toContain('<w:b/>');                    // 粗體留著
    expect(first).toContain('w:val="32"');                // 字級留著

    const second = xml.match(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*Quan trọng[\s\S]*?<\/w:p>/)![0];
    expect(second).toContain('FF0000');                   // 紅字那段的顏色留著
    expect(second).toContain('Vui lòng đội mũ bảo hiểm');
    expect(second).toContain('<w:jc w:val="left"/>');     // 兩端對齊改靠左，拼音文字才不會被拉開
  });

  it('只留譯文：原本就是越南文的段落、表格結構不動', async () => {
    const { xml } = await runDocx('translation-only');
    expect(xml).toContain('<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>An toàn là trên hết</w:t></w:r></w:p>');
    expect(xml).toContain('<w:gridCol w:w="3000"/>');
    expect(xml.match(/<w:p\b/g)!.length).toBe(4);
  });

  it('只留譯文＋兩種語言合成一個檔：兩個譯文上下排，沒有原文', async () => {
    const file = docxFile(await buildDocx(), '說明.docx');
    const [out] = await processDocx(file, ['越南文', '英文'], '', fakeTranslate, noop, notCancelled, 'combined', 'translation-only');
    const zip = await JSZip.loadAsync(await out.blob.arrayBuffer());
    const xml = await zip.file('word/document.xml')!.async('text');
    expect(isWellFormedXml(xml)).toBe(true);
    expect(xml).not.toContain('品質政策');
    const first = xml.match(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*Chính sách chất lượng[\s\S]*?<\/w:p>/)![0];
    // 假 API 兩種語言回一樣的字：出現兩次、中間一個換行
    expect(first.match(/Chính sách chất lượng/g)!.length).toBe(2);
    expect(first.match(/<w:br\/>/g)!.length).toBe(1);
  });
});

// ─── processExcel ───────────────────────────────────────────────────────

async function buildXlsx(): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('點檢表');
  ws.getColumn(1).width = 30;
  ws.getColumn(2).width = 30;
  ws.getCell('A1').value = '品質政策';
  ws.getCell('A1').font = { name: '標楷體', size: 14, bold: true };
  ws.getCell('A2').value = { richText: [
    { text: '重要：', font: { color: { argb: 'FFFF0000' }, size: 12 } },
    { text: '請戴安全帽', font: { size: 12 } },
  ] };
  ws.getCell('A3').value = 'Chính sách chất lượng';   // 原本就是越南文
  ws.getCell('A4').value = 2024;
  ws.getCell('A5').value = '作業前';
  ws.getCell('B5').value = '作業後';
  ws.getCell('B5').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  ws.mergeCells('A6:B6');
  ws.getCell('A6').value = '廠商';
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

async function runXlsx(mode?: ContentMode) {
  const file = new File([await buildXlsx()], '點檢表.xlsx');
  const [out] = await processExcel(file, ['越南文'], '', fakeTranslate, noop, notCancelled, 'combined', mode);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await out.blob.arrayBuffer());
  const ws = wb.getWorksheet('點檢表')!;
  const text = (addr: string) => {
    const v: any = ws.getCell(addr).value;
    if (v && typeof v === 'object' && Array.isArray(v.richText)) return v.richText.map((r: any) => r.text).join('');
    return v;
  };
  return { ws, text };
}

describe('processExcel：原文＋譯文 / 只留譯文', () => {
  it('沒指定時維持原本的雙語輸出', async () => {
    const { text } = await runXlsx();
    expect(text('A1')).toBe('品質政策\nChính sách chất lượng');
    expect(text('A2')).toBe('重要：請戴安全帽\nQuan trọng: Vui lòng đội mũ bảo hiểm');
  });

  it('只留譯文：格子裡只有越南文，沒有多出來的換行', async () => {
    const { text } = await runXlsx('translation-only');
    expect(text('A1')).toBe('Chính sách chất lượng');
    expect(text('A2')).toBe('Quan trọng: Vui lòng đội mũ bảo hiểm');
    expect(text('A5')).toBe('Trước khi làm việc');
    expect(text('B5')).toBe('Sau khi làm việc');
    expect(text('A6')).toBe('Nhà cung cấp');
  });

  it('只留譯文：字型、顏色、底色、合併儲存格保留', async () => {
    const { ws } = await runXlsx('translation-only');
    const a1: any = ws.getCell('A1').value;
    expect(a1.richText[0].font.bold).toBe(true);
    expect(a1.richText[0].font.size).toBe(14);
    const a2: any = ws.getCell('A2').value;
    expect(a2.richText[0].text).toBe('Quan trọng: ');
    expect(a2.richText[0].font.color.argb).toBe('FFFF0000');
    expect((ws.getCell('B5').fill as any).fgColor.argb).toBe('FFFFFF00');
    expect(ws.getCell('B6').isMerged).toBe(true);
  });

  it('只留譯文：原本就是越南文的格子、數字格不動', async () => {
    const { text } = await runXlsx('translation-only');
    expect(text('A3')).toBe('Chính sách chất lượng');
    expect(text('A4')).toBe(2024);
  });
});
