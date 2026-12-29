// 放進檔案時的檢查：打得開嗎、檔案指紋、估計字數（src/utils/filePreflight.ts）
import { describe, expect, it } from 'vitest';
import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import { inspectFile, SCANNED_PAGE_CHARS, xmlTextChars, type PdfLoader } from '../src/utils/filePreflight';

const zipFile = async (name: string, parts: Record<string, string>) => {
  const zip = new JSZip();
  for (const [path, xml] of Object.entries(parts)) zip.file(path, xml);
  const buf = await zip.generateAsync({ type: 'uint8array' });
  return new File([buf], name);
};

describe('檔案檢查', () => {
  it('Word：算出要翻的字數（不算空白、會解開 &amp; 這類符號）和檔案指紋', async () => {
    const f = await zipFile('守則.docx', {
      '[Content_Types].xml': '<Types/>',
      'word/document.xml': '<w:document><w:body><w:p><w:r><w:t>宿舍 守則</w:t></w:r><w:r><w:t xml:space="preserve"> A&amp;B </w:t></w:r></w:p></w:body></w:document>',
      'word/header1.xml': '<w:hdr><w:p><w:r><w:t>頁首</w:t></w:r></w:p></w:hdr>',
      'word/styles.xml': '<w:styles><w:t>不算</w:t></w:styles>',
    });
    const r = await inspectFile(f);
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.chars).toBe(4 + 3 + 2);
    expect(r.hash).toBe(createHash('sha256').update(new Uint8Array(await f.arrayBuffer())).digest('hex'));
  });

  it('Excel、PowerPoint 也算得出字數', async () => {
    const x = await inspectFile(await zipFile('表.xlsx', {
      'xl/workbook.xml': '<workbook/>',
      'xl/sharedStrings.xml': '<sst><si><t>品名</t></si><si><r><t>數量</t></r></si></sst>',
      'xl/worksheets/sheet1.xml': '<worksheet><c t="inlineStr"><is><t>備註</t></is></c></worksheet>',
    }));
    expect(x).toMatchObject({ ok: true, chars: 6 });
    const p = await inspectFile(await zipFile('簡報.pptx', {
      'ppt/presentation.xml': '<p:presentation/>',
      'ppt/slides/slide1.xml': '<p:sld><a:t>安全第一</a:t></p:sld>',
      'ppt/slides/slide2.xml': '<p:sld><a:t>注意</a:t></p:sld>',
    }));
    expect(p).toMatchObject({ ok: true, chars: 6 });
  });

  it('壞掉的檔案、副檔名改過的檔案、空檔案：擋下並說明', async () => {
    const notZip = await inspectFile(new File(['這不是 Word 檔'], '壞掉的檔案.docx'));
    expect(notZip).toMatchObject({ ok: false });
    expect((notZip as { message?: string }).message).toContain('打不開');
    // 是 zip，但其實是 Excel 改成 .docx
    expect((await inspectFile(await zipFile('假的.docx', { 'xl/workbook.xml': '<workbook/>' }))).ok).toBe(false);
    expect((await inspectFile(new File([], '空的.pptx'))).ok).toBe(false);
    expect((await inspectFile(new File(['abc'], '筆記.txt'))).ok).toBe(false);
  });

  it('PDF：檢查檔頭；有文字層的頁算實際字數，掃描頁用估計值；打不開（含密碼）就擋下', async () => {
    const pdfBytes = new TextEncoder().encode('%PDF-1.7\n...');
    const loader: PdfLoader = async () => ({
      numPages: 2,
      getPage: async (n: number) => ({
        getTextContent: async () => ({ items: n === 1 ? [{ str: '工'.repeat(40) }, { str: '  ' }] : [{ str: '' }] }),
      }),
    });
    expect(await inspectFile(new File([pdfBytes], '文宣.pdf'), loader)).toMatchObject({ ok: true, chars: 40 + SCANNED_PAGE_CHARS });

    const locked: PdfLoader = async () => { throw Object.assign(new Error('No password given'), { name: 'PasswordException' }); };
    const r = await inspectFile(new File([pdfBytes], '有密碼.pdf'), locked);
    expect(r.ok).toBe(false);
    expect((r as { message?: string }).message).toContain('密碼');
    expect((await inspectFile(new File(['hello'], '假的.pdf'), loader)).ok).toBe(false);
  });

  it('同一份檔案（換了檔名也一樣）指紋相同；內容不同指紋就不同', async () => {
    const a = await inspectFile(new File([new TextEncoder().encode('%PDF-1.4 a')], 'a.pdf'), async () => ({ numPages: 0, getPage: async () => { throw new Error(); } }));
    const b = await inspectFile(new File([new TextEncoder().encode('%PDF-1.4 a')], '改名.pdf'), async () => ({ numPages: 0, getPage: async () => { throw new Error(); } }));
    const c = await inspectFile(new File([new TextEncoder().encode('%PDF-1.4 b')], 'a.pdf'), async () => ({ numPages: 0, getPage: async () => { throw new Error(); } }));
    expect(a.ok && b.ok && a.hash === b.hash).toBe(true);
    expect(a.ok && c.ok && a.hash !== c.hash).toBe(true);
  });

  it('xmlTextChars 只數指定標籤裡的字', () => {
    expect(xmlTextChars('<a:t>甲&#20057;</a:t><b>丙</b>', /<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)).toBe(2);
  });
});
