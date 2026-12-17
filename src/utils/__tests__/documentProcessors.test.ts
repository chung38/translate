import { describe, it, expect } from 'vitest';
import {
  langBase,
  alreadyHasLanguage,
  neededLanguages,
  isEchoTranslation,
  stripInvalidXmlChars,
  stillNeedsLanguage,
  hasNoTranslatableText,
  mergeVerticalLabelCells,
  sanitizeOutputText,
  excelCellScopes,
} from '../documentProcessors';

// 這幾組測試專門守著前面實際出過問題的地方。
// 共通點是：型別檢查抓不到，執行時也不會噴錯，只會靜靜地不作用。

describe('langBase — App.tsx 傳的是中文顯示名，不是 ISO 代碼', () => {
  it('中文顯示名要能對應', () => {
    expect(langBase('越南文')).toBe('vi');
    expect(langBase('英文')).toBe('en');
    expect(langBase('繁體中文')).toBe('zh');
    expect(langBase('泰文')).toBe('th');
    expect(langBase('印尼文')).toBe('id');
  });

  it('ISO 代碼也要能對應', () => {
    expect(langBase('vi')).toBe('vi');
    expect(langBase('vi-VN')).toBe('vi');
    expect(langBase('en-US')).toBe('en');
    expect(langBase('zh-TW')).toBe('zh');
  });

  it('認不得的值不要當成某個語言', () => {
    expect(langBase('')).toBe('other');
    expect(langBase('克林貢語')).toBe('other');
  });
});

describe('alreadyHasLanguage — 原檔已經有譯文就不要再翻一次', () => {
  it('中文原文對越南文 → 需要翻譯', () => {
    expect(alreadyHasLanguage('企業文化', '越南文')).toBe(false);
  });

  it('中文原文對中文 → 不需要翻譯', () => {
    expect(alreadyHasLanguage('企業文化', '繁體中文')).toBe(true);
  });

  it('已經是越南文 → 不需要再翻', () => {
    expect(alreadyHasLanguage('Chính sách chất lượng', '越南文')).toBe(true);
  });

  it('越南文不可以被誤判成英文', () => {
    expect(alreadyHasLanguage('Chính sách chất lượng', '英文')).toBe(false);
  });

  it('中英混排：翻英文時跳過，翻越南文時仍要翻', () => {
    const mixed = '多說好話、多做好事、多幫助別人 Say good things, do good deeds, and help others more.';
    expect(alreadyHasLanguage(mixed, '英文')).toBe(true);
    expect(alreadyHasLanguage(mixed, '越南文')).toBe(false);
  });

  it('純數字、日期、空字串不用翻', () => {
    expect(alreadyHasLanguage('2024/10/05', '越南文')).toBe(true);
    expect(alreadyHasLanguage('   ', '越南文')).toBe(true);
    expect(alreadyHasLanguage('123 456', '越南文')).toBe(true);
  });

  it('判斷時要先去掉 [fN] 標籤', () => {
    expect(alreadyHasLanguage('[f0]企業文化[/f0]', '繁體中文')).toBe(true);
  });
});

describe('neededLanguages — 只送真正缺的語言去 API', () => {
  it('已經有越南文時只剩英文要翻', () => {
    expect(neededLanguages('Chính sách chất lượng', ['越南文', '英文'])).toEqual(['英文']);
  });

  it('兩種都缺就兩種都送', () => {
    expect(neededLanguages('品質政策', ['越南文', '英文'])).toEqual(['越南文', '英文']);
  });

  it('都不缺就一個都不送', () => {
    expect(neededLanguages('2024/10/05', ['越南文', '英文'])).toEqual([]);
  });
});

describe('isEchoTranslation — 譯文等於原文就不要重複貼', () => {
  it('型號、代碼被原樣回傳', () => {
    expect(isEchoTranslation('ISO9001:2015', 'ISO9001:2015')).toBe(true);
    expect(isEchoTranslation('CNC', 'CNC')).toBe(true);
  });

  it('只差空白或大小寫也算相同', () => {
    expect(isEchoTranslation('Customer Satisfaction', 'customer  satisfaction')).toBe(true);
  });

  it('空字串視為沒有譯文', () => {
    expect(isEchoTranslation('品質政策', '')).toBe(true);
  });

  it('真的翻譯過就不算', () => {
    expect(isEchoTranslation('品質政策', 'Chính sách chất lượng')).toBe(false);
  });

  it('比對前要先去掉標籤', () => {
    expect(isEchoTranslation('[f0]CNC[/f0]', '[f0]CNC[/f0]')).toBe(true);
  });
});

describe('正則多跳脫一層的回歸測試', () => {
  // 這一類 bug 出現過三次：documentProcessors 的 stripTags 寫成 \f（換頁字元）、
  // useTranslation 的四條標籤正則、以及 insertTranslatedSlides 的 nextFreeIndex。
  it('\\f 是換頁字元，不是字母 f', () => {
    expect(/\[\/?\f\d+\]/.test('[f0]')).toBe(false);   // 壞掉的寫法
    expect(/\[\/?f\d+\]/.test('[f0]')).toBe(true);     // 正確的寫法
  });

  it('樣板字串裡的 \\\\d 會變成「反斜線 + d」', () => {
    expect(new RegExp(`^(\\\\d+)$`).test('123')).toBe(false);  // 壞掉的寫法
    expect(new RegExp(`^(\\d+)$`).test('123')).toBe(true);     // 正確的寫法
  });
});

describe('stripInvalidXmlChars — 譯文裡的非法字元會讓整份檔案打不開', () => {
  it('去掉 XML 1.0 不允許的控制字元', () => {
    expect(stripInvalidXmlChars('Bản\u000Bdịch')).toBe('Bảndịch');
    expect(stripInvalidXmlChars('a\u0001b\u001Fc')).toBe('abc');
    expect(stripInvalidXmlChars('x\uFFFEy\uFFFFz')).toBe('xyz');
  });

  it('保留合法的空白字元', () => {
    expect(stripInvalidXmlChars('a\tb\nc\rd')).toBe('a\tb\nc\rd');
  });

  it('去掉落單的代理對，但保留完整的表情符號', () => {
    expect(stripInvalidXmlChars('a\uD83Db')).toBe('ab');       // 落單高位
    expect(stripInvalidXmlChars('a\uDE00b')).toBe('ab');       // 落單低位
    expect(stripInvalidXmlChars('a\uD83D\uDE00b')).toBe('a\uD83D\uDE00b'); // 完整的 😀
  });

  it('一般文字不受影響', () => {
    expect(stripInvalidXmlChars('Chính sách chất lượng 品質政策')).toBe('Chính sách chất lượng 品質政策');
  });
});


// ── 點檢表（表格型 DOCX）實際踩過的坑 ──────────────────────────────────
describe('stillNeedsLanguage', () => {
  it('隔壁是純數字時不能讓這一段被跳過（「序」「日期」就是這樣沒被翻到的）', () => {
    expect(stillNeedsLanguage('序', ['序', '1'], '越南文')).toBe(true);
    expect(stillNeedsLanguage('日期', ['日期', '1'], '越南文')).toBe(true);
  });

  it('隔壁真的是目標語言的譯文才跳過', () => {
    expect(stillNeedsLanguage('安全第一', ['安全第一', 'An toàn là trên hết'], '越南文')).toBe(false);
  });

  it('自己就是純數字或符號 → 不用翻', () => {
    expect(hasNoTranslatableText('1')).toBe(true);
    expect(hasNoTranslatableText('○ ╳ ╱')).toBe(true);
    expect(hasNoTranslatableText('作業前')).toBe(false);
  });
});

describe('mergeVerticalLabelCells', () => {
  const verticalCell =
    '<w:tc><w:tcPr><w:tcW w:w="568" w:type="dxa"/></w:tcPr>' +
    '<w:p><w:r><w:t>作</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>業</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>前</w:t></w:r></w:p></w:tc>';

  it('窄欄裡「每字一段」會被併成一段，整格只翻一次', () => {
    const out = mergeVerticalLabelCells(verticalCell);
    expect((out.match(/<w:p\b/g) || []).length).toBe(1);
    expect(out).toContain('data-vcell="1"');
    expect(out).toContain('<w:br/>');
  });

  it('寬欄不會被動到', () => {
    const wide = verticalCell.replace('w:w="568"', 'w:w="2000"');
    expect(mergeVerticalLabelCells(wide)).toBe(wide);
  });
});

describe('sanitizeOutputText', () => {
  it('排版用的空白標籤要保留，其他空標籤照刪', () => {
    const text = '[f0]Đơn vị[/f0][f1] [/f1][f2]Năm[/f2][f3] [/f3]';
    const kept = sanitizeOutputText(text, '越南文', new Set([1]));
    expect(kept).toContain('[f1]');
    expect(kept).not.toContain('[f3]');
  });
});

describe('excelCellScopes — Excel 以單一儲存格判斷，不再整列一起跳過', () => {
  // 堆高機作業檢點紀錄表（泰文）：同一列的「檢查方法」是中泰雙語，
  // 以前整列串起來判斷 → 同列純中文的「檢查項目」「檢點結果」24 格全部漏翻
  const row = [
    { row: 6, col: 2, text: '腳煞車及手煞車之制動裝置功能正常' },
    { row: 6, col: 3, text: '[f0]動作測試\n[/f0][f1]การทดสอบการทำงาน[/f1]' },
    { row: 6, col: 4, text: '動作測試' },
  ];
  const needs = (cells: typeof row, r: number, c: number, lang = '泰文') => {
    const own = cells.find(x => x.row === r && x.col === c)!.text;
    return stillNeedsLanguage(own, excelCellScopes(cells).get(`${r}:${c}`)!, lang);
  };

  it('隔壁是中泰雙語格，純中文格照樣要翻', () => {
    expect(needs(row, 6, 2)).toBe(true);
    expect(needs(row, 6, 4)).toBe(true);
  });

  it('本身已經有泰文的格子不重翻', () => {
    expect(needs(row, 6, 3)).toBe(false);
  });

  it('雙語表單：隔壁整格是目標語言（沒有中文）才算現成譯文', () => {
    const pair = [
      { row: 1, col: 1, text: '目視' },
      { row: 1, col: 2, text: 'การมองเห็นด้วยตาเปล่า' },
    ];
    expect(needs(pair, 1, 1)).toBe(false);
  });

  it('隔壁是數字或代碼，不能讓中文格被跳過', () => {
    const cells = [
      { row: 2, col: 1, text: '1' },
      { row: 2, col: 2, text: '目視' },
      { row: 2, col: 3, text: 'SH-213' },
    ];
    expect(needs(cells, 2, 2)).toBe(true);
  });
});
