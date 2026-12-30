// 台灣行政用語（監理機關、報廢、過戶）：模型常照字面或照越南的制度翻，讀者會誤會
// 越南文譯法照新北市政府交通局越南文資料：公路監理機關 = cơ quan đăng kiểm đường bộ、報廢 = báo hủy、過戶 = sang tên
import { describe, expect, it } from 'vitest';
import {
  buildGlossaryPrompt, buildReviewPrompt, buildTranslatePrompt, docGuideSection, fixedTermFor, taiwanTermLines,
} from '../functions/_lib/prompt';

describe('taiwanTermLines', () => {
  it('原文有出現才放規則，越南文給固定譯法、提醒不要用 thanh lý', () => {
    const lines = taiwanTermLines(['請向監理機關辦理報廢'], ['越南文']).join('\n');
    expect(lines).toContain('cơ quan đăng kiểm đường bộ');
    expect(lines).toContain('báo hủy');
    expect(lines).toContain('thanh lý');
    expect(taiwanTermLines(['打開總電源'], ['越南文'])).toEqual([]);
  });
  it('其他語言沒有查到官方譯法：只講意思，不硬給譯名', () => {
    const lines = taiwanTermLines(['請向監理站辦理過戶'], ['印尼文']).join('\n');
    expect(lines).toContain('不是單純驗車的檢驗站');
    expect(lines).not.toContain('đăng kiểm');
    expect(lines).not.toContain('sang tên');
  });
});

describe('翻譯、校對、對照表的指令都帶到', () => {
  it('翻譯指令', () => {
    const p = buildTranslatePrompt({ texts: ['請向監理機關辦理報廢'], languages: ['越南文'], industry: '' });
    expect(p).toContain('台灣行政用語');
    expect(p).toContain('báo hủy');
    expect(buildTranslatePrompt({ texts: ['打開總電源'], languages: ['越南文'], industry: '' })).not.toContain('台灣行政用語');
  });
  it('校對指令：譯成 thanh lý 要改', () => {
    const p = buildReviewPrompt({ items: [{ source: '請向監理機關辦理報廢', translation: 'Vui lòng làm thủ tục thanh lý tại cơ quan đăng kiểm' }], language: '越南文', industry: '' });
    expect(p).toContain('台灣行政用語譯錯也要改');
    expect(p).toContain('báo hủy');
  });
  it('對照表指令', () => {
    const p = buildGlossaryPrompt({ texts: ['車輛已移轉', '請向監理機關辦理過戶手續'], languages: ['越南文'], industry: '' });
    expect(p).toContain('sang tên');
    expect(p).toContain('cơ quan đăng kiểm đường bộ');
  });
});

describe('fixedTermFor', () => {
  it('對照表裡模型自己整理的「報廢 = thanh lý」換成固定譯法；別的詞不動', () => {
    expect(fixedTermFor('報廢', '越南文')).toBe('báo hủy');
    expect(fixedTermFor('監理站', '越南文')).toBe('cơ quan đăng kiểm đường bộ');
    expect(fixedTermFor('報廢手續', '越南文')).toBeUndefined();
    expect(fixedTermFor('報廢', '印尼文')).toBeUndefined();
    const section = docGuideSection({ glossary: [{ zh: '報廢', tr: { 越南文: 'thanh lý' } }], address: {} }, ['越南文'], 17);
    expect(section).toContain('báo hủy');
    expect(section).not.toContain('thanh lý');
  });
});
