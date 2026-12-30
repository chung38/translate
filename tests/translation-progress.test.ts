import { describe, expect, it } from 'vitest';
import { splitStatusMessage } from '../src/components/TranslationProgress';

describe('splitStatusMessage（翻譯中的進度文字拆成兩行）', () => {
  it('進度一行、檔名一行', () => {
    expect(splitStatusMessage('正在處理第 1 / 1 份文件: 稅務局公告.pdf')).toEqual({ head: '正在處理第 1 / 1 份文件', name: '稅務局公告.pdf' });
  });
  it('檔名後面的說明跟著檔名', () => {
    expect(splitStatusMessage('正在處理第 2 / 3 份文件: 宿舍守則.docx（12 小時內重試，不再扣額度）'))
      .toEqual({ head: '正在處理第 2 / 3 份文件', name: '宿舍守則.docx（12 小時內重試，不再扣額度）' });
  });
  it('其他訊息整句放第一行', () => {
    expect(splitStatusMessage('翻譯完成！')).toEqual({ head: '翻譯完成！', name: '' });
    expect(splitStatusMessage('')).toEqual({ head: '', name: '' });
  });
});
