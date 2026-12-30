import React from 'react';
import { motion, AnimatePresence } from 'motion/react';

interface TranslationProgressProps {
  status: string;
  statusMessage: string;
  progress: number;
  files?: File[];
  /** 保留給呼叫端相容；每一份的進度改在第一步的檔案列上顯示，這裡不再重複列出 */
  fileProgress?: Record<string, number>;
}

/**
 * 「正在處理第 1 / 2 份文件: 很長的檔名.pdf（說明）」拆成兩行：
 * 第一行是進度、第二行是檔名（太長就截斷，滑過去看完整檔名），不會擠成一團、壓到百分比。
 */
export function splitStatusMessage(message: string): { head: string; name: string } {
  const m = /^(正在處理第\s*\d+\s*\/\s*\d+\s*份文件)\s*[:：]\s*(.+)$/.exec(message || '');
  return m ? { head: m[1], name: m[2] } : { head: message || '', name: '' };
}

export const TranslationProgress: React.FC<TranslationProgressProps> = React.memo(({
  status,
  statusMessage,
  progress,
  files = [],
}) => {
  const running = status === 'processing' || status === 'translating' || status === 'generating';
  const { head, name } = splitStatusMessage(statusMessage);
  return (
    <AnimatePresence>
      {(status !== 'idle' && status !== 'error') && (
        <motion.div
          initial={{ opacity: 0, height: 0 }}
          animate={{ opacity: 1, height: 'auto' }}
          exit={{ opacity: 0, height: 0 }}
          className="tprog"
        >
          <div className="tprog__row">
            <span className="tprog__head" title={statusMessage}>{head}</span>
            {/* 好幾份文件時這是全部的進度；每一份的進度在第一步的檔案列上 */}
            {running && <span className="tprog__pct">{files.length > 1 ? `全部 ${progress}%` : `${progress}%`}</span>}
          </div>
          {name && <p className="tprog__name" title={name}>{name}</p>}
          <div className="tprog__bar">
            <motion.div
              initial={{ width: 0 }}
              animate={{ width: `${progress}%` }}
              className="tprog__fill"
            />
          </div>

        </motion.div>
      )}
    </AnimatePresence>
  );
});
