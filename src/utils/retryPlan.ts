// 翻譯 API 出錯時要不要自動重試、等多久（前端 useTranslation 用）
// 使用的人多時 OpenAI 會回「忙線」（429），要照它說的時間排隊重試；
// 但每日上限、服務商額度用完這種重試也沒用的，要馬上告訴使用者。

/** 翻譯 API 回的錯誤：帶著狀態碼、錯誤代碼、要等幾秒再試，用來決定要不要自動重試 */
export class TranslateApiError extends Error {
  constructor(message: string, public status: number, public code?: string, public retryAfterSec?: number) {
    super(message);
    this.name = 'TranslateApiError';
  }
}

/**
 * 這個錯誤要不要自動重試、等多久（毫秒）。不重試回 null。
 *   每日上限、服務商額度用完、沒登入、沒權限：重試也沒用
 *   忙線（429）、服務商出錯（502～504）：照服務商說的時間等，沒說就 3、6、12…秒，最多等 1 分鐘
 */
export function retryPlan(err: unknown, retryCount: number): { waitMs: number; reason: string } | null {
  const e = err as any;
  const jitter = Math.random() * 1500;
  if (e instanceof TranslateApiError) {
    if (e.code === 'DAILY_LIMIT' || e.code === 'PROVIDER_QUOTA') return null;
    const busy = e.status === 429 || e.status === 502 || e.status === 503 || e.status === 504;
    if (!busy || retryCount >= 8) return null;
    const base = e.retryAfterSec && e.retryAfterSec > 0 ? e.retryAfterSec * 1000 : Math.pow(2, retryCount) * 3000;
    return { waitMs: Math.min(60_000, base) + jitter, reason: e.status === 429 ? 'Rate limit' : 'Server busy' };
  }
  const msg = String(e?.message ?? '');
  const isNetworkError = msg.includes('Load failed') || msg.includes('Failed to fetch') || e?.name === 'TypeError' || msg.includes('NetworkError') || e?.name === 'AbortError';
  const isJsonError = msg.includes('無法解析 API 回傳的 JSON 格式') || msg.includes('API 回傳格式不正確') || msg.includes('API 回傳筆數不一致') || msg.includes('翻譯回傳筆數不一致') || msg.includes('Invalid JSON from server');
  if ((isNetworkError || isJsonError) && retryCount < 10) return { waitMs: 3000 + jitter, reason: isJsonError ? 'JSON Parse Error' : 'Network error' };
  return null;
}
