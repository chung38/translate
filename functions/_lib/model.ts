// ─── 翻譯模型 ─────────────────────────────────────────────────────────────
// 只用 OpenAI（預設 gpt-6-luna，可用 OPENAI_MODEL 換）。隱私權政策寫的也是 OpenAI，
// 要換或加翻譯服務商時，記得一起更新 public/privacy.html。
export const DEFAULT_OPENAI_MODEL = 'gpt-6-luna';
const SYSTEM_PROMPT = 'You are a helpful assistant that translates text into multiple languages and outputs only structured JSON.';
export const GLOSSARY_SYSTEM_PROMPT = 'You are a translation coordinator. You list the names and recurring terms of a document with one fixed translation each, and output only structured JSON.';
export const MATCH_SYSTEM_PROMPT = 'You check whether each translation still matches its (possibly edited) source text, and output only structured JSON.';
export const REVIEW_SYSTEM_PROMPT = 'You are a meticulous translation reviewer. You compare each translation with its source, fix only real errors, and output only structured JSON.';

export interface Provider {
  name: 'openai';
  url: string;
  key: string;
  model: string;
  options: Record<string, unknown>;   // 除了 model、messages 以外的參數
}

// review = true：第二輪校對用的模型（OPENAI_REVIEW_MODEL，沒設就跟翻譯同一個）
export function pickProvider(env: { OPENAI_API_KEY?: string; OPENAI_MODEL?: string; OPENAI_REVIEW_MODEL?: string }, review = false): Provider | null {
  if (env.OPENAI_API_KEY) {
    return {
      name: 'openai',
      url: 'https://api.openai.com/v1/chat/completions',
      key: env.OPENAI_API_KEY,
      model: (review && env.OPENAI_REVIEW_MODEL) || env.OPENAI_MODEL || DEFAULT_OPENAI_MODEL,
      options: {
        reasoning_effort: 'none',   // 翻譯不需要「思考」；開著會變慢，推理用的 token 也照輸出計費
        temperature: 0.3,           // 只有 reasoning_effort 為 none 時才能設
        response_format: { type: 'json_object' },
        max_completion_tokens: 8192,
      },
    };
  }
  return null;
}

// 模型不接受某個選填參數（回 400）時，自動調整後重送，並記住，之後的請求直接用調整後的設定。
const ADJUSTABLE = ['temperature', 'reasoning_effort', 'response_format'] as const;
const learned = new Map<string, Record<string, unknown>>();   // 模型名稱 → 調整後的參數

export function adjustForError(options: Record<string, unknown>, status: number, errorBody: any): Record<string, unknown> | null {
  if (status !== 400) return null;
  const param = String(errorBody?.error?.param ?? '');
  const message = String(errorBody?.error?.message ?? '');
  const bad = ADJUSTABLE.find(k => k in options && (param === k || message.includes(k)));
  if (!bad) return null;
  const next = { ...options };
  if (bad === 'reasoning_effort' && next.reasoning_effort === 'none') {
    next.reasoning_effort = 'low';   // 不支援 none 的模型，用最低的 low
  } else {
    delete next[bad];
    if (bad === 'reasoning_effort') delete next.temperature;   // 有在推理就不能設溫度
  }
  return next;
}

/**
 * 服務商要我們等多久再試（毫秒）：看 retry-after-ms／retry-after 標頭，
 * 沒有的話從錯誤訊息裡的「try again in 1.5s／in 20ms」找。找不到回 null。
 */
export function retryAfterMs(headers: Headers, body: any): number | null {
  const ms = Number(headers.get('retry-after-ms'));
  if (Number.isFinite(ms) && ms > 0) return ms;
  const sec = Number(headers.get('retry-after'));
  if (Number.isFinite(sec) && sec > 0) return sec * 1000;
  const m = /try again in ([\d.]+)\s*(ms|s)\b/i.exec(String(body?.error?.message ?? ''));
  if (m) return Number(m[1]) * (m[2].toLowerCase() === 'ms' ? 1 : 1000);
  return null;
}

/** 服務商帳戶沒錢了（429 但 type／code 是 insufficient_quota）：重試也沒用 */
export const isQuotaExhausted = (body: any) =>
  body?.error?.code === 'insufficient_quota' || body?.error?.type === 'insufficient_quota';

export async function callModel(provider: Provider, prompt: string, systemPrompt = SYSTEM_PROMPT): Promise<Response> {
  let options = learned.get(provider.model) ?? provider.options;
  let adjustments = 0;
  let retries = 3;
  let delay = 1000;

  while (true) {
    let response: Response;
    try {
      response = await fetch(provider.url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${provider.key}` },
        body: JSON.stringify({
          model: provider.model,
          messages: [
            { role: 'system', content: systemPrompt },
            { role: 'user', content: prompt },
          ],
          ...options,
        }),
      });
    } catch (err) {
      if (--retries > 0) {
        await new Promise(r => setTimeout(r, delay));
        delay *= 2;
        continue;
      }
      throw err;
    }

    if (response.ok) return response;

    const text = await response.text();
    let body: any = null;
    try { body = JSON.parse(text); } catch { /* 不是 JSON */ }

    const fixed = adjustments < ADJUSTABLE.length ? adjustForError(options, response.status, body) : null;
    if (fixed) {
      console.warn(`${provider.model} 不接受目前的參數，已自動調整：`, body?.error?.message);
      options = fixed;
      learned.set(provider.model, fixed);
      adjustments++;
      continue;
    }

    // 忙線（429）或服務商出錯（5xx）：在後端先短暫等一下再試；
    // 要等很久（超過 5 秒）就直接回給瀏覽器，由瀏覽器照時間排隊，不要卡住這個請求
    const wait = retryAfterMs(response.headers, body);
    if ((response.status === 429 || response.status >= 500) && !isQuotaExhausted(body) && --retries > 0 && (wait ?? 0) <= 5000) {
      await new Promise(r => setTimeout(r, Math.max(delay, wait ?? 0)));
      delay *= 2;
      continue;
    }

    const headers: Record<string, string> = { 'Content-Type': 'application/json' };
    if (wait) headers['Retry-After'] = String(Math.max(1, Math.ceil(wait / 1000)));
    return new Response(text, { status: response.status, headers });
  }
}

