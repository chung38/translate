// Cloudflare Pages Function — /api/translate：翻譯一批文字
//
// 瀏覽器只送「要翻的句子、目標語言、產業別」，翻譯指令由後端組（functions/_lib/prompt.ts），
// 所以這個 API 只能拿來翻譯。每次呼叫依序檢查：
//   1. 已登入、Email 已驗證
//   2. 帳號沒被停用
//   3. 帶著有效的工作單（X-Job-Id，開始翻譯每份檔案時由 /api/jobs 發出並扣額度），
//      而且這張工作單的字數、次數、語言都沒超出（免費試用每份檔案字數較少）；資料庫出錯時擋下
//      沒接 D1 時退回舊方式：比對 Firestore 的額度與翻譯紀錄筆數
//   4. 每人每日次數上限（管理員不限）
// 共用的程式在 functions/_lib/。
//
// mode: 'glossary' 是翻譯前的第一步：整理整份文件的人名、專有名詞對照表與稱呼（只回對照表）。
// mode: 'match' 是更新翻譯（舊版輸出）：比對每段譯文還對不對得上改過的中文，只回對不上的編號；
//                字數算在工作單另外的「比對」額度，不能拿來翻譯。
// mode: 'review' 是第二輪校對：瀏覽器送「原文＋譯文」，模型只回需要修正的那幾筆。
// 檢查步驟、額度與次數上限都跟翻譯一樣（校對也算一次）。
import type { Env } from '../_lib/env';
import { jsonFor, errorBody, corsHeaders } from '../_lib/http';
import { authenticate } from '../_lib/auth';
import { loadMe } from '../_lib/account';
import { freeFileChars, freeQuota, markJobSucceeded, tierOf, useJob, wanChars, type JobCheck } from '../_lib/credits';
import { pruneUsage, takeDailySlot } from '../_lib/limits';
import { callModel, GLOSSARY_SYSTEM_PROMPT, isQuotaExhausted, MATCH_SYSTEM_PROMPT, pickProvider, REVIEW_SYSTEM_PROMPT } from '../_lib/model';
import { buildGlossaryPrompt, buildMatchPrompt, buildReviewPrompt, buildTranslatePrompt, parseGlossaryRequest, parseMatchRequest, parseReviewRequest, parseTranslateRequest } from '../_lib/prompt';

export const onRequestPost: PagesFunction<Env> = async (context) => {
  const { request, env } = context;
  const json = jsonFor(env, request, 'POST, OPTIONS');

  // ── 1. 身分 ────────────────────────────────────────────────────────────
  const auth = await authenticate(request, env);
  if (!('user' in auth)) {
    const message = auth.status === 401 ? '請先登入後再使用翻譯功能。' : auth.message;
    return json(errorBody(message), auth.status);
  }
  const { user, idToken } = auth;

  // ── 2. 帳號狀態 ────────────────────────────────────────────────────────
  const me = await loadMe(env, user, idToken);
  if (me.pendingDeletion) return json(errorBody('此帳號已停用。'), 403);

  // 瀏覽器只送要翻的句子（或要校對的原文＋譯文）、目標語言、產業別；指令在後端組（functions/_lib/prompt.ts）
  let body: any;
  try {
    body = await request.json();
  } catch {
    return json(errorBody('無效的請求內容'), 400);
  }
  const isReview = body?.mode === 'review';
  const isGlossary = body?.mode === 'glossary';
  const isMatch = body?.mode === 'match';

  const provider = pickProvider(env, isReview);
  if (!provider) {
    return json(errorBody('尚未設定翻譯服務金鑰，請到 Cloudflare → Settings → Variables and Secrets 新增 OPENAI_API_KEY。'), 500);
  }

  let prompt: string;
  let parsed: { chars: number; languages: string[] };
  if (isMatch) {
    const r = parseMatchRequest(body);
    if (!('req' in r)) return json(errorBody(r.message), 400);
    prompt = buildMatchPrompt(r.req);
    parsed = { chars: r.chars, languages: [] };
  } else if (isGlossary) {
    const r = parseGlossaryRequest(body);
    if (!('req' in r)) return json(errorBody(r.message), 400);
    prompt = buildGlossaryPrompt(r.req);
    parsed = { chars: r.chars, languages: r.req.languages };
  } else if (isReview) {
    const r = parseReviewRequest(body);
    if (!('req' in r)) return json(errorBody(r.message), 400);
    prompt = buildReviewPrompt(r.req);
    parsed = { chars: r.chars, languages: [r.req.language] };
  } else {
    const r = parseTranslateRequest(body);
    if (!('req' in r)) return json(errorBody(r.message), r.message.includes('重新整理') ? 403 : 400);
    prompt = buildTranslatePrompt(r.req);
    parsed = { chars: r.chars, languages: r.req.languages };
  }

  // ── 3. 額度：每份檔案要有工作單 ────────────────────────────────────────
  // 有接 D1 卻讀不到額度、或檢查工作單出錯：擋下並請瀏覽器稍後重試（503 會自動排隊重試），
  // 不能放行，否則資料庫一出問題就變成不扣額度、不限字數。
  let jobId = '';
  let firstSuccessPending = false;
  if (env.DB) {
    if (!me.credit) return json(errorBody('暫時無法確認額度，正在重試…', 'CREDIT_UNAVAILABLE'), 503);
    jobId = request.headers.get('X-Job-Id') || '';
    if (!jobId) return json(errorBody('網站已更新，請重新整理頁面後再翻譯。'), 403);
    let check: JobCheck;
    try {
      check = await useJob(env.DB, user.uid, jobId, parsed.chars, parsed.languages, Date.now(), isMatch ? 'match' : 'translate');
    } catch (e) {
      console.error('檢查工作單失敗：', e);
      return json(errorBody('暫時無法確認翻譯授權，正在重試…', 'CREDIT_UNAVAILABLE'), 503);
    }
    if (check.ok === false) return json(errorBody(jobErrorMessage(check.reason, tierOf(me.credit, me.admin, freeQuota(env)), freeFileChars(env)), 'JOB_INVALID'), 403);
    firstSuccessPending = check.firstSuccessPending;
  } else {
    const p = me.profile;
    const quota = p?.quota ?? freeQuota(env);
    if (p && !me.admin && (p.used ?? 0) >= quota) {
      return json(errorBody(`額度已用完（${quota} 份檔案），請聯絡我們加購額度。`), 403);
    }
  }

  // ── 4. 每人每日次數上限（管理員不限）──────────────────────────────────
  if (!me.admin) {
    const slot = await takeDailySlot(env, user.uid);
    // 資料庫出錯時擋下並請瀏覽器稍後重試（跟額度檢查一樣），不再「不限次數」放行
    if (slot?.error) return json(errorBody('暫時無法確認今天的翻譯次數，正在重試…', 'CREDIT_UNAVAILABLE'), 503);
    if (slot && !slot.ok) {
      return json(errorBody(`今天的翻譯次數已達上限（每人每天 ${slot.limit} 次），明天 0 點會重新計算。`, 'DAILY_LIMIT'), 429);
    }
    if (slot && Math.random() < 0.01) context.waitUntil(pruneUsage(env.DB));
  }

  // ── 翻譯 ───────────────────────────────────────────────────────────────
  const headers = { ...corsHeaders(env, request, 'POST, OPTIONS'), 'Content-Type': 'application/json', 'X-Translate-Model': provider.model };
  try {
    const upstream = await callModel(provider, prompt, isReview ? REVIEW_SYSTEM_PROMPT : isGlossary ? GLOSSARY_SYSTEM_PROMPT : isMatch ? MATCH_SYSTEM_PROMPT : undefined);
    const text = await upstream.text();
    if (upstream.ok) {
      // 這份檔案第一次翻譯成功：之後失敗就不退額度（12 小時內重試同一份檔案仍然不扣）
      // 回應之前就記好，免得有人拿到譯文後馬上回報失敗、把額度退回去
      if (firstSuccessPending && env.DB) {
        try { await markJobSucceeded(env.DB, jobId); } catch (e) { console.error('記錄翻譯成功失敗：', e); }
      }
      return new Response(text, { status: 200, headers });
    }

    // 金鑰錯誤或沒有權限，跟「使用者沒登入」(401) 分開，免得前端誤會
    if (upstream.status === 401 || upstream.status === 403) {
      console.error('OpenAI 金鑰被拒絕：', text.slice(0, 300));
      return json(errorBody('翻譯服務拒絕了金鑰，請檢查 Cloudflare 上的 OPENAI_API_KEY 是否正確、OpenAI 帳戶是否還有餘額。'), 502);
    }
    let errorData: any;
    try { errorData = JSON.parse(text); }
    catch { errorData = errorBody(`翻譯服務錯誤（${upstream.status}）`); }

    // OpenAI 帳戶額度用完：重試也沒用，告訴使用者稍後再來，並留紀錄給管理員
    if (isQuotaExhausted(errorData)) {
      console.error('OpenAI 帳戶額度用完（insufficient_quota），請儲值或調高用量上限');
      return json(errorBody('翻譯服務暫時無法使用，我們正在處理，請稍後再試。', 'PROVIDER_QUOTA'), 503);
    }
    // 使用的人多、服務商忙線：回 429＋Retry-After，瀏覽器照時間自動排隊重試
    if (upstream.status === 429) {
      const retryAfter = upstream.headers.get('Retry-After');
      return json(errorBody('目前使用的人比較多，正在排隊重試…', 'BUSY'), 429, retryAfter ? { 'Retry-After': retryAfter } : {});
    }
    if (upstream.status >= 500) {
      return json(errorBody(`翻譯服務暫時忙碌（${upstream.status}），正在重試…`, 'UPSTREAM'), 502);
    }
    return new Response(JSON.stringify(errorData), { status: upstream.status, headers });
  } catch (err: any) {
    return json(errorBody(err?.message || '翻譯請求失敗，請稍後重試。'), 500);
  }
};

function jobErrorMessage(reason: Exclude<JobCheck, { ok: true }>['reason'], tier: 'free' | 'paid', perFile: number): string {
  switch (reason) {
    case 'expired': return '這份檔案開始翻譯已超過 12 小時，請重新按「開始翻譯」。';
    case 'lang': return '這份檔案開始翻譯時沒有選這個語言，請重新按「開始翻譯」。';
    case 'cap': return tier === 'free'
      ? `這份檔案超過免費試用的翻譯量（每份檔案約 ${wanChars(perFile)}字），可以把檔案拆小再翻，或聯絡我們加購額度。`
      : '這份檔案的翻譯量超過單份上限，請把檔案拆小後再翻。';
    default: return '這份檔案的翻譯授權已失效，請重新按「開始翻譯」。';
  }
}

export const onRequestOptions: PagesFunction<Env> = async ({ request, env }) =>
  new Response(null, { status: 204, headers: corsHeaders(env, request, 'POST, OPTIONS') });
