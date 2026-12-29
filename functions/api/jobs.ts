// Cloudflare Pages Function — /api/jobs：開始／結束翻譯一份檔案
//
// body.action：
//   'start'（預設）：開一張工作單，回傳 jobId；之後這份檔案的每一批翻譯都要帶著它（X-Job-Id）。
//                    要帶 fileHash（檔案內容的 SHA-256）、languages（選的語言）、chars（估計字數）。
//                    同一個人 12 小時內同一份檔案還有沒結束的工作單：沿用，不扣額度。
//                    否則扣 1 份額度（管理員不扣）。免費試用的檔案太大：不扣，直接回 413。
//                    客戶改了移件翻翻好的 Word 再上傳時，另外帶 update: { chars, checkChars, marked }
//                    （要重翻的字數、舊版輸出要比對的字數、是不是有書籤的新版輸出）：
//                    已購買額度的帳號、有書籤、要重翻的字數夠少：不扣額度（functions/_lib/credits.ts）。
//   'release'：這份檔案失敗或取消了。一次都沒翻成功就退回 1 份；有翻成功過就留著，12 小時內重試不再扣。
//   'done'   ：這份檔案翻好了，結束工作單。
import type { Env } from '../_lib/env';
import { jsonFor, errorBody, corsHeaders } from '../_lib/http';
import { authenticate } from '../_lib/auth';
import { loadMe, summary } from '../_lib/account';
import { finishJob, freeFileChars, freeQuota, freeUpdatesToday, getCredit, jobCharCap, MAX_CHECK_CHARS, MAX_FREE_UPDATES_PER_DAY, pruneJobs, releaseJob, startJob, tierOf, updateCharCap, updateFreeChars, wanChars } from '../_lib/credits';
import { TARGET_LANGUAGES } from '../_lib/prompt';

const HASH_RE = /^[0-9a-f]{64}$/;
const REFRESH = '網站已更新，請重新整理頁面後再翻譯。';

export const onRequestPost: PagesFunction<Env> = async ({ request, env, waitUntil }) => {
  const json = jsonFor(env, request);
  const auth = await authenticate(request, env);
  if (!('user' in auth)) return json(errorBody(auth.message), auth.status);

  let body: any = {};
  try { body = (await request.json()) ?? {}; } catch { /* 沒帶內容：當成舊版的 start */ }
  const action = typeof body.action === 'string' ? body.action : 'start';
  const uid = auth.user.uid;

  const me = await loadMe(env, auth.user, auth.idToken);
  if (me.pendingDeletion) return json(errorBody('此帳號已停用。'), 403);
  if (!env.DB) return json({ jobId: null, ...summary(me) });   // 沒接 D1：照舊方式翻譯
  // 有接 D1 卻讀不到額度：不能放行（以前會退回舊方式，等於不扣額度就能翻）
  if (!me.credit) return json(errorBody('暫時無法確認額度，請稍後再試。', 'CREDIT_UNAVAILABLE'), 503);

  try {
    if (action === 'release') {
      const r = await releaseJob(env.DB, uid, String(body.jobId ?? ''));
      return json({ ...r, ...summary({ ...me, credit: await getCredit(env.DB, uid) }) });
    }
    if (action === 'done') {
      await finishJob(env.DB, uid, String(body.jobId ?? ''));
      return json({ ok: true });
    }
    if (action !== 'start') return json(errorBody('無效的請求內容（action）'), 400);

    // 新版網頁一定會帶檔案指紋和語言；舊版網頁（還沒重新整理）請它重新整理
    const fileHash = typeof body.fileHash === 'string' ? body.fileHash.toLowerCase() : '';
    const languages = body.languages;
    if (!HASH_RE.test(fileHash)) return json(errorBody(REFRESH), 403);
    if (!Array.isArray(languages) || !languages.length || new Set(languages).size !== languages.length
        || !languages.every((l: unknown) => (TARGET_LANGUAGES as readonly unknown[]).includes(l))) {
      return json(errorBody('無效的請求內容（languages）'), 400);
    }
    const file = String(body.file ?? '');

    const tier = tierOf(me.credit, me.admin, freeQuota(env));
    const perFile = freeFileChars(env);
    // 更新翻譯：只重翻改過的段落，估計字數用要重翻的字數
    const upd = body.update && typeof body.update === 'object' ? body.update : null;
    const updChars = upd ? Math.max(0, Math.floor(Number(upd.chars) || 0)) : 0;
    const checkCap = upd ? Math.min(MAX_CHECK_CHARS, Math.max(0, Math.floor(Number(upd.checkChars) || 0))) : 0;
    const freeUpdate = !!upd && upd.marked === true && !me.admin && tier === 'paid'
      && updChars <= updateFreeChars(env)
      && await freeUpdatesToday(env.DB, uid) < MAX_FREE_UPDATES_PER_DAY;
    // 免費試用：檔案估計字數超過上限就先擋下，不扣額度（真正的上限在 /api/translate 每次都會檢查）
    const est = upd ? updChars : Number(body.chars);
    if (tier === 'free' && Number.isFinite(est) && est > perFile) {
      return json({
        ...errorBody(`這份檔案約 ${wanChars(est)}字，免費試用每份檔案最多約 ${wanChars(perFile)}字，沒有扣額度。可以把檔案拆小再翻，或聯絡我們加購額度。`, 'TOO_LARGE'),
        ...summary(me),
      }, 413);
    }

    const r = await startJob(env.DB, uid, {
      file, fileHash, languages, charge: !me.admin && !freeUpdate,
      charCap: freeUpdate ? (n) => updateCharCap(n, updateFreeChars(env)) : (n) => jobCharCap(tier, n, perFile),
      kind: freeUpdate ? 'update' : 'full',
      checkCap,
    });
    if (Math.random() < 0.02) waitUntil(pruneJobs(env.DB));
    const s = summary({ ...me, credit: r.credit });
    if (!r.ok) return json({ ...errorBody(`額度已用完（共 ${s.quota} 份），請聯絡我們加購額度。`, 'NO_CREDIT'), ...s }, 403);
    return json({ jobId: r.jobId, reused: r.reused, maxChars: r.maxChars, tier, freeUpdate, ...s });
  } catch (e) {
    console.error('翻譯工作單處理失敗：', e);
    return json(errorBody('暫時無法開始翻譯，請稍後再試。'), 500);
  }
};

export const onRequestOptions: PagesFunction<Env> = async ({ request, env }) =>
  new Response(null, { status: 204, headers: corsHeaders(env, request) });
