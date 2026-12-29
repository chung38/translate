// Cloudflare Pages Function — /api/me：目前登入者的額度（網頁右上角、開始翻譯前的檢查用）
import type { Env } from '../_lib/env';
import { jsonFor, errorBody, corsHeaders } from '../_lib/http';
import { authenticate } from '../_lib/auth';
import { loadMe, summary } from '../_lib/account';
import { getCredit, settleStaleJobs } from '../_lib/credits';

export const onRequestGet: PagesFunction<Env> = async ({ request, env }) => {
  const json = jsonFor(env, request);
  const auth = await authenticate(request, env, { requireVerified: false });
  if (!('user' in auth)) return json(errorBody(auth.message), auth.status);
  const me = await loadMe(env, auth.user, auth.idToken);
  // 開始翻譯後沒有下文、一次都沒翻成功的檔案：超過 12 小時就把額度退回來
  if (env.DB && me.credit) {
    try {
      if (await settleStaleJobs(env.DB, auth.user.uid)) me.credit = await getCredit(env.DB, auth.user.uid);
    } catch (e) {
      console.error('自動退回額度失敗：', e);
    }
  }
  return json(summary(me));
};

export const onRequestOptions: PagesFunction<Env> = async ({ request, env }) =>
  new Response(null, { status: 204, headers: corsHeaders(env, request) });
