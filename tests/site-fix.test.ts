// 2026-12-30 網站小修正：/api/me 回免費試用資訊、已有額度帳戶時少讀一次 Firestore、每日次數檢查出錯時擋下
import { afterEach, describe, expect, it, vi } from 'vitest';
import { fakeD1 } from './fake-d1';

vi.mock('../functions/_lib/auth', async (orig) => {
  const real = await orig<typeof import('../functions/_lib/auth')>();
  return {
    ...real,
    authenticate: async (request: Request) => {
      const t = (request.headers.get('Authorization') || '').replace('Bearer ', '');
      if (!t) return { status: 401, message: '請先登入。' };
      const [uid, email] = t.split('|');
      return { user: { uid, email, emailVerified: true }, idToken: t };
    },
  };
});

import { onRequestGet as meGet } from '../functions/api/me';
import { onRequestPost as jobsPost } from '../functions/api/jobs';
import { onRequestPost as translatePost } from '../functions/api/translate';

const call = async (fn: any, env: any, path: string, opts: { token: string; body?: unknown; headers?: Record<string, string> }) => {
  const request = new Request('https://yicipass.com' + path, {
    method: opts.body ? 'POST' : 'GET',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${opts.token}`, ...(opts.headers || {}) },
    body: opts.body ? JSON.stringify(opts.body) : undefined,
  });
  const res: Response = await fn({ request, env, waitUntil: () => {}, params: {}, data: {}, next: async () => new Response() });
  return { status: res.status, body: await res.json().catch(() => null) };
};

function stubFetch() {
  const f = vi.fn(async (url: string) => {
    const u = String(url);
    if (u.includes('api.openai.com')) return Response.json({ choices: [{ message: { content: '{"ok":1}' } }] });
    if (u.endsWith(':runAggregationQuery')) return Response.json([{ result: { aggregateFields: { n: { integerValue: '0' } } } }]);
    return Response.json({ fields: {} });
  });
  vi.stubGlobal('fetch', f);
  return f;
}
const counts = (f: ReturnType<typeof stubFetch>) => f.mock.calls.filter(([u]) => String(u).endsWith(':runAggregationQuery')).length;

afterEach(() => { vi.unstubAllGlobals(); vi.restoreAllMocks(); });

describe('/api/me 回免費試用資訊', () => {
  it('新帳號是免費試用，帶份數與每份字數上限', async () => {
    stubFetch();
    const env = { DB: fakeD1().db, FIREBASE_PROJECT_ID: 'p', FREE_FILE_CHARS: '40000' };
    const r = await call(meGet, env, '/api/me', { token: 'm1|m1@x.tw' });
    expect(r.body).toMatchObject({ enabled: true, quota: 2, remaining: 2, tier: 'free', freeTrial: { files: 2, charsPerFile: 40000 } });
  });
});

describe('Firestore 讀取次數', () => {
  it('第一次建立額度帳戶時才數翻譯紀錄，之後每次翻譯只讀使用者資料一筆', async () => {
    const f = stubFetch();
    const env = { DB: fakeD1().db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' };
    const token = 'f1|f1@x.tw';
    await call(meGet, env, '/api/me', { token });
    expect(counts(f)).toBe(1);   // 建立帳戶：要舊的翻譯紀錄筆數
    const H = 'a'.repeat(64);
    const job = await call(jobsPost, env, '/api/jobs', { token, body: { file: 'a.docx', fileHash: H, languages: ['越南文'], chars: 10 } });
    expect(job.status).toBe(200);
    const before = f.mock.calls.length;
    const t = await call(translatePost, env, '/api/translate', { token, body: { texts: ['安全第一'], languages: ['越南文'] }, headers: { 'X-Job-Id': job.body.jobId } });
    expect(t.status).toBe(200);
    expect(counts(f)).toBe(1);   // 翻譯時沒有再數
    // 這次翻譯打出去的：OpenAI 一次，Firestore 最多一次（快取命中就是 0 次）
    expect(f.mock.calls.length - before).toBeLessThanOrEqual(2);
  });
});

describe('每日次數檢查出錯時擋下', () => {
  it('api_usage 資料表壞掉：回 503（網頁會自動排隊重試），不放行', async () => {
    stubFetch();
    const { db } = fakeD1();
    const env = { DB: db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' };
    const token = 'd1|d1@x.tw';
    const job = await call(jobsPost, env, '/api/jobs', { token, body: { file: 'b.docx', fileHash: 'b'.repeat(64), languages: ['越南文'], chars: 10 } });
    expect(job.status).toBe(200);
    vi.spyOn(console, 'error').mockImplementation(() => {});
    const real = db.prepare.bind(db);
    (db as any).prepare = (sql: string) => { if (/api_usage/.test(sql)) throw new Error('D1 掛了'); return real(sql); };
    const t = await call(translatePost, env, '/api/translate', { token, body: { texts: ['安全第一'], languages: ['越南文'] }, headers: { 'X-Job-Id': job.body.jobId } });
    expect(t.status).toBe(503);
    expect(t.body.error.code).toBe('CREDIT_UNAVAILABLE');
  });
});
