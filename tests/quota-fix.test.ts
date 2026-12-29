// 額度不重扣（失敗／重新整理後重試同一份檔案）、失敗退回、免費試用每份檔案的字數上限、
// 同一個信箱的分身不重複領免費額度、資料庫出錯時擋下（functions/_lib/credits.ts、/api/jobs、/api/translate、/api/me）
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createHash } from 'node:crypto';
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

import {
  createCredit, DEFAULT_FREE_FILE_CHARS, emailKey, getCredit, isDisposableEmail, JOB_CHAR_FACTOR, JOB_MAX_CHARS,
  jobCharCap, listLedger, tierOf, wanChars,
} from '../functions/_lib/credits';
import { onRequestGet as meGet } from '../functions/api/me';
import { onRequestPost as jobsPost } from '../functions/api/jobs';
import { onRequestPost as translatePost } from '../functions/api/translate';

const H = (s: string) => createHash('sha256').update(s).digest('hex');
const HOUR = 3600_000;

const call = async (fn: any, env: any, path: string, opts: { token: string; body?: unknown; headers?: Record<string, string> }) => {
  const pending: Promise<unknown>[] = [];
  const request = new Request('https://yicipass.com' + path, {
    method: opts.body ? 'POST' : 'GET',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${opts.token}`, ...(opts.headers || {}) },
    body: opts.body ? JSON.stringify(opts.body) : undefined,
  });
  const res: Response = await fn({ request, env, waitUntil: (p: Promise<unknown>) => pending.push(p), params: {}, data: {}, next: async () => new Response() });
  await Promise.all(pending);
  return { status: res.status, body: await res.json().catch(() => null) };
};

// Firestore：沒有舊資料（免費 2 份）；可指定額度。OpenAI：一律成功，或一律失敗
function stubFetch(opts: { quota?: Record<string, number>; openaiStatus?: number } = {}) {
  vi.stubGlobal('fetch', vi.fn(async (url: string) => {
    const u = String(url);
    if (u.includes('api.openai.com')) {
      return opts.openaiStatus
        ? Response.json({ error: { message: 'boom' } }, { status: opts.openaiStatus })
        : Response.json({ choices: [{ message: { content: '{"ok":1}' } }] });
    }
    const uid = decodeURIComponent(u.split('/documents/users/')[1]?.split(':')[0] ?? '');
    if (u.endsWith(':runAggregationQuery')) return Response.json([{ result: { aggregateFields: { n: { integerValue: '0' } } } }]);
    const q = opts.quota?.[uid];
    return Response.json({ fields: q !== undefined ? { quota: { integerValue: String(q) } } : {} });
  }));
}

let seq = 0;
const newUser = (email?: string) => {
  const uid = `q${++seq}-${Math.random().toString(36).slice(2, 7)}`;
  return { uid, token: `${uid}|${email ?? `${uid}@x.tw`}` };
};
const start = (file: string, languages = ['越南文'], extra: Record<string, unknown> = {}) =>
  ({ file, fileHash: H(file), languages, ...extra });
const translate = (env: any, token: string, jobId: string, texts = ['安全第一'], languages = ['越南文']) =>
  call(translatePost, env, '/api/translate', { token, body: { texts, languages }, headers: { 'X-Job-Id': jobId } });

describe('重試不重扣、失敗退回', () => {
  let db: D1Database;
  let env: any;
  beforeEach(() => { db = fakeD1().db; env = { DB: db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' }; });
  afterEach(() => { vi.unstubAllGlobals(); vi.useRealTimers(); });

  it('翻到一半重新整理，再翻同一份檔案：沿用同一張工作單，不再扣', async () => {
    stubFetch();
    const { token } = newUser();
    const a = await call(jobsPost, env, '/api/jobs', { token, body: start('宿舍守則.docx') });
    expect(a.status).toBe(200);
    expect(a.body).toMatchObject({ reused: false, used: 1, remaining: 1 });
    expect((await translate(env, token, a.body.jobId)).status).toBe(200);

    // 重新整理後網頁不記得工作單，再按一次「開始翻譯」
    const b = await call(jobsPost, env, '/api/jobs', { token, body: start('宿舍守則.docx', ['越南文', '泰文']) });
    expect(b.body).toMatchObject({ jobId: a.body.jobId, reused: true, used: 1, remaining: 1 });
    // 重試時多選的語言也可以用
    expect((await translate(env, token, b.body.jobId, ['安全第一'], ['泰文'])).status).toBe(200);

    // 翻好之後（done）再翻同一份：算新的一份
    await call(jobsPost, env, '/api/jobs', { token, body: { action: 'done', jobId: a.body.jobId } });
    const c = await call(jobsPost, env, '/api/jobs', { token, body: start('宿舍守則.docx') });
    expect(c.body).toMatchObject({ reused: false, used: 2, remaining: 0 });
    expect(c.body.jobId).not.toBe(a.body.jobId);
    // 結束的工作單不能再用
    expect((await translate(env, token, a.body.jobId)).status).toBe(403);
  });

  it('額度剩 0 份時，重試 12 小時內失敗的檔案照樣可以翻；換一份新檔案才擋', async () => {
    stubFetch();
    const { token } = newUser();
    const a = await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx') });
    await call(jobsPost, env, '/api/jobs', { token, body: start('b.docx') });
    expect((await translate(env, token, a.body.jobId)).status).toBe(200);
    expect((await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx') })).body).toMatchObject({ reused: true, remaining: 0 });
    const c = await call(jobsPost, env, '/api/jobs', { token, body: start('c.docx') });
    expect(c.status).toBe(403);
    expect(c.body.error.code).toBe('NO_CREDIT');
  });

  it('超過 12 小時再翻同一份：算新的一份', async () => {
    stubFetch();
    const { token } = newUser();
    vi.useFakeTimers({ toFake: ['Date'] });
    const a = await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx') });
    expect((await translate(env, token, a.body.jobId)).status).toBe(200);
    vi.setSystemTime(Date.now() + 13 * HOUR);
    const b = await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx') });
    expect(b.body).toMatchObject({ reused: false, used: 2 });
  });

  it('一次都沒翻成功就失敗（例如檔案處理到一半出錯、翻譯服務一直失敗）：退回 1 份，只退一次', async () => {
    stubFetch({ openaiStatus: 500 });
    const { uid, token } = newUser();
    const a = await call(jobsPost, env, '/api/jobs', { token, body: start('壞掉.docx') });
    expect(a.body.used).toBe(1);
    expect((await translate(env, token, a.body.jobId)).status).toBe(502);   // 翻譯服務出錯：不算成功

    const r1 = await call(jobsPost, env, '/api/jobs', { token, body: { action: 'release', jobId: a.body.jobId } });
    expect(r1.body).toMatchObject({ refunded: true, used: 0, remaining: 2 });
    const r2 = await call(jobsPost, env, '/api/jobs', { token, body: { action: 'release', jobId: a.body.jobId } });
    expect(r2.body).toMatchObject({ refunded: false, used: 0 });
    expect((await translate(env, token, a.body.jobId)).status).toBe(403);   // 退回後工作單不能再用
    const log = await listLedger(db, uid);
    expect(log[0]).toMatchObject({ kind: 'refund', files: 1 });
    expect(log.filter(l => l.kind === 'refund')).toHaveLength(1);
  });

  it('翻成功過才失敗：不退，但 12 小時內重試同一份不再扣', async () => {
    stubFetch();
    const { token } = newUser();
    const a = await call(jobsPost, env, '/api/jobs', { token, body: start('a.pdf') });
    expect((await translate(env, token, a.body.jobId)).status).toBe(200);
    const r = await call(jobsPost, env, '/api/jobs', { token, body: { action: 'release', jobId: a.body.jobId } });
    expect(r.body.refunded).toBe(false);
    expect(r.body.retryFreeUntil).toBeGreaterThan(Date.now());
    expect(r.body.used).toBe(1);
    expect((await call(jobsPost, env, '/api/jobs', { token, body: start('a.pdf') })).body).toMatchObject({ reused: true, used: 1 });
  });

  it('開始翻譯後就沒有下文（當掉、關掉頁面）、一次都沒成功：12 小時後打開網站自動退回', async () => {
    stubFetch();
    const { token } = newUser();
    vi.useFakeTimers({ toFake: ['Date'] });
    const ghost = await call(jobsPost, env, '/api/jobs', { token, body: start('沒下文.docx') });
    const used = await call(jobsPost, env, '/api/jobs', { token, body: start('有翻.docx') });
    expect((await translate(env, token, used.body.jobId)).status).toBe(200);
    expect((await call(meGet, env, '/api/me', { token })).body).toMatchObject({ used: 2 });
    vi.setSystemTime(Date.now() + 12 * HOUR + 1000);
    expect((await call(meGet, env, '/api/me', { token })).body).toMatchObject({ used: 1, remaining: 1 });
    expect((await call(meGet, env, '/api/me', { token })).body).toMatchObject({ used: 1 });   // 不會重複退
    expect(ghost.body.jobId).toBeTruthy();
  });

  it('別人的工作單不能退、也不能結束', async () => {
    stubFetch();
    const a = newUser(), b = newUser();
    const job = await call(jobsPost, env, '/api/jobs', { token: a.token, body: start('a.docx') });
    expect((await call(jobsPost, env, '/api/jobs', { token: b.token, body: { action: 'release', jobId: job.body.jobId } })).body.refunded).toBe(false);
    await call(jobsPost, env, '/api/jobs', { token: b.token, body: { action: 'done', jobId: job.body.jobId } });
    expect((await translate(env, a.token, job.body.jobId)).status).toBe(200);
    expect((await call(meGet, env, '/api/me', { token: a.token })).body.used).toBe(1);
  });

  it('舊版網頁（沒帶檔案指紋）：請它重新整理，不扣額度', async () => {
    stubFetch();
    const { token } = newUser();
    const r = await call(jobsPost, env, '/api/jobs', { token, body: { file: 'a.docx' } });
    expect(r.status).toBe(403);
    expect(r.body.error.message).toContain('重新整理');
    expect((await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx', ['火星文']) })).status).toBe(400);
    expect((await call(meGet, env, '/api/me', { token })).body.used).toBe(0);
  });
});

describe('免費試用每份檔案的字數上限', () => {
  let env: any;
  beforeEach(() => { env = { DB: fakeD1().db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' }; });
  afterEach(() => vi.unstubAllGlobals());

  it('上限：免費＝每種語言 5 萬字 × 語言數 × 3.5；付費維持原本的 300 萬', () => {
    expect(jobCharCap('free', 1)).toBe(DEFAULT_FREE_FILE_CHARS * JOB_CHAR_FACTOR);
    expect(jobCharCap('free', 3)).toBe(525_000);
    expect(jobCharCap('paid', 3)).toBe(JOB_MAX_CHARS);
    expect(jobCharCap('free', 5, 10_000_000)).toBe(JOB_MAX_CHARS);   // 再怎麼調也不超過付費的上限
    const c = { uid: 'x', email: null, quota: 2, used: 0 };
    expect(tierOf(c, false, 2)).toBe('free');
    expect(tierOf({ ...c, quota: 22 }, false, 2)).toBe('paid');
    expect(tierOf(c, true, 2)).toBe('paid');
    expect(wanChars(50_000)).toBe('5 萬');
    expect(wanChars(125_000)).toBe('12.5 萬');
  });

  it('免費帳號：估計字數太大的檔案開工作單前就擋下，不扣額度', async () => {
    stubFetch();
    const { token } = newUser();
    const big = await call(jobsPost, env, '/api/jobs', { token, body: start('大檔.pdf', ['越南文'], { chars: 80_000 }) });
    expect(big.status).toBe(413);
    expect(big.body.error.code).toBe('TOO_LARGE');
    expect(big.body.error.message).toContain('沒有扣額度');
    expect(big.body.used).toBe(0);
    expect((await call(jobsPost, env, '/api/jobs', { token, body: start('小檔.pdf', ['越南文'], { chars: 3_000 }) })).status).toBe(200);
  });

  it('免費帳號：工作單送超過上限的字數（不管瀏覽器報多少）就擋，訊息說明免費試用的上限', async () => {
    stubFetch();
    const { token } = newUser();
    const job = await call(jobsPost, env, '/api/jobs', { token, body: start('謊報.docx', ['越南文'], { chars: 10 }) });
    expect(job.body.maxChars).toBe(175_000);
    const chunk = ['字'.repeat(19_000), '字'.repeat(19_000)];   // 每次 38,000 字
    for (let i = 0; i < 4; i++) expect((await translate(env, token, job.body.jobId, chunk)).status).toBe(200);
    const over = await translate(env, token, job.body.jobId, chunk);
    expect(over.status).toBe(403);
    expect(over.body.error.code).toBe('JOB_INVALID');
    expect(over.body.error.message).toContain('免費試用');
  });

  it('工作單只能翻開始時選的語言', async () => {
    stubFetch();
    const { token } = newUser();
    const job = await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx', ['越南文']) });
    const r = await translate(env, token, job.body.jobId, ['安全第一'], ['印尼文']);
    expect(r.status).toBe(403);
    expect(r.body.error.message).toContain('沒有選這個語言');
  });

  it('付費帳號（總額度超過免費份數）：沒有免費試用的單檔上限', async () => {
    const { uid, token } = newUser();
    stubFetch({ quota: { [uid]: 22 } });
    const r = await call(jobsPost, env, '/api/jobs', { token, body: start('大檔.pdf', ['越南文'], { chars: 400_000 }) });
    expect(r.status).toBe(200);
    expect(r.body).toMatchObject({ tier: 'paid', maxChars: JOB_MAX_CHARS });
  });
});

describe('同一個信箱的分身不重複領免費額度', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('Email 整理：Gmail 去掉點和 +後綴；其他網域只去 +後綴', () => {
    expect(emailKey('Wang.Xiao+1@Gmail.com')).toBe('wangxiao@gmail.com');
    expect(emailKey('w.a.n.g.xiao+abc@googlemail.com')).toBe('wangxiao@gmail.com');
    expect(emailKey('mei.lin+shop@outlook.com')).toBe('mei.lin@outlook.com');
    expect(emailKey('boss@yicipass.com')).toBe('boss@yicipass.com');
    expect(emailKey('')).toBeNull();
    expect(isDisposableEmail('abc@mailinator.com')).toBe(true);
    expect(isDisposableEmail('abc+1@YOPMAIL.com')).toBe(true);
    expect(isDisposableEmail('abc@gmail.com')).toBe(false);
  });

  it('加號、點的分身帳號：免費 0 份；同一個信箱重新註冊也一樣；拋棄式信箱 0 份', async () => {
    stubFetch();
    const env = { DB: fakeD1().db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' };
    const me = async (email: string) => (await call(meGet, env, '/api/me', { token: newUser(email).token })).body;
    expect(await me('wangxiao@gmail.com')).toMatchObject({ quota: 2, remaining: 2 });
    expect(await me('wangxiao+1@gmail.com')).toMatchObject({ quota: 0, remaining: 0 });
    expect(await me('wang.xiao+2@gmail.com')).toMatchObject({ quota: 0 });
    expect(await me('WangXiao@googlemail.com')).toMatchObject({ quota: 0 });
    expect(await me('wangxiao@gmail.com')).toMatchObject({ quota: 0 });   // 刪掉帳號用同一個信箱重新註冊（新 uid）
    expect(await me('someone@mailinator.com')).toMatchObject({ quota: 0 });
    expect(await me('wangxiao@yahoo.com.tw')).toMatchObject({ quota: 2 });   // 不同信箱照給

    const alias = newUser('wangxiao+3@gmail.com');
    await call(meGet, env, '/api/me', { token: alias.token });
    const r = await call(jobsPost, env, '/api/jobs', { token: alias.token, body: start('a.docx') });
    expect(r.status).toBe(403);
    expect(r.body.error.code).toBe('NO_CREDIT');
  });

  it('分身帳號另外由管理員加的額度照給，只扣掉免費的份數；紀錄寫明原因', async () => {
    const { db } = fakeD1();
    await createCredit(db, 'main', 'mei@gmail.com', { quota: 2, used: 0 }, Date.now(), 2);
    const c = await createCredit(db, 'alt', 'm.e.i+work@gmail.com', { quota: 12, used: 0 }, Date.now(), 2);
    expect(c.quota).toBe(10);
    expect((await listLedger(db, 'alt'))[0].note).toContain('已經領過免費額度');
  });

  it('舊帳戶會補上整理過的 Email，之後的分身也認得出來', async () => {
    const { db, sqlite } = fakeD1();
    sqlite.exec('CREATE TABLE accounts (uid TEXT PRIMARY KEY, email TEXT, quota INTEGER NOT NULL, used INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)');
    sqlite.exec('CREATE TABLE jobs (id TEXT PRIMARY KEY, uid TEXT NOT NULL, file TEXT, calls INTEGER NOT NULL DEFAULT 0, max_calls INTEGER NOT NULL, created_at INTEGER NOT NULL)');
    sqlite.prepare("INSERT INTO accounts VALUES ('old', 'Chen.Ming@gmail.com', 2, 1, 'x', 'x')").run();
    sqlite.prepare("INSERT INTO jobs VALUES ('j-old', 'old', 'a.docx', 3, 1500, ?)").run(Date.now());
    const alt = await createCredit(db, 'new', 'chenming+2@gmail.com', { quota: 2, used: 0 }, Date.now(), 2);
    expect(alt.quota).toBe(0);
    expect(await getCredit(db, 'old')).toMatchObject({ quota: 2, used: 1 });
    // 升級前發的工作單照樣能用（沒有字數上限欄位時用原本的 300 萬）
    const { useJob } = await import('../functions/_lib/credits');
    expect((await useJob(db, 'old', 'j-old', 1000)).ok).toBe(true);
  });
});

describe('資料庫出錯時擋下，不放行', () => {
  afterEach(() => vi.unstubAllGlobals());

  // 指定的 SQL 一執行就丟錯，模擬 D1 暫時出問題
  function flakyDb(failWhen: (sql: string) => boolean) {
    const { db } = fakeD1();
    let on = false;
    const wrapped = {
      prepare(sql: string) {
        const s = db.prepare(sql);
        const guard = <T>(f: () => Promise<T>) => (on && failWhen(sql) ? Promise.reject(new Error('D1 down')) : f());
        const proxy: any = {
          bind(...v: unknown[]) { s.bind(...v); return proxy; },
          first: () => guard(() => s.first()),
          all: () => guard(() => s.all()),
          run: () => guard(() => s.run()),
        };
        return proxy;
      },
      batch: (list: any[]) => (async () => { const out = []; for (const x of list) out.push(await x.run()); return out; })(),
    };
    return { db: wrapped as unknown as D1Database, fail: (v: boolean) => { on = v; } };
  }

  it('讀不到額度：開工作單和翻譯都回 503（瀏覽器會自動重試），不會退回舊方式免費翻', async () => {
    stubFetch();
    const { db, fail } = flakyDb(sql => sql.includes('FROM accounts WHERE uid'));
    const env = { DB: db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' };
    const { token } = newUser();
    const job = await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx') });
    expect(job.status).toBe(200);
    fail(true);
    expect((await call(jobsPost, env, '/api/jobs', { token, body: start('b.docx') })).status).toBe(503);
    const t = await translate(env, token, job.body.jobId);
    expect(t.status).toBe(503);
    expect(t.body.error.code).toBe('CREDIT_UNAVAILABLE');
    expect(vi.mocked(fetch).mock.calls.some(c => String(c[0]).includes('openai'))).toBe(false);
  });

  it('檢查工作單出錯：回 503，不呼叫翻譯', async () => {
    stubFetch();
    const { db, fail } = flakyDb(sql => sql.includes('UPDATE jobs SET calls'));
    const env = { DB: db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' };
    const { token } = newUser();
    const job = await call(jobsPost, env, '/api/jobs', { token, body: start('a.docx') });
    fail(true);
    expect((await translate(env, token, job.body.jobId)).status).toBe(503);
    expect(vi.mocked(fetch).mock.calls.some(c => String(c[0]).includes('openai'))).toBe(false);
  });
});

describe('更新翻譯（客戶改了移件翻翻好的 Word 再上傳）', () => {
  let db: D1Database;
  let env: any;
  beforeEach(() => { db = fakeD1().db; env = { DB: db, FIREBASE_PROJECT_ID: 'p', OPENAI_API_KEY: 'sk' }; });
  afterEach(() => vi.unstubAllGlobals());

  const paidUser = () => { const u = newUser(); stubFetch({ quota: { [u.uid]: 20 } }); return u; };
  const upd = (chars: number, marked = true, checkChars = 0) => ({ update: { chars, checkChars, marked } });

  it('已購買額度、有書籤、要重翻的字數少：不扣額度，留下紀錄；字數上限只夠更新', async () => {
    const { uid, token } = paidUser();
    const j = await call(jobsPost, env, '/api/jobs', { token, body: start('手冊_改.docx', ['越南文'], upd(800)) });
    expect(j.status).toBe(200);
    expect(j.body).toMatchObject({ freeUpdate: true, used: 0 });
    expect(j.body.maxChars).toBe(3_000 * JOB_CHAR_FACTOR);
    const log = await listLedger(db, uid);
    expect(log[0]).toMatchObject({ kind: 'update', files: 0 });
    expect(log[0].note).toContain('更新翻譯');
    expect((await translate(env, token, j.body.jobId, ['字'.repeat(9_000)])).status).toBe(200);
    expect((await translate(env, token, j.body.jobId, ['字'.repeat(2_000)])).status).toBe(403);   // 超過更新的量
  });

  it('改的字太多、沒書籤（舊版輸出）、免費試用帳號：照常扣 1 份', async () => {
    const a = paidUser();
    expect((await call(jobsPost, env, '/api/jobs', { token: a.token, body: start('大改.docx', ['越南文'], upd(5_000)) })).body).toMatchObject({ freeUpdate: false, used: 1 });
    expect((await call(jobsPost, env, '/api/jobs', { token: a.token, body: start('舊版.docx', ['越南文'], upd(100, false)) })).body).toMatchObject({ freeUpdate: false, used: 2 });
    const free = newUser();
    stubFetch();
    expect((await call(jobsPost, env, '/api/jobs', { token: free.token, body: start('試用.docx', ['越南文'], upd(100)) })).body).toMatchObject({ freeUpdate: false, used: 1 });
  });

  it('免費更新每人 24 小時最多 20 次', async () => {
    const { token } = paidUser();
    for (let i = 0; i < 20; i++) {
      expect((await call(jobsPost, env, '/api/jobs', { token, body: start(`改${i}.docx`, ['越南文'], upd(10)) })).body.freeUpdate).toBe(true);
    }
    expect((await call(jobsPost, env, '/api/jobs', { token, body: start('改21.docx', ['越南文'], upd(10)) })).body).toMatchObject({ freeUpdate: false, used: 1 });
  });

  it('比對（舊版輸出）用另外的字數額度，不能拿來翻譯；沒有比對額度的工作單不能比對', async () => {
    const { token } = paidUser();
    const j = await call(jobsPost, env, '/api/jobs', { token, body: start('舊版.docx', ['越南文'], upd(0, false, 1_000)) });
    const match = (items: { source: string; translation: string }[]) =>
      call(translatePost, env, '/api/translate', { token, body: { mode: 'match', items }, headers: { 'X-Job-Id': j.body.jobId } });
    expect((await match([{ source: '字'.repeat(300), translation: 'a'.repeat(600) }])).status).toBe(200);
    expect((await match([{ source: '字'.repeat(100), translation: 'a'.repeat(100) }])).status).toBe(403);   // 比對額度用完
    expect((await translate(env, token, j.body.jobId, ['安全第一'])).status).toBe(200);   // 翻譯照常
    const k = await call(jobsPost, env, '/api/jobs', { token, body: start('一般.docx') });
    const r = await call(translatePost, env, '/api/translate', { token, body: { mode: 'match', items: [{ source: '甲', translation: 'a' }] }, headers: { 'X-Job-Id': k.body.jobId } });
    expect(r.status).toBe(403);
  });
});
