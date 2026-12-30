// 翻譯 API 的共用程式：Firestore 資料、每日次數上限、翻譯模型（functions/_lib/）
import { afterEach, describe, expect, it, vi } from 'vitest';
import { fakeD1 } from './fake-d1';
import { getProfile as getAccount } from '../functions/_lib/profile';
import { pruneUsage, taipeiDay, takeDailySlot } from '../functions/_lib/limits';
import { adjustForError, callModel, isQuotaExhausted, pickProvider, retryAfterMs } from '../functions/_lib/model';
import { TranslateApiError, retryPlan } from '../src/utils/retryPlan';

describe('taipeiDay', () => {
  it('用台灣時間換日', () => {
    expect(taipeiDay(Date.parse('2026-11-15T15:59:00Z'))).toBe('2026-11-15'); // 台灣 23:59
    expect(taipeiDay(Date.parse('2026-11-15T16:00:00Z'))).toBe('2026-11-16'); // 台灣 00:00
  });
});

describe('takeDailySlot', () => {
  it('沒有接資料庫就不限制', async () => {
    expect(await takeDailySlot({}, 'u')).toBeNull();
  });

  it('到上限就擋，被擋的那次不加次數', async () => {
    const { db, sqlite } = fakeD1();
    const env = { DB: db, DAILY_LIMIT: '3' };
    const now = Date.parse('2026-11-15T02:00:00Z');
    const got = [];
    for (let i = 0; i < 5; i++) got.push(await takeDailySlot(env, 'u1', now));
    expect(got.map(r => r?.ok)).toEqual([true, true, true, false, false]);
    expect(got[2]).toEqual({ ok: true, used: 3, limit: 3 });
    expect(sqlite.prepare('SELECT n FROM api_usage WHERE uid = ?').get('u1')).toEqual({ n: 3 });

    // 別人不受影響；隔天重新計算
    expect((await takeDailySlot(env, 'u2', now))?.ok).toBe(true);
    expect((await takeDailySlot(env, 'u1', now + 86400_000))?.used).toBe(1);
  });

  it('預設每天 2000 次', async () => {
    const { db } = fakeD1();
    expect((await takeDailySlot({ DB: db as any }, 'u'))?.limit).toBe(2000);
  });

  it('資料庫出錯時擋下（回 error，翻譯 API 會請瀏覽器稍後重試）', async () => {
    const broken = { prepare() { throw new Error('D1 掛了'); } };
    vi.spyOn(console, 'error').mockImplementation(() => {});
    expect(await takeDailySlot({ DB: broken as any }, 'u')).toEqual({ ok: false, limit: 2000, error: true });
  });

  it('清掉 90 天前的紀錄', async () => {
    const { db, sqlite } = fakeD1();
    const now = Date.parse('2026-11-15T02:00:00Z');
    await takeDailySlot({ DB: db as any }, 'old', now - 100 * 86400_000);
    await takeDailySlot({ DB: db as any }, 'new', now);
    await pruneUsage(db as any, now);
    expect(sqlite.prepare('SELECT uid FROM api_usage').all()).toEqual([{ uid: 'new' }]);
  });
});

describe('getProfile（Firestore 舊資料）', () => {
  afterEach(() => vi.unstubAllGlobals());

  const stub = (doc: unknown, count: number | null, ok = true) => {
    const fetchMock = vi.fn(async (url: string, _init?: RequestInit) => {
      if (!ok) return new Response('{}', { status: 403 });
      if (String(url).endsWith(':runAggregationQuery')) {
        return Response.json(count === null ? [] : [{ result: { aggregateFields: { n: { integerValue: String(count) } } } }]);
      }
      return Response.json(doc);
    });
    vi.stubGlobal('fetch', fetchMock);
    return fetchMock;
  };

  it('讀出角色、額度、已用份數，並查對的資料庫', async () => {
    const f = stub({ fields: { role: { stringValue: 'user' }, quota: { integerValue: '5' } } }, 3);
    expect(await getAccount('acc1', 'tok', 'proj')).toEqual({ isAdmin: false, pendingDeletion: false, quota: 5, used: 3 });
    const [docUrl, init] = f.mock.calls[0] as [string, RequestInit];
    expect(docUrl).toContain('/projects/proj/databases/ai-studio-');
    expect(docUrl).toContain('/documents/users/acc1');
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer tok');
  });

  it('沒設額度時回 null（由後端決定免費份數）；認得管理員與停用帳號', async () => {
    stub({ fields: { role: { stringValue: 'admin' }, isPendingDeletion: { booleanValue: true } } }, 0);
    expect(await getAccount('acc2', 't', 'p')).toEqual({ isAdmin: true, pendingDeletion: true, quota: null, used: 0 });
  });

  it('讀不到就回 null（放行），而且 1 分鐘內不重查', async () => {
    stub({}, null, false);
    expect(await getAccount('acc3', 't', 'p')).toBeNull();
    const f = stub({ fields: {} }, 1);
    expect(await getAccount('acc4', 't', 'p')).toEqual({ isAdmin: false, pendingDeletion: false, quota: null, used: 1 });
    await getAccount('acc4', 't', 'p');
    expect(f).toHaveBeenCalledTimes(2); // 第二次用快取，沒再打 Firestore
  });

  it('不用數翻譯紀錄時只讀一筆使用者資料（少一次 Firestore 讀取）', async () => {
    const f = stub({ fields: { role: { stringValue: 'user' }, isPendingDeletion: { booleanValue: true } } }, 9);
    expect(await getAccount('acc5', 't', 'p', false)).toEqual({ isAdmin: false, pendingDeletion: true, quota: null, used: null });
    expect(f).toHaveBeenCalledTimes(1);
    expect(String(f.mock.calls[0][0])).not.toContain('runAggregationQuery');
  });
});

describe('翻譯模型', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('用 OpenAI gpt-6-luna、關掉推理；沒設金鑰回 null', () => {
    const o = pickProvider({ OPENAI_API_KEY: 'sk-o' })!;
    expect(o.name).toBe('openai');
    expect(o.model).toBe('gpt-6-luna');
    expect(o.options).toMatchObject({ reasoning_effort: 'none', max_completion_tokens: 8192 });
    expect(o.options).not.toHaveProperty('max_tokens');
    expect(pickProvider({ OPENAI_API_KEY: 'k', OPENAI_MODEL: 'gpt-6-sol' })!.model).toBe('gpt-6-sol');
    expect(pickProvider({ DEEPSEEK_API_KEY: 'sk-d' } as any)).toBeNull();   // DeepSeek 已移除
    expect(pickProvider({})).toBeNull();
  });

  it('模型不接受某個參數時自動調整', () => {
    const base = { reasoning_effort: 'none', temperature: 0.3, response_format: { type: 'json_object' } };
    expect(adjustForError(base, 400, { error: { param: 'temperature', message: "Unsupported parameter: 'temperature'" } }))
      .toEqual({ reasoning_effort: 'none', response_format: { type: 'json_object' } });
    expect(adjustForError(base, 400, { error: { message: "Unsupported value: 'reasoning_effort' does not support 'none'" } }))
      .toMatchObject({ reasoning_effort: 'low' });
    expect(adjustForError(base, 400, { error: { message: 'something else' } })).toBeNull();
    expect(adjustForError(base, 429, { error: { param: 'temperature' } })).toBeNull();
  });

  it('送出正確的請求；被拒的參數拿掉重送後，之後都記得', async () => {
    const bodies: any[] = [];
    vi.stubGlobal('fetch', vi.fn(async (_url: string, init?: RequestInit) => {
      const b = JSON.parse(String(init!.body));
      bodies.push(b);
      if ('temperature' in b) return Response.json({ error: { param: 'temperature', message: "Unsupported parameter: 'temperature'" } }, { status: 400 });
      return Response.json({ choices: [{ message: { content: '{"ok":true}' } }] });
    }));
    const p = pickProvider({ OPENAI_API_KEY: 'sk-test', OPENAI_MODEL: 'luna-test' })!;
    const res = await callModel(p, '翻譯這句');
    expect(res.ok).toBe(true);
    expect(bodies).toHaveLength(2);
    expect(bodies[0]).toMatchObject({ model: 'luna-test', reasoning_effort: 'none', temperature: 0.3 });
    expect(bodies[0].messages[1]).toEqual({ role: 'user', content: '翻譯這句' });
    expect(bodies[1]).not.toHaveProperty('temperature');

    await callModel(p, '第二句');
    expect(bodies).toHaveLength(3);   // 直接用調整後的設定，不會再被拒一次
    expect(bodies[2]).not.toHaveProperty('temperature');
  });

  it('金鑰錯誤直接回傳，不重試', async () => {
    const f = vi.fn(async () => Response.json({ error: { message: 'Incorrect API key provided' } }, { status: 401 }));
    vi.stubGlobal('fetch', f);
    const res = await callModel(pickProvider({ OPENAI_API_KEY: 'bad' })!, 'x');
    expect(res.status).toBe(401);
    expect(f).toHaveBeenCalledTimes(1);
  });
});

describe('很多人同時用：忙線重試', () => {
  afterEach(() => vi.unstubAllGlobals());
  const p = () => pickProvider({ OPENAI_API_KEY: 'sk', OPENAI_MODEL: `busy-${Math.random()}` })!;

  it('讀出服務商要我們等多久', () => {
    expect(retryAfterMs(new Headers({ 'retry-after-ms': '250' }), null)).toBe(250);
    expect(retryAfterMs(new Headers({ 'retry-after': '3' }), null)).toBe(3000);
    expect(retryAfterMs(new Headers(), { error: { message: 'Rate limit reached ... Please try again in 1.5s.' } })).toBe(1500);
    expect(retryAfterMs(new Headers(), { error: { message: 'Please try again in 20ms.' } })).toBe(20);
    expect(retryAfterMs(new Headers(), { error: { message: 'nope' } })).toBeNull();
    expect(isQuotaExhausted({ error: { code: 'insufficient_quota' } })).toBe(true);
    expect(isQuotaExhausted({ error: { code: 'rate_limit_exceeded' } })).toBe(false);
  });

  it('短暫忙線（要等不到 5 秒）在後端直接重試', async () => {
    let n = 0;
    vi.stubGlobal('fetch', vi.fn(async () => (++n === 1
      ? Response.json({ error: { message: 'Rate limit reached' } }, { status: 429, headers: { 'retry-after-ms': '10' } })
      : Response.json({ choices: [{ message: { content: '{}' } }] }))));
    const res = await callModel(p(), 'x');
    expect(res.ok).toBe(true);
    expect(n).toBe(2);
  });

  it('要等很久的忙線直接回給瀏覽器，帶著 Retry-After', async () => {
    const f = vi.fn(async () => Response.json({ error: { message: 'Rate limit reached' } }, { status: 429, headers: { 'retry-after': '20' } }));
    vi.stubGlobal('fetch', f);
    const res = await callModel(p(), 'x');
    expect(res.status).toBe(429);
    expect(res.headers.get('Retry-After')).toBe('20');
    expect(f).toHaveBeenCalledTimes(1);
  });

  it('服務商額度用完不重試', async () => {
    const f = vi.fn(async () => Response.json({ error: { code: 'insufficient_quota', type: 'insufficient_quota', message: 'You exceeded your current quota' } }, { status: 429 }));
    vi.stubGlobal('fetch', f);
    const res = await callModel(p(), 'x');
    expect(res.status).toBe(429);
    expect(f).toHaveBeenCalledTimes(1);
  });

  it('瀏覽器：忙線照時間排隊，每日上限、額度用完不白等', () => {
    const busy = new TranslateApiError('目前使用的人比較多', 429, 'BUSY', 7);
    expect(retryPlan(busy, 0)!.waitMs).toBeGreaterThanOrEqual(7000);
    expect(retryPlan(busy, 0)!.waitMs).toBeLessThan(8600);

    const noHint = new TranslateApiError('Rate limit reached', 429);   // OpenAI 原文訊息沒有「429」三個字也要認得
    const waits = [0, 1, 2, 3, 4, 5].map(i => retryPlan(noHint, i)!.waitMs);
    expect(waits[0]).toBeGreaterThanOrEqual(3000);
    expect(waits[1]).toBeGreaterThanOrEqual(6000);
    for (const w of waits) expect(w).toBeLessThanOrEqual(61_500);   // 每次最多等 1 分鐘
    expect(retryPlan(noHint, 8)).toBeNull();                         // 不會無限等下去

    expect(retryPlan(new TranslateApiError('今天的翻譯次數已達上限', 429, 'DAILY_LIMIT'), 0)).toBeNull();
    expect(retryPlan(new TranslateApiError('翻譯服務暫時無法使用', 503, 'PROVIDER_QUOTA'), 0)).toBeNull();
    expect(retryPlan(new TranslateApiError('請先登入', 401), 0)).toBeNull();
    expect(retryPlan(new TranslateApiError('翻譯服務暫時忙碌', 502, 'UPSTREAM'), 0)).not.toBeNull();
    expect(retryPlan(new TypeError('Failed to fetch'), 0)!.waitMs).toBeGreaterThanOrEqual(3000);
  });
});
