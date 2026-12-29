// ─── 額度與付款紀錄（存在 Cloudflare D1，使用者碰不到）──────────────────────
//
// accounts：每人一筆，quota = 總共可以翻幾份檔案、used = 已經用掉幾份
//           email_key = 整理過的 Email（Gmail 去掉點和 +後綴），同一個信箱只領一次免費額度
// ledger  ：每一次變動的紀錄（建立帳戶、翻譯扣額度、退回、管理員加額度、記錄付款）
// jobs    ：每開始翻譯一份檔案就發一張「工作單」，之後這份檔案的每一批翻譯都要帶著它。
//           工作單綁著檔案（瀏覽器算的 SHA-256）和開始時選的語言：
//             - 同一個人 12 小時內再翻同一份檔案（失敗、重新整理、當掉後重試）沿用同一張，不再扣額度
//             - 一次翻譯都沒成功就失敗或取消：退回 1 份（沒回來處理的，12 小時後自動退）
//             - 每張工作單有次數與字數上限；免費試用的份數每份檔案字數比較少（FREE_FILE_CHARS）
//
// 計費單位：一份上傳的檔案算 1 份，不管選幾種語言、輸出成一個或多個檔案。
//
// 更新翻譯（客戶改了移件翻譯好的 Word 裡幾段中文，再上傳）：只重翻改過的段落。
//   已購買額度的帳號，要重翻的字數在 UPDATE_FREE_CHARS（預設 3,000 字）以內、而且是有書籤的新版輸出：
//   不扣額度，每人每 24 小時最多 MAX_FREE_UPDATES_PER_DAY 次；其他情況照常算 1 份。
//   舊版輸出要先請模型比對（mode: 'match'），比對的字數用工作單另外的額度（max_check_chars），不能拿來翻譯。

export const DEFAULT_FREE_QUOTA = 2;
export const JOB_MAX_CALLS = 3000;   // 開了「翻完再校對」每批會多一次呼叫，所以是原本 1500 的兩倍
export const JOB_MAX_CHARS = 3_000_000;   // 約 250 頁的文件翻 3 種語言（含失敗重送）再校對一次；校對只算原文字數
export const JOB_TTL_MS = 12 * 3600_000;
// 免費試用：每份檔案、每種語言最多約 5 萬字（約 25～30 頁的中文文件）。
// 工作單的字數上限 = 這個數字 × 選的語言數 × 3.5（每種語言各送一次，校對再送一次原文，
// 翻譯前整理人名對照表再送一次原文，加上失敗重送）
export const DEFAULT_FREE_FILE_CHARS = 50_000;
export const JOB_CHAR_FACTOR = 3.5;
export const DEFAULT_UPDATE_FREE_CHARS = 3_000;
export const MAX_FREE_UPDATES_PER_DAY = 20;
export const MAX_CHECK_CHARS = 200_000;   // 舊版輸出比對用的字數上限（原文＋譯文）

export const updateFreeChars = (env: { UPDATE_FREE_CHARS?: string }) => {
  const n = Number(env.UPDATE_FREE_CHARS);
  return Number.isFinite(n) && n >= 0 ? Math.floor(n) : DEFAULT_UPDATE_FREE_CHARS;
};
// 免費更新的工作單字數上限：要重翻的字數 × 語言數 × 3.5（對照表、翻譯、校對）
export const updateCharCap = (langCount: number, freeChars = DEFAULT_UPDATE_FREE_CHARS) =>
  Math.ceil(freeChars * Math.max(1, langCount) * JOB_CHAR_FACTOR);

export interface Credit { uid: string; email: string | null; quota: number; used: number; updated_at?: string }
export interface LedgerEntry { id: number; uid: string; kind: string; files: number; amount: number | null; note: string | null; by_email: string | null; created_at: string }
export type Tier = 'free' | 'paid';

export const freeQuota = (env: { FREE_QUOTA?: string }) => {
  const n = Number(env.FREE_QUOTA);
  return Number.isFinite(n) && n >= 0 ? Math.floor(n) : DEFAULT_FREE_QUOTA;
};

export const freeFileChars = (env: { FREE_FILE_CHARS?: string }) => {
  const n = Number(env.FREE_FILE_CHARS);
  return Number.isFinite(n) && n > 0 ? Math.floor(n) : DEFAULT_FREE_FILE_CHARS;
};

// 總額度沒有超過免費份數（沒買過、管理員也沒加過）＝免費試用；管理員不算
export const tierOf = (credit: Credit | null, admin: boolean, freeQuotaValue: number): Tier =>
  !admin && credit && credit.quota <= freeQuotaValue ? 'free' : 'paid';

// 一張工作單最多可以送多少字（原文字數，每次呼叫累加）
export const jobCharCap = (tier: Tier, langCount: number, freeFileCharsValue = DEFAULT_FREE_FILE_CHARS) =>
  tier === 'paid'
    ? JOB_MAX_CHARS
    : Math.min(JOB_MAX_CHARS, Math.ceil(freeFileCharsValue * Math.max(1, langCount) * JOB_CHAR_FACTOR));

// 字數用「萬」表示：50000 → 5 萬、125000 → 12.5 萬
export const wanChars = (n: number) => {
  const w = Math.round(n / 1000) / 10;
  return `${Number.isInteger(w) ? w : w.toFixed(1)} 萬`;
};

// ─── Email 整理：同一個收件匣的不同寫法算同一個人 ─────────────────────────
// 名字+1@gmail.com、na.me@gmail.com、NAME@googlemail.com 都會寄到 name@gmail.com。
// 所有網域都去掉「+後綴」（Outlook、iCloud 等也支援）；只有 Gmail 會忽略點。
const GMAIL_DOMAINS = new Set(['gmail.com', 'googlemail.com']);
export function emailKey(email: string | null | undefined): string | null {
  const e = String(email ?? '').trim().toLowerCase();
  if (!e) return null;
  const at = e.lastIndexOf('@');
  if (at < 1) return e;
  let local = e.slice(0, at);
  let domain = e.slice(at + 1);
  if (domain === 'googlemail.com') domain = 'gmail.com';
  local = local.split('+')[0] || local;
  if (GMAIL_DOMAINS.has(domain)) local = local.replace(/\./g, '');
  return `${local}@${domain}`;
}

// 常見的拋棄式信箱（收得到驗證信，但用完就丟）：不給免費額度
export const DISPOSABLE_DOMAINS = new Set([
  'mailinator.com', 'guerrillamail.com', 'guerrillamail.net', 'guerrillamail.org', 'sharklasers.com', 'grr.la',
  '10minutemail.com', '10minutemail.net', 'temp-mail.org', 'tempmail.com', 'tempmail.net', 'temp-mail.io',
  'yopmail.com', 'yopmail.net', 'trashmail.com', 'getnada.com', 'nada.email', 'maildrop.cc', 'dispostable.com',
  'mailnesia.com', 'mintemail.com', 'throwawaymail.com', 'fakeinbox.com', 'emailondeck.com', 'tempail.com',
  'mohmal.com', 'mailcatch.com', 'spamgourmet.com', 'moakt.com', 'tmpmail.org', 'tmpmail.net', 'burnermail.io',
  'inboxkitten.com', 'mail.tm', 'mail.gw', 'tempr.email', 'discard.email', 'emailfake.com', 'cs.email',
]);
export const isDisposableEmail = (email: string | null | undefined) => {
  const k = emailKey(email);
  return !!k && DISPOSABLE_DOMAINS.has(k.slice(k.lastIndexOf('@') + 1));
};

const ready = new WeakSet<object>();
async function columnsOf(db: D1Database, table: string): Promise<Set<string>> {
  const rows = await db.prepare(`PRAGMA table_info(${table})`).all<{ name: string }>();
  return new Set((rows.results ?? []).map(r => r.name));
}

export async function ensureCreditTables(db: D1Database) {
  if (ready.has(db)) return;
  await db.batch([
    db.prepare('CREATE TABLE IF NOT EXISTS accounts (uid TEXT PRIMARY KEY, email TEXT, quota INTEGER NOT NULL, used INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL, updated_at TEXT NOT NULL, email_key TEXT)'),
    db.prepare('CREATE TABLE IF NOT EXISTS ledger (id INTEGER PRIMARY KEY AUTOINCREMENT, uid TEXT NOT NULL, kind TEXT NOT NULL, files INTEGER NOT NULL DEFAULT 0, amount INTEGER, note TEXT, by_email TEXT, created_at TEXT NOT NULL)'),
    db.prepare('CREATE INDEX IF NOT EXISTS ledger_uid ON ledger (uid, id)'),
    db.prepare(`CREATE TABLE IF NOT EXISTS jobs (id TEXT PRIMARY KEY, uid TEXT NOT NULL, file TEXT, calls INTEGER NOT NULL DEFAULT 0, max_calls INTEGER NOT NULL, created_at INTEGER NOT NULL, chars INTEGER NOT NULL DEFAULT 0,
      file_hash TEXT, langs TEXT, max_chars INTEGER, ok_calls INTEGER NOT NULL DEFAULT 0, charged INTEGER NOT NULL DEFAULT 0, state TEXT NOT NULL DEFAULT 'open',
      kind TEXT NOT NULL DEFAULT 'full', check_chars INTEGER NOT NULL DEFAULT 0, max_check_chars INTEGER NOT NULL DEFAULT 0)`),
  ]);
  // 舊版建立的資料表少了新欄位：補上
  const jobCols = await columnsOf(db, 'jobs');
  const add: string[] = [];
  if (!jobCols.has('chars')) add.push('ALTER TABLE jobs ADD COLUMN chars INTEGER NOT NULL DEFAULT 0');
  if (!jobCols.has('file_hash')) add.push('ALTER TABLE jobs ADD COLUMN file_hash TEXT');
  if (!jobCols.has('langs')) add.push('ALTER TABLE jobs ADD COLUMN langs TEXT');
  if (!jobCols.has('max_chars')) add.push('ALTER TABLE jobs ADD COLUMN max_chars INTEGER');
  if (!jobCols.has('ok_calls')) add.push('ALTER TABLE jobs ADD COLUMN ok_calls INTEGER NOT NULL DEFAULT 0');
  if (!jobCols.has('charged')) add.push('ALTER TABLE jobs ADD COLUMN charged INTEGER NOT NULL DEFAULT 0');
  if (!jobCols.has('state')) add.push("ALTER TABLE jobs ADD COLUMN state TEXT NOT NULL DEFAULT 'open'");
  if (!jobCols.has('kind')) add.push("ALTER TABLE jobs ADD COLUMN kind TEXT NOT NULL DEFAULT 'full'");
  if (!jobCols.has('check_chars')) add.push('ALTER TABLE jobs ADD COLUMN check_chars INTEGER NOT NULL DEFAULT 0');
  if (!jobCols.has('max_check_chars')) add.push('ALTER TABLE jobs ADD COLUMN max_check_chars INTEGER NOT NULL DEFAULT 0');
  const accCols = await columnsOf(db, 'accounts');
  if (!accCols.has('email_key')) add.push('ALTER TABLE accounts ADD COLUMN email_key TEXT');
  for (const sql of add) {
    try { await db.prepare(sql).run(); } catch { /* 另一台機器剛好也在補，忽略 */ }
  }
  await db.batch([
    db.prepare('CREATE INDEX IF NOT EXISTS jobs_file ON jobs (uid, file_hash)'),
    db.prepare('CREATE INDEX IF NOT EXISTS accounts_email_key ON accounts (email_key)'),
  ]);
  // 舊帳戶補上 email_key（只做一次，之後每個新帳戶建立時就會寫入）
  const missing = await db.prepare('SELECT uid, email FROM accounts WHERE email_key IS NULL AND email IS NOT NULL LIMIT 2000').all<{ uid: string; email: string }>();
  const fills = (missing.results ?? []).map(r => db.prepare('UPDATE accounts SET email_key = ?2 WHERE uid = ?1').bind(r.uid, emailKey(r.email)));
  if (fills.length) await db.batch(fills);
  ready.add(db);
}

export async function getCredit(db: D1Database, uid: string): Promise<Credit | null> {
  await ensureCreditTables(db);
  return db.prepare('SELECT uid, email, quota, used, updated_at FROM accounts WHERE uid = ?1').bind(uid).first<Credit>();
}

// 這個信箱（整理過的寫法）是不是已經有別的帳戶了
async function emailTaken(db: D1Database, uid: string, key: string | null): Promise<boolean> {
  if (!key) return false;
  const row = await db.prepare('SELECT uid FROM accounts WHERE email_key = ?1 AND uid != ?2 LIMIT 1').bind(key, uid).first();
  return !!row;
}

// 第一次使用時建立帳戶。seed 是從舊資料帶過來的額度與已用份數；已經有帳戶就不動。
// 同一個信箱的分身（加號、點）或拋棄式信箱：免費的份數不給，管理員另外加的照給。
export async function createCredit(db: D1Database, uid: string, email: string | null, seed: { quota: number; used: number }, now = Date.now(), freeQuotaValue = DEFAULT_FREE_QUOTA): Promise<Credit> {
  await ensureCreditTables(db);
  const ts = new Date(now).toISOString();
  const key = emailKey(email);
  let quota = seed.quota;
  let why = '';
  if (isDisposableEmail(email)) why = '拋棄式信箱，不給免費額度';
  else if (await emailTaken(db, uid, key)) why = '同一個信箱已經領過免費額度';
  if (why) quota = Math.max(0, quota - freeQuotaValue);
  const ins = await db.prepare(
    'INSERT INTO accounts (uid, email, quota, used, created_at, updated_at, email_key) VALUES (?1, ?2, ?3, ?4, ?5, ?5, ?6) ON CONFLICT (uid) DO NOTHING'
  ).bind(uid, email, quota, seed.used, ts, key).run();
  if (ins?.meta?.changes === 1) {
    const note = [seed.used ? `建立帳戶（之前已用 ${seed.used} 份）` : '建立帳戶', why].filter(Boolean).join('；');
    await db.prepare("INSERT INTO ledger (uid, kind, files, note, created_at) VALUES (?1, 'init', ?2, ?3, ?4)")
      .bind(uid, quota, note, ts).run();
  }
  return (await getCredit(db, uid))!;
}

export interface JobRequest {
  file: string;            // 檔名（只給人看）
  fileHash: string;        // 檔案內容的 SHA-256（瀏覽器算）
  languages: string[];     // 這次選的目標語言
  charge: boolean;         // false：不扣額度（管理員）
  charCap: (langCount: number) => number;   // 依語言數算這張工作單的字數上限
  kind?: 'full' | 'update';  // update：免費的更新翻譯（不扣額度，charge 要是 false）
  checkCap?: number;         // 舊版輸出比對用的字數上限
}
export type StartJobResult =
  | { ok: true; jobId: string; reused: boolean; maxChars: number; credit: Credit | null }
  | { ok: false; credit: Credit | null };

const parseLangs = (s: string | null | undefined): string[] => {
  try { const v = JSON.parse(s || '[]'); return Array.isArray(v) ? v.map(String) : []; } catch { return []; }
};

// 開始翻譯一份檔案。12 小時內同一份檔案已經有還沒結束的工作單：沿用，不扣額度。
// 否則扣 1 份額度（charge = false 時不扣），發一張新工作單。
export async function startJob(db: D1Database, uid: string, req: JobRequest, now = Date.now()): Promise<StartJobResult> {
  await ensureCreditTables(db);
  await settleStaleJobs(db, uid, now);
  const ts = new Date(now).toISOString();
  const name = (req.file || '未命名檔案').slice(0, 200);

  const prev = req.fileHash
    ? await db.prepare("SELECT id, langs, max_chars FROM jobs WHERE uid = ?1 AND file_hash = ?2 AND state = 'open' AND created_at > ?3 ORDER BY created_at DESC LIMIT 1")
        .bind(uid, req.fileHash, now - JOB_TTL_MS).first<{ id: string; langs: string | null; max_chars: number | null }>()
    : null;
  if (prev) {
    const langs = [...new Set([...parseLangs(prev.langs), ...req.languages])];
    const maxChars = Math.max(prev.max_chars ?? 0, req.charCap(langs.length));
    await db.prepare('UPDATE jobs SET langs = ?2, max_chars = ?3, max_check_chars = MAX(max_check_chars, ?4) WHERE id = ?1')
      .bind(prev.id, JSON.stringify(langs), maxChars, Math.max(0, Math.floor(req.checkCap ?? 0))).run();
    return { ok: true, jobId: prev.id, reused: true, maxChars, credit: await getCredit(db, uid) };
  }

  if (req.charge) {
    const row = await db.prepare('UPDATE accounts SET used = used + 1, updated_at = ?2 WHERE uid = ?1 AND used < quota RETURNING used')
      .bind(uid, ts).first();
    if (!row) return { ok: false, credit: await getCredit(db, uid) };
  }
  const jobId = crypto.randomUUID();
  const maxChars = req.charCap(req.languages.length);
  const kind = req.kind === 'update' && !req.charge ? 'update' : 'full';
  const stmts = [db.prepare(
    "INSERT INTO jobs (id, uid, file, calls, max_calls, created_at, file_hash, langs, max_chars, ok_calls, charged, state, kind, max_check_chars) VALUES (?1, ?2, ?3, 0, ?4, ?5, ?6, ?7, ?8, 0, ?9, 'open', ?10, ?11)"
  ).bind(jobId, uid, name, JOB_MAX_CALLS, now, req.fileHash || null, JSON.stringify(req.languages), maxChars, req.charge ? 1 : 0, kind, Math.max(0, Math.floor(req.checkCap ?? 0)))];
  if (req.charge) stmts.push(db.prepare("INSERT INTO ledger (uid, kind, files, note, created_at) VALUES (?1, 'use', -1, ?2, ?3)").bind(uid, name, ts));
  else if (kind === 'update') stmts.push(db.prepare("INSERT INTO ledger (uid, kind, files, note, created_at) VALUES (?1, 'update', 0, ?2, ?3)").bind(uid, `${name}（更新翻譯，不扣額度）`, ts));
  await db.batch(stmts);
  return { ok: true, jobId, reused: false, maxChars, credit: await getCredit(db, uid) };
}

export type JobCheck =
  | { ok: true; firstSuccessPending: boolean }
  | { ok: false; reason: 'missing' | 'closed' | 'expired' | 'cap' | 'lang' };

// 每一批翻譯：確認工作單是本人的、還沒結束或過期、次數與字數都沒超過、語言是開始時選的，順便記下來
// 過去 24 小時用了幾次免費更新
export async function freeUpdatesToday(db: D1Database, uid: string, now = Date.now()): Promise<number> {
  await ensureCreditTables(db);
  const row = await db.prepare("SELECT COUNT(*) AS n FROM jobs WHERE uid = ?1 AND kind = 'update' AND created_at > ?2").bind(uid, now - 86400_000).first<{ n: number }>();
  return Number(row?.n ?? 0);
}

export async function useJob(db: D1Database, uid: string, jobId: string, chars = 0, languages: string[] = [], now = Date.now(), mode: 'translate' | 'match' = 'translate'): Promise<JobCheck> {
  if (!jobId) return { ok: false, reason: 'missing' };
  await ensureCreditTables(db);
  const n = Math.max(0, Math.floor(chars));
  if (mode === 'match') {
    // 比對只用工作單的「比對」額度，不動翻譯的字數
    const row = await db.prepare(
      `UPDATE jobs SET calls = calls + 1, check_chars = check_chars + ?4
       WHERE id = ?1 AND uid = ?2 AND state = 'open' AND calls < max_calls AND created_at > ?3 AND check_chars + ?4 <= max_check_chars
       RETURNING ok_calls`
    ).bind(jobId, uid, now - JOB_TTL_MS, n).first<{ ok_calls: number }>();
    if (row) return { ok: true, firstSuccessPending: false };
    const job = await db.prepare('SELECT state, created_at FROM jobs WHERE id = ?1 AND uid = ?2').bind(jobId, uid).first<{ state: string; created_at: number }>();
    if (!job) return { ok: false, reason: 'missing' };
    if (job.state !== 'open') return { ok: false, reason: 'closed' };
    if (job.created_at <= now - JOB_TTL_MS) return { ok: false, reason: 'expired' };
    return { ok: false, reason: 'cap' };
  }
  const row = await db.prepare(
    `UPDATE jobs SET calls = calls + 1, chars = chars + ?4
     WHERE id = ?1 AND uid = ?2 AND state = 'open' AND calls < max_calls AND created_at > ?3 AND chars + ?4 <= COALESCE(max_chars, ?5)
     RETURNING ok_calls, langs`
  ).bind(jobId, uid, now - JOB_TTL_MS, n, JOB_MAX_CHARS).first<{ ok_calls: number; langs: string | null }>();
  if (row) {
    if (row.langs != null) {
      const allowed = new Set(parseLangs(row.langs));
      if (languages.some(l => !allowed.has(l))) return { ok: false, reason: 'lang' };
    }
    return { ok: true, firstSuccessPending: !row.ok_calls };
  }
  // 沒通過：查一下是哪一項，好給使用者看得懂的訊息
  const job = await db.prepare('SELECT state, created_at FROM jobs WHERE id = ?1 AND uid = ?2').bind(jobId, uid).first<{ state: string; created_at: number }>();
  if (!job) return { ok: false, reason: 'missing' };
  if (job.state !== 'open') return { ok: false, reason: 'closed' };
  if (job.created_at <= now - JOB_TTL_MS) return { ok: false, reason: 'expired' };
  return { ok: false, reason: 'cap' };
}

// 這張工作單第一次翻譯成功：之後失敗就不退額度（已經用到翻譯了），12 小時內重試同一份仍然不扣
export async function markJobSucceeded(db: D1Database, jobId: string) {
  await db.prepare('UPDATE jobs SET ok_calls = ok_calls + 1 WHERE id = ?1 AND ok_calls = 0').bind(jobId).run();
}

// 退回 1 份：只有「有扣過、一次翻譯都沒成功、還沒結束」的工作單才退，而且只會退一次
async function refundJob(db: D1Database, uid: string, jobId: string, why: string, now: number): Promise<boolean> {
  const row = await db.prepare(
    "UPDATE jobs SET state = 'refunded' WHERE id = ?1 AND uid = ?2 AND state = 'open' AND ok_calls = 0 AND charged = 1 RETURNING file"
  ).bind(jobId, uid).first<{ file: string | null }>();
  if (!row) return false;
  const ts = new Date(now).toISOString();
  await db.batch([
    db.prepare('UPDATE accounts SET used = MAX(0, used - 1), updated_at = ?2 WHERE uid = ?1').bind(uid, ts),
    db.prepare("INSERT INTO ledger (uid, kind, files, note, created_at) VALUES (?1, 'refund', 1, ?2, ?3)").bind(uid, `${row.file || '未命名檔案'}（${why}）`, ts),
  ]);
  return true;
}

// 瀏覽器回報這份檔案失敗或取消了。一次都沒翻成功：退回額度並結束工作單；
// 已經翻成功過：留著工作單，12 小時內重試同一份檔案不再扣。
export async function releaseJob(db: D1Database, uid: string, jobId: string, now = Date.now()): Promise<{ refunded: boolean; retryFreeUntil: number | null }> {
  await ensureCreditTables(db);
  if (!jobId) return { refunded: false, retryFreeUntil: null };
  if (await refundJob(db, uid, jobId, '翻譯沒有成功，退回', now)) return { refunded: true, retryFreeUntil: null };
  // 管理員（沒扣）而且一次都沒成功：直接結束
  await db.prepare("UPDATE jobs SET state = 'refunded' WHERE id = ?1 AND uid = ?2 AND state = 'open' AND ok_calls = 0 AND charged = 0").bind(jobId, uid).run();
  const job = await db.prepare("SELECT created_at FROM jobs WHERE id = ?1 AND uid = ?2 AND state = 'open' AND created_at > ?3")
    .bind(jobId, uid, now - JOB_TTL_MS).first<{ created_at: number }>();
  return { refunded: false, retryFreeUntil: job ? job.created_at + JOB_TTL_MS : null };
}

// 這份檔案翻好了：結束工作單（之後再翻同一份檔案算新的一份）
export async function finishJob(db: D1Database, uid: string, jobId: string) {
  await ensureCreditTables(db);
  if (!jobId) return;
  await db.prepare("UPDATE jobs SET state = 'done' WHERE id = ?1 AND uid = ?2 AND state = 'open'").bind(jobId, uid).run();
}

// 開始翻譯後就沒有下文（重新整理、當掉、關掉頁面）、而且一次都沒翻成功的工作單：12 小時後自動退回。
// uid = null 時處理所有人（清理舊工作單前先做）。回傳退了幾份。
export async function settleStaleJobs(db: D1Database, uid: string | null, now = Date.now()): Promise<number> {
  await ensureCreditTables(db);
  const rows = uid
    ? await db.prepare("SELECT id, uid FROM jobs WHERE uid = ?1 AND state = 'open' AND charged = 1 AND ok_calls = 0 AND created_at <= ?2 LIMIT 50").bind(uid, now - JOB_TTL_MS).all<{ id: string; uid: string }>()
    : await db.prepare("SELECT id, uid FROM jobs WHERE state = 'open' AND charged = 1 AND ok_calls = 0 AND created_at <= ?1 LIMIT 200").bind(now - JOB_TTL_MS).all<{ id: string; uid: string }>();
  let n = 0;
  for (const r of rows.results ?? []) {
    if (await refundJob(db, r.uid, r.id, '超過 12 小時沒有翻譯成功，自動退回', now)) n++;
  }
  return n;
}

export async function pruneJobs(db: D1Database, now = Date.now()) {
  try {
    await settleStaleJobs(db, null, now);
    await db.prepare('DELETE FROM jobs WHERE created_at < ?1').bind(now - 7 * 86400_000).run();
  } catch { /* 下次再清 */ }
}

// ─── 管理員用 ────────────────────────────────────────────────────────────
export async function listCredits(db: D1Database): Promise<Credit[]> {
  await ensureCreditTables(db);
  const rows = await db.prepare('SELECT uid, email, quota, used, updated_at FROM accounts ORDER BY updated_at DESC').all<Credit>();
  return rows.results ?? [];
}

export async function listLedger(db: D1Database, uid: string, limit = 50): Promise<LedgerEntry[]> {
  await ensureCreditTables(db);
  const rows = await db.prepare('SELECT * FROM ledger WHERE uid = ?1 ORDER BY id DESC LIMIT ?2').bind(uid, limit).all<LedgerEntry>();
  return rows.results ?? [];
}

export interface Adjustment {
  uid: string;
  email?: string | null;
  kind: 'grant' | 'payment' | 'adjust';   // 加額度／記錄一筆付款／直接設定總額度
  files?: number;      // grant、payment：要加幾份（可為負數，扣回）
  setQuota?: number;   // adjust：總額度直接改成多少
  amount?: number;     // payment：收了多少錢（新台幣）
  note?: string;
  seedUsed?: number;   // 這個人還沒有帳戶時，從翻譯紀錄算出的已用份數
}

export async function adjustCredit(db: D1Database, a: Adjustment, byEmail: string, freeQuotaValue: number, now = Date.now()): Promise<Credit> {
  await ensureCreditTables(db);
  if (!a.uid) throw new Error('缺少 uid');
  const ts = new Date(now).toISOString();
  let credit = await getCredit(db, a.uid);
  if (!credit) credit = await createCredit(db, a.uid, a.email ?? null, { quota: freeQuotaValue, used: Math.max(0, Math.floor(a.seedUsed ?? 0)) }, now, freeQuotaValue);

  let delta: number;
  if (a.kind === 'adjust') {
    const target = Math.floor(Number(a.setQuota));
    if (!Number.isFinite(target) || target < 0) throw new Error('總額度要是 0 以上的整數');
    delta = target - credit.quota;
  } else {
    delta = Math.floor(Number(a.files ?? 0));
    if (!Number.isFinite(delta)) throw new Error('份數要是整數');
    if (a.kind === 'grant' && delta === 0) throw new Error('份數不能是 0');
  }
  const amount = a.kind === 'payment' ? Math.round(Number(a.amount) || 0) : null;
  if (a.kind === 'payment' && !(amount && amount > 0)) throw new Error('請填收款金額');
  if (credit.quota + delta < 0) throw new Error('總額度不能小於 0');

  await db.batch([
    db.prepare('UPDATE accounts SET quota = quota + ?2, email = COALESCE(?3, email), updated_at = ?4 WHERE uid = ?1').bind(a.uid, delta, a.email ?? null, ts),
    db.prepare('INSERT INTO ledger (uid, kind, files, amount, note, by_email, created_at) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7)')
      .bind(a.uid, a.kind, delta, amount, (a.note || '').slice(0, 300) || null, byEmail, ts),
  ]);
  return (await getCredit(db, a.uid))!;
}
