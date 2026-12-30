import firebaseConfig from '../../firebase-applet-config.json';

// 前端用的同一份 Firebase 設定；這裡只取 Firestore 資料庫名稱（AI Studio 建的不是預設資料庫）
const FIRESTORE_DB = (firebaseConfig as { firestoreDatabaseId?: string }).firestoreDatabaseId || '(default)';

// 讀使用者自己在 Firestore 的資料（角色、停用標記、舊額度、翻譯紀錄筆數）。
// 用他自己的登入 token 讀，所以不需要額外金鑰。讀不到（網路問題、資料還沒建立）回 null。
export interface Profile {
  isAdmin: boolean;
  pendingDeletion: boolean;
  quota: number | null;   // 管理員在 Firestore 設的額度（沒設是 null）
  used: number | null;    // 已翻幾份（翻譯紀錄筆數）；withCount = false 時沒查，是 null
}

const TTL = 60_000;   // 同一個人 1 分鐘內只查一次，一份文件會連續呼叫很多次
const cache = new Map<string, { at: number; value: Profile }>();

// withCount：要不要另外數翻譯紀錄筆數（Firestore 的計數查詢另外算讀取次數）。
// 只有第一次建立額度帳戶、或沒接 D1 時才需要；平常翻譯只要看角色與停用標記，少讀一次。
export async function getProfile(uid: string, idToken: string, projectId: string, withCount = true): Promise<Profile | null> {
  const key = withCount ? uid : `${uid}|doc`;
  const hit = cache.get(key) ?? (withCount ? undefined : cache.get(uid));
  if (hit && Date.now() - hit.at < TTL) return hit.value;

  const docUrl = `https://firestore.googleapis.com/v1/projects/${projectId}/databases/${FIRESTORE_DB}/documents/users/${encodeURIComponent(uid)}`;
  const headers = { Authorization: `Bearer ${idToken}`, 'Content-Type': 'application/json' };
  try {
    const [docRes, countRes] = await Promise.all([
      fetch(docUrl, { headers, signal: AbortSignal.timeout(5000) }),
      !withCount ? Promise.resolve(null) : fetch(`${docUrl}:runAggregationQuery`, {
        method: 'POST',
        headers,
        signal: AbortSignal.timeout(5000),
        body: JSON.stringify({
          structuredAggregationQuery: {
            structuredQuery: { from: [{ collectionId: 'history' }] },
            aggregations: [{ alias: 'n', count: {} }],
          },
        }),
      }),
    ]);
    if (!docRes.ok || (countRes && !countRes.ok)) return null;

    const f = ((await docRes.json()) as any)?.fields ?? {};
    let used: number | null = null;
    if (countRes) {
      const agg = (await countRes.json()) as any[];
      used = Number(agg?.[0]?.result?.aggregateFields?.n?.integerValue);
      if (!Number.isFinite(used)) return null;
    }

    const q = Number(f.quota?.integerValue ?? f.quota?.doubleValue);
    const value: Profile = {
      isAdmin: f.role?.stringValue === 'admin',
      pendingDeletion: f.isPendingDeletion?.booleanValue === true,
      quota: Number.isFinite(q) ? q : null,
      used,
    };
    cache.set(key, { at: Date.now(), value });
    return value;
  } catch {
    return null;
  }
}

