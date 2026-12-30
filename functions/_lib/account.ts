import type { Env } from './env';
import { isAdmin, type User } from './auth';
import { getProfile, type Profile } from './profile';
import { createCredit, freeQuota, getCredit, type Credit } from './credits';

export interface Me {
  admin: boolean;
  pendingDeletion: boolean;
  credit: Credit | null;     // null：沒接 D1（退回舊的檢查方式）或讀取失敗（creditError）
  creditError: boolean;      // 有接 D1 但讀不到額度：翻譯要擋下，不能退回舊方式放行
  profile: Profile | null;
}

// 讀出這個人的身分、停用狀態與額度。第一次使用時，從 Firestore 的舊額度與翻譯紀錄筆數建立帳戶。
// 已經有額度帳戶（D1）時，Firestore 只讀使用者資料一筆（角色、停用標記），不再數翻譯紀錄，
// 每次翻譯少一次 Firestore 讀取；第一次建立帳戶時才需要舊的額度與筆數。
export async function loadMe(env: Env, user: User, idToken: string): Promise<Me> {
  let credit: Credit | null = null;
  let creditError = false;
  if (env.DB) {
    try { credit = await getCredit(env.DB, user.uid); }
    catch (e) { console.error('讀取額度失敗：', e); creditError = true; }
  }
  const profile = await getProfile(user.uid, idToken, env.FIREBASE_PROJECT_ID, !env.DB || (!credit && !creditError));
  const admin = isAdmin(env, user, profile?.isAdmin ?? false);
  if (env.DB && !credit && !creditError) {
    try {
      credit = await createCredit(env.DB, user.uid, user.email ?? null, { quota: profile?.quota ?? freeQuota(env), used: profile?.used ?? 0 }, Date.now(), freeQuota(env));
    } catch (e) {
      console.error('讀取額度失敗：', e);
      creditError = true;
    }
  }
  return { admin, pendingDeletion: !!profile?.pendingDeletion, credit, creditError, profile };
}

export const summary = (me: Me) => ({
  enabled: !!me.credit,
  admin: me.admin,
  quota: me.credit?.quota ?? null,
  used: me.credit?.used ?? null,
  remaining: me.credit ? Math.max(0, me.credit.quota - me.credit.used) : null,
});
