/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useEffect } from 'react';
import { saveAs } from 'file-saver';
import { 
  Upload, 
  FileText, 
  Languages, 
  Download, 
  Loader2, 
  RefreshCw,
  CheckCircle2, 
  AlertCircle,
  ArrowRight,
  FileSpreadsheet,
  File as FileIcon,
  Presentation,
  History,
  LogIn,
  LogOut,
  User as UserIcon,
  Clock,
  Shield,
  Search,
  X,
  Settings,
  MailCheck,
  ShieldCheck
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { TranslationProgress } from './components/TranslationProgress';
import { HistoryPanel } from './components/HistoryPanel';
import { AuthModal } from './components/AuthModal';
import { AdminPanel } from './components/AdminPanel';
import { UpgradeModal } from './components/UpgradeModal';
import { DeletedModal } from './components/DeletedModal';
import { UserProfile } from './types';
import { useTranslation, setTranslationJob, setTranslationReview, startDocumentGlossary } from './hooks/useTranslation';
import { api, errorMessage, type Credit } from './utils/api';
import { inspectFile, type Preflight } from './utils/filePreflight';
import { verifySentMessage, verifySendError, VERIFY_FIRST_MESSAGE } from './utils/verifyEmail';
import { processDocx, processExcel, processPdf, processPptx } from './utils/documentProcessors';
import type { PptxLayoutMode, PdfLayoutMode, ContentMode, DocxUpdateReport } from './utils/documentProcessors';
import { 
  auth, 
  db, 
  googleProvider, 
  signInWithPopup,
  getRedirectResult,
  onAuthStateChanged, 
  doc, 
  getDoc, 
  setDoc, 
  deleteDoc,
  collection, 
  addDoc, 
  query, 
  orderBy, 
  onSnapshot, 
  getDocs,
  handleFirestoreError,
  OperationType,
  Timestamp,
  where,
  limit,
  createUserWithEmailAndPassword,
  signInWithEmailAndPassword,
  updateProfile,
  sendEmailVerification,
  deleteUser as deleteAuthUser
} from './firebase';
import type { User } from './firebase';

// Error Boundary Component (Placeholder for functional compatibility)
const ErrorBoundary: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  return <>{children}</>;
};

// 標題的譯文（跟語言選擇連動，讓首屏本身就是一個雙語範例）
const HERO_SUBTITLE: Record<string, string> = {
  '越南文': 'Trạm dịch tài liệu',
  '泰文': 'สถานีแปลเอกสาร',
  '印尼文': 'Stasiun terjemahan dokumen',
  '英文': 'Document translation workbench',
  '繁體中文': '文件翻譯工作台',
};

const AVAILABLE_LANGUAGES = [
  { id: 'zh-TW', name: '繁體中文', native: 'Chinese', label: 'Traditional Chinese', flag: '🇹🇼' },
  { id: 'th', name: '泰文', native: 'ภาษาไทย', label: 'Thai', flag: '🇹🇭' },
  { id: 'id', name: '印尼文', native: 'Indonesia', label: 'Indonesian', flag: '🇮🇩' },
  { id: 'vi', name: '越南文', native: 'Tiếng Việt', label: 'Vietnamese', flag: '🇻🇳' },
  { id: 'en', name: '英文', native: 'English', label: 'English', flag: '🇺🇸' },
];

type TranslationStatus = 'idle' | 'processing' | 'translating' | 'generating' | 'completed' | 'error';

// 免費試用的說明（STEP 3 按鈕下方）：登入後用 /api/me 回的數字；還沒登入時用預設值
// （預設值跟 functions/_lib/credits.ts 的 DEFAULT_FREE_QUOTA、DEFAULT_FREE_FILE_CHARS 一樣，Cloudflare 改了設定要一起改這裡）
const FREE_TRIAL_DEFAULT = { files: 2, charsPerFile: 50_000 };
function freeTrialText(credit: Credit | null) {
  const files = credit?.freeTrial?.files ?? FREE_TRIAL_DEFAULT.files;
  const wan = Math.round((credit?.freeTrial?.charsPerFile ?? FREE_TRIAL_DEFAULT.charsPerFile) / 1000) / 10;
  if (credit?.tier === 'free' && credit.remaining != null) return `免費試用：還剩 ${credit.remaining} 份，每份檔案約 ${wan} 萬字內`;
  return `新帳號免費試用 ${files} 份，每份檔案約 ${wan} 萬字內`;
}

// 嵌在「移次搞定」首頁（iframe）裡時，外層已經有品牌標頭，這裡就不再重複顯示
const EMBEDDED = (() => { try { return window.self !== window.top; } catch { return true; } })();

// 手機、平板（觸控螢幕）：不自動下載。iPhone 一次只接受一個自動下載，第二個會被吞掉，
// 而且下載後會跳到檔案預覽頁、不好回來。改成翻好後列出檔案，點一下用分享選單儲存。
/** 寄出驗證信後要等幾秒才能再寄（連按會被 Firebase 暫時封鎖） */
const RESEND_WAIT_SECONDS = 60;

const IS_TOUCH = typeof window !== 'undefined' && !!window.matchMedia?.('(pointer: coarse)').matches;

const MIME: Record<string, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: 'application/pdf',
};

type OutputFile = { name: string; blob: Blob; saved?: boolean };

// 手機用分享選單（可存到「檔案」、用 Word 開、傳到 LINE），不支援時才一般下載。
// 回傳 true 代表有存到／分享出去；使用者自己關掉分享選單時回傳 false。
async function deliverFile(out: OutputFile): Promise<boolean> {
  if (IS_TOUCH && typeof navigator.share === 'function') {
    const ext = out.name.split('.').pop()?.toLowerCase() || '';
    const file = new File([out.blob], out.name, { type: out.blob.type || MIME[ext] || 'application/octet-stream' });
    if (navigator.canShare?.({ files: [file] })) {
      try {
        await navigator.share({ files: [file] });
        return true;
      } catch (e) {
        if ((e as Error)?.name === 'AbortError') return false;
      }
    }
  }
  saveAs(out.blob, out.name);
  return true;
}

// 精簡的選項列：標題與兩個切換鈕同一行，下面只顯示目前選項的說明（省高度，避免畫面要捲動）
function OptionRow({ n, label, hint, value, onChange, options, compact }: {
  n: string; label: string; hint?: string; compact?: boolean; value: string; onChange: (v: string) => void;
  options: { value: string; title: string; desc?: string }[];
}) {
  const cur = options.find(o => o.value === value);
  return (
    <div>
      <div className="flex flex-wrap items-center justify-between gap-x-3 gap-y-2">
        <div className="step" style={{ marginBottom: 0 }}>
          <span className="step__label">{label}{hint && <span className="step__hint">　{hint}</span>}</span>
        </div>
        <div className="seg" role="radiogroup" aria-label={label}>
          {options.map(o => (
            <button key={o.value} type="button" role="radio" aria-checked={o.value === value} title={o.desc}
              className={o.value === value ? 'seg__btn seg__btn--on' : 'seg__btn'} onClick={() => onChange(o.value)}>
              {o.title}
            </button>
          ))}
        </div>
      </div>
      {cur?.desc && <p className={`mt-1.5 text-xs text-[var(--muted)] leading-relaxed ${compact ? 'lg:hidden' : ''}`}>{cur.desc}</p>}
    </div>
  );
}

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [userProfile, setUserProfile] = useState<UserProfile | null>(null);
  const [isAuthReady, setIsAuthReady] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const [showAdminPanel, setShowAdminPanel] = useState(false);
  const [showUpgradeModal, setShowUpgradeModal] = useState(false);
  const [showAuthModal, setShowAuthModal] = useState(false);
  const [showDeletedModal, setShowDeletedModal] = useState(false);
  const [isPaying, setIsPaying] = useState(false);
  const [pendingOrderId, setPendingOrderId] = useState<string | null>(null);

  const [dbHistory, setDbHistory] = useState<any[]>([]);
  const [files, setFiles] = useState<File[]>([]);
  const [processingFiles, setProcessingFiles] = useState<File[]>([]);
  const [outputs, setOutputs] = useState<OutputFile[]>([]);   // 這次翻好的檔案，可以重複下載
  // 伺服器上的額度（functions/api/me.ts）。enabled = false 時退回舊的 Firestore 算法
  const [credit, setCredit] = useState<Credit | null>(null);
  // 每份放進來的檔案先檢查一次（打得開嗎、檔案指紋、估計字數），結果留著給「開始翻譯」用。
  // 同一份檔案 12 小時內重試不會重複扣額度：由後端依檔案指紋判斷（functions/api/jobs.ts）
  const preflightRef = useRef(new WeakMap<File, Promise<Preflight>>());
  const getPreflight = (file: File) => {
    let p = preflightRef.current.get(file);
    if (!p) {
      p = inspectFile(file).catch(() => ({ ok: false as const, message: `「${file.name}」打不開，請重新選一次檔案。` }));
      preflightRef.current.set(file, p);
    }
    return p;
  };
  const refreshCredit = async () => {
    if (!auth.currentUser) { setCredit(null); return; }
    try {
      const r = await api<Credit>('/api/me');
      setCredit(r.ok ? r.data : null);
    } catch { setCredit(null); }
  };
  // 手機上第一個檔案翻好時，把下載清單捲進畫面
  useEffect(() => {
    if (IS_TOUCH && outputs.length === 1) document.querySelector('.tdl')?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }, [outputs.length]);
  // 語言：預設越南文（移工人數最多）；之後記住這台瀏覽器上次選的
  const [selectedLanguages, setSelectedLanguages] = useState<string[]>(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('yct-langs') || 'null');
      if (Array.isArray(saved) && saved.length && saved.every(x => AVAILABLE_LANGUAGES.some(l => l.name === x))) return saved;
    } catch { /* 讀不到就用預設 */ }
    return ['越南文'];
  });
  useEffect(() => {
    try { localStorage.setItem('yct-langs', JSON.stringify(selectedLanguages)); } catch { /* 無痕模式等存不了：不影響使用 */ }
  }, [selectedLanguages]);
  const [outputMode, setOutputMode] = useState<'combined' | 'separate'>('combined');
  // PPTX 版面模式：append = 同一頁雙語對照；duplicate-slide = 另外插一頁純譯文
  const [pptxLayoutMode, setPptxLayoutMode] = useState<PptxLayoutMode>('append');
  // PDF 版面模式：compare = 原文／譯文對照條列；duplicate-page = 一頁原檔、一頁翻譯
  const [pdfLayoutMode, setPdfLayoutMode] = useState<PdfLayoutMode>('duplicate-page');
  // Word / Excel 輸出內容：bilingual = 原文＋譯文；translation-only = 只留譯文
  const [contentMode, setContentMode] = useState<ContentMode>('bilingual');
  // 翻完再校對：on = 翻好一批後再對照原文檢查一次，自動修正漏譯、數字、用詞（多花一些時間與 API 費用）
  const [reviewMode, setReviewMode] = useState<'on' | 'off'>('on');
  // 更新翻譯：客戶改了移件翻翻好的 Word 再上傳時，哪些段落重翻了
  const [updateReports, setUpdateReports] = useState<(DocxUpdateReport & { file: string; free: boolean })[]>([]);
  const [industry, setIndustry] = useState('');
  const [uploadProgress, setUploadProgress] = useState<Record<string, number>>({});
  const [uploadStatus, setUploadStatus] = useState<Record<string, 'uploading' | 'success' | 'error'>>({});
  const fileInputRef = useRef<HTMLInputElement>(null);

  const {
    status,
    setStatus,
    statusMessage,
    setStatusMessage,
    progress,
    setProgress,
    fileProgress,
    setFileProgress,
    error,
    setError,
    isCancelledRef,
    saveToFirestore,
    translateBatch,
    cancelTranslation,
    qualityIssues,
    clearQualityIssues,
    reviewFixes,
    reviewCount,
    clearReviewFixes
  } = useTranslation(user);

  const [reloadCounter, setReloadCounter] = useState(0);
  // 綠色提示（例如「驗證信已寄出」），跟紅色錯誤分開，不會被當成錯誤
  const [notice, setNotice] = useState<string | null>(null);
  // 放檔案時檢查出打不開、已經從清單拿掉的檔案（每份一行，下次放檔案時清掉，免得以為新放的檔案也有問題）
  const [rejected, setRejected] = useState<string[]>([]);
  const [resendWait, setResendWait] = useState(0);

  useEffect(() => {
    if (resendWait <= 0) return;
    const t = setTimeout(() => setResendWait(w => w - 1), 1000);
    return () => clearTimeout(t);
  }, [resendWait]);

  const resendVerification = async () => {
    if (!user || resendWait > 0) return;
    setResendWait(RESEND_WAIT_SECONDS);   // 先鎖住，避免連點
    try {
      await sendEmailVerification(user);
      setError(null);
      setNotice(verifySentMessage(user.email));
    } catch (e) {
      console.error('Failed to resend verification email', e);
      setNotice(null);
      setError(verifySendError(e));
      setResendWait(0);
    }
  };

  // 登入、完成 Email 驗證後讀一次伺服器上的額度
  useEffect(() => { refreshCredit(); }, [user?.uid, reloadCounter]);

  // 手機 Google redirect 登入結果處理（必須在最頂層，獨立於 AuthModal）
  useEffect(() => {
    const handleRedirectResult = async () => {
      try {
        const result = await getRedirectResult(auth);
        if (result?.user) {
          // redirect 登入成功，onAuthStateChanged 會自動觸發更新 user 狀態
          setShowAuthModal(false);
          console.log('Mobile Google redirect login success:', result.user.email);
        }
      } catch (err: any) {
        if (err.code === 'auth/popup-closed-by-user' || err.code === 'auth/cancelled-popup-request') {
          return;
        }
        console.error('Google redirect result error:', err);
        if (err.code === 'auth/unauthorized-domain') {
          setError('此網域未授權 Google 登入，請聯繫管理員在 Firebase Console 新增授權網域');
        } else {
          setError('Google 登入失敗，請再試一次');
        }
      }
    };
    handleRedirectResult();
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Firebase Auth Listener
  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, async (currentUser) => {
      if (currentUser && !currentUser.emailVerified) {
        try {
          await currentUser.reload();
          setReloadCounter(c => c + 1);
        } catch (e) {
          console.error("Failed to reload user", e);
        }
      }
      setUser(auth.currentUser);
      if (!auth.currentUser) {
        setUserProfile(null);
        setIsAuthReady(true);
      }
    });
    return () => unsubscribe();
  }, []);

  // Poll for email verification status
  useEffect(() => {
    let intervalId: NodeJS.Timeout;
    if (user && !user.emailVerified) {
      intervalId = setInterval(async () => {
        try {
          await user.reload();
          if (auth.currentUser?.emailVerified) {
            setReloadCounter(c => c + 1);
            clearInterval(intervalId);
            setError(null);
            setNotice('Email 驗證完成，可以開始翻譯了。');
          }
        } catch (e) {
          console.error("Failed to poll user reload", e);
        }
      }, 3000);
    }
    return () => {
      if (intervalId) clearInterval(intervalId);
    };
  }, [user, reloadCounter]);

  // Profile Listener
  useEffect(() => {
    if (!user) return;

    const userRef = doc(db, 'users', user.uid);
    let unsubscribeSnapshot: (() => void) | null = null;

    const initProfile = async () => {
      try {
        const userSnap = await getDoc(userRef);
        // 管理員身分改由 Firestore 的 users/{uid}.role 決定，不再用寫死的 email 判斷

        if (!userSnap.exists()) {
          // 第一次登入：只建立自己的資料。
          // 舊版會用 Email 搜尋「所有用戶」來搬移舊資料，但一般用戶沒有權限搜尋全部用戶，
          // 整段會失敗，新用戶就不會出現在管理後台。額度已改由後端記錄，不需要再搬。
          // 這些欄位要符合 firestore.rules 的建立規則（role 為 user、quota 2、isPaid false）。
          const newProfile: UserProfile = {
            uid: user.uid,
            email: user.email || null,
            emailVerified: user.emailVerified,
            displayName: user.displayName || (user.email ? user.email.split('@')[0] : '未命名用戶'),
            photoURL: user.photoURL || null,
            createdAt: Timestamp.now(),
            role: 'user',
            isPaid: false,
            quota: 2,
          };

          Object.keys(newProfile).forEach(key => {
            if (newProfile[key as keyof UserProfile] === undefined) {
              delete newProfile[key as keyof UserProfile];
            }
          });

          await setDoc(userRef, newProfile);
          setUserProfile(newProfile);
        } else {
          const currentData = userSnap.data() as UserProfile;
          
          if (currentData.isPendingDeletion) {
            try {
              if (auth.currentUser) {
                await deleteAuthUser(auth.currentUser);
              }
              await deleteDoc(userRef);
            } catch (e) {
              console.error("Failed to delete user auth record:", e);
              await auth.signOut();
            }
            setShowDeletedModal(true);
            setUser(null);
            setUserProfile(null);
            setIsAuthReady(true);
            return;
          }
          
          let updatedData = { ...currentData };
          let needsUpdate = false;

          if (currentData.emailVerified !== user.emailVerified) {
            updatedData.emailVerified = user.emailVerified;
            needsUpdate = true;
          }

          if (needsUpdate) {
            await setDoc(userRef, updatedData, { merge: true });
          }
          
          setUserProfile(updatedData);
          // 管理員權限一律由 Firebase Console 或後端設定，前端不再自行寫入 role。
        }

        unsubscribeSnapshot = onSnapshot(userRef, async (doc) => {
          if (doc.exists()) {
            const data = doc.data() as UserProfile;
            
            if (data.isPendingDeletion) {
              try {
                if (auth.currentUser) {
                  await deleteAuthUser(auth.currentUser);
                }
                await deleteDoc(userRef);
              } catch (e) {
                console.error("Failed to delete user auth record:", e);
                await auth.signOut();
              }
              setShowDeletedModal(true);
              setUser(null);
              setUserProfile(null);
              return;
            }

            // 未完成 Email 驗證時，畫面上不給管理員權限（真正的權限以規則為準）
            if (data.role === 'admin' && !user.emailVerified) {
              setUserProfile({ ...data, role: 'user' });
            } else {
              setUserProfile(data);
            }
          } else {
            try {
              if (auth.currentUser) {
                await deleteAuthUser(auth.currentUser);
              }
            } catch (e) {
              console.error("Failed to delete user auth record:", e);
              await auth.signOut();
            }
            setShowDeletedModal(true);
            setUser(null);
            setUserProfile(null);
          }
        });

      } catch (error) {
        console.error("Profile initialization error:", error);
      }
      setIsAuthReady(true);
    };

    initProfile();

    return () => {
      if (unsubscribeSnapshot) unsubscribeSnapshot();
    };
  }, [user, reloadCounter]);

  // Firestore History Listener
  useEffect(() => {
    if (!user || !isAuthReady) {
      setDbHistory([]);
      return;
    }

    const historyRef = collection(db, 'users', user.uid, 'history');
    const q = query(historyRef, orderBy('timestamp', 'desc'));

    const unsubscribe = onSnapshot(q, (snapshot) => {
      const items = snapshot.docs.map(doc => ({
        id: doc.id,
        ...doc.data()
      }));
      setDbHistory(items);
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, `users/${user.uid}/history`, user);
    });

    return () => unsubscribe();
  }, [user, isAuthReady]);

  // Listen for payment updates
  useEffect(() => {
    if (!user || !isPaying) return;
    
    if (pendingOrderId) {
      const paymentRef = doc(db, 'payments', pendingOrderId);
      const unsubscribe = onSnapshot(paymentRef, (doc) => {
        if (doc.exists() && doc.data().status === 'completed') {
          setPendingOrderId(null);
          setIsPaying(false);
          setStatus('completed');
          setStatusMessage('支付成功！額度已更新。');
        }
      }, (error) => {
        console.error("Specific payment listener error:", error);
      });
      return () => unsubscribe();
    }

    const fiveMinutesAgo = new Date(Date.now() - 5 * 60 * 1000);
    const paymentsRef = collection(db, 'payments');
    const q = query(
      paymentsRef, 
      where('userId', '==', user.uid), 
      where('status', '==', 'completed'),
      where('createdAt', '>=', Timestamp.fromDate(fiveMinutesAgo)),
      limit(1)
    );
    
    const unsubscribe = onSnapshot(q, (snapshot) => {
      if (!snapshot.empty) {
        setIsPaying(false);
        setStatus('completed');
        setStatusMessage('支付成功！額度已更新。');
      }
    }, (error) => {
      console.error("Fallback payment listener error:", error);
    });
    
    return () => unsubscribe();
  }, [user, isPaying, pendingOrderId]);

  const handleLogin = async () => {
    setError(null);
    setShowAuthModal(true);
  };

  const handleLogout = async () => {
    setError(null);
    await auth.signOut();
  };

  // Check for payment confirmation on mount
  useEffect(() => {
    const urlParams = new URLSearchParams(window.location.search);
    const transactionId = urlParams.get('transactionId');
    const orderId = urlParams.get('orderId');
    const statusParam = urlParams.get('status');
    const messageParam = urlParams.get('message');
    
    if (statusParam === 'success') {
      setStatus('completed');
      setStatusMessage('支付成功！額度已更新。');
      window.history.replaceState({}, document.title, window.location.pathname);
    } else if (statusParam === 'error') {
      setError(messageParam || '支付失敗');
      setStatus('error');
      window.history.replaceState({}, document.title, window.location.pathname);
    } else if (transactionId && orderId) {
      const confirmPayment = async () => {
        setStatus('processing');
        setStatusMessage('正在確認支付狀態...');
        try {
          const response = await fetch('/api/linepay/confirm', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ transactionId, orderId }),
          });
          const data = await response.json();
          if (data.success) {
            setStatus('completed');
            setStatusMessage('支付成功！額度已更新。');
            window.history.replaceState({}, document.title, window.location.pathname);
          } else {
            throw new Error(data.error || '支付確認失敗');
          }
        } catch (err: any) {
          setError(err.message);
          setStatus('error');
        }
      };
      confirmPayment();
    }
  }, []);

  // 檔案在瀏覽器裡處理：手機記憶體少，太大的檔案容易讓分頁當掉，所以手機上限比較低
  const MAX_FILE_SIZE = (IS_TOUCH ? 50 : 250) * 1024 * 1024;
  const MAX_FILE_MB = IS_TOUCH ? 50 : 250;
  const MAX_FILE_COUNT = 10;

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFiles = Array.from(e.target.files || []) as File[];
    if (selectedFiles.length > 0) {
      setRejected([]);   // 上一次被拿掉的檔案訊息不再顯示
      setError(null);
      if (files.length + selectedFiles.length > MAX_FILE_COUNT) {
        setError(`一次最多只能處理 ${MAX_FILE_COUNT} 個檔案`);
        e.target.value = '';
        return;
      }

      const validExtensions = ['docx', 'xlsx', 'pdf', 'pptx'];
      const legacyExtensions = ['doc', 'xls', 'ppt'];
      const newFiles: File[] = [];
      let hasInvalid = false;
      let hasLegacy = false;
      let hasOversized = false;

      selectedFiles.forEach(f => {
        const extension = f.name.split('.').pop()?.toLowerCase();
        if (legacyExtensions.includes(extension || '')) {
          hasLegacy = true;
        } else if (!validExtensions.includes(extension || '')) {
          hasInvalid = true;
        } else if (f.size > MAX_FILE_SIZE) {
          hasOversized = true;
        } else {
          newFiles.push(f);
        }
      });

      if (newFiles.length > 0) {
        const existingNames = new Set(files.map(f => f.name));
        const uniqueNewFiles = newFiles.filter(f => !existingNames.has(f.name));
        // 同名的檔案不重複加入：說一聲，免得以為已經放進去了
        const dupNames = [...new Set(newFiles.filter(f => existingNames.has(f.name)).map(f => f.name))];
        if (dupNames.length) setNotice(`${dupNames.map(n => `「${n}」`).join('、')}已經在清單裡，沒有重複加入。如果是另一份同名的檔案，請先移除清單裡的那份，或把檔案改名後再放。`);
        setFiles(prev => {
          const names = new Set(prev.map(f => f.name));
          return [...prev, ...uniqueNewFiles.filter(f => !names.has(f.name))];
        });
        
        if (hasLegacy) {
          setError('系統不支援舊版 .doc, .xls, .ppt 格式，請先使用 Office 另存為 .docx, .xlsx, .pptx 後再上傳。');
        } else if (hasOversized) {
          setError(`部分檔案超過 ${MAX_FILE_MB}MB 限制，已跳過${IS_TOUCH ? '（手機上限 50MB，大檔案請用電腦翻譯）' : ''}`);
        } else if (hasInvalid) {
          setError('部分檔案格式不支援，已跳過');
        } else {
          setError(null);
        }
        
        setStatus('idle');

        // 真的打開每份檔案檢查一次；打不開的（壞掉、副檔名改過、PDF 有密碼）當場拿掉，不會扣額度
        uniqueNewFiles.forEach(file => {
          setUploadStatus(prev => ({ ...prev, [file.name]: 'uploading' }));
          setUploadProgress(prev => ({ ...prev, [file.name]: 30 }));
          getPreflight(file).then(r => {
            if (r.ok) {
              setUploadStatus(prev => ({ ...prev, [file.name]: 'success' }));
              setUploadProgress(prev => ({ ...prev, [file.name]: 100 }));
              return;
            }
            setFiles(prev => prev.filter(f => f !== file));
            setUploadStatus(prev => { const next = { ...prev }; delete next[file.name]; return next; });
            setUploadProgress(prev => { const next = { ...prev }; delete next[file.name]; return next; });
            setRejected(prev => [...prev, r.message]);
          });
        });

      } else if (hasLegacy) {
        setError('系統不支援舊版 .doc, .xls, .ppt 格式，請先使用 Office 另存為 .docx, .xlsx, .pptx 後再上傳。');
      } else if (hasOversized) {
        setError(`檔案大小不能超過 ${MAX_FILE_MB}MB${IS_TOUCH ? '（手機記憶體有限；大檔案請用電腦翻譯，上限 250MB）' : ''}`);
      } else if (hasInvalid) {
        setError('請上傳有效的 .docx, .xlsx, .pdf 或 .pptx 檔案');
      }
      e.target.value = '';
    }
  };

  const removeFile = (index: number) => {
    const fileToRemove = files[index];
    setFiles(prev => prev.filter((_, i) => i !== index));
    if (fileToRemove) {
      setUploadStatus(prev => {
        const next = { ...prev };
        delete next[fileToRemove.name];
        return next;
      });
      setUploadProgress(prev => {
        const next = { ...prev };
        delete next[fileToRemove.name];
        return next;
      });
    }
    if (files.length === 1) {
      setStatus('idle');
      setProgress(0);
    }
  };

  const toggleLanguage = (langName: string) => {
    setSelectedLanguages(prev => 
      prev.includes(langName) 
        ? prev.filter(l => l !== langName)
        : [...prev, langName]
    );
  };

  const processFiles = async () => {
    if (files.length === 0 || selectedLanguages.length === 0) return;
    
    if (!user) {
      setError('請先登入以使用翻譯功能');
      return;
    }

    try {
      await user.reload();
    } catch (e) {
      console.error("Failed to reload user", e);
    }

    if (!auth.currentUser?.emailVerified && !userProfile?.isManuallyAdded) {
      setError(VERIFY_FIRST_MESSAGE);
      return;
    }

    const serverQuota = credit?.enabled && !credit.admin;
    const isAdmin = credit?.enabled ? credit.admin : userProfile?.role === 'admin';
    const quota = userProfile?.quota || 2;

    if (serverQuota) {
      // 額度由後端判斷：12 小時內重試同一份檔案不會再扣，所以剩 0 份時重試失敗的檔案也要放行
    } else if (!isAdmin) {
      if (dbHistory.length >= quota) {
        setError(`額度已達上限 (${quota}份檔案)，請升級以繼續使用`);
        return;
      }
      if (dbHistory.length + files.length > quota) {
        setError(`剩餘額度 ${quota - dbHistory.length} 份，請減少上傳檔案數量或升級額度`);
        return;
      }
    }

    try {
      setStatus('processing');
      setError(null);
      setRejected([]);
      clearQualityIssues();
      clearReviewFixes();
      setUpdateReports([]);
      setTranslationReview(reviewMode === 'on');
      setProgress(0);
      setFileProgress({});
      setOutputs([]);
      isCancelledRef.current = false;

      const filesToProcess = [...files];
      const failedFiles: { name: string; reason: string }[] = [];
      let succeededCount = 0;
      setProcessingFiles(filesToProcess);
      for (let i = 0; i < filesToProcess.length; i++) {
        if (isCancelledRef.current) break;
        
        const currentFile = filesToProcess[i];
        const extension = currentFile.name.split('.').pop()?.toLowerCase();
        
        setStatusMessage(`正在處理第 ${i + 1} / ${filesToProcess.length} 份文件: ${currentFile.name}`);
        
        const baseProgress = (i / filesToProcess.length) * 100;
        const fileWeight = 100 / filesToProcess.length;
        
        const updateFileProgress = (p: number, currentStatus?: TranslationStatus) => {
          setFileProgress(prev => ({ ...prev, [currentFile.name]: p }));
          setProgress(Math.round(baseProgress + (p * fileWeight / 100)));
          if (currentStatus) setStatus(currentStatus);
        };

        let jobId: string | null = null;
        try {
          // 先確認檔案打得開，再向後端開一張工作單（扣 1 份額度）。
          // 同一份檔案 12 小時內還有沒結束的工作單：後端沿用，不再扣（失敗、重新整理、當掉後重試都一樣）
          const pre = await getPreflight(currentFile);
          if (!pre.ok) throw new Error(pre.message);
          const r = await api<{ jobId: string | null; reused?: boolean; freeUpdate?: boolean } & Partial<Credit>>('/api/jobs', {
            method: 'POST',
            body: JSON.stringify({
              file: currentFile.name, fileHash: pre.hash, languages: selectedLanguages, chars: pre.chars,
              // 移件翻翻過的 Word（客戶改了中文再上傳）：只重翻改過的段落
              ...(pre.update ? { update: { chars: pre.update.changedChars, checkChars: pre.update.checkChars, marked: pre.update.marked } } : {}),
            }),
          });
          if (!r.ok) {
            const err = new Error(errorMessage(r.data, '無法開始翻譯，請稍後再試'));
            const code = (r.data as { error?: { code?: string } })?.error?.code;
            // 帳號停用、網站要重新整理：後面的檔案也不用試了。額度不足、檔案太大只影響這一份
            if (r.status === 403 && code !== 'NO_CREDIT') (err as Error & { stopAll?: boolean }).stopAll = true;
            throw err;
          }
          jobId = r.data.jobId;
          if (r.data.reused) setStatusMessage(`正在處理第 ${i + 1} / ${filesToProcess.length} 份文件: ${currentFile.name}（12 小時內重試，不再扣額度）`);
          else if (r.data.freeUpdate) setStatusMessage(`正在處理第 ${i + 1} / ${filesToProcess.length} 份文件: ${currentFile.name}（更新翻譯：只重翻改過的段落，不扣額度）`);
          const freeUpdate = !!r.data.freeUpdate;
          if (r.data.enabled) setCredit(prev => ({ ...(prev as Credit), ...r.data } as Credit));
          setTranslationJob(jobId);
          startDocumentGlossary();   // 每份檔案各自整理人名與專有名詞對照表

          let results: { blob: Blob, name: string }[] = [];
          switch (extension) {
            case 'docx':
              results = await processDocx(currentFile, selectedLanguages, industry, translateBatch, updateFileProgress, isCancelledRef, outputMode, contentMode,
                (rep) => setUpdateReports(prev => [...prev, { ...rep, file: currentFile.name, free: freeUpdate }]));
              break;
            case 'xlsx':
              results = await processExcel(currentFile, selectedLanguages, industry, translateBatch, updateFileProgress, isCancelledRef, outputMode, contentMode,
                (rep) => setUpdateReports(prev => [...prev, { ...rep, file: currentFile.name, free: freeUpdate }]));
              break;
            case 'pdf':
              results = await processPdf(currentFile, selectedLanguages, industry, translateBatch, updateFileProgress, isCancelledRef, outputMode, pdfLayoutMode);
              break;
            case 'pptx':
              results = await processPptx(currentFile, selectedLanguages, industry, translateBatch, updateFileProgress, isCancelledRef, outputMode, pptxLayoutMode,
                (rep) => setUpdateReports(prev => [...prev, { ...rep, file: currentFile.name, free: freeUpdate }]));
              break;
            default:
              console.warn(`不支援的檔案格式: ${currentFile.name}`);
          }
          
          if (results && results.length > 0) {
            for (const result of results) {
              if (!IS_TOUCH) saveAs(result.blob, result.name);   // 電腦照舊自動下載
              setOutputs(prev => [...prev, { ...result, saved: !IS_TOUCH }]);
              await saveToFirestore(currentFile.name, result.name, extension || 'unknown', selectedLanguages, industry);
            }
          }

          succeededCount++;
          // 翻好了：結束工作單（之後再翻同一份算新的一份）
          if (jobId) void api('/api/jobs', { method: 'POST', body: JSON.stringify({ action: 'done', jobId }) }).catch(() => {});
          setFiles(prev => prev.filter(f => f !== currentFile));
        } catch (fileErr) {
          console.error(`處理檔案 ${currentFile.name} 時發生錯誤:`, fileErr);
          let reason = fileErr instanceof Error ? fileErr.message : '未知錯誤';
          // 失敗或取消：一次都沒翻成功就退回額度；有翻成功過的，12 小時內重試這份檔案不再扣
          if (jobId) {
            try {
              const rel = await api<{ refunded?: boolean; retryFreeUntil?: number | null }>('/api/jobs', { method: 'POST', body: JSON.stringify({ action: 'release', jobId }) });
              if (rel.ok && rel.data.refunded) reason += '（這份沒有扣額度）';
              else if (rel.ok && rel.data.retryFreeUntil) reason += '（12 小時內重新翻譯這份檔案不會再扣額度）';
            } catch { /* 沒回報成功也沒關係：沒翻成功的 12 小時後會自動退回 */ }
          }
          failedFiles.push({ name: currentFile.name, reason });
          if ((fileErr as { stopAll?: boolean })?.stopAll) break;
        }
      }
      setTranslationJob(null);
      refreshCredit();

      if (!isCancelledRef.current) {
        // 有檔案失敗時不能再顯示「全部完成」，否則畫面會同時出現錯誤和完成
        if (failedFiles.length > 0) {
          setError(
            failedFiles.map(f => `${f.name}：${f.reason}`).join('\n')
          );
          setStatus('error');
          setStatusMessage(
            succeededCount > 0
              ? `完成 ${succeededCount} 份，${failedFiles.length} 份失敗`
              : `${failedFiles.length} 份檔案都沒有成功`
          );
          setProgress(0);
        } else {
          setStatus('completed');
          setStatusMessage('所有翻譯已完成！');
          setProgress(100);
        }
      }
    } catch (err) {
      console.error(err);
      setError(err instanceof Error ? err.message : '處理檔案時發生錯誤');
      setStatus('error');
      setStatusMessage('發生錯誤');
    }
  };

  const isUploading = files.some(f => uploadStatus[f.name] === 'uploading');

  return (
    <ErrorBoundary>
      <div className="app-shell h-screen overflow-auto font-sans">

        {/* Deleted Account Modal */}
        <DeletedModal 
          isOpen={showDeletedModal} 
          onClose={() => setShowDeletedModal(false)} 
        />

        {/* Auth Modal */}
        <AuthModal 
          isOpen={showAuthModal} 
          onClose={() => setShowAuthModal(false)} 
          onSuccess={(msg, isError) => {
            if (!msg) return;
            if (isError) { setError(msg); setNotice(null); }
            else { setNotice(msg); setError(null); setResendWait(RESEND_WAIT_SECONDS); }
          }}
        />

        {/* History Panel Overlay */}
        <HistoryPanel 
          isOpen={showHistory} 
          onClose={() => setShowHistory(false)} 
          dbHistory={dbHistory} 
        />

        {/* Upgrade Modal */}
        <UpgradeModal 
          isOpen={showUpgradeModal} 
          onClose={() => setShowUpgradeModal(false)} 
          user={user} 
          setStatus={setStatus} 
          setStatusMessage={setStatusMessage} 
          setError={setError} 
        />

        {/* Admin Panel */}
        <AdminPanel 
          isOpen={showAdminPanel} 
          onClose={() => setShowAdminPanel(false)} 
          user={user}
          userProfile={userProfile}
        />

        <div className={`w-full max-w-[95vw] sm:max-w-2xl lg:max-w-6xl mx-auto p-3 sm:p-4 lg:h-full lg:flex lg:flex-col ${EMBEDDED ? '' : 'md:pt-8'}`}>

        {/* 三步驟：放檔案 → 選語言 → 開始翻譯。電腦版三張卡片並排，一個畫面看完；手機版上下排 */}
        <div className="tri">
          <header className="tri__top">
            <div className="min-w-0">
              <h1 className="tri__title">三步驟，<em>文件翻好</em></h1>
              <p className="tri__sub">譯文直接排進原檔，版面和表格都留著</p>
            </div>
            {/* Auth Bar — 標題上方，非左對齊中間內容區塊 */}
            {isAuthReady && (
              <motion.div
                initial={{ opacity: 0, y: -6 }}
                animate={{ opacity: 1, y: 0 }}
                transition={{ delay: 0.05, duration: 0.4 }}
                className="flex items-center gap-2"
              >
                {user ? (
                  <div className="flex items-center gap-2">
                    <button 
                      onClick={() => setShowHistory(!showHistory)}
                      className="iconbtn"
                      title="翻譯紀錄"
                    >
                      <Clock className="w-5 h-5" />
                    </button>
                    {userProfile?.role === 'admin' && (
                      <button 
                        onClick={() => setShowAdminPanel(true)}
                        className="iconbtn"
                        title="管理後台"
                      >
                        <Shield className="w-5 h-5" />
                      </button>
                    )}
                    <div className="neo-pill neo-pill--user">
                      {user.photoURL ? (
                        <img src={user.photoURL} alt={user.displayName || userProfile?.displayName || ""} className="w-6 h-6 rounded-full" referrerPolicy="no-referrer" />
                      ) : (
                        <UserIcon className="w-4 h-4 text-[var(--muted)]" />
                      )}
                      <span className="neo-pill__name text-sm font-medium text-[var(--ink)] inline-block max-w-[120px] truncate sm:max-w-[200px]">
                        {user.displayName || userProfile?.displayName || user.email?.split('@')[0]}
                      </span>
                      {credit?.enabled ? (
                        <div className="neo-pill__tags flex items-center gap-1.5 ml-1">
                          {credit.admin ? (
                            <span className="tag tag--signal">Admin</span>
                          ) : (
                            <span className="num text-[11px] font-bold text-[var(--signal-ink)]" title={`共 ${credit.quota} 份，已用 ${credit.used} 份`}>剩 {credit.remaining} 份</span>
                          )}
                        </div>
                      ) : userProfile && (
                        <div className="neo-pill__tags flex items-center gap-1.5 ml-1">
                          {userProfile.role === 'admin' ? (
                            <span className="tag tag--signal">Admin</span>
                          ) : userProfile.isPaid ? (
                            <div className="flex items-center gap-1">
                              <span className="tag tag--signal">Pro</span>
                              <span className="num text-[10px] text-[var(--signal-ink)]">{userProfile.quota}次</span>
                            </div>
                          ) : (
                            <div className="flex items-center gap-1">
                              <span className="tag">
                                {userProfile.isPaid ? 'Pro' : 'Free'}
                              </span>
                              <span className="num text-[10px] text-[var(--muted)]">({dbHistory.length}/{userProfile.quota})</span>
                            </div>
                          )}
                        </div>
                      )}
                      {!user.emailVerified && !userProfile?.isManuallyAdded && (
                        <button
                          onClick={resendVerification}
                          disabled={resendWait > 0}
                          title={resendWait > 0 ? '剛寄出，請先到信箱（含垃圾郵件）找找看' : '再寄一次驗證信'}
                          className="tag tag--brass ml-2 hover:brightness-95 disabled:opacity-60 disabled:cursor-default"
                        >
                          {resendWait > 0 ? `已寄出（${resendWait} 秒後可再寄）` : '重發驗證信'}
                        </button>
                      )}
                      <button onClick={handleLogout} className="ml-2 text-[var(--muted)] hover:text-[var(--alert)] transition-colors">
                        <LogOut className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                ) : (
                  <button 
                    onClick={handleLogin}
                    className="neo-pill"
                  >
                    <LogIn className="w-4 h-4 text-[var(--signal)]" />
                    <span>登入</span>
                  </button>
                )}
              </motion.div>
            )}
          </header>

          <div className="tri__notes">
            {/* 綠色提示：驗證信已寄出、驗證完成等 */}
            <AnimatePresence>
            {notice && (
              <motion.div
                key="notice-top"
                initial={{ opacity: 0, y: -8 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -8 }}
                className="note note--signal mb-4"
                role="status"
              >
                <MailCheck className="w-4 h-4 shrink-0 mt-0.5" />
                <p className="flex-1 whitespace-pre-line">{notice}</p>
                <button onClick={() => setNotice(null)} aria-label="關閉提示" className="opacity-60 hover:opacity-100 transition-opacity ml-2 shrink-0">
                  <X className="w-4 h-4" />
                </button>
              </motion.div>
            )}
            </AnimatePresence>

            {/* Error Message — 顯示在頂部 */}
            <AnimatePresence>
            {error && (
              <motion.div
                key="error-top"
                initial={{ opacity: 0, y: -8 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -8 }}
                className="note note--alert mb-4"
              >
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <div className="flex-1">
                  <p className="font-medium">發生錯誤</p>
                  <p className="mt-0.5 whitespace-pre-line">{error}</p>
                </div>
                <button onClick={() => setError(null)} className="opacity-60 hover:opacity-100 transition-opacity ml-2 shrink-0">
                  <X className="w-4 h-4" />
                </button>
              </motion.div>
            )}
            </AnimatePresence>

            {/* 打不開、已經從清單拿掉的檔案（跟上面的錯誤分開，說清楚是哪一份） */}
            <AnimatePresence>
            {rejected.length > 0 && (
              <motion.div
                key="rejected-top"
                initial={{ opacity: 0, y: -8 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -8 }}
                className="note note--alert mb-4"
              >
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <div className="flex-1">
                  <p className="font-medium">{rejected.length > 1 ? `這 ${rejected.length} 份檔案打不開，已從清單拿掉` : '這份檔案打不開，已從清單拿掉'}</p>
                  <p className="mt-0.5 whitespace-pre-line">{rejected.join('\n')}</p>
                </div>
                <button onClick={() => setRejected([])} aria-label="關閉提示" className="opacity-60 hover:opacity-100 transition-opacity ml-2 shrink-0">
                  <X className="w-4 h-4" />
                </button>
              </motion.div>
            )}
            </AnimatePresence>

            {updateReports.length > 0 && status !== 'processing' && status !== 'translating' && status !== 'generating' && (
              <div className="note note--signal mb-4">
                <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
                <div className="flex-1">
                  {updateReports.map((u, k) => (
                    <div key={k} className={k ? 'mt-2' : ''}>
                      <p className="font-bold">「{u.file}」是移件翻翻過的檔案，已更新翻譯{u.free ? '（這次沒有扣額度）' : ''}</p>
                      {u.checkFailed ? (
                        <p>這份檔案沒有更新紀錄，這次沒能比對出哪些地方改過，所以舊譯文都沒動。請稍後再試一次。</p>
                      ) : u.changed.length ? (
                        <>
                          <p>重翻了 {u.changed.length} 處改過的中文，其他 {u.unchanged} 處保留原本的譯文：</p>
                          <ul className="list-disc pl-4 space-y-0.5">
                            {u.changed.slice(0, 10).map((c, i) => <li key={i}>{c}</li>)}
                          </ul>
                          {u.changed.length > 10 && <p className="mt-1">…等共 {u.changed.length} 處</p>}
                        </>
                      ) : (
                        <p>沒有找到改過的中文，{u.unchanged} 處原本的譯文都保留。新加的中文會照常翻譯。</p>
                      )}
                    </div>
                  ))}
                </div>
                <button onClick={() => setUpdateReports([])} aria-label="關閉" className="opacity-60 hover:opacity-100 transition-opacity ml-2 shrink-0">
                  <X className="w-4 h-4" />
                </button>
              </div>
            )}

            {reviewCount > 0 && status !== 'processing' && status !== 'translating' && status !== 'generating' && (
              <details className="note note--signal mb-4 !block">
                <summary className="cursor-pointer">
                  <ShieldCheck className="w-4 h-4 inline -mt-0.5 mr-1" />
                  <b>自動校對修正了 {reviewCount} 處</b>（點開看）
                </summary>
                <p className="mt-1">翻完後已對照原文再檢查一次，以下的地方已直接改在檔案裡。</p>
                <ul className="list-disc pl-4 mt-1 space-y-1">
                  {reviewFixes.slice(0, 10).map((f, i) => (
                    <li key={i}>
                      [{f.lang}・{f.type}] {f.source}
                      <br /><span className="opacity-70 line-through">{f.before}</span>
                      <br /><span>{f.after}</span>
                    </li>
                  ))}
                </ul>
                {reviewCount > 10 && <p className="mt-1">…等共 {reviewCount} 處</p>}
                <button type="button" onClick={() => clearReviewFixes()} className="mt-2 text-xs underline opacity-70 hover:opacity-100">關閉</button>
              </details>
            )}

            {qualityIssues.length > 0 && (
              <div className="note note--brass mb-4">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <div className="flex-1">
                  <p className="font-bold mb-1">
                    有 {qualityIssues.length} 段建議人工確認
                  </p>
                  <p className="mb-1">
                    這些段落重翻兩次後仍疑似沒有翻到（常見於人名、品牌、料號，或原文本來就是外文）。
                    檔案已經正常產出，這些段落維持原樣。
                  </p>
                  <ul className="list-disc pl-4 space-y-0.5">
                    {qualityIssues.slice(0, 10).map((issue, i) => (
                      <li key={i}>[{issue.lang}] {issue.source}</li>
                    ))}
                  </ul>
                  {qualityIssues.length > 10 && (
                    <p className="mt-1">…等共 {qualityIssues.length} 段</p>
                  )}
                </div>
                <button
                  onClick={() => clearQualityIssues()}
                  className="opacity-60 hover:opacity-100 transition-opacity ml-2 shrink-0"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            )}

          </div>

          <div className="tri__cols">
            <section className="tcard tcard--1">
              <span className="tcard__n">STEP 1</span>
              <h2 className="tcard__h">放檔案</h2>
            <div 
              onClick={() => fileInputRef.current?.click()}
              className={files.length > 0 ? 'drop drop--filled' : 'drop'}
            >
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={handleFileChange}
                accept=".docx,.xlsx,.pdf,.pptx,.doc,.xls,.ppt"
                multiple
                className="hidden"
              />
              
              <div className="drop__icon" aria-hidden="true">📂</div>
              <div className="drop__text">
                <p className="drop__title">{files.length > 0 ? '再加檔案' : '把檔案拖進來'}</p>
                <p className="drop__hint">{files.length > 0 ? '可以一次翻譯多份' : '或點這裡選擇，可以一次選多份'}</p>
              </div>
              {files.length === 0 && (
                <div className="drop__types">
                  <span style={{ background: '#2b579a' }}>Word</span><span style={{ background: '#217346' }}>Excel</span><span style={{ background: '#d24726' }}>PPT</span><span style={{ background: '#b30b00' }}>PDF</span>
                </div>
              )}
            </div>

            {/* File List */}
            <AnimatePresence>
              {files.length > 0 && (
                <motion.div 
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  className="tlist space-y-2"
                >
                  {files.some(f => f.name.toLowerCase().endsWith('.pdf')) && (
                    <details className="note note--brass mb-3 !block">
                      <summary className="font-bold cursor-pointer">PDF 翻譯注意事項（點開看）</summary>
                        <p className="mt-1">PDF 無法像 Word 一樣直接改寫內文，系統是擷取文字翻譯後另外產生版面。選「一頁原檔一頁翻譯」時，原稿頁會原樣保留（轉成圖片），後面插入一頁依原位置排版的譯文頁；選「對照條列」則是整份重排成原文／譯文清單。若為掃描檔或圖片 PDF，系統會自動啟用 OCR（光學字元辨識），辨識需要較長時間，且位置可能不精準。表格密集或特殊字體的檔案，仍建議先轉成 Word 或 Excel 再翻譯。</p>
                    </details>
                  )}
                  <div className="flex justify-between items-center px-1 mb-2">
                    <span className="text-[13px] font-semibold text-[var(--ink)]">待處理檔案 ({files.length})</span>
                    {status === 'idle' && (
                      <button 
                        onClick={() => setFiles([])}
                        className="text-xs text-[var(--alert)] hover:underline"
                      >
                        全部清除
                      </button>
                    )}
                  </div>
                  {files.map((f, idx) => (
                    <motion.div 
                      key={`${f.name}-${idx}`}
                      initial={{ opacity: 0, x: -10 }}
                      animate={{ opacity: 1, x: 0 }}
                      exit={{ opacity: 0, x: 10 }}
                      className="filerow"
                    >
                      <div className="flex items-center gap-4 min-w-0">
                        <div className="filerow__icon">
                          {f.name.endsWith('.docx') && <FileText className="w-5 h-5" />}
                          {f.name.endsWith('.xlsx') && <FileSpreadsheet className="w-5 h-5" />}
                          {f.name.endsWith('.pdf') && <FileIcon className="w-5 h-5" />}
                          {f.name.endsWith('.pptx') && <Presentation className="w-5 h-5" />}
                        </div>
                        <div className="min-w-0">
                          <p className="text-sm font-medium text-[var(--ink)] truncate">{f.name}</p>
                          <p className="num text-[10px] text-[var(--muted)] mt-0.5">{(f.size / 1024).toFixed(1)} KB</p>
                        </div>
                      </div>
                      
                      <div className="flex items-center gap-4">
                        {status !== 'idle' && status !== 'error' && (
                          <div className="flex flex-col items-end gap-1.5">
                            <span className="num text-[10px] text-[var(--signal)]">
                              {fileProgress[f.name] || 0}%
                            </span>
                            <div className="meter">
                              <div 
                                className="meter__fill" 
                                style={{ width: `${fileProgress[f.name] || 0}%` }}
                              />
                            </div>
                          </div>
                        )}
                        
                        {status === 'idle' && uploadStatus[f.name] === 'uploading' && (
                          <div className="flex flex-col items-end gap-1.5">
                            <span className="num text-[10px] text-[var(--muted)]">
                              {Math.round(uploadProgress[f.name] || 0)}%
                            </span>
                            <div className="meter">
                              <div 
                                className="meter__fill" 
                                style={{ width: `${uploadProgress[f.name] || 0}%` }}
                              />
                            </div>
                          </div>
                        )}

                        {status === 'idle' && uploadStatus[f.name] === 'success' && (
                          <div className="flex items-center gap-2">
                            <span className="tag tag--signal flex items-center gap-1">
                              <CheckCircle2 className="w-3 h-3" />
                              檔案正常
                            </span>
                            <button 
                              onClick={() => removeFile(idx)}
                              className="p-1.5 rounded-[6px] text-[var(--muted)] hover:text-[var(--alert)] hover:bg-[var(--alert-dim)] transition-all"
                            >
                              <X className="w-4 h-4" />
                            </button>
                          </div>
                        )}

                        {status === 'idle' && !uploadStatus[f.name] && (
                          <button 
                            onClick={() => removeFile(idx)}
                            className="p-1.5 rounded-[6px] text-[var(--muted)] hover:text-[var(--alert)] hover:bg-[var(--alert-dim)] transition-all"
                          >
                            <X className="w-4 h-4" />
                          </button>
                        )}

                        {status === 'completed' && fileProgress[f.name] === 100 && (
                          <div className="w-7 h-7 rounded-full bg-[var(--signal-dim)] flex items-center justify-center">
                            <CheckCircle2 className="w-4 h-4 text-[var(--signal)]" />
                          </div>
                        )}
                      </div>
                    </motion.div>
                  ))}
                </motion.div>
              )}
            </AnimatePresence>

            </section>

            <section className="tcard tcard--2">
              <span className="tcard__n">STEP 2</span>
              <h2 className="tcard__h">選語言<span className="tcard__hint">可複選</span></h2>
              <div className="tlangs">
                {AVAILABLE_LANGUAGES.map((lang) => (
                  <button
                    key={lang.id}
                    type="button"
                    aria-pressed={selectedLanguages.includes(lang.name)}
                    onClick={() => toggleLanguage(lang.name)}
                    className={selectedLanguages.includes(lang.name) ? 'tlang tlang--on' : 'tlang'}
                  >
                    <i className={`fl fl--${lang.id}`} aria-hidden="true" />
                    <span className="min-w-0">{lang.name}<small>{lang.native}</small></span>
                  </button>
                ))}
              </div>

              <div className="tfield">
                <label className="tfield__label" htmlFor="industry">產業別<span className="tcard__hint">選填，用來校準專有名詞</span></label>
                <div className="relative">
                  <input
                    type="text"
                    value={industry}
                    onChange={(e) => setIndustry(e.target.value)}
                    id="industry"
                    placeholder="例如：電子、紡織、汽車..."
                    className="input"
                  />
                </div>
              </div>

              {selectedLanguages.length > 1 && (
                <OptionRow n="04" label="輸出成"  value={outputMode} onChange={v => setOutputMode(v as any)}
                  options={[{ value: 'combined', title: '一個檔案' }, { value: 'separate', title: '每種語言各一個' }]} />
              )}

            </section>

            <section className={`tcard tcard--3${status === 'processing' || status === 'translating' || status === 'generating' ? ' tcard--busy' : ''}`}>
              <span className="tcard__n">STEP 3</span>
              <h2 className="tcard__h">開始翻譯</h2>
              <div className="tsum">
                <div><b>{files.length}</b><span>份文件</span></div>
                <div><b>{selectedLanguages.length}</b><span>種語言</span></div>
              </div>
              <div className="tcard__opts">
                <OptionRow compact n="05" label="翻完再校對" value={reviewMode} onChange={v => setReviewMode(v as 'on' | 'off')}
                  options={[
                    { value: 'on', title: '開（建議）', desc: '翻好後再對照原文檢查一次，自動修正漏譯、譯錯、數字單位不符、前後用詞不一。翻譯時間會長一些。' },
                    { value: 'off', title: '關', desc: '只翻一次，速度較快。' },
                  ]} />
              {files.some(f => /\.(docx|xlsx)$/i.test(f.name)) && (
                <OptionRow compact n="05" label="Word / Excel 內容" hint="只影響 Word、Excel" value={contentMode} onChange={v => setContentMode(v as ContentMode)}
                  options={[
                    { value: 'bilingual', title: '原文＋譯文', desc: '譯文接在原文下方，方便對照。' },
                    { value: 'translation-only', title: '只留譯文', desc: '原文換成譯文，格式和版面照舊。原本就是目標語言的內容保持不動。' },
                  ]} />
              )}

              {files.some(f => f.name.toLowerCase().endsWith('.pptx')) && (
                <OptionRow compact n="05" label="簡報版面" hint="只影響 PowerPoint" value={pptxLayoutMode} onChange={v => setPptxLayoutMode(v as any)}
                  options={[
                    { value: 'append', title: '同頁對照', desc: '譯文接在原文下方，頁數不變。文字較多的頁面會自動縮小字級。' },
                    { value: 'duplicate-slide', title: '另加譯文頁', desc: '原稿頁保持不動，後面插入一頁純譯文。版面不變形，頁數會變兩倍。' },
                  ]} />
              )}

              {files.some(f => f.name.toLowerCase().endsWith('.pdf')) && (
                <OptionRow n={files.some(f => f.name.toLowerCase().endsWith('.pptx')) ? '06' : '05'} compact label="PDF 版面" hint="只影響 PDF" value={pdfLayoutMode} onChange={v => setPdfLayoutMode(v as any)}
                  options={[
                    { value: 'duplicate-page', title: '一頁原檔一頁翻譯', desc: '原稿頁原樣保留，後面插入一頁譯文，譯文放在原文的相同位置。頁數會變兩倍。' },
                    { value: 'compare', title: '對照條列', desc: '整份重排成「一行原文、一行譯文」的清單，不保留原始版面。適合只要看文字內容。' },
                  ]} />
              )}

              </div>
            {/* Progress & Status */}
            <TranslationProgress 
              status={status} 
              statusMessage={statusMessage} 
              progress={progress} 
              files={processingFiles}
              fileProgress={fileProgress}
            />
              {outputs.length > 0 && (
                <div className="tdl">
                  <div className="tdl__top">
                    <p className="tdl__h">
                      {outputs.every(o => o.saved) ? '全部存好了' : IS_TOUCH ? '翻好了！點一下儲存或分享' : '翻好的檔案（沒下載到可以再點一次）'}
                    </p>
                    <button type="button" className="tdl__clear" onClick={() => {
                      const left = outputs.filter(o => !o.saved).length;
                      if (left > 0 && !window.confirm(`還有 ${left} 個檔案沒存，清除後要重新翻譯才拿得到。確定要清除嗎？`)) return;
                      setOutputs([]);
                    }}>清除</button>
                  </div>
                  {outputs.map((o, i) => (
                    <button key={i} type="button" className={`tdl__item${o.saved ? ' is-saved' : ''}`}
                      onClick={async () => {
                        if (await deliverFile(o)) setOutputs(prev => prev.map((x, j) => j === i ? { ...x, saved: true } : x));
                      }}>
                      <span className="tdl__name">{o.name}</span>
                      <span className="tdl__act">{o.saved ? (IS_TOUCH ? '✓ 已存' : '✓ 已下載') : (IS_TOUCH ? '儲存' : '下載')}</span>
                    </button>
                  ))}
                </div>
              )}
              <div className="tgo">
                {!user ? (
                  <button
                    onClick={handleLogin}
                    className="btn btn--primary"
                  >
                    <LogIn className="w-5 h-5 shrink-0" />
                    <span className="truncate">請先登入以開始翻譯</span>
                  </button>
                ) : (!user.emailVerified && !userProfile?.isManuallyAdded) ? (
                  <button
                    onClick={async () => {
                      try {
                        await user.reload();
                        if (auth.currentUser?.emailVerified) {
                          setReloadCounter(c => c + 1);
                        } else {
                          setError(VERIFY_FIRST_MESSAGE);
                        }
                      } catch (e) {
                        setError(VERIFY_FIRST_MESSAGE);
                      }
                    }}
                    className="btn btn--brass"
                  >
                    <AlertCircle className="w-5 h-5 shrink-0" />
                    <span className="truncate">請先驗證 Email 以開始翻譯</span>
                  </button>
                ) : (
                  <button
                    disabled={files.length === 0 || selectedLanguages.length === 0 || status === 'processing' || status === 'translating' || status === 'generating' || isUploading}
                    onClick={processFiles}
                    className="btn btn--primary"
                  >
                    {status === 'idle' && (
                      <>
                        <span className="truncate">
                          {isUploading ? '檢查檔案中...' : files.length === 0 ? '先放檔案' : selectedLanguages.length === 0 ? '先選語言' : '🚀 開始翻譯'}
                        </span>
                      </>
                    )}
                    {(status === 'processing' || status === 'translating' || status === 'generating') && (
                      <>
                        <Loader2 className="w-4 h-4 animate-spin shrink-0" />
                        <span className="truncate">正在處理 {Object.keys(fileProgress).length} / {files.length}...</span>
                      </>
                    )}
                    {status === 'completed' && (
                      <>
                        <CheckCircle2 className="w-4 h-4" />
                        <span>全部翻譯完成</span>
                      </>
                    )}
                    {status === 'error' && (
                      <>
                        <AlertCircle className="w-4 h-4" />
                        <span>重試</span>
                      </>
                    )}
                  </button>
                )}
                
                {(status === 'processing' || status === 'translating' || status === 'generating') && (
                  <button
                    onClick={cancelTranslation}
                    className="btn btn--quiet"
                  >
                    取消翻譯
                  </button>
                )}
              </div>
              <p className="tcard__tip">{IS_TOUCH ? '翻好後點檔名儲存' : '翻好會自動下載'}</p>
              {(!user || credit?.tier === 'free') && (
                <p className="tfree">{freeTrialText(credit)}</p>
              )}
              <p className="tlegal">
                開始翻譯即表示同意<a href="/terms" target="_blank" rel="noopener">服務條款</a>與<a href="/privacy" target="_blank" rel="noopener">隱私權政策</a>。AI 翻譯僅供參考，安全與法律文件請人工確認。
              </p>
            </section>
          </div>
        </div>
      </div>
    </div>
    </ErrorBoundary>
  );
}
