// ─── 翻譯指令（提示詞）──────────────────────────────────────────────────
// 由後端組，瀏覽器只送「要翻的句子、目標語言、產業別」。
// 這樣別人就算繞過網頁，也只能拿這個 API 來翻譯，不能拿去問其他問題。
// 這段文字從原本的前端程式原封不動搬過來（含縮排），改動會影響翻譯品質，請小心。

export const TARGET_LANGUAGES = ['繁體中文', '泰文', '印尼文', '越南文', '英文'] as const;
export const MAX_TEXTS_PER_CALL = 50;
export const MAX_CHARS_PER_TEXT = 20_000;
export const MAX_CHARS_PER_CALL = 40_000;
export const MAX_INDUSTRY_CHARS = 30;

// 整份文件共用的對照表（人名、專有名詞、反覆出現的用語），由瀏覽器先送 mode: 'glossary' 整理出來，
// 之後每一批翻譯、校對都帶著「這一批用得到的那幾條」，同一個人整份文件只會有一種譯名。
export interface GlossaryEntry { zh: string; tr: Record<string, string> }
export interface DocGuide {
  glossary: GlossaryEntry[];
  address: Record<string, string>;   // 第二人稱稱呼，例如 { 越南文: 'chị' }
}
export interface TranslateRequest extends Partial<DocGuide> { texts: string[]; languages: string[]; industry: string }

export const MAX_GLOSSARY_ENTRIES = 60;
const MAX_TERM_CHARS = 40;
const MAX_TERM_TRANSLATION_CHARS = 80;
const MAX_ADDRESS_CHARS = 20;

// 對照表與稱呼會放進指令：去掉換行、控制字元，限制長度與筆數，不能拿來夾帶其他指令
const cleanShort = (v: unknown, max: number) => typeof v === 'string'
  ? v.replace(/[\u0000-\u001f\u007f`<>{}]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max)
  : '';

export function parseDocGuide(body: any, languages: readonly string[]): DocGuide {
  const glossary: GlossaryEntry[] = [];
  if (Array.isArray(body?.glossary)) {
    for (const e of body.glossary.slice(0, MAX_GLOSSARY_ENTRIES)) {
      const zh = cleanShort(e?.zh, MAX_TERM_CHARS);
      if (!zh || !e?.tr || typeof e.tr !== 'object') continue;
      const tr: Record<string, string> = {};
      for (const lang of languages) {
        const v = cleanShort(e.tr[lang], MAX_TERM_TRANSLATION_CHARS);
        if (v) tr[lang] = v;
      }
      if (Object.keys(tr).length) glossary.push({ zh, tr });
    }
  }
  const address: Record<string, string> = {};
  if (body?.address && typeof body.address === 'object') {
    for (const lang of languages) {
      const v = cleanShort(body.address[lang], MAX_ADDRESS_CHARS).replace(/["'「」]/g, '');
      if (v) address[lang] = v;
    }
  }
  return { glossary, address };
}

// 對照表與稱呼的指令段落（翻譯、校對共用）。沒有就回傳空字串
export function docGuideSection(guide: Partial<DocGuide>, languages: readonly string[], n: number): string {
  const lines: string[] = [];
  const entries = (guide.glossary || [])
    .map(e => ({ zh: e.zh, tr: Object.fromEntries(languages.filter(l => e.tr[l]).map(l => [l, fixedTermFor(e.zh, l) ?? e.tr[l]])) }))
    .filter(e => Object.keys(e.tr).length);
  if (entries.length) {
    lines.push(`${n}. **本文件對照表（必須照用）：** 下列人名、專有名詞與用語在整份文件都要用同一個譯法。原文出現左邊的中文時，譯文一律照表寫右邊的譯名，不可改寫、不可另外音譯、也不可保留中文：
         ${JSON.stringify(entries)}`);
    n++;
  }
  const addr = languages.filter(l => guide.address?.[l]).map(l => `${l}一律用「${guide.address![l]}」`);
  if (addr.length) lines.push(`${n}. **稱呼一致：** 整份文件對讀者或受訪者的第二人稱稱呼要統一：${addr.join('；')}。`);
  return lines.length ? '\n      ' + lines.join('\n      ') + '\n' : '';
}

// 檢查瀏覽器送來的內容；不合格回傳錯誤訊息
export function parseTranslateRequest(body: any): { ok: true; req: TranslateRequest; chars: number } | { ok: false; message: string } {
  if (body && typeof body.prompt === 'string') return { ok: false, message: '網站已更新，請重新整理頁面後再翻譯。' };
  const texts = body?.texts, languages = body?.languages;
  if (!Array.isArray(texts) || !texts.length || texts.length > MAX_TEXTS_PER_CALL || !texts.every((t: unknown) => typeof t === 'string')) {
    return { ok: false, message: '無效的請求內容（texts）' };
  }
  if (texts.some((t: string) => t.length > MAX_CHARS_PER_TEXT)) return { ok: false, message: '有段落太長，超過單段處理上限。' };
  const chars = texts.reduce((n: number, t: string) => n + t.length, 0);
  if (chars > MAX_CHARS_PER_CALL) return { ok: false, message: '文本內容過長，超過系統單次處理限制。' };
  if (!Array.isArray(languages) || !languages.length || languages.length > TARGET_LANGUAGES.length
      || new Set(languages).size !== languages.length
      || !languages.every((l: unknown) => (TARGET_LANGUAGES as readonly unknown[]).includes(l))) {
    return { ok: false, message: '無效的請求內容（languages）' };
  }
  // 產業別會放進指令裡：限制長度、去掉換行與引號類符號，避免被拿來夾帶其他指令
  const industry = typeof body.industry === 'string'
    ? body.industry.replace(/[\r\n\t`"'「」{}\[\]<>]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, MAX_INDUSTRY_CHARS)
    : '';
  return { ok: true, req: { texts, languages, industry, ...parseDocGuide(body, languages) }, chars };
}

// 日期、人名的規則只放這次要翻的語言那幾行，指令短一點（每一批都會送，字數就是費用）
const DATE_RULE: Record<string, string> = {
  越南文: '越南文改成「日/月/年」（例：2026/12/19 → 19/12/2026；11/3～11/30 → 3/11～30/11）。',
  印尼文: '印尼文改成「日/月/年」（例：2026/12/19 → 19/12/2026；11/3～11/30 → 3/11～30/11）。',
  泰文: '泰文改成「日/月/年」，年份用西元，不要換成佛曆（例：2026/12/19 → 19/12/2026）。',
  英文: '英文用英文月份避免誤讀（例：2026/12/19 → Dec 19, 2026；11/3 → Nov 3）。',
};
const ROC_EXAMPLE: Record<string, string> = {
  越南文: '「115年12月29日」→「ngày 29 tháng 12 năm 2026」，不要只寫「Năm 115」',
  印尼文: '「115年12月29日」→「29 Desember 2026」',
  泰文: '「115年12月29日」→「29 ธันวาคม 2026」',
  英文: '「115年12月29日」→「Dec 29, 2026」',
};
const NAME_RULE: Record<string, string> = {
  越南文: '越南文用漢越音（例：康財華 → Khang Tài Hoa；越南籍員工的名字如 阮氏生 → Nguyễn Thị Sinh）。',
  印尼文: '印尼文：台灣人名用台灣常見的護照拼法、姓在前（例：王小明 → Wang Hsiao-Ming）；印尼籍員工的中文譯名能看出原名就還原成原名。',
  英文: '英文：台灣人名用台灣常見的護照拼法、姓在前（例：王小明 → Wang Hsiao-Ming）；外籍員工的中文譯名能看出原名就還原成原名。',
  泰文: '泰文用泰文字母音譯；泰籍員工的中文譯名能看出原名就還原成原名。',
};
const COLLEAGUE: Record<string, string> = { 越南文: 'nhân viên', 印尼文: 'karyawan', 泰文: 'พนักงาน', 英文: 'employee' };

// 台灣行政用語：模型常照字面或照自己國家的制度翻，讀者會誤會要去哪裡、要辦什麼。
// 只在這一批原文有出現時才放進指令（每一批都會送，字數就是費用）。
// 越南文的譯法照台灣官方的越南文資料（新北市政府交通局「懶人包」越南文版：
// 公路監理機關 = cơ quan đăng kiểm đường bộ、報廢 = báo hủy、過戶 = sang tên）。
// 其他語言還沒有查到官方譯法，只寫意思，不硬給譯名。
export interface TaiwanTerm { match: RegExp; zh: string; meaning: string; tr: Partial<Record<string, string>>; avoid?: Partial<Record<string, string>> }
export const TAIWAN_TERMS: TaiwanTerm[] = [
  {
    match: /監理(機關|站|所|單位|處)/,
    zh: '監理機關／監理站／監理所',
    meaning: '台灣交通部公路局的監理單位，辦車籍、牌照、駕照、過戶、報廢；不是單純驗車的檢驗站',
    tr: { 越南文: 'cơ quan đăng kiểm đường bộ' },
  },
  {
    match: /報廢/,
    zh: '報廢（車輛）',
    meaning: '到監理單位辦理註銷車籍、繳回車牌（車子不再使用）；不是把車賣掉或變賣',
    tr: { 越南文: 'báo hủy' },
    avoid: { 越南文: 'thanh lý' },
  },
  {
    match: /過戶/,
    zh: '過戶（車輛）',
    meaning: '把車主名義改成新車主',
    tr: { 越南文: 'sang tên' },
  },
];

/** 對照表裡剛好是這些用語本身的（例：「報廢」），用固定譯法，不用模型自己整理的 */
export function fixedTermFor(zh: string, lang: string): string | undefined {
  const t = TAIWAN_TERMS.find(x => new RegExp(`^(?:${x.match.source})$`).test(zh.trim()));
  return t?.tr[lang];
}

/** 這幾段原文用到的台灣行政用語規則；沒有就回傳空陣列 */
export function taiwanTermLines(texts: readonly string[], languages: readonly string[]): string[] {
  const joined = texts.join('\n');
  return TAIWAN_TERMS.filter(t => t.match.test(joined)).map(t => {
    const tr = languages.filter(l => t.tr[l]).map(l => `${l}譯為「${t.tr[l]}」`);
    const avoid = languages.filter(l => t.avoid?.[l]).map(l => `${l}不要用「${t.avoid![l]}」`);
    return `「${t.zh}」是${t.meaning}${tr.length ? `：${tr.join('、')}` : ''}${avoid.length ? `（${avoid.join('、')}）` : ''}。`;
  });
}

export function dateAndNameRules(languages: readonly string[]): string {
  const langs = languages.filter(l => DATE_RULE[l]);
  if (!langs.length) return '';
  const pick = (m: Record<string, string>) => langs.map(l => `\n         - ${m[l]}`).join('');
  return `      15. **日期寫法（避免讀者看反）：** 原文是台灣寫法：「11/3」是 11 月 3 日（月在前），「2026/12/19」是年/月/日。${pick(DATE_RULE)}
         - 民國年要換成西元年（民國年＋1911），例：${langs.map(l => ROC_EXAMPLE[l]).join('；')}。
         - 除了民國年換算，日期裡的數字不可改變；原文日期本身有誤（例如 11/31）也照原數字寫，不要自行更正。
      16. **人名與專有名詞：** 人名、公司名、工廠名、地名要寫成讀者看得懂的目標語言文字，不可保留中文字，同一個名字整份文件只用一種寫法；公司、部門名稱的一般用語照意思翻，專有的部分音譯。${pick(NAME_RULE)}
         - 台灣公司文件裡的「同仁」指公司員工（${langs.map(l => `${l} ${COLLEAGUE[l]}`).join('、')}），不是「同事」。`;
}

function taiwanTermSection(texts: readonly string[], languages: readonly string[]): string {
  const lines = taiwanTermLines(texts, languages);
  if (!lines.length) return '';
  return `\n      16-1. **台灣行政用語（照意思翻，不要照字面或照其他國家的制度翻）：**${lines.map(l => `\n         - ${l}`).join('')}`;
}

export function buildTranslatePrompt({ texts, languages: targetLangs, industry, glossary, address }: TranslateRequest): string {
  const industryContext = industry ? `。這是一個關於「${industry}」行業的文件，請使用該行業的專業術語進行翻譯` : '';
  return `你是一個專業的翻譯官${industryContext}。
      請將以下文字陣列中的每一項同時翻譯成以下語言：${targetLangs.join('、')}。

      請嚴格以 JSON 格式回傳結果，格式如下：
      {
        "translations": [
          { ${targetLangs.map(l => `"${l}": "翻譯內容"`).join(', ')} },
          ...
        ]
      }

      要求：
      1. 確保回傳的 "translations" 陣列長度與輸入的文字陣列長度完全一致 (${texts.length})。
      2. 每個物件的鍵 (Key) 必須完全對應目標語言名稱：${targetLangs.map(l => `"${l}"`).join(', ')}。
      3. **極度重要：翻譯後的文字內容中，絕對不要包含任何語言名稱的標籤或前綴（例如絕對不要出現 [英文]、[泰文]、English: 等字樣），只能有翻譯後的純文字。**
      4. 確保翻譯內容完全使用目標語言，不要夾雜原始語言。
      5. **標籤保留與對應：** 譯文必須原封不動地保留原文中的排版標籤 (如 [f0], [f1])。
      6. **每一個原文中出現的 tag 都必須在譯文中出現一次且只出現一次，不能遺失、不能合併、不能改變編號。**
      7. **若原文有 [f0]...[/f0][f1]...[/f1][f2]...[/f2]，譯文也必須保留完全相同的 [f0]、[f1]、[f2] 結構。**
      8. **禁止把兩個 tag 的內容合併成一個 tag，也禁止省略任何短詞內容；像「現場」、「日期」、「地址」這類短詞也必須翻譯。**
      9. **防斷字原則：** 當原文的標籤切斷了同一個詞 (如 \`[f1]設[/f1][f2]備[/f2]\`)，翻譯後的目標語言「同一個音節/單字」內部**絕對不能有空格** (例如 \`[f1]thi[/f1][f2]ết bị[/f2]\`)。
      10. **不同詞彙之間的必定空格 (Critical Spacing Rule)：** 當原文在沒有空格的狀態下切換標籤 (例如 \`[f0]打開[/f0][f1]總電源[/f1]\`)，當翻譯為越南文或英文時，**如果這兩個標籤代表的是兩個不同的單字，你必須在標籤內側或外側加上空格！**
         **[極度重要範例]：**
         ❌ 錯誤：\`[f0]Mở[/f0][f1]tủ điện số PB1[/f1]\` (單字會黏在一起變成 Mởtủ)
         ✅ 正確：\`[f0]Mở [/f0][f1]tủ điện số PB1[/f1]\` (加上了空格，單字分離)
         ❌ 錯誤：\`[f2], sau đó[/f2][f3]bật công tắc[/f3]\` (變成 đóbật)
         ✅ 正確：\`[f2], sau đó [/f2][f3]bật công tắc[/f3]\`
      11. **表單填寫空格保留與字母防散（極度重要）：**
         - 若原文中存在連續多個空白字元（例如做為排版或手寫填寫空間的 \`年   月   日\` 或 \`Name:      \`），你**必須**在翻譯結果中原封不動保留對應的大片空白（例如 \`Năm   Tháng   Ngày\`）。
         - **但是！** 若原文是因為排版對齊，而在同一個詞彙的中文字之間插入了空格（例如 \`申  請  人:\` 或 \`工  作  地:\`），當翻譯成拼音語言（如英文、印文、越文）時，**絕對不准**將空格照抄分布到字母之間！請直接輸出正常拼寫的單字（例如輸出 \`Pemohon:\`，**嚴禁**輸出 \`P e m o h o n:\`；輸出 \`Người yêu cầu:\`，**嚴禁**輸出 \`N g ư ờ i  y ê u  c ầ u:\`）。
      12. 不要包含任何 Markdown 標籤（如 \`\`\`json）或額外文字，只回傳純 JSON 字串。
      13. **完整翻譯檢查：**
         - 原文中的中文正文必須完整翻譯，不得因為句子內含英文專有名詞、設備名稱、縮寫或型號而略過其餘中文。
         - Interlock、LOTO、HMI、AUTO、MANUAL、VETO、Human Limits 等術語可依語意保留，但周圍所有中文必須完整翻譯。
         - 若目標語言為印尼文，譯文不得殘留中文字，也禁止出現「jika 不幸 menimbulkan」這類中印混雜內容。
      14. **忠實與精確（極度重要）：**
         - 數字、金額、時間、百分比、單位（如 °C、kg、mm、V、bar）、型號、料號、電話必須與原文完全一致，不可換算、四捨五入、改寫或省略。
         - 「禁止」「不得」「嚴禁」「必須」「應」「可以」等語氣與否定詞要準確翻出，不可弱化、遺漏或顛倒（例如「不得」不可譯成「可以」）。
         - 不可加入原文沒有的內容或說明，也不可省略原文任何部分（括號內文字、條件、例外、步驟編號都要翻）。
         - 同一批內容中，同一個詞或術語要用同一種譯法。
         - 原文開頭的編號（如 Q1、1.、(一)）和譯文之間要留一個空格（例如 \`Q8 Anh/chị...\`，不要寫成 \`Q8Anh/chị\`）。
${dateAndNameRules(targetLangs)}${taiwanTermSection(texts, targetLangs)}
${docGuideSection({ glossary, address }, targetLangs, 17)}
      待翻譯內容陣列：
      ${JSON.stringify(texts)}`;
}

// ─── 校對（第二輪）───────────────────────────────────────────────────────
// 翻完之後把「原文＋譯文」再送一次，請模型只挑出真正的錯誤並給修正後的整段譯文。
// 回傳的修正由瀏覽器再檢查一次（標籤、數字、中文殘留）才會採用，見 src/utils/review.ts。

export const MAX_REVIEW_ITEMS = 50;

export interface ReviewItem { source: string; translation: string }
export interface ReviewRequest extends Partial<DocGuide> { items: ReviewItem[]; language: string; industry: string }

const cleanIndustry = (v: unknown) => typeof v === 'string'
  ? v.replace(/[\r\n\t`"'「」{}\[\]<>]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, MAX_INDUSTRY_CHARS)
  : '';

// 檢查校對請求：{ mode: 'review', items: [{ source, translation }], languages: [一種語言], industry }
// chars 只算原文字數（跟翻譯時一樣），工作單的字數上限才會維持「文件大小」的意思
export function parseReviewRequest(body: any): { ok: true; req: ReviewRequest; chars: number } | { ok: false; message: string } {
  const items = body?.items, languages = body?.languages;
  if (!Array.isArray(items) || !items.length || items.length > MAX_REVIEW_ITEMS
      || !items.every((it: any) => it && typeof it.source === 'string' && typeof it.translation === 'string')) {
    return { ok: false, message: '無效的請求內容（items）' };
  }
  if (items.some((it: ReviewItem) => it.source.length > MAX_CHARS_PER_TEXT || it.translation.length > MAX_CHARS_PER_TEXT)) {
    return { ok: false, message: '有段落太長，超過單段處理上限。' };
  }
  const total = items.reduce((n: number, it: ReviewItem) => n + it.source.length + it.translation.length, 0);
  if (total > MAX_CHARS_PER_CALL) return { ok: false, message: '文本內容過長，超過系統單次處理限制。' };
  if (!Array.isArray(languages) || languages.length !== 1 || !(TARGET_LANGUAGES as readonly unknown[]).includes(languages[0])) {
    return { ok: false, message: '無效的請求內容（languages）' };
  }
  const chars = items.reduce((n: number, it: ReviewItem) => n + it.source.length, 0);
  return {
    ok: true,
    req: { items: items.map((it: ReviewItem) => ({ source: it.source, translation: it.translation })), language: languages[0], industry: cleanIndustry(body.industry), ...parseDocGuide(body, languages) },
    chars,
  };
}

export const REVIEW_TYPES = ['漏譯', '譯錯', '數字', '語言', '用詞', '拼字'] as const;

export function buildReviewPrompt({ items, language, industry, glossary, address }: ReviewRequest): string {
  const industryContext = industry ? `，熟悉「${industry}」行業的專業術語` : '';
  const list = items.map((it, i) => ({ i, src: it.source, tgt: it.translation }));
  const termLines = taiwanTermLines(items.map(it => it.source), [language]);
  const reviewTermLines = termLines.length
    ? `\n   台灣行政用語譯錯也要改（照意思，不是照字面）：${termLines.map(l => `\n   - ${l}`).join('')}`
    : '';
  return `你是嚴謹的翻譯校對員${industryContext}。下面每一筆是中文「原文」(src) 和它的「${language}譯文」(tgt)。
請逐筆對照原文檢查譯文，只找出真正的錯誤並修正。要抓的錯誤：
1. 漏譯：原文的內容（短詞、括號內文字、條件、否定詞、步驟）在譯文裡不見了。
2. 譯錯：意思錯誤或相反，特別是「禁止／不得／必須／應／可以」等語氣與否定、主詞與動作對象。
3. 數字：數字、金額、日期、時間、百分比、單位、型號、電話與原文不一致（例如 80°C 寫成 8°C、每 2 小時寫成每 3 小時）。
   日期要用${language}讀者不會看反的寫法：越南文、印尼文、泰文是「日/月/年」（台灣原文 11/3 是 11 月 3 日 → 3/11），英文用英文月份；民國年（如 115年）要換成西元年（2026），只寫 115 算錯。
4. 語言：譯文不是${language}、夾雜其他語言，或殘留沒翻的中文（人名、公司名也要寫成${language}讀者看得懂的文字；譯名後面括號附原文中文不算錯）。
5. 用詞：同一個人名、術語前後寫法不一致，或沒照下面的對照表；第二人稱稱呼沒照指定的寫法；「同仁」譯成「同事」（應該是員工）。${reviewTermLines}
6. 拼字：拼錯的字、拼音文字的字母被空格拆散（例如 P e m o h o n），或編號和譯文黏在一起（例如 Q8Anh/chị 應為 Q8 Anh/chị）。
${docGuideSection({ glossary, address }, [language], 7).replace(/^\n      /, '').replace(/\n      /g, '\n')}
不算錯、不要改：措辭風格、同義詞、語序等「可以更好」但意思正確的地方。沒有錯就不要列。

修正規則：
- 只列出需要修正的那幾筆，fixed 是修正後的「整段」譯文，不是只給改的字。
- 原文中的 [f0]...[/f0] 這類標籤必須原封不動保留在 fixed 中，編號與數量都和原文一樣。
- 保留原譯文中正確的部分和排版空白，只改錯的地方，不要整段重寫。
- fixed 裡不要加語言名稱、說明或 Markdown。

只回傳 JSON：{"fixes":[{"i":編號,"type":"${REVIEW_TYPES.join('|')}","fixed":"修正後的整段譯文"}]}
全部正確就回傳 {"fixes":[]}。

待校對內容：
${JSON.stringify(list)}`;
}

// ─── 對照表（第一步）──────────────────────────────────────────────────────
// 翻譯前先把整份文件（分段）送一次，請模型列出人名、專有名詞與反覆出現的用語，
// 並為每種目標語言決定一個固定譯名；越南文等需要時也決定整份文件的第二人稱稱呼。
export const MAX_GLOSSARY_TEXTS = 400;
export const MAX_GLOSSARY_TERMS = 40;

export interface GlossaryRequest { texts: string[]; languages: string[]; industry: string }

export function parseGlossaryRequest(body: any): { ok: true; req: GlossaryRequest; chars: number } | { ok: false; message: string } {
  const texts = body?.texts, languages = body?.languages;
  if (!Array.isArray(texts) || !texts.length || texts.length > MAX_GLOSSARY_TEXTS || !texts.every((t: unknown) => typeof t === 'string')) {
    return { ok: false, message: '無效的請求內容（texts）' };
  }
  const chars = texts.reduce((n: number, t: string) => n + t.length, 0);
  if (chars > MAX_CHARS_PER_CALL) return { ok: false, message: '文本內容過長，超過系統單次處理限制。' };
  if (!Array.isArray(languages) || !languages.length || languages.length > TARGET_LANGUAGES.length
      || new Set(languages).size !== languages.length
      || !languages.every((l: unknown) => (TARGET_LANGUAGES as readonly unknown[]).includes(l) && l !== '繁體中文')) {
    return { ok: false, message: '無效的請求內容（languages）' };
  }
  return { ok: true, req: { texts, languages, industry: cleanIndustry(body.industry) }, chars };
}

export function buildGlossaryPrompt({ texts, languages, industry }: GlossaryRequest): string {
  const industryContext = industry ? `（「${industry}」行業）` : '';
  const trShape = languages.map(l => `"${l}":"譯名"`).join(',');
  const addressLangs = languages.filter(l => l === '越南文' || l === '泰文');
  const addressPart = addressLangs.length
    ? `
3. 第二人稱稱呼：如果文件裡有對讀者或受訪者說話的「你、您」，依對方的性別、身分決定整份文件統一用哪個稱呼：${addressLangs.map(l => l === '越南文' ? '越南文從 anh、chị、em、bạn 選一個（看不出性別用 anh/chị）' : '泰文用 คุณ').join('；')}。沒有第二人稱就不用填。`
    : '';
  return `你是專業的文件翻譯統籌${industryContext}。下面是一份中文文件的全部段落（依出現順序）。在正式翻譯成 ${languages.join('、')} 之前，請先整理「整份文件都要統一譯法」的對照表：
1. 列出文件裡的專有名詞：人名、公司名、工廠名、部門或單位的專名、地名、品牌。人名一定要列，即使只出現一次。
2. 列出出現兩次以上、容易前後譯得不一樣的用語或職稱（例如「同仁」「單位主管」「陪同人員」）。最多 ${MAX_GLOSSARY_TERMS} 條，專有名詞優先。
${addressPart}
譯名規則：
- 越南文：人名用漢越音（例：康財華 → Khang Tài Hoa；越南籍員工的中文譯名還原成越南原名，如 阮氏生 → Nguyễn Thị Sinh）。
- 印尼文、英文：台灣人名用台灣常見的護照拼法、姓在前（例：王小明 → Wang Hsiao-Ming）；印尼籍員工的中文譯名能看出原名就還原。
- 泰文：用泰文字母音譯；泰籍員工的中文譯名能看出原名就還原。
- 公司、工廠、部門：一般用語照意思翻，專有部分照上面的方式音譯。
- 「同仁」在台灣公司文件指員工（越南文 nhân viên、印尼文 karyawan、泰文 พนักงาน、英文 employee），不是同事。${taiwanTermLines(texts, languages).map(l => `\n- ${l}`).join('')}
- 譯名只寫目標語言文字，不要附中文、不要加說明。zh 要跟原文的寫法一字不差。

只回傳 JSON：{"terms":[{"zh":"原文","type":"人名|公司|地名|用語","tr":{${trShape}}}],"address":{"越南文":"稱呼"}}
沒有要列的就回傳 {"terms":[],"address":{}}。

文件段落：
${JSON.stringify(texts)}`;
}

// ─── 比對（更新翻譯，舊版輸出用）──────────────────────────────────────────
// 客戶拿翻好的雙語檔改了某幾段中文再上傳，但檔案是舊版輸出、沒有書籤可以比對：
// 送「原文＋現在的譯文」，請模型只回哪幾筆的譯文已經對不上原文。不回任何譯文。
export function parseMatchRequest(body: any): { ok: true; req: { items: ReviewItem[]; industry: string }; chars: number } | { ok: false; message: string } {
  const items = body?.items;
  if (!Array.isArray(items) || !items.length || items.length > MAX_REVIEW_ITEMS
      || !items.every((it: any) => it && typeof it.source === 'string' && typeof it.translation === 'string')) {
    return { ok: false, message: '無效的請求內容（items）' };
  }
  if (items.some((it: ReviewItem) => it.source.length > MAX_CHARS_PER_TEXT || it.translation.length > MAX_CHARS_PER_TEXT)) {
    return { ok: false, message: '有段落太長，超過單段處理上限。' };
  }
  const chars = items.reduce((n: number, it: ReviewItem) => n + it.source.length + it.translation.length, 0);
  if (chars > MAX_CHARS_PER_CALL) return { ok: false, message: '文本內容過長，超過系統單次處理限制。' };
  return { ok: true, req: { items: items.map((it: ReviewItem) => ({ source: it.source, translation: it.translation })), industry: cleanIndustry(body.industry) }, chars };
}

export function buildMatchPrompt({ items, industry }: { items: ReviewItem[]; industry: string }): string {
  const industryContext = industry ? `（「${industry}」行業）` : '';
  const list = items.map((it, i) => ({ i, src: it.source, tgt: it.translation }));
  return `你是翻譯比對員${industryContext}。下面每一筆是中文原文 (src) 和之前翻好的外文譯文 (tgt)。客戶可能改過其中幾筆的中文，但譯文還是舊的。
請逐筆判斷：譯文是否仍然完整對應「現在的」原文？
- 不符合：原文多了、少了或改了內容（數字、日期、人名、地點、動作、否定、條件），譯文沒有跟著改。
- 符合：意思都對得上，只是用詞可以更好、語序不同，或人名寫法不同但指的是同一個人。
只回傳 JSON：{"changed":[不符合的編號]}，全部符合就回傳 {"changed":[]}。

待比對內容：
${JSON.stringify(list)}`;
}
