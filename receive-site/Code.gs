/**
 * 三信家商餐飲科 進貨驗收（給管理者用平板點貨）
 *
 * © 2026 翁煒程 版權所有。
 * 本系統之程式碼、介面設計與內容均受中華民國著作權法保護，僅供三信家商餐飲科教職員內部使用。
 * 未經著作權人書面同意，禁止以任何形式重製、拷貝、修改、轉載或散佈本系統之程式碼、畫面及網址，
 * 亦不得提供予校外人士使用。違者將依法追究相關法律責任。
 *
 * 跟訂貨系統共用同一份試算表：讀「叫貨紀錄」（③ 叫貨單，已確定的），驗收結果寫進「驗收紀錄」「驗收明細」分頁。
 * 部署成網頁應用程式：執行身分「我」。打開後要用訂貨系統的「管理者」帳號、密碼登入（跟訂貨系統同一組密碼）。
 */

const SPREADSHEET_ID = '1qIQe4STafrhzQk4I7NLkZQxJGe5hozf0g04zvJ-qZ_I';   // 訂貨系統的試算表
const SITE_TITLE = '三信家商餐飲科 進貨驗收';
const PHOTO_FOLDER_NAME = '三信家商餐飲科進貨銷貨單';   // 銷貨單照片放在雲端硬碟這個資料夾（每週一個子資料夾）
const SHEET = { purchase: '叫貨紀錄', purchaseHist: '歷史叫貨紀錄', checks: '驗收紀錄', lines: '驗收明細', slip: '銷貨單明細', prices: '單價表', items: '食材總表', drafts: '驗收暫存' };
const DRAFT_HEADERS = ['驗收編號', '暫存時間', '內容'];
const SLIP_REC = '銷貨單紀錄', SLIP_REC_HEADERS = ['驗收編號', '送貨日期（起）', '廠商', '送貨組別', '銷貨單照片', '銷貨單金額', '銷貨單合計', '備註', '更新時間', '更新人', '沒有銷貨單', '發票號碼', '發票日期', '發票金額', '經費編號', '發票經費編號', '發票照片'];   // 一張銷貨單可以有好幾張發票：一行一張   // 沒有銷貨單：颱風假、停課整張沒送時填原因
const CHECK_HEADERS = ['驗收編號', '送貨日期（起）', '送貨日期（迄）', '廠商', '送貨組別', '驗收時間', '品項數', '問題數', '銷貨單照片', '備註', '驗收人', '銷貨單金額', '銷貨單合計', '簽名人', '驗收人簽名'];
const SLIP_HEADERS = ['驗收編號', '送貨日期（起）', '廠商', '食材名稱', '銷貨單品名', '數量', '單位', '單價', '金額', '貨品編號', '第幾張', '銷貨單日期', '類型', '件數', '件數單位', '每單位重量', '重量單位', '上課班級', '老師', '單子合計'];   // 上課班級／老師／單子合計：菜商一班一張單，每張記是哪一班、單子底下寫的合計   // 每單位重量：1 罐／1 包幾 g（規格）。單價照重量算的（海鮮、肉）：數量／單位存總重量、件數另外記；照罐算的：數量／單位照罐   // 類型：食材／器材（每張銷貨單選一類）   // 第幾張：照紙本一張一張打的
const PRICE_HEADERS = ['廠商', '食材名稱', '單位', '單價', '銷貨單品名', '更新日期', '驗收編號', '貨品編號', '換算'];   // 換算：1 個「單位」等於多少，例如「190 顆」「1000 g」
const LINE_HEADERS = ['驗收編號', '廠商', '送貨組別', '班級', '食材名稱', '應到', '實到', '狀態', '備註', '處理狀態', '處理時間', '處理備註', '照片'];
// 驗收扣除：少送、沒送、缺貨的品項記一筆「扣除比例」（0～1），訂貨系統的老師料單據此標示、成本也照實到的量算；同一張驗收重存會蓋掉
const CUT_SHEET = '驗收扣除', CUT_HEADERS = ['驗收編號', '送貨日期（起）', '送貨日期（迄）', '廠商', '班級', '食材名稱', '應到', '實到', '狀態', '扣除比例', '更新時間'];
/** 少送算比例＝1 − 實到／應到（單位要一樣或都是重量）；沒送、缺貨＝1；算不出來回傳空字串 */
function cutRatio_(x) {
  if (x.status === '沒送' || x.status === '缺貨') return 1;
  const e = parseQty_(x.expect), g = parseQty_(x.got);
  if (!e || !g || !(e.qty > 0)) return '';
  let ge = e.qty, gg = g.qty;
  if (e.unit !== g.unit) {
    if (GRAMS[e.unit] && GRAMS[g.unit]) { ge = e.qty * GRAMS[e.unit]; gg = g.qty * GRAMS[g.unit]; } else return '';
  }
  return Math.max(0, Math.min(1, Math.round((1 - gg / ge) * 10000) / 10000));
}
// 照班級點貨的廠商（其他廠商點品項總量）
const PER_CLASS = /^[ABD]/;
const ISSUE_STATES = ['待處理', '已補送', '換貨', '退貨', '扣款', '不用補'];
const CHECK_STATUS = ['到齊', '少送', '沒送', '送錯', '多送', '品質不好', '缺貨', '其他', '停送'];   // 停送：颱風假、停課，廠商沒送也不用送（不算問題、不算錢）
// 同一家廠商、送兩個地方：訂貨系統裡分開記（C烘焙蛋／C中餐蛋），驗收時合成一張，分「送烘焙教室」「送中餐教室」兩段
const SITE_VENDORS = { 'C烘焙蛋': { base: 'C蛋商', site: '送烘焙教室' }, 'C中餐蛋': { base: 'C蛋商', site: '送中餐教室' } };

// ---------------------------------------------------------------------
// 登入：用訂貨系統的帳號密碼（「帳號設定」分頁），只有管理者可以進來
// ---------------------------------------------------------------------
const ADMIN_ACCOUNTS = ['管理者'];          // 跟訂貨系統一樣：內建管理者＋「帳號設定」管理者欄打勾的
const RCV_SESSION_HOURS = 12;               // 登入後幾小時內不用再登入（平板放著隔天要重登）
const RCV_MAX_FAILS = 5, RCV_LOCK_MINUTES = 15;
let CURRENT_USER_ = '';                      // 這次呼叫是誰（驗收人、浮水印用）

// ---------------------------------------------------------------------
// 密碼加密：試算表「帳號設定」的密碼存成 enc1:亂碼（鑰匙放在程式的設定裡，不在試算表）。
// 沒加密的密碼照樣能登入，所以萬一出問題：在試算表的密碼格直接打新密碼就好。訂貨網、驗收網這一段要一樣。
// ---------------------------------------------------------------------
const PW_MARK_ = 'enc1:';
/** 一把鑰匙＋一次性號碼 → 32 個數字（加密用的亂數） */
function pwBlock_(key, s) { return Utilities.computeHmacSha256Signature(s, key).map(function (b) { return b & 255; }); }
function pwHex_(a) { return a.map(function (b) { return ('0' + b.toString(16)).slice(-2); }).join(''); }
function pwXor_(key, nonce, bytes) {
  const out = [];
  for (let i = 0; i < bytes.length; i += 32) { const k = pwBlock_(key, 'ks|' + nonce + '|' + i / 32); for (let j = i; j < Math.min(i + 32, bytes.length); j++) out.push(bytes[j] ^ k[j - i]); }
  return out;
}
/** 試算表上的密碼 → 真正的密碼。沒加密的原樣回傳；讀不出來回傳 null */
function pwDec_(stored) {
  const s = String(stored == null ? '' : stored).trim();
  if (s.indexOf(PW_MARK_) !== 0) return String(stored == null ? '' : stored);
  const key = pwKey_(), p = s.slice(PW_MARK_.length).split(':');
  if (!key || p.length !== 3 || !/^([0-9a-f]{64})+$/.test(p[1])) return null;
  if (pwHex_(pwBlock_(key, 'mac|' + p[0] + '|' + p[1])).slice(0, 32) !== p[2]) return null;
  const b = pwXor_(key, p[0], p[1].match(/../g).map(function (h) { return parseInt(h, 16); }));
  try { return decodeURIComponent(b.slice(1, 1 + b[0]).map(function (x) { return '%' + ('0' + x.toString(16)).slice(-2); }).join('')); } catch (e) { return null; }
}
/** 打的密碼對不對 */
function pwIs_(stored, typed) { const p = pwDec_(stored); return p !== null && p === String(typed == null ? '' : typed); }
/** 鑰匙：訂貨網「更新進貨驗收」時一起放進這個專案的 PwKey 檔 */
function pwKey_() { return typeof PW_KEY_SHARED_ === 'string' ? PW_KEY_SHARED_ : ''; }

function rcvLogin(account, password) {
  account = clean_(account, 30);
  password = String(password == null ? '' : password);
  if (!account || !password) throw new Error('請輸入帳號和密碼。');
  const cache = CacheService.getScriptCache(), failKey = 'rfail:' + account;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= RCV_MAX_FAILS) throw new Error('密碼錯誤次數過多，請 ' + RCV_LOCK_MINUTES + ' 分鐘後再試。');
  const t = readTable_('帳號設定', ['帳號', '密碼', '啟用']);
  const acc = t.rows.find(function (r) { return String(r['帳號']).trim() === account; });
  if (acc && isTrue_(acc['啟用']) && pwDec_(acc['密碼']) === null) throw new Error('驗收網還讀不懂加密的密碼：請到訂貨網「系統設定」按「⟳ 更新進貨驗收」。');
  const ok = acc && isTrue_(acc['啟用']) && pwIs_(acc['密碼'], password);
  const admin = ok && (ADMIN_ACCOUNTS.indexOf(account) >= 0 || (t.cols['管理者'] !== undefined && isTrue_(acc['管理者'])));
  rcvLog_(account, ok ? (admin ? '成功（驗收系統）' : '不是管理者（驗收系統）') : '失敗（驗收系統）');
  if (!ok) {
    cache.put(failKey, String(fails + 1), RCV_LOCK_MINUTES * 60);
    throw new Error('帳號或密碼不正確（跟訂貨系統同一組，有分大小寫）。');
  }
  if (!admin) throw new Error('驗收系統只有管理者可以登入。');
  cache.remove(failKey);
  const token = Utilities.getUuid();
  cache.put('rsess:' + token, account, Math.min(RCV_SESSION_HOURS * 3600, 21600));   // Google 暫存最多 6 小時；有在用會一直延長（api）
  return { token: token, account: account };
}
/** 從訂貨系統 LINE 管理者選單「驗收系統」來的一次性登入碼（試算表「LINE登入碼」，10 分鐘、用一次）：不用打密碼 */
function rcvLoginByLink(code) {
  code = String(code || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 64);
  if (!code || !ss_().getSheetByName('LINE登入碼')) throw new Error('這個登入連結已經過期或用過了，請在 LINE 再按一次，或用帳號密碼登入。');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let account = '';
  try {
    const sh = ss_().getSheetByName('LINE登入碼'), t = readTableNow_('LINE登入碼', ['碼', '帳號', '期限']);
    const r = t.rows.filter(function (x) { return String(x['碼']).trim() === code && String(x['系統'] || '').trim() === '驗收'; })[0];
    if (r) { wrDeleteBlock_(sh, r._row, 1); SpreadsheetApp.flush(); }   // 用過就刪掉
    if (r && r['期限'] instanceof Date && r['期限'].getTime() > Date.now()) account = String(r['帳號']).trim();
  } finally { lock.releaseLock(); }
  if (!account) throw new Error('這個登入連結已經過期或用過了，請在 LINE 再按一次，或用帳號密碼登入。');
  const t2 = readTable_('帳號設定', ['帳號', '啟用']);
  const acc = t2.rows.find(function (x) { return String(x['帳號']).trim() === account; });
  const admin = acc && isTrue_(acc['啟用']) && (ADMIN_ACCOUNTS.indexOf(account) >= 0 || (t2.cols['管理者'] !== undefined && isTrue_(acc['管理者'])));
  if (!admin) throw new Error('驗收系統只有管理者可以登入。');
  rcvLog_(account, '成功（驗收系統・LINE 連結）');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('rsess:' + token, account, Math.min(RCV_SESSION_HOURS * 3600, 21600));
  return { token: token, account: account };
}
function rcvLogout(token) { CacheService.getScriptCache().remove('rsess:' + String(token || '')); return true; }
function rcvLog_(account, result) {
  try { appendRows_('登入資訊', [{ '登入時間': new Date(), '帳號': account, '結果': result }]); } catch (e) { console.error(e.message); }
}
function isTrue_(v) { return v === true || String(v).trim().toUpperCase() === 'TRUE' || String(v).trim() === '是'; }   // 跟訂貨系統一樣

/** 網頁呼叫伺服器一律經過這裡：先檢查登入，再呼叫對應的功能（功能名稱後面有 _，網頁不能直接呼叫） */
const API_ = {
  getWeek: function (a) { return getWeek_.apply(null, a); }, moveSlip: function (a) { return moveSlip_.apply(null, a); }, fundCodes: function () { return fundCodes_(); }, saveCheck: function (a) { return saveCheck_.apply(null, a); },
  saveSlip: function (a) { return saveSlip_.apply(null, a); }, slipMonth: function (a) { return slipMonth_.apply(null, a); }, getPhoto: function (a) { return getPhoto_.apply(null, a); }, deleteSlip: function (a) { return deleteSlip_.apply(null, a); },
  uploadPhoto: function (a) { return uploadPhoto_.apply(null, a); }, rotatePhoto: function (a) { return rotatePhoto_.apply(null, a); }, readSlip: function (a) { return readSlip_.apply(null, a); }, readSlips: function (a) { return readSlips_.apply(null, a); },
  priceSearch: function (a) { return priceSearch_.apply(null, a); },
  aiKeyStatus: function () { return aiKeyStatus_(); }, aiKeySet: function (a) { return aiKeySet_.apply(null, a); },
  aiModelSet: function (a) { return aiModelSet_.apply(null, a); },
  getMonth: function (a) { return getMonthBySlip_.apply(null, a); }, getSlipBatch: function (a) { return getSlipBatch_.apply(null, a); }, findClassBatch: function (a) { return findClassBatch_.apply(null, a); }, findPaperBatch: function (a) { return findPaperBatch_.apply(null, a); }, findItemBatch: function (a) { return findItemBatch_.apply(null, a); }, vendorBatches: function (a) { return vendorBatches_.apply(null, a); }, findDelivery: function (a) { return findDelivery_.apply(null, a); }, auditSlips: function (a) { return auditSlips_.apply(null, a); }, movePaper: function (a) { return movePaper_.apply(null, a); }, saveMonth: function (a) { return saveMonth_.apply(null, a); },
  saveDraftRemote: function (a) { return saveDraftRemote_.apply(null, a); }, slipDraftSave: function (a) { return slipDraftSave_.apply(null, a); }, slipDraftGet: function (a) { return slipDraftGet_.apply(null, a); }, dropDraftRemote: function (a) { return dropDraftRemote_.apply(null, a); },
  getIssues: function (a) { return getIssues_.apply(null, a); }, setIssues: function (a) { return setIssues_.apply(null, a); },
  whoAmI: function () { return CURRENT_USER_; }, dataVer: function () { return CacheService.getScriptCache().get('rcvDataVer') || ''; },
  hxGet: function (a) { return hxGet_.apply(null, a); }, hxCandidates: function (a) { return hxCandidates_.apply(null, a); },
  hxRenameVendor: function (a) { return hxRenameVendor_.apply(null, a); },
  hxSaveInvoice: function (a) { return hxSaveInvoice_.apply(null, a); }, hxDeleteInvoice: function (a) { return hxDeleteInvoice_.apply(null, a); },
  hxSetDone: function (a) { return hxSetDone_.apply(null, a); },
  hxSignSheet: function (a) { return hxSignSheet_.apply(null, a); },
  signLineList: function () { return signLineList_(); }, signLineCode: function (a) { return signLineCode_.apply(null, a); }, signLineUnbind: function (a) { return signLineUnbind_.apply(null, a); },
  signLineSetPush: function (a) { return signLineSetPush_.apply(null, a); }, signLineSetToken: function (a) { return signLineSetToken_.apply(null, a); },
  signLineMenu: function (a) { return signLineMenu_.apply(null, a); }, hxStats: function (a) { return hxStats_.apply(null, a); },
  hxSaveCats: function (a) { return hxSaveCats_.apply(null, a); },
  hxBudgets: function () { return hxBudgets_(); }, hxSaveBudget: function (a) { return hxSaveBudgets_([a[0]]); },
  hxSaveBudgets: function (a) { return hxSaveBudgets_.apply(null, a); },
  hxItems: function () { return hxItems_(); }, hxPrintData: function (a) { return hxPrintData_.apply(null, a); }, hxOrders: function (a) { return hxOrders_.apply(null, a); },
  hxDeleteBudget: function (a) { return hxDeleteBudget_.apply(null, a); },
  addItemAlias: function (a) { return addItemAlias_.apply(null, a); },
  hxSaveCode: function (a) { return hxSaveCode_.apply(null, a); }, hxDeleteCode: function (a) { return hxDeleteCode_.apply(null, a); },
};
function api(token, fn, args) {
  const cache = CacheService.getScriptCache(), sk = 'rsess:' + String(token || ''), account = cache.get(sk);
  if (!account) throw new Error('請重新登入。');
  if (!API_[fn]) throw new Error('沒有這個功能：' + fn);
  // 有在用就延長登入（Google 暫存最多只放 6 小時，不延長的話用到一半會被登出）
  try { cache.put(sk, account, 21600); } catch (e) {}
  CURRENT_USER_ = account;
  const out = API_[fn](args || []);
  // 有存東西：記一個「資料版本」，別台電腦／平板每 15 秒問一次，變了就自動重新載入列表
  if (!NO_WRITE_FN_.test(fn)) { try { cache.put('rcvDataVer', String(Date.now()) + ':' + account, 21600); } catch (e) {} }
  return out;
}
const NO_WRITE_FN_ = /^(getWeek|getMonth|getSlipBatch|findClassBatch|findPaperBatch|findItemBatch|vendorBatches|rotatePhoto|findDelivery|getIssues|slipMonth|hxGet|hxCandidates|hxStats|hxBudgets|hxItems|hxPrintData|hxOrders|whoAmI|dataVer|getPhoto|readSlip|readSlips|priceSearch|aiKeyStatus|fundCodes|slipDraftGet|slipDraftSave|signLineList|uploadPhoto)$/;

/**
 * 授權跳不出來、或出現「你沒有呼叫 ○○ 的權限」時：在 Apps Script 編輯器選這個函式按「執行」。
 * 有任何一項權限沒勾到（例如「連線至外部服務」），會跳出授權視窗補勾；全部都有就直接執行完畢。
 */
function authorizeAll() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  return '全部權限都有了';
}

function doGet(e) {
  // 🤖 訂貨系統的排程（每天 17:00）叫這個網址：送貨日到了、還沒驗收的自動驗收。只會做「本來就該自動驗收」的，誰叫都一樣
  if (e && e.parameter && e.parameter.autorcv) {
    let out;
    try { out = autoReceive_(); } catch (err) { out = { error: String(err && err.message || err) }; }
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  // 送簽單上的 QR code／LINE 通知的連結：不用登入，只能確認那一筆的那一關
  if (e && e.parameter && e.parameter.sign) {
    return HtmlService.createHtmlOutput(signPageHtml_(String(e.parameter.sign)))
      .setTitle('核銷送簽確認').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(SITE_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------------------------------------------------------------------
// 🤖 自動驗收：下午 5 點後還沒驗收的進貨
// 菜商、肉商、海鮮（有送貨組別）：這張最後一個送貨日 17:00 後；蛋、乾貨、飲調、生涯實作（一週一張）：那週星期五 17:00 後
// 點到一半（驗收暫存）的：保留已點的（少送、缺貨…照存），沒點的當到齊。不用簽名，簽名人寫「🤖 系統自動驗收」
// 只做開始用這個功能之後的（AUTO_RCV_SINCE），以前沒驗收的舊單不會一次全部被驗收；排程漏跑的，3 天內會補
// ---------------------------------------------------------------------
const AUTO_RCV_HOUR = 17, AUTO_RCV_SIGNER = '🤖 系統自動驗收';
function autoReceive_() {
  const c = CacheService.getScriptCache();
  if (c.get('autoRcvBusy')) return { done: [], skip: '剛剛才跑過' };
  c.put('autoRcvBusy', '1', 300);
  const now = new Date(), hr = Number(Utilities.formatDate(now, tz_(), 'H'));
  const td = today_(), tds = dateStr_(td), oldest = dateStr_(addDays_(td, -3));
  const props = PropertiesService.getScriptProperties();
  let since = props.getProperty('AUTO_RCV_SINCE');
  if (!since) { since = tds; props.setProperty('AUTO_RCV_SINCE', since); }
  const recs = readSlipRecs_(), prices = readPrices_(), drafts = readDrafts_(), mon = mondayOf_(td), done = [], failed = [];
  [addDays_(mon, -7), mon, addDays_(mon, 7)].forEach(function (fd) {
    const f = dateStr_(fd), t = dateStr_(addDays_(fd, 4));
    weekBatches_(purchaseRows_(f, t), f, readChecks_(f), prices, recs).batches.forEach(function (b) {
      if (b.check || !b.lines.length) return;
      const weekly = !b.group || b.group === '生涯';
      const due = weekly ? t : b.useDates[b.useDates.length - 1];
      if (!due || due < since || due < oldest || due > tds || (due === tds && hr < AUTO_RCV_HOUR)) return;
      let d = {}; try { d = drafts[b.id] ? JSON.parse(drafts[b.id].data) || {} : {}; } catch (e) { d = {}; }
      const marks = d.marks || {};
      const items = b.lines.map(function (x) {
        const m = marks[x.key] || {};
        let st = m.status || '到齊', got = m.got || '', note = m.note || '';
        // 點到一半沒填完整的：不能卡住，改成「其他」並寫原因
        if ((st === '少送' || st === '多送') && !String(got).trim()) { note = (note ? note + '；' : '') + '標了' + st + '但沒填實到'; st = '其他'; }
        if (st === '其他' && !String(note).trim()) note = '標了其他但沒寫狀況';
        return { cls: x.cls, name: x.name, expect: x.expect, got: got, status: st, note: note, photos: m.photos || [] };
      });
      const marked = items.filter(function (x, i) { return marks[b.lines[i].key] && marks[b.lines[i].key].status; }).length;
      try {
        CURRENT_USER_ = AUTO_RCV_SIGNER;
        saveCheck_({ auto: true, from: f, to: t, vendor: b.vendor, group: b.group, items: items,
          note: ('🤖 下午 5 點還沒驗收，系統自動驗收' + (marked ? '（已點 ' + marked + ' 項照存，其他 ' + (items.length - marked) + ' 項當到齊）' : '（全部當到齊）') + (d.note ? '。' + d.note : '')).slice(0, 200) });
        done.push(b.vendor + (b.group ? '（' + b.group + '）' : ''));
      } catch (e) { failed.push(b.vendor + '：' + e.message); }
    });
  });
  if (done.length) { try { c.put('rcvDataVer', String(Date.now()) + ':auto', 21600); } catch (e) {} }
  return { done: done, failed: failed };
}

// ---------------------------------------------------------------------
// 讀這一週要驗收的叫貨單
// ---------------------------------------------------------------------

/** monday：'yyyy-MM-dd'（那週星期一）。回傳每一張 ③ 叫貨單（廠商＋送貨組別）和驗收狀態 */
function getWeek_(monday, mode) {
  const from = parseDate_(monday) || mondayOf_(today_());
  const to = addDays_(from, 4);
  const f = dateStr_(from), t = dateStr_(to);
  const recs = readSlipRecs_(), prices = readPrices_();
  const out = weekBatches_(purchaseRows_(f, t), f, readChecks_(f), prices, recs);
  out.batches.forEach(function (b) { b.from = f; });
  // 照「實際送到的日子」列：前一週星期五就送到的 → 這週的移到上一週列；下週的拉到這週列（標「下週用」）。驗收、銷貨單都一樣
  //   ・菜商、肉商、海鮮的一二組（星期五進貨，下週一、二用）
  //   ・一週只進一次的（蛋、乾貨、飲調、統清…沒有送貨組別）：也是前一週星期五送
  //   生涯實作另外一批，不移
  const early = function (b) { const g = String(b.group || ''); return !/生涯$/.test(g) && (!g || g.charAt(0) === '一'); };
  out.earlyMoved = out.batches.filter(early).map(function (b) { return b.vendor + (b.group ? '（' + b.group + '）' : ''); });
  out.batches = out.batches.filter(function (b) { return !early(b); });
  const nf = dateStr_(addDays_(from, 7)), nt = dateStr_(addDays_(from, 11));
  const nx = weekBatches_(purchaseRows_(nf, nt), nf, readChecks_(nf), prices, recs);
  nx.batches.filter(early).forEach(function (b) { b.from = nf; b.early = true; out.batches.push(b); });
  if (mode === 'slip') slipWeekView_(out, f, recs, prices);
  else out.extras = extraSlips_(recs, f, t);
  out.lastUnits = lastUnits_(); out.slipMem = SLIP_MEM_;
  out.vprices = prices;   // 臨時銷貨單、新增銷貨單也帶單價表最新的價格
  const drafts = readDrafts_();
  out.batches.forEach(function (b) { delete b.list; b.draft = drafts[b.id] || null; });
  return out;
}

/**
 * 💰 銷貨單分頁：照「銷貨單上的日期」分週（週一～週日），不是叫貨的那週。
 * - 這週叫貨、銷貨單還沒填或沒填日期的：照樣列在這週（才能填）
 * - 這週叫貨、銷貨單日期全部在別週的：移到那一週（out.movedOut 記下來給畫面說明）
 * - 別週叫貨、銷貨單上有這週日期的：拉進來（b.otherWeek）
 * 一張叫貨單的銷貨單跨兩週的：兩週都會出現，畫面只算日期在這週的金額
 */
function slipWeekView_(out, f, recs, prices) {
  const sEnd = dateStr_(addDays_(parseDate_(f), 6));
  const inWk = function (d) { return d >= f && d <= sEnd; };
  const dates = function (b) { return ((b.slip && b.slip.rows) || []).map(function (r) { return r.date; }).filter(Boolean); };
  out.movedOut = [];
  out.batches = out.batches.filter(function (b) {
    const ds = dates(b);
    if (!ds.length || ds.some(inWk)) return true;
    out.movedOut.push({ vendor: b.vendor, group: b.group, dates: ds.filter(function (d, i, a) { return a.indexOf(d) === i; }).sort() });
    return false;
  });
  // 別週叫貨、銷貨單日期在這週的
  if (!SLIPS_MEMO_) SLIPS_MEMO_ = slipsById_();
  const have = {}, need = {};
  out.batches.forEach(function (b) { have[b.id] = true; });
  Object.keys(SLIPS_MEMO_).forEach(function (id) {
    const m = String(id).match(/^R(\d{4})(\d{2})(\d{2})-/);
    if (!m || have[id]) return;
    const wk = m[1] + '-' + m[2] + '-' + m[3];
    // 這週的一二組提早列到上一週了，但銷貨單日期就在這週：也要拉回來，不然兩週都看不到
    if (SLIPS_MEMO_[id].some(function (r) { return r.date && inWk(r.date); })) (need[wk] = need[wk] || {})[id] = true;
  });
  Object.keys(need).sort().forEach(function (wk) {
    const other = weekBatches_(purchaseRows_(wk, dateStr_(addDays_(parseDate_(wk), 4))), wk, readChecks_(wk), prices, recs);
    other.batches.forEach(function (b) { if (need[wk][b.id]) { b.from = wk; b.otherWeek = wk !== f; out.batches.push(b); } });
  });
  // 菜商比較晚開單：前兩週（含這週一二組，上週四五就送到的）還沒填銷貨單的叫貨單也列在這週，單子日期那週就找得到
  out.batches.forEach(function (b) { have[b.id] = true; });
  [-14, -7, 0].forEach(function (n) {
    const wk = dateStr_(addDays_(parseDate_(f), n));
    weekBatches_(purchaseRows_(wk, dateStr_(addDays_(parseDate_(wk), 4))), wk, readChecks_(wk), prices, recs).batches.forEach(function (b) {
      const sl = b.slip;
      if (have[b.id] || (sl && (sl.amount > 0 || (sl.rows || []).length || sl.noSlip)) || b.stopAll) return;
      if (n === 0 && !(b.group && b.group.charAt(0) === '一')) return;   // 這週其他組本來就列在這週
      have[b.id] = true; b.from = wk; b.late = true; out.batches.push(b);
    });
  });
  // 臨時銷貨單：照送貨日期（週一～週日）
  out.extras = extraSlips_(recs, f, sEnd);
  out.slipTo = sEnd;
}

/**
 * 銷貨單上次打的單位：{ 廠商: { 品名: 單位 } }（照試算表順序，後面的蓋前面的＝最新的），打品名時自動帶。
 * 同一趟順便整理 SLIP_MEM_（乾貨、飲調這種牌子、規格常換的）：
 *   names：{ 廠商: { 單子上的寫法: 食材名稱 } }，例如「康寶雞粉」→ 雞粉，下次打一樣的就認得
 *   kinds：{ 廠商: { 食材名稱: [{ sn, unit, price, w }] } }，買過的規格（最新的在前面，最多 5 種；w＝1 個單位幾 g）
 */
var SLIP_MEM_ = { names: {}, kinds: {} };
function lastUnits_() {
  const out = {}, names = {}, kinds = {};
  SLIP_MEM_ = { names: names, kinds: kinds };
  if (!ss_().getSheetByName(SHEET.slip)) return out;
  const WGM = { 'g': 1, '公克': 1, '公斤': 1000, '斤': 600, '台斤': 600, '兩': 37.5 };
  readTable_(SHEET.slip, ['廠商', '食材名稱', '單位']).rows.forEach(function (r) {
    const v = String(r['廠商'] || '').trim(), it = String(r['食材名稱'] || '').trim(), sn = String(r['銷貨單品名'] || '').trim();
    const n = it || sn, u = String(r['單位'] || '').trim();
    if (v && n && u) (out[v] = out[v] || {})[n] = u;
    if (!v || !it) return;
    if (sn && sn !== it) (names[v] = names[v] || {})[sn] = it;
    const pr = Number(r['單價']);
    if (!u || WGM[u] || !(pr > 0) || String(r['件數'] || '') !== '') return;   // 秤重的（肉、菜、海鮮）沒有規格的問題
    const m = kinds[v] = kinds[v] || {};
    (m[it] = m[it] || []).push({ u: u, p: pr, w: (Number(r['每單位重量']) || 0) * (WGM[String(r['重量單位'] || '').trim()] || 0), sn: sn && sn !== it ? sn : '', b: brandOf_(sn, it) });
  });
  Object.keys(kinds).forEach(function (v) { Object.keys(kinds[v]).forEach(function (it) {
    const rows = kinds[v][it]; rows.forEach(function (x, i) { x.i = i; });
    const lastI = function (s) { return s.rows[s.rows.length - 1].i; };
    kinds[v][it] = specSplit_(rows).sort(function (a, b) { return lastI(b) - lastI(a); }).slice(0, 5).map(function (s) {
      const sn = s.rows.map(function (x) { return x.sn; }).filter(Boolean);
      return { sn: sn[sn.length - 1] || '', unit: s.u, price: s.p, w: s.w };
    });
  }); });
  return out;
}

/** 叫貨紀錄裡送貨日期在 f～t（'yyyy-MM-dd'）的 */
/**
 * 叫貨紀錄再加上「歷史叫貨紀錄」（訂貨網每週把送貨日期超過 30 天的搬過去）裡送貨日期在 since 以後的。
 * 要查的日期都還在叫貨紀錄裡就不讀歷史。
 */
function purRowsSince_(since) {
  const rows = readTable_(SHEET.purchase, ['送貨日期', '廠商', '食材名稱']).rows;
  let min = '';
  rows.forEach(function (r) { const d = purchaseDate_(r['送貨日期']); if (/^\d{4}-/.test(d) && (!min || d < min)) min = d; });
  if (since && min && since >= min) return rows;
  const sh = ss_().getSheetByName(SHEET.purchaseHist);
  if (!sh || sh.getLastRow() < 2) return rows;
  return rows.concat(readTable_(SHEET.purchaseHist, ['送貨日期']).rows.filter(function (r) { return !since || purchaseDate_(r['送貨日期']) >= since; }));
}
function purchaseRows_(f, t) {
  return purRowsSince_(f).map(function (r) {
    return {
      date: purchaseDate_(r['送貨日期']), group: String(r['送貨組別'] || '').trim(), vendor: String(r['廠商'] || '').trim(),
      className: String(r['上課班級'] || '').trim(), teacher: String(r['老師'] || '').trim(), name: String(r['食材名稱'] || '').trim(),
      qty: Number(r['叫貨量']) || 0, unit: String(r['叫貨單位'] || '').trim(), kind: String(r['類型'] || '訂單').trim(),
      need: Number(r['需求量']) || 0, needUnit: String(r['需求單位'] || '').trim(),
      note: String(r['備註'] || '').trim(), status: String(r['狀態'] || '').trim(),
    };
  }).filter(function (r) { return r.date >= f && r.date <= t && r.vendor && r.name; });
}

/** 一週（f＝星期一）的叫貨紀錄 → 一張張 ③ 叫貨單（b.list 是原始的叫貨紀錄） */
function weekBatches_(rows, f, checked, prices, recs) {
  const t = dateStr_(addDays_(parseDate_(f), 4));
  rows = rows.filter(function (r) { return r.date >= f && r.date <= t; });
  const drafts = {}, by = {};
  rows.forEach(function (r) {
    const sv = SITE_VENDORS[r.vendor];
    if (r.status === '草稿') { drafts[sv ? sv.base : r.vendor] = true; return; }
    // 🎓 生涯實作（送貨組別後面有「生涯」）：另外一張，不跟一般課混
    const k = sv ? sv.base + '|' + (/生涯$/.test(r.group) ? '生涯' : '') : r.vendor + '|' + r.group;
    (by[k] = by[k] || []).push(r);
  });
  const batches = Object.keys(by).sort().map(function (k) {
    const list = by[k], sv = SITE_VENDORS[list[0].vendor];
    const vendor = sv ? sv.base : list[0].vendor, group = sv ? (/生涯$/.test(list[0].group) ? '生涯' : '') : list[0].group;
    const id = checkId_(f, vendor, group), gb = group.replace(/生涯$/, '');
    const b = { id: id, vendor: vendor, group: group, career: /生涯$/.test(group), label: (/生涯$/.test(group) ? '🎓 生涯實作・' : '') + vendor + (gb ? '（送貨組別 ' + gb + '，星期' + gb.split('').join('、') + '）' : ''),
      perClass: PER_CLASS.test(vendor), lines: sv ? siteLines_(list) : batchLines_(list, vendor), check: checked[id] || null,
      prices: prices[vendor] || {}, list: list,
      // 扣貨全部扣掉（叫貨量 0）的：不用點、廠商不會送，另外列出來，免得以為沒送
      deducted: list.filter(function (r) { return r.kind === '訂單' && r.need > 0 && !(r.qty > 0); }).map(function (r) {
        return { date: r.date, cls: r.className || '（沒填班級）', teacher: r.teacher, name: r.name, need: fmtQty_(r.need) + ' ' + (r.needUnit || r.unit) };
      }).sort(function (a, c) { return (a.date + a.cls).localeCompare(c.date + c.cls, 'zh-Hant') || a.name.localeCompare(c.name, 'zh-Hant'); }) };
    // 驗收標成「停送」的（颱風假、停課）：整張停送就不用銷貨單；只停幾天的，填銷貨單時不算那幾項
    const stop = stoppedLines_(b);
    b.stopKeys = stop.keys; b.stopAll = stop.all; b.stopNote = stop.note;
    b.useDates = list.map(function (r) { return r.date; }).filter(function (d, i, a) { return d && a.indexOf(d) === i; }).sort();   // 卡片上寫「上課用哪幾天」
    b.totals = nameTotals_(stop.n ? list.filter(function (r) { return !stop.isStopped(r); }) : list);
    // 銷貨單（照片＋金額）：「銷貨單」分頁存的優先；舊資料是跟驗收一起存的
    const rec = recs && recs[id], c = b.check;
    b.slip = rec ? { rows: (c && c.slip ? c.slip.rows : null) || slipsFor_(id), total: rec.total, amount: rec.amount, photos: rec.photos, note: rec.note, time: rec.time, by: rec.by, noSlip: rec.noSlip, invs: rec.invs, code: rec.code }
      : c && ((c.slip && c.slip.rows.length) || c.photos.length) ? { rows: c.slip ? c.slip.rows : [], total: c.slip ? c.slip.total : '', amount: c.amount, photos: c.photos, note: '', time: c.time, by: '', legacy: true } : null;
    return b;
  });
  return { from: f, to: t, batches: batches, drafts: Object.keys(drafts).filter(function (v) { return !batches.some(function (b) { return b.vendor === v; }); }) };
}

/**
 * 驗收時標成「停送」的品項：對回叫貨單的行（同班同樣食材照順序一行對一行，跟畫面一樣）。
 * 回傳 { keys: { 行的 key: 原因 }, n, all: 整張都停送, note: 原因, isStopped(叫貨紀錄的一行) }
 */
function stoppedLines_(b) {
  const keys = {}, c = b.check, used = {};
  if (c) c.lines.forEach(function (l) {
    const x = b.lines.filter(function (y) { return y.cls === l.cls && y.name === l.name && !used[y.key]; })[0];
    if (!x) return;
    used[x.key] = true;
    if (l.status === '停送') keys[x.key] = l.note || '停送';
  });
  const ks = Object.keys(keys), n = ks.length;
  const sites = {};
  Object.keys(SITE_VENDORS).forEach(function (v) { sites[v] = SITE_VENDORS[v].site; });
  const seen = {};   // 照班級點的：key 的編法跟 batchLines_ 一樣（完全一樣的第 2 筆加 #2）
  const isStopped = function (r) {
    if (!n) return false;
    if (b.perClass) {
      if (r.kind === '合計' || !(r.qty > 0)) return false;
      const cls = r.kind === '補庫存' ? '補庫存' : r.className || '（沒填班級）';
      const base = r.date + '|' + cls + '|' + r.teacher + '|' + r.name + '|' + r.unit;
      const i = seen[base] = (seen[base] || 0) + 1;
      return keys[i > 1 ? base + '#' + i : base] !== undefined;
    }
    // 點總量的：那一樣整週停送
    const site = sites[r.vendor] || '';
    return b.lines.some(function (x) { return keys[x.key] !== undefined && x.name === r.name && (!x.cls || x.cls === site); });
  };
  return { keys: keys, n: n, all: !!(n && n === b.lines.length), note: n ? keys[ks[0]] : '', isStopped: isStopped };
}

/** 每樣食材這張叫貨單一共叫多少（同一樣有好幾種單位就不算）：{ 食材名稱: { qty, unit } }，給銷貨單金額「手動填」先帶數量 */
function nameTotals_(list) {
  const tot = {};
  const byVendor = {};
  list.forEach(function (r) { (byVendor[r.vendor] = byVendor[r.vendor] || []).push(r); });
  Object.keys(byVendor).forEach(function (v) {
    const rows = byVendor[v], ovr = {};
    rows.forEach(function (r) { if (r.kind === '合計') ovr[r.name] = r; });
    const add = function (n, qty, unit) {
      const cv = convertUnit_(qty, unit, v, n), t = tot[n];
      if (!t) tot[n] = { qty: cv.qty, unit: cv.unit };
      else if (t.unit === cv.unit) t.qty = Math.round((t.qty + cv.qty) * 100) / 100;
      else t.mixed = true;
    };
    rows.forEach(function (r) { if (r.kind !== '合計' && r.qty > 0 && !ovr[r.name]) add(r.name, r.qty, r.unit); });
    Object.keys(ovr).forEach(function (n) { if (ovr[n].qty > 0) add(n, ovr[n].qty, ovr[n].unit); });
  });
  Object.keys(tot).forEach(function (n) { if (tot[n].mixed) delete tot[n]; });
  return tot;
}

/** 單價表：{ 廠商: { 食材名稱: { price, unit, date } } }（同一樣有好幾種單位時取最新的） */
function readPrices_() {
  const out = {};
  if (!ss_().getSheetByName(SHEET.prices)) return out;
  readTable_(SHEET.prices, ['廠商', '食材名稱', '單價']).rows.forEach(function (r) {
    const v = String(r['廠商']).trim(), n = String(r['食材名稱']).trim(), pr = Number(r['單價']);
    if (!v || !n || !(pr > 0)) return;
    const d = purchaseDate_(r['更新日期']), m = out[v] = out[v] || {};
    const cv = parseQty_(r['換算']);
    if (!m[n] || d >= m[n].date) m[n] = { price: pr, unit: String(r['單位'] || '').trim(), date: d, conv: cv && cv.qty > 0 ? cv : null };
  });
  return out;
}

/** 送兩個地方的廠商：各地方分開算總量，班級欄放「送烘焙教室／送中餐教室」 */
function siteLines_(list) {
  const out = [];
  Object.keys(SITE_VENDORS).map(function (v) { return [v, SITE_VENDORS[v].site]; })
    .sort(function (a, b) { return a[1].localeCompare(b[1], 'zh-Hant'); }).forEach(function (p) {
      batchLines_(list.filter(function (r) { return r.vendor === p[0]; }), p[0]).forEach(function (x) {
        out.push(Object.assign({}, x, { key: p[1] + x.key, cls: p[1] }));
      });
    });
  return out;
}

/** 一張叫貨單要點的品項：A／B／D 照班級（各班明細），其他照品項總量（跟 ③ 叫貨單的合計一樣，含在 ③ 直接改過的合計） */
function batchLines_(list, vendor) {
  const live = list.filter(function (r) { return r.kind !== '合計' && r.qty > 0; });
  const ovr = {};
  list.forEach(function (r) { if (r.kind === '合計') ovr[r.name] = r; });
  if (PER_CLASS.test(vendor)) {
    const out = live.map(function (r) {
      const cls = r.kind === '補庫存' ? '補庫存' : r.className || '（沒填班級）';
      const show = vendorQty_(r.qty, r.unit, vendor, r.name);
      // 扣貨扣掉一部分（叫的比老師訂的少）：旁邊標出來，點貨的人才知道少的是用庫存
      const ded = r.kind === '訂單' && r.need > 0 && r.qty < r.need && r.unit === r.needUnit ? '扣貨扣掉 ' + fmtQty_(Math.round((r.need - r.qty) * 100) / 100) + ' ' + r.unit + '，老師訂 ' + fmtQty_(r.need) + ' ' + r.unit : '';
      return { key: r.date + '|' + cls + '|' + r.teacher + '|' + r.name + '|' + r.unit, cls: cls, teacher: r.kind === '補庫存' ? '' : r.teacher, date: r.date, name: r.name,
        expect: show, note: r.note, ded: ded, ovr: ovr[r.name] ? '合計改成 ' + (ovr[r.name].qty > 0 ? fmtQty_(ovr[r.name].qty) + ' ' + ovr[r.name].unit : '不叫') : '' };
    });
    // 被直接改成「不叫」的品項不用點
    // 同班同一樣食材不同天（或同一天叫兩次）要各點各的：key 帶日期、老師，完全一樣的再加 #2、#3
    const seen = {};
    out.forEach(function (x) { const n = seen[x.key] = (seen[x.key] || 0) + 1; if (n > 1) x.key += '#' + n; });
    return out.filter(function (x) { return !(ovr[x.name] && !(ovr[x.name].qty > 0)); })
      .sort(function (a, b) { return (a.date + a.cls).localeCompare(b.date + b.cls, 'zh-Hant') || a.name.localeCompare(b.name, 'zh-Hant'); });
  }
  const tot = {};
  live.forEach(function (r) {
    if (ovr[r.name]) return;
    const cv = convertUnit_(r.qty, r.unit, vendor, r.name), k = r.name + '|' + cv.unit;
    (tot[k] = tot[k] || { name: r.name, unit: cv.unit, qty: 0 }).qty += cv.qty;
  });
  Object.keys(ovr).forEach(function (n) {
    const o = ovr[n];
    if (!(o.qty > 0)) return;
    const cv = convertUnit_(o.qty, o.unit, vendor, n);
    tot[n + '|' + cv.unit] = { name: n, unit: cv.unit, qty: cv.qty };
  });
  return Object.keys(tot).map(function (k) {
    const t = tot[k];
    return { key: '|' + t.name + '|' + t.unit, cls: '', name: t.name, expect: fmtTotal_(t.qty, t.unit, t.name) };
  }).sort(function (a, b) { return a.name.localeCompare(b.name, 'zh-Hant'); });
}

function readChecks_(from) {
  const out = {};
  const sh = ss_().getSheetByName(SHEET.checks);
  if (!sh || sh.getLastRow() < 2) return out;
  const lines = linesById_(), slips = slipsById_();
  readTable_(SHEET.checks, ['驗收編號']).rows.forEach(function (r) {
    if (purchaseDate_(r['送貨日期（起）']) !== from) return;
    const id = String(r['驗收編號']).trim();
    out[id] = { time: fmtDateTime_(r['驗收時間']), items: Number(r['品項數']) || 0, issues: Number(r['問題數']) || 0,
      photos: String(r['銷貨單照片'] || '').split(/\n+/).filter(Boolean), note: String(r['備註'] || ''), lines: lines[id] || [],
      amount: Number(r['銷貨單金額']) || 0, signer: String(r['簽名人'] || ''), signature: String(r['驗收人簽名'] || ''), slip: slips[id] ? { rows: slips[id], total: r['銷貨單合計'] === '' || r['銷貨單合計'] === undefined ? '' : String(r['銷貨單合計']) } : null };
  });
  return out;
}

let SLIPS_MEMO_ = null;
function slipsFor_(id) { if (!SLIPS_MEMO_) SLIPS_MEMO_ = slipsById_(); return SLIPS_MEMO_[id] || []; }

function slipsById_() {
  const out = {};
  const sh = ss_().getSheetByName(SHEET.slip);
  if (!sh || sh.getLastRow() < 2) return out;
  readTable_(SHEET.slip, ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號']).trim();
    (out[id] = out[id] || []).push({ name: String(r['食材名稱'] || ''), slipName: String(r['銷貨單品名'] || ''), qty: String(r['數量'] === undefined ? '' : r['數量']),
      unit: String(r['單位'] || ''), price: String(r['單價'] === undefined ? '' : r['單價']), amount: String(r['金額'] === undefined ? '' : r['金額']),
      code: String(r['貨品編號'] || ''), sheet: Number(r['第幾張']) || 0, date: r['銷貨單日期'] instanceof Date ? dateStr_(r['銷貨單日期']) : String(r['銷貨單日期'] || '').replace(/^'/, ''),
      kind: String(r['類型'] || '').trim() === '器材' || isGearV_(r['廠商']) ? '器材' : '食材', pcs: r['件數'] === undefined || r['件數'] === '' ? '' : String(r['件數']), pcsUnit: String(r['件數單位'] || ''),
      pw: r['每單位重量'] === undefined || r['每單位重量'] === '' ? '' : String(r['每單位重量']), pwu: String(r['重量單位'] || ''),
      cls: String(r['上課班級'] || '').replace(/^'/, '').trim(), teacher: String(r['老師'] || '').trim(), ptotal: r['單子合計'] === undefined || r['單子合計'] === '' ? '' : String(r['單子合計']) });
  });
  return out;
}

function linesById_() {
  const out = {};
  const sh = ss_().getSheetByName(SHEET.lines);
  if (!sh || sh.getLastRow() < 2) return out;
  readTable_(SHEET.lines, ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號']).trim();
    (out[id] = out[id] || []).push({ cls: String(r['班級'] || ''), name: String(r['食材名稱'] || ''),
      got: String(r['實到'] || ''), status: String(r['狀態'] || ''), note: String(r['備註'] || ''), photos: photoList_(r['照片']) });
  });
  return out;
}

function checkId_(from, vendor, group) { return 'R' + from.replace(/-/g, '') + '-' + vendor + (group ? '-' + group : ''); }

// ---------------------------------------------------------------------
// 存驗收結果
// ---------------------------------------------------------------------

/** 經費編號清單（只有編號、課名、金額、類別），給銷貨單選 */
let FUND_CODES_ = null;
function fundCodes_() {
  if (FUND_CODES_) return FUND_CODES_;
  FUND_CODES_ = !ss_().getSheetByName('經費編號') ? [] : readTable_('經費編號', ['編號']).rows.filter(function (r) { return String(r['編號']).trim(); }).map(function (r) {
    return { code: String(r['編號']).trim().toUpperCase(), name: String(r['實習課程名稱'] || r['名稱'] || '').trim(), amount: Number(r['金額']) || 0, cat: hxCat_(r['類別']), group: String(r['組別'] || '').trim() };
  });
  return FUND_CODES_;
}
/** 以前寫在銷貨單備註裡的經費編號（例如「C30051 餅乾製作實務」）：備註裡有經費編號表上的編號就拿來用 */
function codeInNote_(note) {
  const m = String(note || '').toUpperCase().match(/[A-Z]\d{5}/g);
  if (!m) return '';
  const all = fundCodes_().map(function (c) { return c.code; });
  return m.filter(function (c) { return all.indexOf(c) >= 0; })[0] || '';
}

/** 銷貨單紀錄的發票（號碼、日期、金額各一欄，好幾張用換行分開）→ [{ no, date, amount }] */
function slipInvs_(r) {
  const sp = function (v) { return v instanceof Date ? [dateStr_(v)] : String(v == null ? '' : v).replace(/^'/, '').split(/\n/).map(function (x) { return x.replace(/^'/, '').trim(); }); };
  const nos = sp(r['發票號碼']), ds = sp(r['發票日期']), as = sp(r['發票金額']), cs = sp(r['發票經費編號']), ps = sp(r['發票照片']), out = [];
  for (let i = 0; i < Math.max(nos.length, ds.length, ps.length); i++) {
    const no = nos[i] || '', d = ds[i] || '', a = as[i] === undefined || as[i] === '' ? '' : Number(as[i]), ph = String(ps[i] || '').split(/\s+/).filter(Boolean);
    if (no || d || ph.length) out.push({ no: no, date: d, amount: a === '' || isNaN(a) ? '' : a, code: cs[i] || '', photos: ph });
  }
  return out;
}

/** 銷貨單紀錄：{ 驗收編號: { photos, amount, total, note, time, by } } */
function readSlipRecs_() {
  const out = {};
  if (!ss_().getSheetByName(SLIP_REC)) return out;
  readTable_(SLIP_REC, ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號']).trim();
    if (id) out[id] = { id: id, date: purchaseDate_(r['送貨日期（起）']), vendor: String(r['廠商'] || '').trim(), group: String(r['送貨組別'] || '').trim(),
      photos: String(r['銷貨單照片'] || '').split(/\n+/).filter(Boolean), amount: Number(r['銷貨單金額']) || 0,
      total: r['銷貨單合計'] === '' || r['銷貨單合計'] === undefined ? '' : String(r['銷貨單合計']), note: String(r['備註'] || ''), time: fmtDateTime_(r['更新時間']), by: String(r['更新人'] || ''), noSlip: String(r['沒有銷貨單'] || '').trim(),
      invs: slipInvs_(r), code: String(r['經費編號'] || '').trim() || codeInNote_(r['備註']) };
  });
  return out;
}

/**
 * 「💰 銷貨單」分頁：存銷貨單照片和金額（跟驗收點貨分開，還沒驗收也可以先存）。
 * p = { from, vendor, group, photos: [url], note, slip: { total, rows: [{ name, slipName, qty, unit, price, amount, code, noPrice }] } }
 */
function saveSlip_(p) {
  // 臨時銷貨單（不在叫貨單裡）：編號 S 開頭，日期是送貨那天
  const extra = !!p.extra, vendor = clean_(p.vendor, 30), group = extra ? '' : clean_(p.group, 10);
  const from = dateStr_(parseDate_(extra ? p.date : p.from));
  if (!vendor) throw new Error('請填廠商（不在系統裡的商店也可以直接打名字）。');
  if (!from) throw new Error(extra ? '請選送貨日期。' : '資料不完整，請重新整理。');
  const id = extra ? (/^S\d{8}-/.test(String(p.id || '')) ? clean_(p.id, 60) : 'S' + from.replace(/-/g, '') + '-' + vendor + '-' + Utilities.formatDate(new Date(), tz_(), 'HHmmss')) : checkId_(from, vendor, group);
  const photos = (p.photos || []).filter(function (u) { return /^https:\/\/(drive|docs)\.google\.com\//.test(String(u)); }).slice(0, 30);
  const slip = (p.slip && p.slip.rows || []).map(function (x) {
    const q4 = num_(x.qty) === '' ? '' : Math.round(Number(String(x.qty).replace(/[,，\s]/g, '')) * 10000) / 10000;   // 斤兩換成斤會有 4 位小數（3 兩＝0.1875 斤）
    return { name: clean_(x.name, 40), slipName: clean_(x.slipName, 60), qty: q4, unit: clean_(x.unit, 10), price: num_(x.price), amount: amt0_(x.amount),
      code: normCode_(clean_(x.code, 20)), noPrice: !!x.noPrice, sheet: Number(x.sheet) || '', date: parseDate_(x.date) ? dateStr_(parseDate_(x.date)) : '', kind: x.kind === '器材' || isGearV_(vendor) ? '器材' : '食材',
      pcs: num_(x.pcs), pcsUnit: clean_(x.pcsUnit, 10), pw: num_(x.pw), pwu: clean_(x.pwu, 10),
      cls: clean_(x.cls, 20), teacher: clean_(x.teacher, 20), ptotal: num_(x.ptotal) };
  }).filter(function (x) { return (x.name || x.slipName) && (x.qty !== '' || x.price !== '' || x.amount !== ''); });
  const sum = Math.round(slip.reduce(function (a, x) { return a + (Number(x.amount) || 0); }, 0) * 100) / 100;
  const noSlip = clean_(p.noSlip, 50);
  // 這張銷貨單的發票（可以好幾張；核銷時自動帶入）
  const invs = (p.invs || (p.invNo || p.invDate ? [{ no: p.invNo, date: p.invDate }] : [])).slice(0, 10).map(function (x) {
    const a = num_(x.amount);
    return { no: clean_(x.no, 30).toUpperCase(), date: parseDate_(x.date) ? dateStr_(parseDate_(x.date)) : '', amount: a, code: normCode_(clean_(x.code, 20)),
      photos: (x.photos || []).filter(function (u) { return /^https:\/\/(drive|docs)\.google\.com\//.test(String(u)); }).slice(0, 10) };
  }).filter(function (x) { return x.no || x.date || x.photos.length; });   // 這次沒有銷貨單（颱風假、停課）：不填金額
  if (noSlip) slip.length = 0;
  const total = p.slip && !noSlip ? num_(p.slip.total) : '';
  ensureSheet_(SLIP_REC, SLIP_REC_HEADERS);
  ensureSheet_(SHEET.slip, SLIP_HEADERS);
  const lock = waitLock_();
  try {
    const rt = readTable_(SLIP_REC, ['驗收編號']);
    // 有人（或另一台）在你打開之後已經存過這張：先擋下來，免得蓋掉別人的（p.force＝確定要蓋）
    if (!p.force && p.baseTime !== undefined) {
      const ex = rt.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; })[0];
      const exTime = ex ? fmtDateTime_(ex['更新時間']) : '';
      if (exTime && exTime !== String(p.baseTime || '')) throw new Error('CONFLICT:這張銷貨單在你打開之後，' + (String(ex['更新人'] || '') || '別人') + ' 在 ' + exTime + ' 已經存過了。');
    }
    const old = rt.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
    var savedAt = new Date();
    try { dropDraft_('S:' + id); } catch (e) {}   // 打到一半的暫存（跨裝置的）用不到了
    if (old.length) deleteRows_(rt.sheet, old.map(function (r) { return r._row; }));
    appendRows_(SLIP_REC, [{ '驗收編號': id, '送貨日期（起）': from, '廠商': vendor, '送貨組別': group, '銷貨單照片': photos.join('\n'),
      '銷貨單金額': slip.length ? sum : total !== '' ? Number(total) : '', '銷貨單合計': total, '備註': clean_(p.note, 200), '更新時間': savedAt, '更新人': CURRENT_USER_ || '', '沒有銷貨單': noSlip,
      '發票號碼': invs.length ? "'" + invs.map(function (x) { return x.no; }).join('\n') : '', '發票日期': invs.length ? "'" + invs.map(function (x) { return x.date; }).join('\n') : '',
      '發票金額': invs.some(function (x) { return x.amount !== ''; }) ? "'" + invs.map(function (x) { return x.amount; }).join('\n') : '',
      '經費編號': clean_(p.code, 20).toUpperCase(), '發票經費編號': invs.some(function (x) { return x.code; }) ? "'" + invs.map(function (x) { return x.code; }).join('\n') : '',
      '發票照片': invs.some(function (x) { return x.photos.length; }) ? invs.map(function (x) { return x.photos.join(' '); }).join('\n') : '' }]);
    const st = readTable_(SHEET.slip, ['驗收編號']);
    const oldSlip = st.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
    if (oldSlip.length) deleteRows_(st.sheet, oldSlip.map(function (r) { return r._row; }));
    if (slip.length) {
      appendRows_(SHEET.slip, slip.map(function (x) {
        return { '驗收編號': id, '送貨日期（起）': from, '廠商': vendor, '食材名稱': x.name, '銷貨單品名': x.slipName, '數量': x.qty, '單位': x.unit, '單價': x.price, '金額': x.amount, '貨品編號': x.code,
          '第幾張': x.sheet, '銷貨單日期': x.date ? "'" + x.date : '', '類型': x.kind, '件數': x.pcs, '件數單位': x.pcs !== '' ? x.pcsUnit : '', '每單位重量': x.pw, '重量單位': x.pw !== '' ? x.pwu : '',
          '上課班級': x.cls ? "'" + x.cls : '', '老師': x.teacher, '單子合計': x.ptotal };
      }));
      savePrices_(vendor, from, id, slip);
    }
  } finally {
    lock.releaseLock();
  }
  return { id: id, amount: slip.length ? sum : total !== '' ? Number(total) : '', rows: slip.length, photos: photos.length, noSlip: noSlip, time: fmtDateTime_(savedAt) };   // 只填合計：金額＝合計
}

/**
 * 銷貨單月合計：ym＝'yyyy-MM'。每一行照「銷貨單日期」算在哪一週、哪個月；沒填日期的（只填合計、舊資料）照那張叫貨單第一天送貨的日期。
 * 回傳 { ym, weeks: [{ from, to, total, food, gear, byVendor }], vendors, byVendor, food, gear, total, missing: [還沒填金額的叫貨單] }
 */
function slipMonth_(ym) {
  const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) throw new Error('月份不正確。');
  const start = new Date(Number(m[1]), Number(m[2]) - 1, 1), end = new Date(Number(m[1]), Number(m[2]), 0);
  const ms = dateStr_(start), me = dateStr_(end), first = mondayOf_(start);
  const rows = purchaseRows_(dateStr_(first), dateStr_(addDays_(end, 6))), recs = readSlipRecs_(), prices = readPrices_();
  const weeks = {}, vendors = {}, missing = [], stopped = [];
  for (let d = first; d <= end; d = addDays_(d, 7)) { const k = dateStr_(d); weeks[k] = { from: k, to: dateStr_(addDays_(d, 4)), total: 0, food: 0, gear: 0, byVendor: {} }; }   // 每一週都列（沒有也顯示 $0）
  const add = function (d, vendor, kind, amt) {
    if (!d || d < ms || d > me || !amt) return;
    const wk = dateStr_(mondayOf_(parseDate_(d)));
    const w = weeks[wk] = weeks[wk] || { from: wk, to: dateStr_(addDays_(parseDate_(wk), 4)), total: 0, food: 0, gear: 0, byVendor: {} };
    w.total = round2_(w.total + amt); w[kind === '器材' ? 'gear' : 'food'] = round2_(w[kind === '器材' ? 'gear' : 'food'] + amt);
    w.byVendor[vendor] = round2_((w.byVendor[vendor] || 0) + amt); vendors[vendor] = true;
  };
  const addSlip = function (id, vendor, firstDate, rec) {
    const rs = slipsFor_(id);
    if (rs.length) rs.forEach(function (r) { add(r.date || firstDate, vendor, r.kind, Number(r.amount) || 0); });
    else if (rec && rec.amount) add(firstDate, vendor, isGearV_(vendor) ? '器材' : '食材', rec.amount);   // 只填合計
  };
  for (let d = first; d <= end; d = addDays_(d, 7)) {
    const f = dateStr_(d), wk = weekBatches_(rows, f, readChecks_(f), prices, recs);
    wk.batches.forEach(function (b) {
      const dates = b.list.map(function (r) { return r.date; }).sort(), d0 = dates[0];
      if (!dates.some(function (x) { return x >= ms && x <= me; })) return;
      if (b.slip && b.slip.amount > 0) addSlip(b.id, b.vendor, d0, b.slip);
      else if ((b.slip && b.slip.noSlip) || b.stopAll) stopped.push({ id: b.id, vendor: b.vendor, label: b.label, date: d0, note: (b.slip && b.slip.noSlip) || b.stopNote });
      else missing.push({ id: b.id, vendor: b.vendor, label: b.label, date: d0 });
    });
  }
  extraSlips_(recs, ms, me).forEach(function (x) { addSlip(x.id, x.vendor, x.date, x.slip); });
  const list = Object.keys(weeks).sort().map(function (k) { return weeks[k]; });
  const byVendor = {};
  list.forEach(function (w) { Object.keys(w.byVendor).forEach(function (v) { byVendor[v] = round2_((byVendor[v] || 0) + w.byVendor[v]); }); });
  const sum = function (k) { return round2_(list.reduce(function (n, w) { return n + w[k]; }, 0)); };
  return { ym: ym, weeks: list, vendors: Object.keys(vendors).sort(), byVendor: byVendor, food: sum('food'), gear: sum('gear'), total: sum('total'), missing: missing, stopped: stopped };
}

/**
 * 銷貨單填錯週（例如 11/2 的單填到 11/9 那張叫貨單）：整份搬到另一張叫貨單或變成臨時銷貨單。
 * t = { from（那週星期一）, vendor, group }，或 { extra: true, vendor, date }。照片、品項、發票、經費編號、備註一起搬。
 * 銷貨單上每一張的日期不在新的那週的，改成 t.date（沒給就用那週第一天）。已經拿去核銷的不能搬。
 */
function moveSlip_(fromId, t) {
  fromId = clean_(fromId, 60); t = t || {};
  const recs = readSlipRecs_(), rec = recs[fromId];
  if (!rec) throw new Error('這張還沒存過銷貨單，不用搬。');
  const used = hxReadInvoices_().filter(function (inv) { return inv.checks.some(function (c) { return String(c).split('@')[0] === fromId; }); })[0];
  if (used) throw new Error('這張已經拿去核銷了（發票 ' + (used.no || used.id) + '），請先到核銷把它取消勾選再搬。');
  let toId, from, vendor, group, d0, d1;
  if (t.extra) {
    vendor = clean_(t.vendor || rec.vendor, 30); from = parseDate_(t.date) ? dateStr_(parseDate_(t.date)) : '';
    if (!from) throw new Error('請選日期。');
    toId = 'S' + from.replace(/-/g, '') + '-' + vendor + '-' + Utilities.formatDate(new Date(), tz_(), 'HHmmss'); group = ''; d0 = d1 = from;
  } else {
    from = parseDate_(t.from) ? dateStr_(mondayOf_(parseDate_(t.from))) : ''; vendor = clean_(t.vendor, 30); group = clean_(t.group, 10);
    if (!from || !vendor) throw new Error('請選要搬到哪一張叫貨單。');
    toId = checkId_(from, vendor, group); d0 = from; d1 = dateStr_(addDays_(parseDate_(from), 4));
  }
  if (toId === fromId) throw new Error('就是同一張，不用搬。');
  const to = recs[toId];
  if (to && (to.amount || to.photos.length || slipsFor_(toId).length || to.invs.length)) throw new Error('要搬過去的那張已經有銷貨單了（$' + to.amount + '），請先清掉那張再搬。');
  const newDate = parseDate_(t.date) ? dateStr_(parseDate_(t.date)) : d0;
  const lock = waitLock_();
  let fixed = 0;
  try {
    const rt = readTable_(SLIP_REC, ['驗收編號']);
    const mine = rt.rows.filter(function (r) { return String(r['驗收編號']).trim() === fromId; });
    const empty = rt.rows.filter(function (r) { return String(r['驗收編號']).trim() === toId; }).map(function (r) { return r._row; });
    mine.forEach(function (r) {
      setCell_(rt, r._row, '驗收編號', toId); setCell_(rt, r._row, '送貨日期（起）', from); setCell_(rt, r._row, '廠商', vendor); setCell_(rt, r._row, '送貨組別', group);
      setCell_(rt, r._row, '更新時間', new Date()); setCell_(rt, r._row, '更新人', CURRENT_USER_ || '');
      if (rt.cols['備註'] !== undefined) setCell_(rt, r._row, '備註', (String(r['備註'] || '') + '（從 ' + fromId + ' 搬過來）').slice(0, 200));
    });
    if (ss_().getSheetByName(SHEET.slip)) {
      const st = readTable_(SHEET.slip, ['驗收編號']);
      st.rows.filter(function (r) { return String(r['驗收編號']).trim() === fromId; }).forEach(function (r) {
        setCell_(st, r._row, '驗收編號', toId); setCell_(st, r._row, '送貨日期（起）', from); setCell_(st, r._row, '廠商', vendor); if (st.cols['類型'] !== undefined && isGearV_(vendor)) setCell_(st, r._row, '類型', '器材');
        const sd = r['銷貨單日期'] instanceof Date ? dateStr_(r['銷貨單日期']) : String(r['銷貨單日期'] || '').replace(/^'/, '');
        if (st.cols['銷貨單日期'] !== undefined && (!sd || sd < d0 || sd > d1)) { setCell_(st, r._row, '銷貨單日期', "'" + newDate); fixed++; }
      });
    }
    if (empty.length) deleteRows_(rt.sheet, empty);   // 那張原本只有空白紀錄（例如按過「這次沒有銷貨單」又改回）
    SLIPS_MEMO_ = null;
  } finally {
    lock.releaseLock();
  }
  return { id: toId, from: from, vendor: vendor, group: group, fixed: fixed };
}

/** 刪掉一張臨時銷貨單（叫貨單上的不能刪，只能清空） */
function deleteSlip_(id) {
  id = clean_(id, 60);
  if (!/^S\d{8}-/.test(id)) throw new Error('只有「臨時銷貨單」可以刪除。');
  const lock = waitLock_();
  try {
    [SLIP_REC, SHEET.slip].forEach(function (n) {
      if (!ss_().getSheetByName(n)) return;
      const t = readTable_(n, ['驗收編號']);
      deleteRows_(t.sheet, t.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; }).map(function (r) { return r._row; }));
    });
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** 臨時銷貨單（S 開頭），送貨日期在 f～t：[{ id, vendor, date, slip }] */
function extraSlips_(recs, f, t, vendor) {
  return Object.keys(recs).filter(function (id) { const r = recs[id]; return /^S\d{8}-/.test(id) && r.date >= f && r.date <= t && (!vendor || r.vendor === vendor); })
    .map(function (id) { const r = recs[id]; return { id: id, vendor: r.vendor, date: r.date, slip: { rows: slipsFor_(id), total: r.total, amount: r.amount, photos: r.photos, note: r.note, time: r.time, by: r.by, invs: r.invs, code: r.code } }; })
    .sort(function (a, b) { return a.date.localeCompare(b.date) || a.vendor.localeCompare(b.vendor, 'zh-Hant'); });
}

/**
 * p = { from, to, vendor, group, note, photos: [url], items: [{ cls, name, expect, got, status, note }],
 *       slip: { total, rows: [{ name（食材名稱，空白＝叫貨單沒有的）, slipName, qty, unit, price, amount }] }（選填，銷貨單金額） }
 * status：到齊／少送／沒送／送錯／多送。同一張叫貨單重新驗收會蓋掉上次的（已經處理過的問題保留處理狀態）。
 */
function saveCheck_(p) {
  const from = dateStr_(parseDate_(p.from)), to = dateStr_(parseDate_(p.to));
  const vendor = clean_(p.vendor, 30), group = clean_(p.group, 10);
  if (!from || !vendor) throw new Error('資料不完整，請重新整理。');
  const items = (p.items || []).map(function (x) {
    const st = CHECK_STATUS.indexOf(x.status) >= 0 ? x.status : '';
    if (!st) throw new Error('「' + x.name + '」還沒點：請按 ✓ 或標記少送、沒送、送錯。');
    if ((st === '少送' || st === '多送') && !String(x.got || '').trim()) throw new Error('「' + x.name + '」' + st + '，請填實際送來多少。');
    if (st === '其他' && !String(x.note || '').trim()) throw new Error('「' + x.name + '」選了「其他」，請在備註寫是什麼狀況。');
    const got = st === '到齊' ? clean_(x.expect, 30) : st === '沒送' || st === '缺貨' || st === '停送' ? '0'
      : st === '品質不好' || st === '其他' ? clean_(x.got, 30) || clean_(x.expect, 30) : clean_(x.got, 30);
    return { cls: clean_(x.cls, 30), name: clean_(x.name, 40), expect: clean_(x.expect, 30), got: got, status: st, note: clean_(x.note, 100),
      photos: (x.photos || []).filter(function (u) { return /^https:\/\/(drive|docs)\.google\.com\//.test(String(u)); }).slice(0, 6) };
  });
  const id = checkId_(from, vendor, group);
  const issues = items.filter(function (x) { return x.status !== '到齊' && x.status !== '停送'; });
  const allStopped = items.length && items.every(function (x) { return x.status === '停送'; });
  // 驗收人簽名：新簽的存成圖片放雲端硬碟；沒重簽就沿用上次的
  const signer = p.auto ? AUTO_RCV_SIGNER : clean_(p.signer, 20);
  let sigUrl = /^https:\/\/(drive|docs)\.google\.com\//.test(String(p.signatureUrl || '')) ? String(p.signatureUrl) : '';
  if (p.signature) sigUrl = saveImage_(p.signature, 'image/png', from, vendor, '驗收簽名' + (signer ? ' ' + signer : ''), 'png').url;
  if (!sigUrl && !allStopped && !p.auto) throw new Error('請在「驗收人簽名」簽名。');   // 🤖 自動驗收不用簽   // 整張停送（沒有貨）不用簽
  const slip = (p.slip && p.slip.rows || []).map(function (x) {
    return { name: clean_(x.name, 40), slipName: clean_(x.slipName, 60), qty: num_(x.qty), unit: clean_(x.unit, 10), price: num_(x.price), amount: amt0_(x.amount),
      code: normCode_(clean_(x.code, 20)), noPrice: !!x.noPrice };   // noPrice：這一行含別的品項（廠商開在一起），單價不準，不進單價表
  }).filter(function (x) { return (x.name || x.slipName) && (x.qty !== '' || x.price !== '' || x.amount !== ''); });
  const slipSum = slip.reduce(function (a, x) { return a + (Number(x.amount) || 0); }, 0);
  const slipTotal = p.slip ? num_(p.slip.total) : '';
  const withSlip = p.slip !== undefined || p.photos !== undefined;   // 新版：銷貨單金額、照片在「銷貨單」分頁另外存，驗收不動它們
  const lock = waitLock_();
  try {
    ensureSheet_(SHEET.checks, CHECK_HEADERS);
    ensureSheet_(SHEET.lines, LINE_HEADERS);
    ensureSheet_(SHEET.slip, SLIP_HEADERS);
    // 上次驗收過的問題，處理狀態保留
    const keep = {};
    const lt = readTable_(SHEET.lines, ['驗收編號']);
    const oldLines = lt.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
    oldLines.forEach(function (r) {
      keep[String(r['班級']) + '|' + String(r['食材名稱'])] = { st: r['處理狀態'], t: r['處理時間'], n: r['處理備註'] };
    });
    if (oldLines.length) deleteRows_(lt.sheet, oldLines.map(function (r) { return r._row; }));
    const ct = readTable_(SHEET.checks, ['驗收編號']);
    const oldChecks = ct.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
    const old = oldChecks[0] || {};
    if (oldChecks.length) deleteRows_(ct.sheet, oldChecks.map(function (r) { return r._row; }));
    appendRows_(SHEET.checks, [{ '驗收編號': id, '送貨日期（起）': from, '送貨日期（迄）': to, '廠商': vendor, '送貨組別': group,
      '驗收時間': new Date(), '品項數': items.length, '問題數': issues.length, '銷貨單照片': withSlip ? (p.photos || []).join('\n') : old['銷貨單照片'] || '',
      '備註': clean_(p.note, 200), '驗收人': CURRENT_USER_ || Session.getActiveUser().getEmail() || '',
      '銷貨單金額': withSlip ? (slip.length ? Math.round(slipSum * 100) / 100 : '') : old['銷貨單金額'] === undefined ? '' : old['銷貨單金額'],
      '銷貨單合計': withSlip ? slipTotal : old['銷貨單合計'] === undefined ? '' : old['銷貨單合計'], '簽名人': signer, '驗收人簽名': sigUrl }]);
    dropDraft_(id);
    if (withSlip) {
    const st = readTable_(SHEET.slip, ['驗收編號']);
    const oldSlip = st.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
    if (oldSlip.length) deleteRows_(st.sheet, oldSlip.map(function (r) { return r._row; }));
    if (slip.length) {
      appendRows_(SHEET.slip, slip.map(function (x) {
        return { '驗收編號': id, '送貨日期（起）': from, '廠商': vendor, '食材名稱': x.name, '銷貨單品名': x.slipName, '數量': x.qty, '單位': x.unit, '單價': x.price, '金額': x.amount,
          '貨品編號': x.code };
      }));
      savePrices_(vendor, from, id, slip);
    }
    }
    appendRows_(SHEET.lines, items.map(function (x) {
      const k = keep[x.cls + '|' + x.name];
      const issue = x.status !== '到齊';
      return { '驗收編號': id, '廠商': vendor, '送貨組別': group, '班級': x.cls, '食材名稱': x.name, '應到': x.expect,
        '實到': x.got, '狀態': x.status, '備註': x.note, '照片': x.photos.join('\n'),
        '處理狀態': issue ? (k && k.st && k.st !== '' ? k.st : '待處理') : '', '處理時間': issue && k ? k.t || '' : '', '處理備註': issue && k ? k.n || '' : '' };
    }));
    // 少送、沒送、缺貨：另記一筆扣除比例，老師料單與成本跟著扣（補送不加回；重存這張驗收會蓋掉）
    ensureSheet_(CUT_SHEET, CUT_HEADERS);
    const cutT = readTable_(CUT_SHEET, ['驗收編號']);
    const oldCut = cutT.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
    if (oldCut.length) deleteRows_(cutT.sheet, oldCut.map(function (r) { return r._row; }));
    const cutRows = items.filter(function (x) { return x.status === '少送' || x.status === '沒送' || x.status === '缺貨'; }).map(function (x) {
      return { '驗收編號': id, '送貨日期（起）': from, '送貨日期（迄）': to, '廠商': vendor, '班級': x.cls, '食材名稱': x.name, '應到': x.expect, '實到': x.got, '狀態': x.status, '扣除比例': cutRatio_(x), '更新時間': new Date() };
    });
    if (cutRows.length) appendRows_(CUT_SHEET, cutRows);
  } finally {
    lock.releaseLock();
  }
  let mail = '';
  if (issues.length) {
    try {
      const mailTo = Session.getEffectiveUser().getEmail();
      if (mailTo) {
        MailApp.sendEmail({ to: mailTo, subject: '【進貨驗收】' + vendor + ' 有 ' + issues.length + ' 項問題（' + rangeText_(from, to) + '）',
          htmlBody: '<p>' + escHtml_(vendor + (group ? ' 送貨組別 ' + group : '') + '，' + rangeText_(from, to) + (signer ? '（驗收人：' + signer + '）' : '')) + '：</p><ul>' +
            issues.map(function (x) { return '<li>' + escHtml_((x.cls ? x.cls + ' ' : '') + x.name + '：' + issueText_(x)) + '</li>'; }).join('') + '</ul>' +
            '<p>到進貨驗收網站的「問題追蹤」複製給廠商的文字、記錄處理結果。</p>' });
        mail = '已寄 Email 提醒。';
      }
    } catch (e) { mail = 'Email 寄送失敗：' + e.message; }
  }
  return { id: id, items: items.length, issues: issues.length, mail: mail, amount: slip.length ? Math.round(slipSum * 100) / 100 : 0 };
}

/** 實到只打數字的：補上應到的單位（應到 1 斤、實到 0.5 → 0.5 斤） */
function gotText_(got, expect) {
  const g = String(got === undefined || got === null ? '' : got).trim(), m = String(expect || '').trim().match(/^[\d.\/\s]+([^\d\s.\/]+)$/);
  return /^\d+(\.\d+)?$/.test(g) && m ? g + ' ' + m[1] : g;
}
function issueText_(x) {
  if (x.status === '沒送') return '沒送（應到 ' + x.expect + '）' + (x.note ? '，' + x.note : '');
  if (x.status === '送錯') return '送錯（應到 ' + x.expect + '）' + (x.note ? '，' + x.note : '');
  if (x.status === '缺貨') return '廠商缺貨（應到 ' + x.expect + '）' + (x.note ? '，' + x.note : '');
  if (x.status === '其他') return '其他：' + x.note + (x.got !== x.expect ? '（實到 ' + gotText_(x.got, x.expect) + '）' : '');
  if (x.status === '品質不好') return '品質不好（' + gotText_(x.got, x.expect) + '）' + (x.note ? '，' + x.note : '') + (x.photos && x.photos.length ? '（有拍照）' : '');
  return x.status + '：應到 ' + x.expect + '，實到 ' + gotText_(x.got, x.expect) + (x.note ? '，' + x.note : '');
}

// ---------------------------------------------------------------------
// 銷貨單照片
// ---------------------------------------------------------------------

/** data：base64（不含 data: 開頭），回傳 { url, name } */
function uploadPhoto_(data, mime, from, vendor, what) {
  if (!data) throw new Error('沒有照片。');
  return saveImage_(data, mime || 'image/jpeg', from, vendor, clean_(what, 40) || '銷貨單', 'jpg');
}

/** 照片轉正：網頁轉好的圖蓋回雲端硬碟同一個檔案（網址不變；Drive 會留舊版本 30 天） */
function rotatePhoto_(url, data) {
  const id = fileIdOf_(url);
  if (!id || !data) throw new Error('照片連結不正確。');
  let f;
  try { f = DriveApp.getFileById(id); } catch (e) { throw new Error('找不到這張照片（可能被刪掉了）。'); }
  if (!inPhotoFolder_(f)) throw new Error('這不是驗收系統的照片。');
  const bytes = Utilities.base64Decode(String(data).replace(/^data:[^,]*,/, ''));
  if (bytes.length < 2000) throw new Error('照片內容不正確。');
  const r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files/' + id + '?uploadType=media&supportsAllDrives=true', {
    method: 'patch', contentType: 'image/jpeg', payload: bytes, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
  if (r.getResponseCode() !== 200) { console.error('rotatePhoto_ ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 300)); throw new Error('存不進雲端硬碟（' + r.getResponseCode() + '），請再試一次。'); }
  CacheService.getScriptCache().remove('phs:' + id);
  return true;
}

function photoList_(v) { return String(v || '').split(/\n+/).filter(Boolean); }

/** 圖片存到雲端硬碟「進貨銷貨單」資料夾的那週子資料夾 */
function saveImage_(data, mime, from, vendor, what, ext) {
  const week = dateStr_(parseDate_(from) || today_());
  const sub = weekFolder_(week);
  const name = week + ' ' + clean_(vendor, 30) + ' ' + what + ' ' + Utilities.formatDate(new Date(), tz_(), 'HHmmss') + '.' + ext;
  const blob = Utilities.newBlob(Utilities.base64Decode(String(data).replace(/^data:[^,]*,/, '')), mime, name);
  const f = sub.createFile(blob);
  return { url: f.getUrl(), name: name, id: f.getId() };
}

/** 那週的照片資料夾：記住資料夾編號，不用每張照片都在整個雲端硬碟找一次（找資料夾很慢） */
function weekFolder_(week) {
  const cache = CacheService.getScriptCache(), key = 'phfolder:' + week;
  const id = cache.get(key);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const props = PropertiesService.getScriptProperties();
  let root = null;
  const rid = props.getProperty('PHOTO_ROOT_ID');
  if (rid) { try { root = DriveApp.getFolderById(rid); if (root.isTrashed()) root = null; } catch (e) { root = null; } }
  if (!root) { root = folderNamed_(PHOTO_FOLDER_NAME, null); props.setProperty('PHOTO_ROOT_ID', root.getId()); }
  const sub = folderNamed_(week + ' 那週', root);
  cache.put(key, sub.getId(), 6 * 3600);
  return sub;
}

/**
 * 在驗收系統裡看照片（其他管理者不用 Google 帳號）：只讀「進貨銷貨單」資料夾裡的照片。
 * small＝縮圖（月結的照片明細用），否則原圖（上傳時已經縮到長邊 1600）。回傳 data URL。
 */
function getPhoto_(url, small) {
  const id = fileIdOf_(url) || (/^[\w-]{20,}$/.test(String(url || '')) ? String(url) : '');
  if (!id) throw new Error('照片連結不正確。');
  const cache = CacheService.getScriptCache(), ck = 'ph' + (small ? 's:' : ':') + id, hit = small ? cache.get(ck) : null;
  if (hit) return hit;
  let f;
  try { f = DriveApp.getFileById(id); } catch (e) { throw new Error('找不到這張照片（可能被刪掉了）。'); }
  if (!inPhotoFolder_(f)) throw new Error('這不是驗收系統的照片。');
  let blob = small ? (f.getThumbnail ? f.getThumbnail() : null) : null;
  if (!blob) blob = f.getBlob();
  if (blob.getBytes().length > 4 * 1024 * 1024) throw new Error('照片太大，請到雲端硬碟看。');
  const out = 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes());
  if (small && out.length < 90000) { try { cache.put(ck, out, 6 * 3600); } catch (e) {} }
  return out;
}
/** 這個檔案是不是在「進貨銷貨單」資料夾（或它的每週子資料夾）裡 */
function inPhotoFolder_(f) {
  const props = PropertiesService.getScriptProperties();
  let rid = props.getProperty('PHOTO_ROOT_ID');
  if (!rid) { const it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME); if (it.hasNext()) { rid = it.next().getId(); props.setProperty('PHOTO_ROOT_ID', rid); } }
  if (!rid) return false;
  const ps = f.getParents();
  while (ps.hasNext()) {
    const p = ps.next();
    if (p.getId() === rid) return true;
    const pp = p.getParents();
    while (pp.hasNext()) if (pp.next().getId() === rid) return true;
  }
  return false;
}

function folderNamed_(name, parent) {
  const it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : (parent ? parent.createFolder(name) : DriveApp.createFolder(name));
}

// ---------------------------------------------------------------------
// 第 2 階段：讀銷貨單（Google 雲端硬碟內建的文字辨識，免費）→ 品名、數量、單價、金額
// ---------------------------------------------------------------------

/**
 * photos：這次拍的銷貨單照片網址；names：這張叫貨單的食材名稱。
 * 回傳 { text, rows: { 食材名稱: { slipName, qty, unit, price, amount, sure } }, extras: [{ slipName, qty, unit, price, amount }], total }
 */
function readSlip_(photos, vendor, names) {
  const ids = (photos || []).map(fileIdOf_).filter(Boolean);
  if (!ids.length) throw new Error('請先拍銷貨單。');
  if (aiKey_()) {   // AI：每張照片各讀一次，合成一張
    const rs = aiReadSlips_(ids.slice(0, 6).map(function (id, i) { return { url: photos[i], id: id }; }), clean_(vendor, 30), names || []);
    const out = { text: rs.map(function (r) { return r.text; }).join('\n'), rows: {}, extras: [], total: '' };
    let tot = 0, hasTot = false;
    rs.forEach(function (r) { out.extras = out.extras.concat(r.extras); if (r.total !== '') { tot += Number(r.total) || 0; hasTot = true; } });
    if (hasTot) out.total = round2_(tot);
    return out;
  }
  const text = ocrTexts_(ids.slice(0, 6)).join('\n');
  return parseSlip_(text, slipKeys_(clean_(vendor, 30), (names || []).map(function (n) { return clean_(n, 40); }).filter(Boolean)));
}

/**
 * 好幾張出貨單，一張照片一張單分開讀（菜商一班一張）：每張回傳 { url, text, rows, extras, total, date（單據日期）, no（單據編號） }
 * 一次最多 12 張（Google 辨識同時送）
 */
function readSlips_(photos, vendor, names) {
  const list = (photos || []).map(function (u) { return { url: u, id: fileIdOf_(u) }; }).filter(function (x) { return x.id; }).slice(0, 12);
  if (!list.length) throw new Error('請先拍銷貨單。');
  if (aiKey_()) return aiReadSlips_(list, clean_(vendor, 30), names || []);   // 設了 AI 金鑰：用 AI 看照片（手寫、歪的也讀得懂）
  const keys = slipKeys_(clean_(vendor, 30), (names || []).map(function (n) { return clean_(n, 40); }).filter(Boolean));
  const texts = ocrTexts_(list.map(function (x) { return x.id; }));
  return list.map(function (x, i) {
    const text = texts[i] || '', r = parseSlip_(text, keys);
    r.url = x.url;
    const d = text.match(/(?:單據|銷貨|出貨|交貨)?日期\s*[:：]?\s*(\d{3,4})\s*[\/\-.年]\s*(\d{1,2})\s*[\/\-.月]\s*(\d{1,2})/);
    if (d) { let y = Number(d[1]); if (y < 1911) y += 1911; r.date = y + '-' + ('0' + d[2]).slice(-2) + '-' + ('0' + d[3]).slice(-2); } else r.date = '';
    const no = text.match(/(?:單據|銷貨單|出貨單)?編號\s*[:：]?\s*([A-Za-z0-9-]{6,})/);
    r.no = no ? no[1] : '';
    return r;
  });
}

// ---------------------------------------------------------------------
// AI 讀銷貨單照片（Claude）：金鑰存在指令碼屬性，畫面上看不到、也不會傳回瀏覽器
// ---------------------------------------------------------------------
// 可選的 AI 型號（價格：每百萬 token 輸入／輸出，美元）
const AI_MODELS = {
  'claude-haiku-5-5': { name: '便宜（Haiku）', note: '每張約 NT$0.05～0.1' },
  'claude-sonnet-5-5': { name: '中等（Sonnet）', note: '每張約 NT$0.5～1' },
  'claude-opus-5-5': { name: '最準（Opus）', note: '每張約 NT$1～2' }
};
const AI_MODEL_DEFAULT = 'claude-haiku-5-5';
function aiModel_() { const m = PropertiesService.getScriptProperties().getProperty('AI_MODEL'); return AI_MODELS[m] ? m : AI_MODEL_DEFAULT; }
function aiKey_() { return PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY') || ''; }
function aiKeyStatus_() {
  const k = aiKey_();
  return { set: !!k, tail: k ? k.slice(-4) : '', model: aiModel_(),
    models: Object.keys(AI_MODELS).map(function (id) { return { id: id, name: AI_MODELS[id].name, note: AI_MODELS[id].note }; }) };
}
/** 換 AI 型號（不用重貼金鑰） */
function aiModelSet_(m) {
  if (!AI_MODELS[m]) throw new Error('沒有這個型號。');
  PropertiesService.getScriptProperties().setProperty('AI_MODEL', m);
  return aiKeyStatus_();
}
/** 存／清掉 AI 金鑰（key 空白＝清掉，改回 Google 文字辨識） */
function aiKeySet_(key) {
  key = String(key || '').trim();
  const pr = PropertiesService.getScriptProperties();
  if (!key) { pr.deleteProperty('ANTHROPIC_API_KEY'); return aiKeyStatus_(); }
  if (!/^sk-ant-[\w-]{20,}$/.test(key)) throw new Error('金鑰格式不對：應該是 sk-ant- 開頭的一長串。');
  pr.setProperty('ANTHROPIC_API_KEY', key);
  return aiKeyStatus_();
}
const AI_SLIP_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['date', 'no', 'total', 'rows'],
  properties: {
    date: { type: 'string', description: '單上的日期，yyyy-mm-dd；民國年換成西元；看不到就空字串' },
    no: { type: 'string', description: '單據編號；沒有就空字串' },
    total: { anyOf: [{ type: 'number' }, { type: 'null' }], description: '單上寫的合計／總額；沒有就 null' },
    rows: { type: 'array', items: { type: 'object', additionalProperties: false, required: ['name', 'slip_name', 'qty', 'unit', 'price', 'amount'],
      properties: {
        name: { type: 'string', description: '品名：對得到「已知品名」就用那個名字（一字不差），對不到就照單上寫的' },
        slip_name: { type: 'string', description: '單上原本寫的品名' },
        qty: { anyOf: [{ type: 'number' }, { type: 'null' }], description: '數量；斤兩換成斤的小數（1斤10兩＝1.625），台斤就是斤' },
        unit: { type: 'string', description: '單位；台斤寫「斤」' },
        price: { anyOf: [{ type: 'number' }, { type: 'null' }], description: '單價（跟 unit 同一個單位）' },
        amount: { anyOf: [{ type: 'number' }, { type: 'null' }], description: '這一行的金額／小計' } } } }
  }
};
/** list = [{ url, id }] → 跟 readSlips_ 一樣的格式 [{ url, text, rows: {}, extras: [{ slipName, qty, unit, price, amount }], total, date, no }] */
function aiReadSlips_(list, vendor, names) {
  const key = aiKey_();
  // 已知品名：叫貨單的＋食材總表這家廠商的（讓 AI 把「紅K」「雞翅」換成系統的名字）
  const known = [];
  (names || []).forEach(function (n) { n = clean_(n, 40); if (n && known.indexOf(n) < 0) known.push(n); });
  try { readTable_(SHEET.items, ['食材名稱']).rows.forEach(function (r) { const n = String(r['食材名稱']).trim(); if (n && String(r['廠商'] || '').trim() === vendor && known.indexOf(n) < 0) known.push(n); }); } catch (e) {}
  const prompt = '這是廠商「' + vendor + '」的銷貨單／出貨單／收據照片（可能是電腦印的或手寫的）。請把每一行品項讀出來。\n' +
    '規則：\n- 只讀單上真的有的品項，不要編；看不清楚的數字填 null。\n- 斤兩：「1斤10」「1斤10兩」＝1.625 斤，「11兩」＝0.6875 斤；台斤就寫「斤」。\n' +
    '- 品名對得到下面「已知品名」就用那個名字（例如單上寫「紅K」→紅蘿蔔、「雞胸」→雞胸肉(1付=2片)、「梅肉」→豬梅花肉），對不到就照單上寫。\n' +
    '- 不要讀「以下空白」、表頭、合計那幾行當品項。\n\n已知品名：' + known.slice(0, 400).join('、');
  const model = aiModel_();
  const fb = model === 'claude-opus-5-5';   // 只有 Opus 支援伺服器端備援；Haiku 送了會 400
  const hdr = { 'x-api-key': key, 'anthropic-version': '2026-10-21' };
  if (fb) hdr['anthropic-beta'] = 'server-side-fallback-2026-07-01';
  const req = function (x) {
    const blob = DriveApp.getFileById(x.id).getBlob();
    return { url: 'https://api.anthropic.com/v1/messages', method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: hdr,
      payload: JSON.stringify(Object.assign({ model: model, max_tokens: 16000 }, fb ? { fallbacks: 'default' } : {}, {
        output_config: { effort: 'low', format: { type: 'json_schema', schema: AI_SLIP_SCHEMA } },
        messages: [{ role: 'user', content: [
          { type: 'image', source: { type: 'base64', media_type: blob.getContentType() || 'image/jpeg', data: Utilities.base64Encode(blob.getBytes()) } },
          { type: 'text', text: prompt }] }] })) };
  };
  const reqs = list.map(req);
  let res = UrlFetchApp.fetchAll(reqs);
  // 忙碌（429、5xx）等一下再送一次
  const again = [];
  res.forEach(function (r, i) { const c = r.getResponseCode(); if (c === 429 || c >= 500) again.push(i); });
  if (again.length) { Utilities.sleep(2500); const r2 = UrlFetchApp.fetchAll(again.map(function (i) { return reqs[i]; })); again.forEach(function (i, k) { res[i] = r2[k]; }); }
  const errs = [];
  const out = list.map(function (x, i) {
    const r = res[i], code = r.getResponseCode(), body = r.getContentText();
    const fail = function (why) { errs.push(why); return { url: x.url, text: '', rows: {}, extras: [], total: '', date: '', no: '' }; };
    if (code === 401) return fail('AI 金鑰不對或已停用');
    if (code >= 300) { let m = ''; try { m = JSON.parse(body).error.message; } catch (e) { m = body.slice(0, 120); } console.error('AI ' + code + ' ' + body.slice(0, 400)); return fail('AI 讀取失敗（' + code + '：' + m + '）'); }
    let j; try { j = JSON.parse(body); } catch (e) { return fail('AI 回傳看不懂'); }
    if (j.stop_reason === 'refusal') return fail('AI 拒絕讀這張');
    if (j.stop_reason === 'max_tokens') return fail('這張品項太多，AI 沒讀完');
    const t = (j.content || []).filter(function (b) { return b.type === 'text'; })[0];
    let d; try { d = JSON.parse(t ? t.text : ''); } catch (e) { return fail('AI 回傳格式不對'); }
    const extras = (d.rows || []).filter(function (y) { return String(y.name || y.slip_name || '').trim(); }).map(function (y) {
      const v = function (n) { return n === null || n === undefined || isNaN(Number(n)) ? '' : String(round2_(Number(n))); };
      return { slipName: String(y.name || y.slip_name).trim(), qty: y.qty === null ? '' : String(y.qty), unit: String(y.unit || '').trim(), price: v(y.price), amount: v(y.amount), sure: true, code: '' };
    });
    const dt = /^\d{4}-\d{2}-\d{2}$/.test(String(d.date || '')) ? d.date : '';
    return { url: x.url, text: JSON.stringify(d), rows: {}, extras: extras, total: d.total === null || d.total === undefined ? '' : d.total, date: dt, no: String(d.no || '') };
  });
  if (!out.some(function (x) { return x.text; })) throw new Error(errs[0] || 'AI 讀取失敗，請再試一次或手動填。');
  return out;
}

function fileIdOf_(url) {
  const m = String(url || '').match(/\/d\/([\w-]{20,})/) || String(url || '').match(/[?&]id=([\w-]{20,})/);
  return m ? m[1] : '';
}

/** 照片 → 文字：轉成 Google 文件（會做中文文字辨識）、匯出純文字，再把暫存的文件丟到垃圾桶。好幾張同時送，不用一張一張排隊 */
function ocrTexts_(fileIds) {
  const auth = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  // 語言提示：Google 有時候回「Invalid Value」（400）不收 zh-TW，就改 zh，再不行就不給語言（Google 自己判斷）
  const LANGS = ['zh-TW', 'zh', ''];
  const blobs = fileIds.map(function (fileId) { return DriveApp.getFileById(fileId).getBlob(); });
  const upReq = function (i, lang) {
    const blob = blobs[i], boundary = 'slip' + Date.now() + i;
    const meta = JSON.stringify({ name: '[銷貨單辨識暫存]', mimeType: 'application/vnd.google-apps.document' });
    const head = Utilities.newBlob('--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta +
      '\r\n--' + boundary + '\r\nContent-Type: ' + (blob.getContentType() || 'image/jpeg') + '\r\n\r\n').getBytes();
    const tail = Utilities.newBlob('\r\n--' + boundary + '--').getBytes();
    return { url: 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id' + (lang ? '&ocrLanguage=' + encodeURIComponent(lang) : ''), method: 'post',
      contentType: 'multipart/related; boundary=' + boundary, payload: head.concat(blob.getBytes(), tail), headers: auth, muteHttpExceptions: true };
  };
  let res = UrlFetchApp.fetchAll(fileIds.map(function (x, i) { return upReq(i, LANGS[0]); }));
  for (let li = 0; li < LANGS.length; li++) {
    const again = [];
    res.forEach(function (r, i) { if (r.getResponseCode() >= 300) again.push(i); });
    if (!again.length) break;
    // 400＝不收這個語言 → 換下一個語言；其他（Google 忙碌）等一下用同一個語言再送
    const lang = res[again[0]].getResponseCode() === 400 ? LANGS[li + 1] : LANGS[li];
    if (lang === undefined) break;
    if (res[again[0]].getResponseCode() !== 400) Utilities.sleep(1500);
    const r2 = UrlFetchApp.fetchAll(again.map(function (i) { return upReq(i, lang); }));
    again.forEach(function (i, k) { res[i] = r2[k]; });
  }
  // 還是失敗：改用「在雲端硬碟複製成 Google 文件」的方式辨識（不給語言）
  const bad = [];
  res.forEach(function (r, i) { if (r.getResponseCode() >= 300) bad.push(i); });
  if (bad.length) {
    const r3 = UrlFetchApp.fetchAll(bad.map(function (i) {
      return { url: 'https://www.googleapis.com/drive/v3/files/' + fileIds[i] + '/copy?fields=id&supportsAllDrives=true', method: 'post', contentType: 'application/json',
        payload: JSON.stringify({ name: '[銷貨單辨識暫存]', mimeType: 'application/vnd.google-apps.document' }), headers: auth, muteHttpExceptions: true };
    }));
    bad.forEach(function (i, k) { if (r3[k].getResponseCode() < 300) res[i] = r3[k]; });
  }
  const docIds = res.map(function (r) { return r.getResponseCode() < 300 ? JSON.parse(r.getContentText()).id : ''; });
  if (!docIds.some(Boolean)) {
    let why = '';
    try { const j = JSON.parse(res[0].getContentText()); why = (j.error && (j.error.message || (j.error.errors && j.error.errors[0] && j.error.errors[0].message))) || ''; } catch (e) { why = String(res[0].getContentText() || '').slice(0, 150); }
    console.error('ocrTexts_ ' + res[0].getResponseCode() + ' ' + res[0].getContentText().slice(0, 500));
    throw new Error('銷貨單辨識失敗（' + res[0].getResponseCode() + (why ? '：' + why : '') + '），請再試一次或手動填。');
  }
  try {
    const ok = docIds.filter(Boolean);
    const outs = UrlFetchApp.fetchAll(ok.map(function (id) { return { url: 'https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', headers: auth, muteHttpExceptions: true }; }));
    // 跟照片一張對一張（讀失敗的那張是空字串，後面的不會錯位）
    let k = 0;
    return docIds.map(function (id) { if (!id) return ''; const o = outs[k++]; return o.getResponseCode() < 300 ? o.getContentText('UTF-8') : ''; });
  } finally {
    docIds.filter(Boolean).forEach(function (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} });
  }
}

/** 要找的字：食材名稱、食材總表的「別名」、這家廠商以前銷貨單上的品名（單價表記下來的）。回傳 [{ key, name }]，長的先比 */
function slipKeys_(vendor, names) {
  const want = {}, keys = [], codes = {};
  names.forEach(function (n) { want[n] = true; });
  const add = function (k, n) { k = normKey_(k); if (k && want[n] && !keys.some(function (x) { return x.key === k; })) keys.push({ key: k, name: n }); };
  names.forEach(function (n) { add(n, n); });
  if (ss_().getSheetByName(SHEET.prices)) readTable_(SHEET.prices, ['廠商', '食材名稱']).rows.forEach(function (r) {
    if (String(r['廠商']).trim() !== vendor) return;
    const n = String(r['食材名稱']).trim();
    add(r['銷貨單品名'], n);
    const c = normCode_(r['貨品編號']);
    if (c && want[n]) codes[c] = n;
  });
  if (ss_().getSheetByName(SHEET.items)) {
    const t = readTable_(SHEET.items, ['食材名稱']);
    if (t.cols['別名'] !== undefined) t.rows.forEach(function (r) {
      const n = String(r['食材名稱']).trim();
      if (want[n]) String(r['別名'] || '').split(/[,，、]+/).forEach(function (a) { add(a, n); });
    });
  }
  keys.sort(function (a, b) { return b.key.length - a.key.length; });
  keys.codes = codes;   // 廠商的貨品編號 → 食材名稱（以前存過的）
  return keys;
}

function normKey_(s) {
  return String(s || '').replace(/[\uFF01-\uFF5E]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/[\s　()（）\[\]【】*＊]/g, '').toLowerCase();
}

const SLIP_UNITS = /(公斤|kg|台斤|斤|兩|包|箱|盒|顆|粒|罐|瓶|把|袋|條|支|個|片|桶|打|盤|籃|件|組|g|克)/i;
const SLIP_UNIT_SAME = { '台斤': '斤', 'kg': '公斤', 'KG': '公斤', 'Kg': '公斤', '克': 'g', 'G': 'g' };
const SLIP_CODE = /(?:^|\s)(?:\d{1,2}\s+)?([A-Za-z]{1,3}\d{1,5}(?:[-~～]\d{1,3}){0,2})(?=\s)/;   // 貨品編號，例如 B01-2、A28、L06、A116~02、A005-9-3
const SLIP_TOTAL = /(合計|總計|總金額|金額合計|應收|小計|總額|本單)/;

function parseSlip_(text, keys) {
  const lines = String(text || '').split(/\r?\n/).map(function (l) {
    return l.replace(/[\uFF01-\uFF5E]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).replace(/\u3000/g, ' ').trim();
  }).filter(Boolean);
  const rows = {}, extras = [];
  let total = '';
  const nums = function (s) {
    return (s.match(/\d+(?:,\d{3})*(?:\.\d+)?/g) || []).map(function (x) { return Number(x.replace(/,/g, '')); });
  };
  // 第 qi 個數字的單位：緊接在後面的（「0.1 kg 650 65」），沒有就取緊接在前面的（旺來興「袋 2 590」）；品名規格裡的「22kg」「1.66斤」不會被當成數量的單位
  const unitNear = function (s, qi) {
    const re = /\d+(?:,\d{3})*(?:\.\d+)?/g, after = new RegExp('^\\s*' + SLIP_UNITS.source, 'i'), before = new RegExp(SLIP_UNITS.source + '\\s*$', 'i');
    let m, k = 0;
    while ((m = re.exec(s))) {
      if (k++ !== qi) continue;
      const a = s.slice(m.index + m[0].length).match(after);
      if (a) return a[1];
      const b = s.slice(0, m.index).match(before);
      return b ? b[1] : '';
    }
    return '';
  };
  const codes = keys.codes || {};
  const findKey = function (l) {
    const cm = l.match(SLIP_CODE), code = cm ? normCode_(cm[1]) : '';
    if (code && codes[code]) {   // 以前存過的貨品編號：最準
      const nm = codes[code], rest = l.slice(l.indexOf(cm[1]) + cm[1].length).replace(/^\s*[^\d\s]+/, '');
      return { k: { key: '', name: nm }, code: code, rest: rest, partial: false };
    }
    const n = normKey_(l);
    for (let i = 0; i < keys.length; i++) {
      const at = n.indexOf(keys[i].key);
      if (at < 0) continue;
      // 品名前後還連著別的中文字（例如「二砂糖」找到「砂糖」）：可能是別的東西，標「請確認」
      // 括號裡的是規格（例如「高麗菜(初秋)」），不算
      const m = normKey_(l.replace(/[(（][^)）]*[)）]/g, ' ')), at2 = m.indexOf(keys[i].key), t = at2 >= 0 ? m : n, p = at2 >= 0 ? at2 : at;
      const cjk = /[\u4e00-\u9fff]/, before = t.charAt(p - 1), after = t.charAt(p + keys[i].key.length);
      return { k: keys[i], at: at, partial: cjk.test(before) || cjk.test(after), code: code };
    }
    return null;
  };
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    if (/單價/.test(l) && /(數量|品名)/.test(l)) continue;   // 表頭
    if (SLIP_TOTAL.test(l)) {
      let ns = nums(l.replace(/.*?(合計|總計|總金額|金額合計|應收|小計|總額|本單)/, ''));
      if (!ns.length && lines[i + 1] && !findKey(lines[i + 1])) ns = nums(lines[i + 1]);
      if (ns.length) total = ns[ns.length - 1];
      continue;
    }
    const hit = findKey(l);
    let rest = hit ? (hit.rest !== undefined ? hit.rest : afterKey_(l, hit.k.key)) : l;
    let ns = nums(rest);
    if (hit && !ns.length && lines[i + 1] && !findKey(lines[i + 1]) && !SLIP_TOTAL.test(lines[i + 1])) { rest = lines[i + 1]; ns = nums(rest); i++; }
    const v = slipNumbers_(ns);
    const u0 = (v.qi !== undefined && unitNear(rest, v.qi)) || (rest.match(SLIP_UNITS) || [])[1] || '', u = SLIP_UNIT_SAME[u0] || SLIP_UNIT_SAME[u0.toLowerCase()] || u0;
    if (hit) {
      const r = rows[hit.k.name];
      const slipName = slipNameOf_(l);
      if (!r) rows[hit.k.name] = { slipName: slipName, qty: v.qty, unit: u, price: v.price, amount: v.amount, sure: v.sure && !hit.partial, partial: !!hit.partial, code: hit.code || '' };
      else if (r.unit === u && v.qty !== '') {   // 同一樣分好幾行（例如分兩箱）：數量、金額加起來
        r.qty = round2_((Number(r.qty) || 0) + v.qty);
        if (v.amount !== '') r.amount = round2_((Number(r.amount) || 0) + v.amount);
      }
    } else if (ns.length >= 2 && /[\u4e00-\u9fff]{2,}/.test(l) && !/(日期|電話|傳真|統一編號|統編|地址|單號|編號|客戶|頁)/.test(l)) {
      const nm = slipNameOf_(l), cm = l.match(SLIP_CODE);
      if (nm) extras.push({ slipName: nm, qty: v.qty, unit: u, price: v.price, amount: v.amount, sure: v.sure, code: cm ? normCode_(cm[1]) : '' });
    }
  }
  return { text: lines.slice(0, 300).join('\n'), rows: rows, extras: extras.slice(0, 40), total: total };
}

/** 貨品編號統一寫法：大寫，「~」「～」都當成「-」 */
function normCode_(c) { return String(c || '').trim().toUpperCase().replace(/[~～]/g, '-'); }

/** 一行裡的品名：去掉序號、貨品編號、數字、單位 */
function slipNameOf_(l) {
  const parts = l.replace(/^\s*\d{1,2}\s*[.、]/, ' ').replace(SLIP_CODE, ' ').replace(/[A-Za-z]?\d{5,}/g, ' ')   // 序號、貨號、條碼
    .replace(/^([^(（]*?)[(（][^)）]*[)）]\s*(?=[\u4e00-\u9fff])/, '$1')   // 品名前面的括號，例如「(PET瓶)公賣局米酒」
    .replace(/\d+(?:,\d{3})*(?:\.\d+)?/g, ' ').replace(new RegExp(SLIP_UNITS.source, 'gi'), ' ')
    .replace(/[:：|]/g, ' ').replace(/([\u4e00-\u9fff]) (?=[\u4e00-\u9fff])/g, '$1').replace(/\s+/g, ' ').trim().split(' ');
  const nm = parts.filter(function (x) { return /[\u4e00-\u9fff]{2,}|[A-Za-z]{3,}/.test(x); })[0] || parts[0] || '';
  return nm.replace(/^(.{2,}?)[(（].*$/, '$1').slice(0, 40);
}

function afterKey_(line, key) {
  // 品名後面的字（品名前面常有貨號，不要算進數量）
  let acc = '';
  for (let i = 0; i < line.length; i++) {
    acc += line[i];
    if (normKey_(acc).indexOf(key) >= 0) return line.slice(i + 1);
  }
  return line;
}

/** 一行裡的數字 → 數量、單價、金額：有三個數字且「數量×單價≈金額」最準 */
function slipNumbers_(ns) {
  const out = { qty: '', price: '', amount: '', sure: false };
  if (!ns.length) return out;
  const ok = function (a, b, c) { return ns[c] > 0 && Math.abs(ns[a] * ns[b] - ns[c]) <= Math.max(0.6, ns[c] * 0.01); };
  // 先找連在一起的「數量 單價 金額」（從後面找，前面規格欄的數字比較不會誤判）
  for (let i = ns.length - 3; i >= 0; i--) if (ok(i, i + 1, i + 2)) return { qty: ns[i], price: ns[i + 1], amount: ns[i + 2], sure: true, qi: i };
  for (let a = 0; a < ns.length; a++) for (let b = a + 1; b < ns.length; b++) for (let c = b + 1; c < ns.length; c++) {
    if (ns[c] > 0 && Math.abs(ns[a] * ns[b] - ns[c]) <= Math.max(0.6, ns[c] * 0.01)) return { qty: ns[a], price: ns[b], amount: ns[c], sure: true, qi: a };
  }
  out.qty = ns[0]; out.qi = 0;
  if (ns.length >= 3) { out.price = ns[ns.length - 2]; out.amount = ns[ns.length - 1]; }
  else if (ns.length === 2) { out.amount = ns[1]; out.price = ns[0] ? round2_(ns[1] / ns[0]) : ''; }
  return out;
}

/** 單價表：每家廠商每樣食材（同一單位）留最新的單價，之後算成本用 */
function savePrices_(vendor, from, id, slip) {
  const list = slip.filter(function (x) { return x.name && Number(x.price) > 0 && !x.noPrice; });
  if (!list.length) return;
  ensureSheet_(SHEET.prices, PRICE_HEADERS);
  const t = readTable_(SHEET.prices, ['廠商', '食材名稱']);
  const add = [], added = {};
  list.forEach(function (x) {
    const d = x.date || from;   // 照銷貨單上的日期比新舊：最新日期的價格留在單價表，下一張自動帶
    const r = t.rows.find(function (y) { return String(y['廠商']).trim() === vendor && String(y['食材名稱']).trim() === x.name && String(y['單位'] || '').trim() === x.unit; });
    if (r) {
      if (purchaseDate_(r['更新日期']) > d) return;   // 已經有更新的價格
      setCell_(t, r._row, '單價', x.price); setCell_(t, r._row, '更新日期', d); setCell_(t, r._row, '驗收編號', id);
      r['更新日期'] = d;
      if (x.slipName) setCell_(t, r._row, '銷貨單品名', x.slipName);
      if (x.code && t.cols['貨品編號'] !== undefined) setCell_(t, r._row, '貨品編號', x.code);
    } else {
      const k = x.name + '|' + x.unit, o = { '廠商': vendor, '食材名稱': x.name, '單位': x.unit, '單價': x.price, '銷貨單品名': x.slipName, '更新日期': d, '驗收編號': id, '貨品編號': x.code };
      if (added[k] === undefined) { added[k] = add.length; add.push(o); }
      else if (add[added[k]]['更新日期'] <= d) add[added[k]] = o;   // 同一張打了兩次：留日期新的
    }
  });
  if (add.length) appendRows_(SHEET.prices, add);
}

function num_(v) {
  const s = String(v === undefined || v === null ? '' : v).replace(/[,，\s]/g, '');
  if (s === '') return '';
  const n = Number(s);
  if (!isFinite(n) || n < 0) throw new Error('金額或數量「' + v + '」不是數字。');
  return round2_(n);
}
/** 銷貨單金額：四捨五入到整數 */
function amt0_(v) { const n = num_(v); return n === '' ? '' : Math.round(Math.round(n * 1000) / 1000); }
function round2_(n) { return Math.round(Number(n) * 100) / 100; }

// ---------------------------------------------------------------------
// 月結對帳：一家廠商一個月送了多少錢（有填銷貨單金額用填的，沒填用「實到數量 × 單價表」估），跟發票／對帳單比
// ---------------------------------------------------------------------

const MONTH_HEADERS = ['廠商', '月份', '系統金額', '發票金額', '差額', '對帳時間', '發票照片', '備註'];

/** vendor：叫貨單上的廠商（A菜商、C蛋商、E烘焙乾貨…）；ym：'yyyy-MM' */
/** 銷貨單上的日期（不重複、排好）：月結對帳每一列顯示「單據日期」 */
function slipDates_(slip) {
  const ds = ((slip && slip.rows) || []).map(function (r) { return r.date; }).filter(Boolean);
  return ds.filter(function (d, i) { return ds.indexOf(d) === i; }).sort();
}

/**
 * 銷貨單打班級找不到：前後 3 週這家廠商哪幾張叫貨單有這一班（常見：下週一二組提早這週四、五送到，打錯張）
 * 回傳 [{ id, group, dates, cls, teacher, items }]，離 around 近的在前
 */
/** 這張叫貨單「應該」哪天進貨：三四五組＝那週星期二；一二組、一週一批＝前一週星期五（生涯實作不判斷） */
function deliverDay_(id, group) {
  const m = String(id || '').match(/^R(\d{4})(\d{2})(\d{2})-/);
  if (!m || /生涯$/.test(String(group || ''))) return null;
  const mon = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return addDays_(mon, String(group || '').charAt(0) === '三' ? 1 : -3);
}
/** 銷貨單日期跟這張叫貨單的進貨日差 1 天以內（星期四送星期五的也算）；沒有銷貨單日期就不篩 */
function slipDayOk_(o, slipDate) {
  const s = parseDate_(slipDate); if (!s) return true;
  const d = deliverDay_(o.id, o.group); if (!d) return true;
  return Math.abs(s - d) <= 86400000 * 1.5;
}
function findClassBatch_(vendor, no, around, exceptId, slipDate) {
  const norm = function (x) { return String(x || '').replace(/[\s　]/g, '').replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }); };
  no = norm(no); vendor = String(vendor || '').trim();
  const a = parseDate_(around) || today_();
  if (!no || !vendor) return [];
  const hit = function (c) { c = norm(c); return c === no || c.split(/[\/、,.．]/).indexOf(no) >= 0; };
  const by = {};
  purchaseRows_(dateStr_(addDays_(a, -21)), dateStr_(addDays_(a, 21))).forEach(function (r) {
    const sv = SITE_VENDORS[r.vendor], v = sv ? sv.base : r.vendor;
    if (v !== vendor || r.status === '草稿' || !hit(r.className)) return;
    const id = checkId_(dateStr_(mondayOf_(parseDate_(r.date))), v, sv ? '' : r.group);
    if (id === exceptId) return;
    const k = id + '|' + r.className + '|' + r.teacher;
    const o = by[k] = by[k] || { id: id, group: sv ? '' : r.group, dates: [], cls: r.className, teacher: r.teacher, items: [] };
    if (o.dates.indexOf(r.date) < 0) o.dates.push(r.date);
    if (o.items.indexOf(r.name) < 0) o.items.push(r.name);
  });
  const dist = function (o) { return Math.abs(parseDate_(o.dates.sort()[0]) - a); };
  return Object.keys(by).map(function (k) { return by[k]; }).filter(function (o) { return slipDayOk_(o, slipDate); }).sort(function (x, y) { return dist(x) - dist(y); }).slice(0, 4);
}

/**
 * 單子沒寫班級、這張叫貨單裡又猜不到：照打的品名，在前後 3 週這家廠商的叫貨單裡找最像的班（晚開單、提早送常打錯張）
 * names: [品名]；回傳 [{ id, group, dates, cls, teacher, items, hit, all }]
 */
function findPaperBatch_(vendor, names, around, exceptId, byBatch, slipDate) {
  vendor = String(vendor || '').trim();
  names = (names || []).map(function (n) { return String(n || '').trim(); }).filter(Boolean);
  const a = parseDate_(around) || today_();
  if (!vendor || names.length < 2) return [];
  const strip = function (x) { return String(x).replace(/[(（][^)）]*[)）]/g, '').trim(); };
  const like = function (x, y) {
    const p = strip(x), q = strip(y);
    if (!p || !q) return false;
    if (p === q || p.indexOf(q) >= 0 || q.indexOf(p) >= 0) return true;
    let c = 0; for (let i = 0; i < p.length; i++) if (q.indexOf(p[i]) >= 0 && p.indexOf(p[i]) === i) c++;
    return c >= 2;
  };
  const by = {};
  purchaseRows_(dateStr_(addDays_(a, -21)), dateStr_(addDays_(a, 21))).forEach(function (r) {
    const sv = SITE_VENDORS[r.vendor], v = sv ? sv.base : r.vendor;
    if (v !== vendor || r.status === '草稿') return;
    const id = checkId_(dateStr_(mondayOf_(parseDate_(r.date))), v, sv ? '' : r.group);
    if (id === exceptId) return;
    const k = byBatch ? id : id + '|' + r.date + '|' + r.className + '|' + r.teacher;   // byBatch：整張叫貨單一起比（不分班的廠商）
    const o = by[k] = by[k] || { id: id, group: sv ? '' : r.group, dates: [], cls: byBatch ? '' : r.className, teacher: byBatch ? '' : r.teacher, items: [] };
    if (o.dates.indexOf(r.date) < 0) o.dates.push(r.date);
    if (o.items.indexOf(r.name) < 0) o.items.push(r.name);
  });
  return Object.keys(by).map(function (k) {
    const o = by[k];
    o.hit = names.filter(function (n) { return o.items.some(function (w) { return like(n, w); }); }).length;
    o.all = o.items.length;
    o.sc = o.hit / (names.length + o.all - o.hit);
    o.dates.sort();
    return o;
  }).filter(function (o) { return o.hit >= 2 && o.sc >= 0.3 && slipDayOk_(o, slipDate); })   // 有銷貨單日期：只找那天進貨的叫貨單（菜商每週買的菜都很像，不看日期會一直配到上週、下下週）
    .sort(function (x, y) { return y.sc - x.sc || Math.abs(parseDate_(x.dates[0]) - a) - Math.abs(parseDate_(y.dates[0]) - a); }).slice(0, 3);
}

/**
 * 新增銷貨單：這家廠商前後兩週叫的貨，讓人選「這張單子是哪一次叫的」（提早到、晚到，日期對不上也能選）。
 * 回傳 [{ id, group, day 平常進貨日, n 幾樣, items, amount 已經填的金額 }]，離單子日期最近的排前面，最多 5 張
 */
function vendorBatches_(vendor, date) {
  vendor = String(vendor || '').trim();
  const a = parseDate_(date) || today_(), mon = mondayOf_(a), by = {};
  if (!vendor) return [];
  purchaseRows_(dateStr_(addDays_(mon, -14)), dateStr_(addDays_(mon, 18))).forEach(function (r) {
    const sv = SITE_VENDORS[r.vendor], v = sv ? sv.base : r.vendor;
    if (v !== vendor || r.status === '草稿' || !(r.qty > 0)) return;
    const g = sv ? (/生涯$/.test(r.group) ? '生涯' : '') : r.group, m = mondayOf_(parseDate_(r.date)), id = checkId_(dateStr_(m), v, g);
    const o = by[id] = by[id] || { id: id, group: g, day: dateStr_(deliverDay_(id, g) || parseDate_(r.date)), items: [] };
    if (o.items.indexOf(r.name) < 0) o.items.push(r.name);
  });
  const slips = slipsById_(), far = function (o) { return Math.abs(parseDate_(o.day) - a); };
  return Object.keys(by).map(function (id) {
    const o = by[id]; o.n = o.items.length; o.items = o.items.slice(0, 6);
    o.amount = (slips[id] || []).reduce(function (t, r) { return t + (Number(r.amount) || 0); }, 0);
    return o;
  }).sort(function (x, y) { return far(x) - far(y); }).slice(0, 5);
}

/**
 * 銷貨單上有、這張叫貨單沒有的品項：前後 3 週這家廠商哪一張叫貨單有叫（早送、晚開單）。
 * 回傳 { 品名: [{ id, date, group, qty: '3包' }] }，離這張最近的排前面，最多 2 張
 */
function findItemBatch_(vendor, names, around, exceptId) {
  vendor = String(vendor || '').trim();
  const a = parseDate_(around) || today_(), want = {}, out = {}, by = {};
  (names || []).slice(0, 80).forEach(function (n) { n = String(n || '').trim(); if (n) want[n] = true; });
  if (!vendor || !Object.keys(want).length) return out;
  purchaseRows_(dateStr_(addDays_(a, -21)), dateStr_(addDays_(a, 21))).forEach(function (r) {
    const sv = SITE_VENDORS[r.vendor], v = sv ? sv.base : r.vendor;
    if (v !== vendor || r.status === '草稿' || !want[r.name] || !(r.qty > 0)) return;
    const id = checkId_(dateStr_(mondayOf_(parseDate_(r.date))), v, sv ? '' : r.group);
    if (id === exceptId) return;
    const k = r.name + '|' + id, o = by[k] = by[k] || { name: r.name, id: id, date: r.date, group: sv ? '' : r.group, u: {} };
    if (r.date < o.date) o.date = r.date;
    o.u[r.unit] = (o.u[r.unit] || 0) + r.qty;
  });
  Object.keys(by).map(function (k) { return by[k]; }).sort(function (x, y) { return Math.abs(parseDate_(x.date) - a) - Math.abs(parseDate_(y.date) - a); }).forEach(function (o) {
    const l = out[o.name] = out[o.name] || [];
    if (l.length < 2) l.push({ id: o.id, date: o.date, group: o.group, qty: Object.keys(o.u).map(function (u) { return fmtQty_(o.u[u]) + u; }).join('＋') });
  });
  return out;
}

/**
 * 🔎 以前存過的銷貨單，有沒有打錯張（這週送、下週才用的常算到別週）：
 * 每一張（菜商照「第幾張」一班一張；其他廠商整份）跟自己那張叫貨單比，前後三週別張叫貨單明顯更像的列出來。
 * 回傳 [{ id, vendor, group, from, sheets, cls, n, amount, own: { hit }, best: { id, group, dates, cls, hit, items }, used }]
 */
function auditSlips_(f, t) {
  const tt = parseDate_(t) || today_(), ff = parseDate_(f) || addDays_(tt, -56);
  const recs = readSlipRecs_(); if (!SLIPS_MEMO_) SLIPS_MEMO_ = slipsById_();
  const G = {};   // 叫貨單（整張）和叫貨單裡的每一班
  purchaseRows_(dateStr_(addDays_(ff, -28)), dateStr_(addDays_(tt, 28))).forEach(function (r) {
    if (r.status === '草稿') return;
    const sv = SITE_VENDORS[r.vendor], v = sv ? sv.base : r.vendor, mon = dateStr_(mondayOf_(parseDate_(r.date))), id = checkId_(mon, v, sv ? '' : r.group);
    [['B|' + id, ''], ['C|' + id + '|' + r.className, r.className]].forEach(function (kc) {
      const o = G[kc[0]] = G[kc[0]] || { lvl: kc[0].charAt(0), id: id, vendor: v, mon: mon, group: sv ? '' : r.group, dates: [], cls: kc[1], items: [] };
      if (o.dates.indexOf(r.date) < 0) o.dates.push(r.date);
      if (o.items.indexOf(r.name) < 0) o.items.push(r.name);
    });
  });
  const used = {};
  try { hxReadInvoices_().forEach(function (inv) { inv.checks.forEach(function (c) { used[String(c).split('@')[0]] = inv.no || inv.id; }); }); } catch (e) {}
  const strip = function (x) { return String(x).replace(/[(（][^)）]*[)）]/g, '').trim(); };
  const like = function (x, y) {
    const p = strip(x), q = strip(y); if (!p || !q) return false;
    if (p === q || p.indexOf(q) >= 0 || q.indexOf(p) >= 0) return true;
    let c = 0; for (let i = 0; i < p.length; i++) if (q.indexOf(p[i]) >= 0 && p.indexOf(p[i]) === i) c++;
    return c >= 2;
  };
  const score = function (names, g) { const hit = names.filter(function (n) { return g.items.some(function (w) { return like(n, w); }); }).length; return { hit: hit, sc: hit / (names.length + g.items.length - hit) }; };
  const fs = dateStr_(mondayOf_(ff)), ts = dateStr_(tt), out = [];
  Object.keys(SLIPS_MEMO_).forEach(function (id) {
    const m = id.match(/^R(\d{4})(\d{2})(\d{2})-/), rec = recs[id];
    if (!m || !rec) return;
    const mon = m[1] + '-' + m[2] + '-' + m[3];
    if (mon < fs || mon > ts) return;
    const rows = SLIPS_MEMO_[id].filter(function (x) { return x.kind !== '器材' || /-H/.test(id); }), per = rows.some(function (x) { return x.cls; });
    const U = {};
    rows.forEach(function (x) {
      const k = per ? String(x.sheet || 0) : 'all', u = U[k] = U[k] || { sheets: [], names: [], cls: '', amount: 0 };
      const n = x.name || x.slipName; if (n && u.names.indexOf(n) < 0) u.names.push(n);
      if (u.sheets.indexOf(Number(x.sheet) || 0) < 0) u.sheets.push(Number(x.sheet) || 0);
      if (x.cls) u.cls = x.cls; u.amount += Number(x.amount) || 0;
      if (x.date && !u.date) u.date = x.date;   // 銷貨單日期：只跟那天進貨的叫貨單比
    });
    Object.keys(U).forEach(function (k) {
      const u = U[k]; if (u.names.length < 3) return;
      const lvl = per ? 'C' : 'B', a = parseDate_(mon);
      let own = { hit: 0, sc: 0 }, best = null, bs = null;
      Object.keys(G).forEach(function (gk) {
        const g = G[gk]; if (g.lvl !== lvl || g.vendor !== rec.vendor) return;
        if (Math.abs(parseDate_(g.mon) - a) > 21 * 86400000) return;
        const s = score(u.names, g);
        if (g.id === id) { if (s.sc > own.sc) own = s; return; }
        if (u.date && !slipDayOk_(g, u.date)) return;   // 別天進貨的不推薦（菜商每週的菜都很像）
        if (!bs || s.sc > bs.sc) { bs = s; best = g; }
      });
      if (!best || bs.sc < own.sc + 0.2 || bs.hit < Math.max(3, own.hit + 2)) return;
      out.push({ id: id, vendor: rec.vendor, group: rec.group, from: mon, sheets: u.sheets.sort(), cls: u.cls, n: u.names.length, amount: Math.round(u.amount),
        own: { hit: own.hit }, best: { id: best.id, from: best.mon, group: best.group, dates: best.dates.slice().sort(), cls: best.cls, hit: bs.hit, items: best.items.slice(0, 10) }, used: used[id] || '' });
    });
  });
  return out.sort(function (x, y) { return x.id < y.id ? 1 : -1; }).slice(0, 80);
}

/**
 * 存過的銷貨單裡「某幾張」（第幾張）搬到別張叫貨單：銷貨單明細改編號、接在那張後面；兩邊的銷貨單金額重算。照片留在原本那張。
 * t = { id: 目標叫貨單編號, from: 那週星期一, group }
 */
function movePaper_(fromId, sheets, t) {
  fromId = clean_(fromId, 60); t = t || {};
  sheets = (sheets || []).map(Number);
  const recs = readSlipRecs_(), rec = recs[fromId];
  if (!rec) throw new Error('這張還沒存過銷貨單。');
  const used = hxReadInvoices_().filter(function (inv) { return inv.checks.some(function (c) { return String(c).split('@')[0] === fromId; }); })[0];
  if (used) throw new Error('這張已經拿去核銷了（發票 ' + (used.no || used.id) + '），請先到核銷把它取消勾選再搬。');
  const toId = clean_(t.id, 60), m = toId.match(/^R(\d{4})(\d{2})(\d{2})-/);
  if (!m || toId === fromId) throw new Error('要搬到哪一張不正確。');
  const from = m[1] + '-' + m[2] + '-' + m[3], group = clean_(t.group, 10), vendor = rec.vendor;
  if (recs[toId] && hxReadInvoices_().some(function (inv) { return inv.checks.some(function (c) { return String(c).split('@')[0] === toId; }); })) throw new Error('要搬過去的那張已經核銷了，不能再加。');
  const lock = waitLock_();
  let moved = 0, amt = 0;
  try {
    const st = readTable_(SHEET.slip, ['驗收編號']);
    let max = 0;
    st.rows.forEach(function (r) { if (String(r['驗收編號']).trim() === toId) max = Math.max(max, Number(r['第幾張']) || 0); });
    const map = {}; sheets.forEach(function (s, i) { map[s] = max + i + 1; });
    st.rows.forEach(function (r) {
      if (String(r['驗收編號']).trim() !== fromId || map[Number(r['第幾張']) || 0] === undefined) return;
      setCell_(st, r._row, '驗收編號', toId); setCell_(st, r._row, '送貨日期（起）', from); setCell_(st, r._row, '第幾張', map[Number(r['第幾張']) || 0]);
      moved++; amt += Number(r['金額']) || 0;
    });
    if (!moved) throw new Error('找不到要搬的那幾張（可能已經改過了），請重新整理。');
    const rt = readTable_(SLIP_REC, ['驗收編號']), now = new Date();
    const fr = rt.rows.filter(function (r) { return String(r['驗收編號']).trim() === fromId; })[0];
    if (fr) { setCell_(rt, fr._row, '銷貨單金額', Math.max(0, Math.round(((Number(fr['銷貨單金額']) || 0) - amt) * 100) / 100)); setCell_(rt, fr._row, '更新時間', now); setCell_(rt, fr._row, '更新人', CURRENT_USER_ || ''); }
    const tr = rt.rows.filter(function (r) { return String(r['驗收編號']).trim() === toId; })[0];
    if (tr) { setCell_(rt, tr._row, '銷貨單金額', Math.round(((Number(tr['銷貨單金額']) || 0) + amt) * 100) / 100); setCell_(rt, tr._row, '更新時間', now); setCell_(rt, tr._row, '更新人', CURRENT_USER_ || ''); }
    else appendRows_(SLIP_REC, [{ '驗收編號': toId, '送貨日期（起）': from, '廠商': vendor, '送貨組別': group, '銷貨單金額': Math.round(amt * 100) / 100, '備註': '（從 ' + fromId + ' 搬過來）', '更新時間': now, '更新人': CURRENT_USER_ || '' }]);
    SLIPS_MEMO_ = null;
  } finally {
    lock.releaseLock();
  }
  return { id: toId, moved: moved, amount: Math.round(amt) };
}

/** 月結對帳點一列：拿那一張叫貨單（或臨時銷貨單）的完整資料，直接打開銷貨單查看／修改 */
/**
 * 🔍 找送貨日：打廠商（代號或公司名）或品名，前後四週哪幾張叫貨單有，各是哪天上課用、銷貨單填了沒、單子上的日期。
 * vendors：網頁先把公司名換成的廠商代號。回傳 [{ id, vendor, group, from, useDates, items, slipDates, amount, checked }]
 */
function findDelivery_(q, vendors, around) {
  q = String(q || '').trim(); vendors = (vendors || []).map(String);
  if (!q && !vendors.length) return [];
  const a = mondayOf_(parseDate_(around) || today_());
  const by = {};
  purchaseRows_(dateStr_(addDays_(a, -28)), dateStr_(addDays_(a, 32))).forEach(function (r) {
    if (r.status === '草稿') return;
    const sv = SITE_VENDORS[r.vendor], v = sv ? sv.base : r.vendor;
    const g = sv ? (/生涯$/.test(r.group) ? '生涯' : '') : r.group;
    const vHit = vendors.indexOf(v) >= 0 || (q && v.indexOf(q) >= 0), iHit = q && String(r.name || '').indexOf(q) >= 0;
    const f = dateStr_(mondayOf_(parseDate_(r.date))), id = checkId_(f, v, g);
    const o = by[id] = by[id] || { id: id, vendor: v, group: g, from: f, useDates: [], items: [], hit: false };
    if (o.useDates.indexOf(r.date) < 0) o.useDates.push(r.date);
    if (iHit && o.items.indexOf(r.name) < 0) o.items.push(r.name);
    if (vHit || iHit) o.hit = true;
  });
  const recs = readSlipRecs_(), slips = slipsById_(), chk = {};
  return Object.keys(by).map(function (k) { return by[k]; }).filter(function (o) { return o.hit; }).map(function (o) {
    if (!chk[o.from]) chk[o.from] = readChecks_(o.from);
    const rec = recs[o.id], rows = slips[o.id] || [];
    o.useDates.sort();
    o.slipDates = rows.map(function (r) { return r.date; }).filter(function (d, i, x) { return d && x.indexOf(d) === i; }).sort();
    o.amount = rec ? rec.amount || 0 : 0; o.noSlip = !!(rec && rec.noSlip);
    o.checked = !!chk[o.from][o.id];
    delete o.hit;
    return o;
  }).sort(function (x, y) { return x.from.localeCompare(y.from) || x.vendor.localeCompare(y.vendor); }).slice(0, 40);
}

function getSlipBatch_(id) {
  id = String(id || '');
  const recs = readSlipRecs_();
  if (/^S\d{8}-/.test(id)) {
    const r = recs[id];
    if (!r) throw new Error('找不到這張臨時銷貨單，可能已經刪除了。');
    const x = extraSlips_(recs, r.date, r.date, r.vendor).filter(function (y) { return y.id === id; })[0];
    if (!x) throw new Error('找不到這張臨時銷貨單。');
    return { extra: x, vprices: readPrices_(), lastUnits: lastUnits_(), slipMem: SLIP_MEM_ };
  }
  const m = id.match(/^R(\d{4})(\d{2})(\d{2})-/);
  if (!m) throw new Error('叫貨單編號不正確。');
  const f = m[1] + '-' + m[2] + '-' + m[3], t = dateStr_(addDays_(parseDate_(f), 4));
  const wk = weekBatches_(purchaseRows_(f, t), f, readChecks_(f), readPrices_(), recs);
  const b = wk.batches.filter(function (x) { return x.id === id; })[0];
  if (!b) throw new Error('找不到這張叫貨單，可能叫貨單已經改過。');
  b.from = f; delete b.list; b.draft = readDrafts_()[id] || null;
  return { batch: b, lastUnits: lastUnits_(), slipMem: SLIP_MEM_ };
}

/**
 * 月結對帳畫面用：以「銷貨單上的日期」為主。
 * 填好銷貨單的：照單據日期算在哪個月（例如 12/1 送的貨、單子 11/27 開的 → 算 11 月；一張跨兩個月的照每行日期拆開）。
 * 還沒填銷貨單的（估算）：照送貨日期。核銷那邊還是用 getMonth_（勾過的紀錄不會亂掉）。
 */
function getMonthBySlip_(vendor, ym) {
  const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) throw new Error('月份不正確。');
  const y = Number(m[1]), mo = Number(m[2]) - 1;
  const ymOf = function (d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM'); };
  const ms = ym + '-01', me = dateStr_(new Date(y, mo + 1, 0));
  const cur = getMonth_(vendor, ym);
  if (!cur.vendor) return cur;
  const inM = function (d) { return d >= ms && d <= me; };
  const seen = {}, entries = [];
  [ymOf(new Date(y, mo - 1, 1)), ym, ymOf(new Date(y, mo + 1, 1))].forEach(function (k) {
    (k === ym ? cur : getMonth_(vendor, k)).entries.forEach(function (e) {
      const sd = e.slipDates || [];
      if (e.fromSlip && !e.stopped && sd.length) {
        const its = e.items.filter(function (x) { return inM(x.date || sd[0]); });
        if (!its.length || seen[e.id]) return;
        seen[e.id] = true;
        e.deliver = e.date;
        e.date = sd.filter(inM)[0] || sd[0];
        if (its.length !== e.items.length) { e.items = its; e.amount = round2_(its.reduce(function (n, x) { return n + (Number(x.amount) || 0); }, 0)); e.partial = true; }
        entries.push(e);
      } else if (k === ym && !seen[e.id]) { seen[e.id] = true; e.deliver = e.date; entries.push(e); }
    });
  });
  entries.sort(function (a, b) { return a.date.localeCompare(b.date) || a.label.localeCompare(b.label); });
  cur.entries = entries;
  return cur;
}

function getMonth_(vendor, ym) {
  const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) throw new Error('月份不正確。');
  const start = new Date(Number(m[1]), Number(m[2]) - 1, 1), end = new Date(Number(m[1]), Number(m[2]), 0);
  const ms = dateStr_(start), me = dateStr_(end);
  const first = mondayOf_(start);
  const rows = purchaseRows_(dateStr_(first), me), prices = readPrices_(), recs = readSlipRecs_();
  const vendors = {};
  rows.forEach(function (r) { const sv = SITE_VENDORS[r.vendor]; vendors[sv ? sv.base : r.vendor] = true; });
  extraSlips_(recs, ms, me).forEach(function (x) { vendors[x.vendor] = true; });
  vendor = clean_(vendor, 30);
  const out = { vendor: vendor, ym: ym, vendors: Object.keys(vendors).sort(), entries: [], record: null };
  if (!vendor) return out;
  const pr = prices[vendor] || {};
  for (let d = first; d <= end; d = addDays_(d, 7)) {
    const f = dateStr_(d), wk = weekBatches_(rows, f, readChecks_(f), prices, recs);
    wk.batches.filter(function (b) { return b.vendor === vendor; }).forEach(function (b) {
      const inMonth = b.list.filter(function (r) { return r.date >= ms && r.date <= me; });
      if (!inMonth.length) return;
      const dates = b.list.map(function (r) { return r.date; }).sort(), whole = inMonth.length === b.list.length;
      // 點總量的（乾貨、蛋）一週只送一次：照第一天算在哪個月
      if (!b.perClass && dates[0] < ms) return;
      const e = { id: b.id, label: b.label, date: inMonth.map(function (r) { return r.date; }).sort()[0], checked: !!b.check, items: [], amount: 0, estimated: false, noPrice: [],
        invs: b.slip ? b.slip.invs || [] : [], code: b.slip ? b.slip.code || '' : '' };
      // 照片明細：「銷貨單」分頁拍的照片、驗收時有問題品項的照片
      e.photos = b.slip ? (b.slip.photos || []) : [];
      e.itemPhotos = b.check ? (b.check.lines || []).filter(function (l) { return l.photos && l.photos.length; })
        .map(function (l) { return { name: (l.cls ? l.cls + ' ' : '') + l.name, status: l.status, note: l.note, photos: l.photos }; }) : [];
      const lineDate = {};
      b.lines.forEach(function (x) { lineDate[x.cls + '|' + x.name] = x.date || dates[0]; });
      const noSlip = !(b.slip && b.slip.amount > 0) && ((b.slip && b.slip.noSlip) || (b.stopAll && b.stopNote));
      if (noSlip) {
        // 颱風假、停課整張沒送：沒有銷貨單、不算錢
        e.stopped = noSlip; e.fromSlip = true;
      } else if (b.slip && whole && b.slip.amount > 0) {
        // 填了銷貨單金額：照填的（只填合計的沒有品項，列一行合計）
        b.slip.rows.forEach(function (x) {
          e.items.push({ cls: '', name: x.name || x.slipName, got: x.qty + ' ' + x.unit, price: x.price, amount: Number(x.amount) || 0, kind: x.kind || '食材', sheet: Number(x.sheet) || 0, date: x.date || '' });
        });
        if (!b.slip.rows.length) e.items.push({ cls: '', name: '銷貨單合計（只填合計，沒有品項）', got: '', price: '', amount: b.slip.amount });
        e.fromSlip = true;
        e.amount = b.slip.amount;
      } else if (b.check) {
        b.check.lines.forEach(function (l) {
          const dt = lineDate[l.cls + '|' + l.name] || dates[0];
          if (dt < ms || dt > me) return;
          e.items.push(estimateItem_(l.cls, l.name, l.got, pr[l.name], e));
        });
      } else {
        // 還沒驗收：照叫貨量估
        const tot = nameTotals_(b.perClass ? inMonth : b.list);
        Object.keys(tot).forEach(function (n) {
          const t0 = tot[n];
          e.items.push(estimateItem_('', n, t0.unit === '兩' ? fmtTotal_(t0.qty, '兩', n) : fmtQty_(t0.qty) + ' ' + t0.unit, pr[n], e));
        });
      }
      e.amount = round2_(e.amount);
      e.slipDates = slipDates_(b.slip);
      out.entries.push(e);
    });
  }
  // 臨時銷貨單（不在叫貨單裡的送貨）：照填的金額
  extraSlips_(recs, ms, me, vendor).forEach(function (x) {
    out.entries.push({ id: x.id, label: vendor + '（臨時銷貨單）', date: x.date, checked: true, extra: true, fromSlip: true, amount: round2_(x.slip.amount || 0), estimated: false, noPrice: [],
      invs: x.slip.invs || [], code: x.slip.code || '', slipDates: slipDates_(x.slip),
      photos: x.slip.photos, itemPhotos: [], items: x.slip.rows.map(function (r) { return { cls: '', name: r.name || r.slipName, got: r.qty + ' ' + r.unit, price: r.price, amount: Number(r.amount) || 0, kind: r.kind || '食材', sheet: Number(r.sheet) || 0, date: r.date || '' }; }) });
  });
  out.entries.sort(function (a, b) { return a.date.localeCompare(b.date) || a.label.localeCompare(b.label); });
  if (ss_().getSheetByName('月結對帳')) {
    const r = readTable_('月結對帳', ['廠商', '月份']).rows.filter(function (x) { return String(x['廠商']).trim() === vendor && monthStr_(x['月份']) === ym; })[0];
    if (r) out.record = { invoice: r['發票金額'], system: r['系統金額'], time: fmtDateTime_(r['對帳時間']), photos: String(r['發票照片'] || '').split(/\n+/).filter(Boolean), note: String(r['備註'] || '') };
  }
  return out;
}

function monthStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  return String(v || '').trim().replace(/^'/, '').replace(/\//g, '-').slice(0, 7);
}

/** 一項的金額 ≈ 數量 × 單價表的價格（單位不同時用重量換算） */
function estimateItem_(cls, name, got, p, e) {
  const q = parseQty_(got), it = { cls: cls, name: name, got: got, price: p ? p.price : '', amount: null, unit: p ? p.unit : '' };
  if (q && q.qty === 0) { it.amount = 0; return it; }
  if (!p) { e.noPrice.push(name); return it; }
  const qty = qtyIn_(q, p);
  if (qty === null) { e.noPrice.push(name + '（單位對不上）'); return it; }
  it.amount = round2_(qty * p.price);
  e.amount += it.amount; e.estimated = true;
  return it;
}

/** 數量 q（{qty, unit}）換成單價表那一項的單位：同單位、重量互換，或用「換算」（例如 1 K＝190 顆、1 罐＝1000 g）。換不了回傳 null */
function qtyIn_(q, p) {
  if (!q) return null;
  if (q.unit === p.unit) return q.qty;
  if (GRAMS[q.unit] && GRAMS[p.unit]) return q.qty * GRAMS[q.unit] / GRAMS[p.unit];
  const c = p.conv;
  if (c) {
    if (q.unit === c.unit) return q.qty / c.qty;
    if (GRAMS[q.unit] && GRAMS[c.unit]) return q.qty * GRAMS[q.unit] / GRAMS[c.unit] / c.qty;
  }
  return null;
}

/** 「1 斤 8 兩」「2000 g」「10 顆」「2斤半」「半斤」「0」→ { qty, unit } */
function parseQty_(s) {
  s = String(s || '').replace(/\s+/g, '');
  if (s === '' ) return null;
  if (/^0+(\.0+)?$/.test(s)) return { qty: 0, unit: '' };
  let m = s.match(/^半(斤|公斤)$/);
  if (m) return { qty: 0.5, unit: m[1] };
  m = s.match(/^([\d.]+)斤(半|([\d.]+)兩)?$/);
  if (m) return { qty: Number(m[1]) + (m[2] === '半' ? 0.5 : m[3] ? Number(m[3]) / 16 : 0), unit: '斤' };
  m = s.match(/^([\d.]+)(公斤|kg)半?$/i);
  if (m) return { qty: Number(m[1]) + (/半$/.test(s) ? 0.5 : 0), unit: '公斤' };
  m = s.match(/^([\d.]+)([^\d.]+)$/);
  if (m) return { qty: Number(m[1]), unit: ({ '克': 'g', 'G': 'g', '台斤': '斤', 'KG': '公斤', 'kg': '公斤' })[m[2]] || m[2] };
  return null;
}

/** 存對帳結果（同一家同一個月存一筆，重存會蓋掉） */
function saveMonth_(p) {
  const vendor = clean_(p.vendor, 30), ym = String(p.ym || '');
  if (!vendor || !/^\d{4}-\d{2}$/.test(ym)) throw new Error('資料不完整，請重新整理。');
  const sys = num_(p.system), inv = num_(p.invoice);
  if (inv === '') throw new Error('請填發票（或對帳單）上的金額。');
  const lock = waitLock_();
  try {
    ensureSheet_('月結對帳', MONTH_HEADERS);
    const t = readTable_('月結對帳', ['廠商', '月份']);
    const old = t.rows.filter(function (x) { return String(x['廠商']).trim() === vendor && monthStr_(x['月份']) === ym; });
    if (old.length) deleteRows_(t.sheet, old.map(function (r) { return r._row; }));
    appendRows_('月結對帳', [{ '廠商': vendor, '月份': "'" + ym, '系統金額': sys, '發票金額': inv, '差額': sys === '' ? '' : round2_(inv - sys),
      '對帳時間': new Date(), '發票照片': (p.photos || []).join('\n'), '備註': clean_(p.note, 200) }]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

// ---------------------------------------------------------------------
// 暫時儲存：點到一半先存到試算表（換平板、清掉瀏覽器資料也不會不見），完成驗收後刪掉
// ---------------------------------------------------------------------

function readDrafts_() {
  const out = {};
  if (!ss_().getSheetByName(SHEET.drafts)) return out;
  readTable_(SHEET.drafts, ['驗收編號', '內容']).rows.forEach(function (r) {
    const t = r['暫存時間'] instanceof Date ? r['暫存時間'] : null;
    out[String(r['驗收編號']).trim()] = { ts: t ? t.getTime() : 0, at: t ? Utilities.formatDate(t, tz_(), 'M/d HH:mm') : '', data: String(r['內容'] || '') };
  });
  return out;
}

/** id：驗收編號；data：JSON 字串（點到哪裡、實到、備註、照片、銷貨單金額…，不含簽名） */
function saveDraftRemote_(id, data) {
  id = String(id || '').trim();
  if (!/^R\d{8}-/.test(id)) throw new Error('驗收編號不正確，請重新整理。');
  data = String(data || '');
  if (data.length > 45000) throw new Error('內容太多，存不進去（照片請少一點）。');
  try { JSON.parse(data); } catch (e) { throw new Error('內容格式不正確。'); }
  const lock = waitLock_();
  try {
    ensureSheet_(SHEET.drafts, DRAFT_HEADERS);
    dropDraft_(id);
    const now = new Date();
    appendRows_(SHEET.drafts, [{ '驗收編號': id, '暫存時間': now, '內容': data }]);
    return { ts: now.getTime(), at: Utilities.formatDate(now, tz_(), 'M/d HH:mm') };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 銷貨單打到一半：自動存一份到試算表（「驗收暫存」分頁，編號前面加 S:），換電腦、換手機打開也接得下去。
 * 按「儲存銷貨單」後刪掉。
 */
function slipDraftSave_(id, data) {
  id = String(id || '').trim();
  if (!/^[RS]\d{8}-/.test(id)) return { skip: true };
  data = String(data || '');
  if (data.length > 45000) return { skip: true, tooBig: true };
  try { JSON.parse(data); } catch (e) { throw new Error('內容格式不正確。'); }
  const lock = waitLock_();
  try {
    ensureSheet_(SHEET.drafts, DRAFT_HEADERS);
    dropDraft_('S:' + id);
    const now = new Date();
    appendRows_(SHEET.drafts, [{ '驗收編號': 'S:' + id, '暫存時間': now, '內容': data }]);
    return { ts: now.getTime(), at: Utilities.formatDate(now, tz_(), 'M/d HH:mm') };
  } finally { lock.releaseLock(); }
}
function slipDraftGet_(id) {
  id = String(id || '').trim();
  const d = readDrafts_()['S:' + id];
  return d ? d : null;
}
/** 「清掉、重新點」：刪掉試算表裡的暫存 */
function dropDraftRemote_(id) {
  id = String(id || '').trim();
  if (!/^R\d{8}-/.test(id)) return { ok: true };
  const lock = waitLock_();
  try { dropDraft_(id); } finally { lock.releaseLock(); }
  return { ok: true };
}

function dropDraft_(id) {
  if (!ss_().getSheetByName(SHEET.drafts)) return;
  const t = readTable_(SHEET.drafts, ['驗收編號']);
  const old = t.rows.filter(function (r) { return String(r['驗收編號']).trim() === id; });
  if (old.length) deleteRows_(t.sheet, old.map(function (r) { return r._row; }));
}

// ---------------------------------------------------------------------
// 問題追蹤
// ---------------------------------------------------------------------

/** all = true 連處理完的一起列（最近 60 天） */
function getIssues_(all) {
  const sh = ss_().getSheetByName(SHEET.lines);
  if (!sh || sh.getLastRow() < 2) return { list: [], states: ISSUE_STATES, pending: draftIssues_() };
  const checks = {};
  if (ss_().getSheetByName(SHEET.checks)) readTable_(SHEET.checks, ['驗收編號']).rows.forEach(function (r) {
    checks[String(r['驗收編號']).trim()] = { from: purchaseDate_(r['送貨日期（起）']), to: purchaseDate_(r['送貨日期（迄）']),
      time: fmtDateTime_(r['驗收時間']), photos: String(r['銷貨單照片'] || '').split(/\n+/).filter(Boolean) };
  });
  const recs = readSlipRecs_();   // 「銷貨單」分頁存的照片
  Object.keys(checks).forEach(function (id) { if (recs[id] && recs[id].photos.length) checks[id].photos = recs[id].photos; });
  const since = dateStr_(addDays_(today_(), -60));
  const list = readTable_(SHEET.lines, ['驗收編號', '狀態']).rows.filter(function (r) {
    const st = String(r['狀態'] || '').trim();
    if (!st || st === '到齊' || st === '停送') return false;
    const done = String(r['處理狀態'] || '').trim() && String(r['處理狀態']).trim() !== '待處理';
    const c = checks[String(r['驗收編號']).trim()];
    return all ? !c || c.from >= since : !done;
  }).map(function (r) {
    const id = String(r['驗收編號']).trim(), c = checks[id] || {};
    return { row: r._row, id: id, vendor: String(r['廠商'] || ''), group: String(r['送貨組別'] || ''), from: c.from || '', to: c.to || '', time: c.time || '',
      photos: c.photos || [], cls: String(r['班級'] || ''), name: String(r['食材名稱'] || ''), expect: String(r['應到'] || ''), got: String(r['實到'] || ''),
      status: String(r['狀態'] || ''), note: String(r['備註'] || ''), state: String(r['處理狀態'] || '待處理') || '待處理',
      doneTime: fmtDateTime_(r['處理時間']), doneNote: String(r['處理備註'] || ''), itemPhotos: photoList_(r['照片']) };
  });
  return { list: list, states: ISSUE_STATES, pending: draftIssues_() };
}

/** 暫時儲存（還沒完成驗收）裡標了缺貨、少送…的品項，先列在問題追蹤，免得忘記 */
function draftIssues_() {
  const out = [], drafts = readDrafts_();
  Object.keys(drafts).forEach(function (id) {
    const m = id.match(/^R(\d{4})(\d{2})(\d{2})-(.+)$/);
    if (!m) return;
    let d = null;
    try { d = JSON.parse(drafts[id].data); } catch (e) { return; }
    const items = [];
    Object.keys(d && d.marks || {}).forEach(function (k) {
      const x = d.marks[k], st = x && x.status;
      if (!st || st === '到齊' || st === '停送') return;
      const p = k.split('|');
      items.push({ cls: p[0] || '', name: p[1] || k, status: st, got: String(x.got || ''), note: String(x.note || '') });
    });
    if (!items.length) return;
    const rest = m[4].split('-');
    out.push({ id: id, from: m[1] + '-' + m[2] + '-' + m[3], vendor: rest[0], group: rest.slice(1).join('-'), at: drafts[id].at, items: items });
  });
  return out.sort(function (a, b) { return a.from < b.from ? -1 : a.from > b.from ? 1 : 0; });
}

/** 記錄問題的處理結果：rows = 驗收明細的列號 */
function setIssues_(rows, state, note) {
  if (ISSUE_STATES.indexOf(state) < 0) throw new Error('處理狀態不正確。');
  const lock = waitLock_();
  try {
    const t = readTable_(SHEET.lines, ['驗收編號', '處理狀態']);
    (rows || []).forEach(function (row) {
      const r = t.rows.find(function (x) { return x._row === Number(row); });
      if (!r) return;
      setCell_(t, r._row, '處理狀態', state);
      setCell_(t, r._row, '處理時間', state === '待處理' ? '' : new Date());
      if (note !== undefined && note !== null) setCell_(t, r._row, '處理備註', clean_(note, 100));
    });
  } finally {
    lock.releaseLock();
  }
  return getIssues_(false);
}

// ---------------------------------------------------------------------
// 單位換算（跟訂貨系統 ③ 叫貨單一樣）
// ---------------------------------------------------------------------

const GRAMS = { 'g': 1, '公斤': 1000, '斤': 600, '兩': 37.5, 'T': 15, 't': 5 };   // 1 大T＝15 g、1 小T＝5 g（跟訂貨系統一樣）
const COUNT_UNITS = { '個': '顆', '粒': '顆', '顆': '顆', '根': '條', '支': '條', '條': '條' };
const EGG_GRAMS = 50;
function isEgg_(name) { return String(name || '').trim() === '雞蛋'; }
function gramVendor_(v) { return /^[EF]/.test(v || ''); }
function convertUnit_(qty, unit, vendor, name) {
  if (GRAMS[unit] && isEgg_(name)) return { qty: Math.round(qty * GRAMS[unit] / EGG_GRAMS * 100) / 100, unit: '顆' };
  if (!GRAMS[unit]) return { qty: qty, unit: COUNT_UNITS[unit] || unit };
  if (gramVendor_(vendor)) return { qty: Math.round(qty * GRAMS[unit] * 100) / 100, unit: 'g' };
  const target = /^[AB]/.test(vendor || '') ? '兩' : '公斤';
  return { qty: Math.round(qty * GRAMS[unit] / GRAMS[target] * 100) / 100, unit: target };
}
function vendorQty_(qty, unit, vendor, name) {
  if (gramVendor_(vendor) && GRAMS[unit] && !isEgg_(name)) return Math.ceil(Number(qty) * GRAMS[unit] - 1e-6) + ' g';
  const cv = convertUnit_(Number(qty), unit, vendor, name);
  if (cv.unit === '兩' || (cv.unit === '顆' && isEgg_(name) && GRAMS[unit])) return fmtTotal_(cv.qty, cv.unit, name);
  return fmtQty_(qty) + ' ' + unit;
}
function fmtTotal_(qty, unit, name) {
  if (unit === '兩') {
    const n = Math.ceil(qty - 1e-6), jin = Math.floor(n / 16), liang = n % 16;
    return jin ? jin + ' 斤' + (liang ? ' ' + liang + ' 兩' : '') : n + ' 兩';
  }
  if (unit === '顆' && isEgg_(name)) return Math.ceil(qty - 1e-6) + ' 顆';
  if (unit === 'g') return Math.ceil(qty - 1e-6) + ' g';
  return fmtQty_(qty) + ' ' + unit;
}
function fmtQty_(n) { return String(Math.round(Number(n) * 100) / 100); }

// ---------------------------------------------------------------------
// 核銷專區：發票（一張發票包含哪幾次送貨）→ 拆到各經費類別 → 各類別經手人確認「已核銷」→ 統計表
// 跟驗收（點貨）分開：只讀驗收的結果，不改驗收紀錄
// ---------------------------------------------------------------------

const HX_INVOICE_HEADERS = ['發票編號', '廠商', '發票號碼', '發票日期', '發票金額', '涵蓋方式', '起', '迄', '驗收編號', '系統金額', '發票照片', '備註', '建立時間', '建立人', '銷貨單照片', '送貨照片'];   // 銷貨單照片：核銷時另外拍的（收據、另外叫料）；送貨照片：勾的銷貨單的照片（存檔時記下）
const HX_ALLOC_HEADERS = ['發票編號', '類別', '金額', '經手人', '狀態', '核銷日期', '核銷人', '明細', '經費編號', '簽核紀錄'];   // 簽核紀錄：一關一行「關卡|按的人|時間」   // 經費編號：「C30033=18400、C30034=9200」   // 明細：這一類填的好幾筆，例如「150+80+20」
const HX_LINE_HEADERS = ['發票編號', '發票號碼', '發票日期', '金額', '照片', '備註', '付款方式', '付款對象'];   // 付款方式：匯款／現金／回科辦現金／老師先墊／廠商月結
// 另外叫料：不在叫貨單裡的（臨時電話加叫、系統外的商店、活動用、老師先買後報帳），一項一列，金額算進那一類
const HX_EXTRA_HEADERS = ['發票編號', '日期', '品名', '金額', '類別', '購買人', '備註', '含在分配'];   // 含在分配＝是：發票為了湊足經費編號金額開的品項，錢已經算在類別分配（經費編號）裡，不再另外加   // 一筆核銷可以有好幾張發票（「發票編號」是這筆核銷的編號）
const HX_CAT_HEADERS = ['類別', '經手人', '排序', '再確認', '隱藏'];   // 隱藏：打勾的類別整個核銷系統都不列（新增核銷、預算、經費編號、統計），舊發票不動
   // 經手人可以好幾位（、隔開，誰都可以按）；再確認：經手人之後還要誰確認，照順序，例如「組長、主任」
const HX_BUDGET_HEADERS = ['預算編號', '類別', '名稱', '起', '迄', '預算', '備註', '更新時間', '更新人'];
const HX_DEFAULT_CATS = ['國中技藝班（餐旅）', '國中技藝班（食品）', '特教班', '實習實作', '餐飲科科費', '國中生涯實作（三信）', '國中生涯實作（國中）', '未未成果展'];
// 類別改名：試算表裡舊的名字讀進來時換成新的（舊資料不用動，存檔時寫新的名字）
const HX_CAT_RENAME = { '餐飲科課費': '餐飲科科費' };
function hxCat_(v) { const k = String(v == null ? '' : v).trim(); return HX_CAT_RENAME[k] || k; }

/** 類別和經手人：[{ name, handler }]（第一次用會建「核銷類別」分頁，放預設的 8 類） */
function hxCats_() {
  const sh = ss_().getSheetByName('核銷類別');
  if (!sh || sh.getLastRow() < 2) {
    ensureSheet_('核銷類別', HX_CAT_HEADERS);
    if (ss_().getSheetByName('核銷類別').getLastRow() < 2) appendRows_('核銷類別', HX_DEFAULT_CATS.map(function (n, i) { return { '類別': n, '經手人': '', '排序': i + 1 }; }));
  }
  return readTable_('核銷類別', ['類別']).rows.filter(function (r) { return String(r['類別']).trim(); })
    .sort(function (a, b) { return (Number(a['排序']) || 99) - (Number(b['排序']) || 99); })
    .map(function (r) { const h = r['隱藏']; return { name: hxCat_(r['類別']), handler: String(r['經手人'] || '').trim(), review: String(r['再確認'] || '').trim(), hidden: h === true || /^(TRUE|是|1|v|✓)$/i.test(String(h || '').trim()) }; });
}

/** 存類別設定：list = [{ name, handler }]，照順序 */
function hxSaveCats_(list) {
  list = (list || []).map(function (x) { return { name: clean_(x.name, 30), handler: clean_(x.handler, 60), review: clean_(x.review, 60), hidden: !!x.hidden }; }).filter(function (x) { return x.name; });
  if (!list.length) throw new Error('至少要有一個類別。');
  if (list.every(function (x) { return x.hidden; })) throw new Error('至少要留一個類別不隱藏。');
  const seen = {};
  list.forEach(function (x) { if (seen[x.name]) throw new Error('類別「' + x.name + '」重複了。'); seen[x.name] = true; });
  const lock = waitLock_();
  try {
    ensureSheet_('核銷類別', HX_CAT_HEADERS);
    const t = readTable_('核銷類別', ['類別']);
    if (t.rows.length) deleteRows_(t.sheet, t.rows.map(function (r) { return r._row; }));
    appendRows_('核銷類別', list.map(function (x, i) { return { '類別': x.name, '經手人': x.handler, '排序': i + 1, '再確認': x.review, '隱藏': x.hidden ? '是' : '' }; }));
  } finally {
    lock.releaseLock();
  }
  return hxCats_();
}

function hxReadInvoices_() {
  const out = [], by = {};
  if (ss_().getSheetByName('核銷發票')) readTable_('核銷發票', ['發票編號']).rows.forEach(function (r) {
    const id = String(r['發票編號']).trim();
    if (!id) return;
    const d = r['發票日期'] instanceof Date ? dateStr_(r['發票日期']) : String(r['發票日期'] || '').replace(/^'/, '');
    by[id] = { id: id, vendor: String(r['廠商'] || ''), no: String(r['發票號碼'] || '').replace(/^'/, ''), date: d, amount: Number(r['發票金額']) || 0,
      mode: String(r['涵蓋方式'] || ''), from: r['起'] instanceof Date ? dateStr_(r['起']) : String(r['起'] || '').replace(/^'/, ''),
      to: r['迄'] instanceof Date ? dateStr_(r['迄']) : String(r['迄'] || '').replace(/^'/, ''),
      checks: String(r['驗收編號'] || '').split(/\n+/).filter(Boolean), system: r['系統金額'] === '' ? '' : Number(r['系統金額']),
      photos: String(r['發票照片'] || '').split(/\n+/).filter(Boolean), slipPhotos: String(r['銷貨單照片'] || '').split(/\n+/).filter(Boolean), autoPhotos: String(r['送貨照片'] || '').split(/\n+/).filter(Boolean), note: String(r['備註'] || ''), created: fmtDateTime_(r['建立時間']), by: String(r['建立人'] || ''), allocs: [], lines: [], extras: [] };
    out.push(by[id]);
  });
  if (ss_().getSheetByName('核銷分配')) readTable_('核銷分配', ['發票編號', '類別']).rows.forEach(function (r) {
    const inv = by[String(r['發票編號']).trim()];
    if (!inv) return;
    const amt = Number(r['金額']) || 0, parts = String(r['明細'] === undefined ? '' : r['明細']).replace(/^'/, '').split('+').map(Number).filter(function (n) { return !isNaN(n) && n; });
    inv.allocs.push({ cat: hxCat_(r['類別']), amount: amt, parts: parts.length || String(r['明細'] || '').replace(/^'/, '') === '0' ? parts : [amt], handler: String(r['經手人'] || ''), status: String(r['狀態'] || '待核銷'),
      doneDate: r['核銷日期'] instanceof Date ? dateStr_(r['核銷日期']) : String(r['核銷日期'] || ''), doneBy: String(r['核銷人'] || ''), signs: hxSigns_(r['簽核紀錄']),
      codes: String(r['經費編號'] || '').split(/[、,，\n]+/).map(function (x) { const m = x.trim().match(/^([A-Za-z0-9-]+)=([\d.]+)$/); return m ? { code: m[1], amount: Number(m[2]) } : null; }).filter(Boolean) });
  });
  if (ss_().getSheetByName('核銷發票明細')) readTable_('核銷發票明細', ['發票編號']).rows.forEach(function (r) {
    const inv = by[String(r['發票編號']).trim()];
    if (!inv) return;
    inv.lines.push({ no: String(r['發票號碼'] || '').replace(/^'/, ''), date: r['發票日期'] instanceof Date ? dateStr_(r['發票日期']) : String(r['發票日期'] || '').replace(/^'/, ''),
      amount: Number(r['金額']) || 0, photos: String(r['照片'] || '').split(/\n+/).filter(Boolean), note: String(r['備註'] || ''),
      pay: String(r['付款方式'] || '').trim(), payee: String(r['付款對象'] || '').trim() });
    // 以前寫在備註的「匯款給鎧澤老師」「回科辦-現金」：讀成付款方式／對象
    const L = inv.lines[inv.lines.length - 1], m = L.note.match(/^匯款給\s*(.+)$/);
    if (!L.pay && m) { L.pay = '匯款'; L.payee = L.payee || m[1].trim(); L.guess = true; }
    else if (!L.pay && /^回科辦/.test(L.note)) { L.pay = '回科辦現金'; L.payee = L.payee || '科辦'; L.guess = true; }
  });
  if (ss_().getSheetByName('核銷另外叫料')) readTable_('核銷另外叫料', ['發票編號']).rows.forEach(function (r) {
    const inv = by[String(r['發票編號']).trim()];
    if (!inv) return;
    inv.extras.push({ date: r['日期'] instanceof Date ? dateStr_(r['日期']) : String(r['日期'] || '').replace(/^'/, ''), name: String(r['品名'] || ''), amount: Number(r['金額']) || 0,
      cat: hxCat_(r['類別']), buyer: String(r['購買人'] || ''), note: String(r['備註'] || ''), fill: String(r['含在分配'] || '').trim() === '是' });
  });
  // 舊的（只有一張發票、還沒有明細的）
  out.forEach(function (inv) { if (!inv.lines.length) inv.lines.push({ no: inv.no, date: inv.date, amount: inv.amount, photos: inv.photos }); });
  return out.sort(function (a, b) { return b.date.localeCompare(a.date) || b.created.localeCompare(a.created); });
}

/** 核銷首頁：類別、廠商、發票（可以篩廠商、發票月份 'yyyy-MM'） */
function hxGet_(vendor, ym) {
  const cats = hxCats_();
  let list = hxReadInvoices_();
  const vendors = {};
  list.forEach(function (x) { vendors[x.vendor] = true; });
  // 最近三個月有叫貨的廠商也列進選單
  const now = today_();
  purRowsSince_(dateStr_(addDays_(now, -100))).forEach(function (r) {
    const d = parseDate_(purchaseDate_(r['送貨日期']));
    if (!d || d < addDays_(now, -100)) return;
    const v = String(r['廠商'] || '').trim(), sv = SITE_VENDORS[v];
    if (v) vendors[sv ? sv.base : v] = true;
  });
  const rc = readSlipRecs_();   // 臨時銷貨單的廠商（例如全聯）也列進選單
  Object.keys(rc).forEach(function (id) { if (/^S\d{8}-/.test(id) && rc[id].vendor) vendors[rc[id].vendor] = true; });
  const budgets = hxBudgets_(list), codes = hxCodes_(list);
  const mp = hxStepMaps_(codes);
  list.forEach(function (inv) { inv.allocs.forEach(function (a) { a.steps = hxSteps_(a, mp.cat, mp.code); }); });
  if (vendor) list = list.filter(function (x) { return x.vendor === vendor; });
  if (ym) list = list.filter(function (x) { return x.date.slice(0, 7) === ym; });
  return { cats: cats, vendors: Object.keys(vendors).filter(Boolean).sort(), invoices: list, budgets: budgets, codes: codes, me: CURRENT_USER_ };
}

/** 這家廠商在 from～to 之間的每一次送貨（驗收）：金額、各班金額，已經算進哪張發票 */
/**
 * 一次送貨開了好幾張發票（超過經費編號的預算，廠商拆成兩張銷貨單、兩張發票）：照發票拆開，各自拿去不同筆核銷。
 * 紙本張數跟發票張數一樣時，第 1 張發票＝第 1 張紙本銷貨單的品項（照順序）。回傳 null＝不用拆
 */
function entryInvParts_(e) {
  const iv = (e.invs || []).filter(function (x) { return x.no; });
  if (iv.length < 2) return null;
  const sheets = e.items.map(function (x) { return Number(x.sheet) || 0; }).filter(function (n, i, a) { return n && a.indexOf(n) === i; }).sort(function (a, b) { return a - b; });
  const given = iv.reduce(function (n, x) { return n + (x.amount === '' ? 0 : Number(x.amount) || 0); }, 0), blank = iv.filter(function (x) { return x.amount === ''; });
  return iv.map(function (x, i) {
    const sh = sheets.length === iv.length ? sheets[i] : 0;
    const amount = x.amount === '' ? (x === blank[0] ? Math.max(0, round2_(e.amount - given)) : 0) : Number(x.amount) || 0;
    return { no: String(x.no).toUpperCase(), date: x.date || '', amount: amount, code: x.code || e.code || '', sheet: sh, photos: x.photos || [],
      items: sh ? e.items.filter(function (y) { return (Number(y.sheet) || 0) === sh; }) : e.items };
  });
}
function hxCandidates_(vendor, from, to, exceptId) {
  vendor = clean_(vendor, 30);
  const f = parseDate_(from), t = parseDate_(to);
  if (!vendor || !f || !t) throw new Error('請選廠商和日期。');
  if (t < f) throw new Error('迄日不能早於起日。');
  if ((t - f) / 86400000 > 190) throw new Error('一次最多查半年。');
  const used = {};
  hxReadInvoices_().forEach(function (inv) { if (inv.id !== exceptId) inv.checks.forEach(function (c) { used[c] = inv.no || inv.id; }); });
  const out = [];
  for (let m = new Date(f.getFullYear(), f.getMonth(), 1); m <= t; m = new Date(m.getFullYear(), m.getMonth() + 1, 1)) {
    const ym = Utilities.formatDate(m, tz_(), 'yyyy-MM');
    getMonth_(vendor, ym).entries.forEach(function (e) {
      if (e.date < dateStr_(f) || e.date > dateStr_(t) || e.stopped) return;   // 停送的沒有錢，不用核銷
      const sums = function (items, scale) {
        const byCls = {}, byKind = {};
        items.forEach(function (x) { const a = (Number(x.amount) || 0) * scale, k = x.cls || '', kd = x.kind || '食材'; byCls[k] = round2_((byCls[k] || 0) + a); byKind[kd] = round2_((byKind[kd] || 0) + a); });
        return { byCls: byCls, byKind: byKind };
      };
      const base = e.id + '@' + ym, parts = entryInvParts_(e);
      if (!parts) {
        const s0 = sums(e.items, 1);
        out.push({ key: base, id: e.id, date: e.date, label: e.label, checked: e.checked, amount: e.amount, estimated: e.estimated, fromSlip: !!e.fromSlip, invs: e.invs || [], code: e.code || '', photos: e.photos || [],
          noPrice: e.noPrice.length, byCls: s0.byCls, byKind: s0.byKind, items: e.items, usedBy: used[base] || '' });
        return;
      }
      // 好幾張發票：一張發票一個選項（以前整張勾過的，每張都算已用）
      parts.forEach(function (pt) {
        const itAmt = pt.items.reduce(function (n, x) { return n + (Number(x.amount) || 0); }, 0), s1 = sums(pt.items, pt.sheet ? 1 : (e.amount ? pt.amount / e.amount : 0));
        const k = base + '#' + pt.no;
        out.push({ key: k, id: e.id, photos: e.photos || [], date: e.date, label: e.label + '・發票 ' + pt.no + (pt.sheet ? '（第 ' + pt.sheet + ' 張）' : ''), checked: e.checked, amount: pt.amount, estimated: e.estimated, fromSlip: !!e.fromSlip,
          invs: [{ no: pt.no, date: pt.date, amount: pt.amount, code: pt.code, photos: pt.photos }], code: pt.code, noPrice: e.noPrice.length, byCls: s1.byCls, byKind: s1.byKind, items: pt.items,
          itemsAmt: round2_(itAmt), usedBy: used[k] || used[base] || '' });
      });
    });
  }
  return out.sort(function (a, b) { return a.date.localeCompare(b.date); });
}

/**
 * 新增／修改一筆核銷：p = { id?, vendor, lines:[{no, date, amount, photos}]（好幾張發票）, mode, from, to, checks:[key], system, note,
 *   allocs:[{cat, parts:[金額…]}]（每一類可以填好幾筆） }
 */
function hxUrls_(l) { return (l || []).filter(function (u, i, a) { return /^https:\/\/(drive|docs)\.google\.com\//.test(String(u)) && a.indexOf(u) === i; }).slice(0, 60); }
function hxSaveInvoice_(p) {
  const vendor = clean_(p.vendor, 30);
  if (!vendor) throw new Error('請填廠商（不在系統裡的商店也可以直接打名字）。');
  const lines = (p.lines || []).map(function (l) { return { no: clean_(l.no, 30), date: parseDate_(l.date) ? dateStr_(parseDate_(l.date)) : '', amount: round2_(Number(l.amount) || 0), photos: (l.photos || []).slice(0, 20), note: clean_(l.note, 100), pay: clean_(l.pay, 20), payee: clean_(l.payee, 40) }; })
    .filter(function (l) { return l.no || l.amount || l.photos.length; });
  if (!lines.length) throw new Error('請至少填一張發票。');
  lines.forEach(function (l, i) {
    if (!l.date) throw new Error('第 ' + (i + 1) + ' 張發票沒有填日期。');
    if (!(l.amount > 0)) throw new Error('第 ' + (i + 1) + ' 張發票沒有填金額。');
  });
  const amount = round2_(lines.reduce(function (n, l) { return n + l.amount; }, 0));
  p.date = lines.map(function (l) { return l.date; }).sort().pop();   // 統計表照最後一張發票的月份
  p.no = lines.map(function (l) { return l.no; }).filter(Boolean).join('、');
  p.photos = [].concat.apply([], lines.map(function (l) { return l.photos; }));
  const cats = hxCats_(), handler = {};
  cats.forEach(function (c) { handler[c.name] = c.handler; });
  const extras = (p.extras || []).map(function (x) {
    return { date: parseDate_(x.date) ? dateStr_(parseDate_(x.date)) : '', name: clean_(x.name, 60), amount: round2_(Number(x.amount) || 0), cat: clean_(x.cat, 30), buyer: clean_(x.buyer, 30), note: clean_(x.note, 100), fill: !!x.fill };
  }).filter(function (x) { return x.name || x.amount; });
  extras.forEach(function (x, i) {
    if (!x.name) throw new Error('另外叫料第 ' + (i + 1) + ' 項沒有填品名。');
    if (!x.amount) throw new Error('另外叫料「' + x.name + '」沒有填金額。');
    if (!x.cat) throw new Error('另外叫料「' + x.name + '」沒有選類別。');
  });
  // 每一類＝自己填的幾筆（明細）＋另外叫料這一類的金額
  const byCat = {};
  (p.allocs || []).forEach(function (a) {
    const c = clean_(a.cat, 30), parts = (a.parts || [a.amount]).map(Number).filter(function (n) { return !isNaN(n) && n; });
    const codes = (a.codes || []).map(function (x) { return { code: clean_(x.code, 20).replace(/[^A-Za-z0-9-]/g, ''), amount: round2_(Number(x.amount) || 0) }; }).filter(function (x) { return x.code && x.amount > 0; });
    if (c) { const o = byCat[c] = byCat[c] || { parts: [], extra: 0, codes: [] }; o.parts = o.parts.concat(parts); o.codes = (o.codes || []).concat(codes); }
  });
  extras.forEach(function (x) { if (!x.fill) (byCat[x.cat] = byCat[x.cat] || { parts: [], extra: 0 }).extra = round2_(byCat[x.cat].extra + x.amount); });
  const allocs = Object.keys(byCat).map(function (c) {
    const o = byCat[c];
    return { cat: c, parts: o.parts, codes: o.codes || [], amount: round2_(o.parts.reduce(function (n, x) { return n + x; }, 0) + o.extra) };
  }).filter(function (a) { return a.amount; });
  if (!allocs.length) throw new Error('請把發票金額拆到類別。');
  const sum = round2_(allocs.reduce(function (n, a) { return n + a.amount; }, 0));
  if (Math.abs(sum - amount) >= 1) throw new Error('各類別合計 $' + sum + '，跟發票合計 $' + amount + ' 不一樣。');
  allocs.forEach(function (a) { if (handler[a.cat] === undefined) throw new Error('沒有「' + a.cat + '」這個類別。'); });
  hxEnsureSheets_();   // 建分頁、補欄位放在鎖外面（第一次比較慢，不要卡住別人）
  const lock = waitLock_();
  try {
    let id = clean_(p.id, 40), old = {};
    if (id) {
      const ti = readTable_('核銷發票', ['發票編號']), ta = readTable_('核銷分配', ['發票編號', '類別']);
      const ri = ti.rows.filter(function (r) { return String(r['發票編號']).trim() === id; });
      if (!ri.length) throw new Error('找不到這張發票，可能被刪掉了。');
      const ra = ta.rows.filter(function (r) { return String(r['發票編號']).trim() === id; });
      ra.forEach(function (r) { old[hxCat_(r['類別'])] = r; });   // 已核銷的類別：金額沒改就保留核銷狀態
      deleteRows_(ta.sheet, ra.map(function (r) { return r._row; }));
      deleteRows_(ti.sheet, ri.map(function (r) { return r._row; }));
      ['核銷發票明細', '核銷另外叫料'].forEach(function (n) {
        const tl = readTable_(n, ['發票編號']);
        deleteRows_(tl.sheet, tl.rows.filter(function (r) { return String(r['發票編號']).trim() === id; }).map(function (r) { return r._row; }));
      });
    } else {
      id = 'HX' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    }
    appendRows_('核銷發票', [{ '發票編號': id, '廠商': vendor, '發票號碼': "'" + clean_(p.no, 300), '發票日期': "'" + dateStr_(parseDate_(p.date)), '發票金額': amount,
      '涵蓋方式': p.mode === 'range' ? '日期區間' : '勾選', '起': p.from ? "'" + p.from : '', '迄': p.to ? "'" + p.to : '', '驗收編號': (p.checks || []).join('\n'),
      '系統金額': p.system === '' || p.system === undefined ? '' : round2_(p.system), '發票照片': (p.photos || []).join('\n'), '備註': clean_(p.note, 200),
      '建立時間': new Date(), '建立人': CURRENT_USER_,
      '銷貨單照片': hxUrls_(p.slipPhotos).join('\n'), '送貨照片': hxUrls_(p.autoPhotos).slice(0, 60).join('\n') }]);
    appendRows_('核銷分配', allocs.map(function (a) {
      const o = old[a.cat], keep = o && String(o['狀態']) === '已核銷' && Math.abs((Number(o['金額']) || 0) - a.amount) < 0.01;
      return { '發票編號': id, '類別': a.cat, '金額': a.amount, '經手人': handler[a.cat] || '', '狀態': keep ? '已核銷' : '待核銷',
        '核銷日期': keep ? o['核銷日期'] : '', '核銷人': keep ? o['核銷人'] : '', '明細': "'" + (a.parts.length ? a.parts.join('+') : '0'),
        '經費編號': a.codes.map(function (x) { return x.code + '=' + x.amount; }).join('、'),
        '簽核紀錄': o && Math.abs((Number(o['金額']) || 0) - a.amount) < 0.01 ? String(o['簽核紀錄'] || '') : '' };   // 金額沒改：已經確認的關卡留著
    }));
    if (extras.length) appendRows_('核銷另外叫料', extras.map(function (x) {
      return { '發票編號': id, '日期': x.date ? "'" + x.date : '', '品名': x.name, '金額': x.amount, '類別': x.cat, '購買人': x.buyer, '備註': x.note, '含在分配': x.fill ? '是' : '' };
    }));
    appendRows_('核銷發票明細', lines.map(function (l) {
      return { '發票編號': id, '發票號碼': "'" + l.no, '發票日期': "'" + l.date, '金額': l.amount, '照片': l.photos.join('\n'), '備註': l.note, '付款方式': l.pay, '付款對象': l.payee };
    }));
    return { id: id };
  } finally {
    lock.releaseLock();
  }
}

/** 核銷用到的分頁：沒有就建、缺欄位就補；檢查過記 6 小時，之後不再每次檢查 */
function hxEnsureSheets_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('hxSheetsOk6')) return;
  ensureSheet_('核銷發票', HX_INVOICE_HEADERS);
  ensureSheet_('核銷分配', HX_ALLOC_HEADERS);
  ensureSheet_('核銷發票明細', HX_LINE_HEADERS);
  ensureSheet_('核銷另外叫料', HX_EXTRA_HEADERS);
  if (ss_().getSheetByName('核銷類別')) ensureSheet_('核銷類別', HX_CAT_HEADERS);
  cache.put('hxSheetsOk6', '1', 6 * 3600);
}

// ---------------------------------------------------------------------
// 另外叫料快速 key：食材總表的品名（打字跳出來選）、從老師的訂單匯入
// ---------------------------------------------------------------------

/**
 * 列印請購單：這筆核銷勾的送貨，照銷貨單上每張選的「食材／器材」分開
 * 回傳 { vendor, date, amount, no, kinds: { 食材: { amount, items: [{ name, unit, qty, amount }] }, 器材: {…} } }
 */
function hxPrintData_(id) {
  const inv = hxReadInvoices_().filter(function (x) { return x.id === id; })[0];
  if (!inv) throw new Error('找不到這筆核銷，可能被刪掉了。');
  const kinds = {}, add = function (kind, name, qty, unit, amount) {
    const k = kinds[kind] = kinds[kind] || { amount: 0, items: [] };
    const n = String(name || '').trim() || '（沒有品名）', u = String(unit || '').trim();
    let it = k.items.filter(function (x) { return x.name === n && x.unit === u; })[0];
    if (!it) { it = { name: n, unit: u, qty: 0, amount: 0 }; k.items.push(it); }
    const q = Number(qty); if (q > 0) it.qty = Math.round((it.qty + q) * 10000) / 10000;
    it.amount = round2_(it.amount + (Number(amount) || 0)); k.amount = round2_(k.amount + (Number(amount) || 0));
  };
  const months = {};
  const onlyInv = {};   // 照發票拆開勾的：只印那張發票（那張紙本）的品項
  inv.checks.forEach(function (key) {
    const m = String(key).split('@'); if (!m[1]) return;
    const ym = m[1].split('#')[0], no = m[1].split('#')[1];
    (months[ym] = months[ym] || []).push(m[0]);
    if (no) (onlyInv[m[0]] = onlyInv[m[0]] || []).push(no);
  });
  Object.keys(months).forEach(function (ym) {
    getMonth_(inv.vendor, ym).entries.forEach(function (e) {
      if (months[ym].indexOf(e.id) < 0) return;
      let its = e.items;
      if (onlyInv[e.id]) { const pts = entryInvParts_(e) || []; its = [].concat.apply([], pts.filter(function (pt) { return onlyInv[e.id].indexOf(pt.no) >= 0; }).map(function (pt) { return pt.items; })); }
      its.filter(function (x, i, a) { return a.indexOf(x) === i; }).forEach(function (x) {
        const m = String(x.got || '').trim().match(/^([\d.]+)\s*(.*)$/);
        add(x.kind || '食材', x.name, m ? m[1] : '', m ? m[2] : '', x.amount);
      });
    });
  });
  inv.extras.forEach(function (x) { add(isGearV_(inv.vendor) ? '器材' : '食材', x.name, '', '', x.amount); });   // 另外叫料當食材
  return { id: inv.id, vendor: inv.vendor, date: inv.date, amount: inv.amount, no: inv.no, kinds: kinds };
}

/** 食材總表啟用中的品名：[[名稱, 別名, 廠商]]（快取 1 小時） */
function hxItems_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('hxItems2');
  if (hit) return JSON.parse(hit);
  const out = [];
  if (ss_().getSheetByName(SHEET.items)) readTable_(SHEET.items, ['食材名稱']).rows.forEach(function (r) {
    const n = String(r['食材名稱'] || '').trim();
    if (!n || (r['啟用'] !== undefined && String(r['啟用']).trim() !== '' && !isTrue_(r['啟用']))) return;
    out.push([n, String(r['別名'] || '').trim(), String(r['廠商'] || '').trim(), String(r['單位'] || '').trim()]);
  });
  try { cache.put('hxItems2', JSON.stringify(out), 3600); } catch (e) {}
  return out;
}

/**
 * 銷貨單上廠商的叫法（例如「大骨高湯罐」）加成食材總表某一樣（高湯罐）的別名：
 * 訂貨網算老師料單成本時，就對得到這張銷貨單的單價；老師打這個叫法也找得到。
 */
function addItemAlias_(itemName, alias) {
  itemName = clean_(itemName, 40); alias = clean_(alias, 40);
  if (!itemName || !alias) throw new Error('資料不完整。');
  if (itemName === alias) return { ok: true, items: hxItems_() };
  const lock = waitLock_();
  try {
    const t = readTable_(SHEET.items, ['食材名稱']);
    if (t.cols['別名'] === undefined) throw new Error('食材總表沒有「別名」欄，請先在訂貨網加一個別名（審核食材 → 別名）建立這一欄。');
    const key = function (v) { return String(v || '').replace(/[\s()（）\[\]【】]/g, '').toLowerCase(); };
    if (t.rows.some(function (r) { return key(r['食材名稱']) === key(alias); })) throw new Error('「' + alias + '」本身就是食材總表的另一樣，不能當別名。');
    const r = t.rows.filter(function (x) { return String(x['食材名稱']).trim() === itemName; })[0];
    if (!r) throw new Error('食材總表找不到「' + itemName + '」。');
    const list = String(r['別名'] || '').split(/[,，、]+/).map(function (x) { return x.trim(); }).filter(Boolean);
    if (list.indexOf(alias) < 0) list.push(alias);
    const v = list.join(',');
    if (v.length > 200) throw new Error('「' + itemName + '」的別名太多了。');
    wrSet_(t.sheet.getRange(r._row, t.cols['別名']), [[v]], '@');
    tableMemoClear_();
    CacheService.getScriptCache().remove('hxItems2');
  } finally {
    lock.releaseLock();
  }
  return { ok: true, items: hxItems_() };
}

/**
 * 老師的訂單（訂單總表＋歷史訂單），使用日期在 from～to：
 * [{ no, date, teacher, cls, project, dept, items: [{ name, qty, unit, vendor, bought }] }]（bought＝已經透過廠商叫貨）
 */
function hxOrders_(from, to, q) {
  const f = parseDate_(from), t = parseDate_(to);
  if (!f || !t) throw new Error('請選日期。');
  if ((t - f) / 86400000 > 92) throw new Error('日期範圍最多 3 個月。');
  const fs = dateStr_(f), ts = dateStr_(t), by = {}, words = String(q || '').trim().toLowerCase().split(/\s+/).filter(Boolean);
  ['訂單總表', '歷史訂單'].forEach(function (name) {
    if (!ss_().getSheetByName(name)) return;
    readTable_(name, ['訂單編號', '食材名稱']).rows.forEach(function (r) {
      const d = purchaseDate_(r['使用日期']), st = String(r['狀態'] || '').trim();
      if (d < fs || d > ts || st === '已取消') return;
      const no = String(r['訂單編號'] || '').trim(), n = String(r['食材名稱'] || '').trim();
      if (!no || !n) return;
      const o = by[no] = by[no] || { no: no, date: d, teacher: String(r['代訂對象老師'] || '').trim() || String(r['操作老師'] || '').trim(),
        cls: String(r['上課班級'] || '').trim(), project: String(r['實作項目'] || '').trim(), dept: String(r['科別'] || '').trim(), items: [] };
      o.items.push({ name: n, qty: r['數量'] === '' ? '' : Number(r['數量']) || r['數量'], unit: String(r['單位'] || '').trim(), vendor: String(r['廠商'] || '').trim(),
        bought: st === '已叫貨' && !isTrue_(r['不叫貨']) && String(r['廠商'] || '').trim() !== '自備' });
    });
  });
  let list = Object.keys(by).map(function (k) { return by[k]; });
  if (words.length) list = list.filter(function (o) {
    const hay = [o.teacher, o.cls, o.project, o.dept, o.items.map(function (x) { return x.name; }).join(' ')].join(' ').toLowerCase();
    return words.every(function (w) { return hay.indexOf(w) >= 0; });
  });
  list.sort(function (a, b) { return b.date.localeCompare(a.date) || a.cls.localeCompare(b.cls); });
  return { list: list.slice(0, 80), more: Math.max(0, list.length - 80) };
}

// ---------------------------------------------------------------------
// 經費編號（例如實習實作 C30033）：核銷時勾編號，這裡算每個編號用了多少、用在哪幾張發票
// ---------------------------------------------------------------------
function hxCodes_(invoices) {
  if (!ss_().getSheetByName('經費編號')) return [];
  const list = readTable_('經費編號', ['編號', '金額']).rows.filter(function (r) { return String(r['編號']).trim(); }).map(function (r) {
    return { code: String(r['編號']).trim(), name: String(r['實習課程名稱'] || r['名稱'] || '').trim(), amount: Number(r['金額']) || 0, vendors: String(r['廠商'] || '').trim(),
      month: String(r['開發票月份'] || '').trim(), cat: hxCat_(r['類別']), group: String(r['組別'] || '').trim(), note: String(r['備註'] || '').trim(), handler: String(r['經手人'] || '').trim(), used: 0, done: 0, uses: [] };
  });
  const by = {};
  list.forEach(function (c) { by[c.code] = c; });
  (invoices || hxReadInvoices_()).forEach(function (inv) {
    inv.allocs.forEach(function (a) {
      (a.codes || []).forEach(function (x) {
        const c = by[x.code];
        if (!c) return;
        c.used = round2_(c.used + x.amount);
        if (a.status === '已核銷') c.done = round2_(c.done + x.amount);
        c.uses.push({ id: inv.id, no: inv.no, vendor: inv.vendor, date: inv.date, amount: x.amount, status: a.status });
      });
    });
  });
  list.forEach(function (c) { c.left = round2_(c.amount - c.used); });
  return list;
}

/**
 * 新增／修改一個分支（經費編號）：8 大類每一類底下都可以分支，例如實習實作 → 歐式點心 C30039。
 * c = { code（沒填自動編，例如 B001）, old（修改時原本的編號）, cat, name, amount, group, vendors, month, note }
 */
const FUND_HEADERS = ['編號', '實習課程名稱', '金額', '廠商', '開發票月份', '類別', '組別', '備註', '經手人'];
function hxSaveCode_(c) {
  c = c || {};
  const cat = hxCat_(clean_(c.cat, 30)), name = clean_(c.name, 40), amount = Number(c.amount);
  if (!cat) throw new Error('請選大類。');
  if (!name) throw new Error('請填分支名稱（例如：歐式點心）。');
  if (!(amount >= 0) || amount > 9999999) throw new Error('金額不正確。');
  const lock = waitLock_();
  try {
    const sh = ensureSheet_('經費編號', FUND_HEADERS);
    const t = readTable_('經費編號', ['編號']);
    const all = t.rows.map(function (r) { return String(r['編號']).trim().toUpperCase(); });
    const old = clean_(c.old, 20).toUpperCase();
    let code = clean_(c.code, 20).toUpperCase();
    if (!code) {   // 沒有學校編號的分支：自動編 B001、B002…
      let n = 1; while (all.indexOf('B' + ('00' + n).slice(-3)) >= 0) n++;
      code = 'B' + ('00' + n).slice(-3);
    }
    if (code !== old && all.indexOf(code) >= 0) throw new Error('編號「' + code + '」已經有了。');
    const row = { '編號': code, '實習課程名稱': name, '金額': amount, '廠商': clean_(c.vendors, 60), '開發票月份': clean_(c.month, 30), '類別': cat, '組別': clean_(c.group, 20), '備註': clean_(c.note, 100), '經手人': clean_(c.handler, 60) };
    const r = old ? t.rows.filter(function (x) { return String(x['編號']).trim().toUpperCase() === old; })[0] : null;
    if (old && !r) throw new Error('找不到編號「' + old + '」，請重新整理。');
    if (r) {
      if (code !== old && hxCodeUsed_(old)) throw new Error('「' + old + '」已經用在核銷了，編號不能改（其他欄位可以改）。');
      Object.keys(row).forEach(function (k) { if (t.cols[k] !== undefined) setCell_(t, r._row, k, row[k]); });
    } else {
      appendRows_('經費編號', [row]);
    }
    FUND_CODES_ = null;
  } finally {
    lock.releaseLock();
  }
  return hxCodes_();
}
function hxCodeUsed_(code) {
  return hxReadInvoices_().some(function (inv) { return inv.allocs.some(function (a) { return (a.codes || []).some(function (x) { return String(x.code).toUpperCase() === code; }); }); });
}
function hxDeleteCode_(code) {
  code = clean_(code, 20).toUpperCase();
  if (hxCodeUsed_(code)) throw new Error('「' + code + '」已經用在核銷了，不能刪（先到發票把這筆拿掉）。');
  const lock = waitLock_();
  try {
    const t = readTable_('經費編號', ['編號']);
    const rows = t.rows.filter(function (r) { return String(r['編號']).trim().toUpperCase() === code; }).map(function (r) { return r._row; });
    if (rows.length) deleteRows_(t.sheet, rows);
    FUND_CODES_ = null;
  } finally {
    lock.releaseLock();
  }
  return hxCodes_();
}

// ---------------------------------------------------------------------
// 預算：每一類可以有好幾筆（各自的起迄日），已用＝這段期間發票日期落在裡面、分到這一類的金額
// ---------------------------------------------------------------------

/** [{ id, cat, name, from, to, amount, note, done, pending, used, left }]（invoices 不給就自己讀） */
function hxBudgets_(invoices) {
  if (!ss_().getSheetByName('核銷預算')) return [];
  const ds = function (v) { return v instanceof Date ? dateStr_(v) : String(v || '').replace(/^'/, ''); };
  const list = readTable_('核銷預算', ['預算編號', '類別']).rows.filter(function (r) { return String(r['預算編號']).trim(); }).map(function (r) {
    return { id: String(r['預算編號']).trim(), cat: hxCat_(r['類別']), name: String(r['名稱'] || ''), from: ds(r['起']), to: ds(r['迄']),
      amount: Number(r['預算']) || 0, note: String(r['備註'] || ''), done: 0, pending: 0, n: 0 };
  });
  if (!list.length) return [];
  (invoices || hxReadInvoices_()).forEach(function (inv) {
    inv.allocs.forEach(function (a) {
      list.forEach(function (b) {
        if (b.cat !== a.cat || inv.date < b.from || inv.date > b.to) return;
        if (a.status === '已核銷') b.done = round2_(b.done + a.amount); else b.pending = round2_(b.pending + a.amount);
        b.n++;
      });
    });
  });
  list.forEach(function (b) { b.used = round2_(b.done + b.pending); b.left = round2_(b.amount - b.used); });
  return list.sort(function (a, b) { return b.from.localeCompare(a.from) || a.cat.localeCompare(b.cat, 'zh-Hant'); });
}

/** 新增或修改預算（一次好幾類）：list = [{ id?, cat, name, from, to, amount, note }] */
function hxSaveBudgets_(list) {
  const rows = (list || []).map(function (b) {
    const cat = clean_(b.cat, 30), name = clean_(b.name, 40), f = parseDate_(b.from), t = parseDate_(b.to), amt = Number(String(b.amount || '').replace(/[,，\s$]/g, ''));
    if (!cat) throw new Error('請選類別。');
    if (!f || !t) throw new Error('「' + cat + '」請填起訖日期。');
    if (t < f) throw new Error('「' + cat + '」迄日不能比起日早。');
    if (!(amt > 0)) throw new Error('「' + cat + '」請填核定金額。');
    return { id: clean_(b.id, 40), row: { '類別': cat, '名稱': name, '起': "'" + dateStr_(f), '迄': "'" + dateStr_(t), '預算': amt, '備註': clean_(b.note, 100), '更新時間': new Date(), '更新人': CURRENT_USER_ || '' } };
  });
  if (!rows.length) return hxBudgets_();
  ensureSheet_('核銷預算', HX_BUDGET_HEADERS);
  const lock = waitLock_();
  try {
    const tb = readTable_('核銷預算', ['預算編號']), add = [];
    rows.forEach(function (x, i) {
      if (x.id) {
        const r = tb.rows.filter(function (y) { return String(y['預算編號']).trim() === x.id; })[0];
        if (!r) throw new Error('「' + x.row['類別'] + '」這一期找不到，可能被別人刪掉了，請重新整理。');
        Object.keys(x.row).forEach(function (h) { setCell_(tb, r._row, h, x.row[h]); });
      } else {
        x.row['預算編號'] = 'BG' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMddHHmmss') + ('0' + i).slice(-2) + Math.floor(Math.random() * 90 + 10);
        add.push(x.row);
      }
    });
    if (add.length) appendRows_('核銷預算', add);
  } finally {
    lock.releaseLock();
  }
  return hxBudgets_();
}

function hxDeleteBudget_(id) {
  id = clean_(id, 40);
  if (!ss_().getSheetByName('核銷預算')) return [];
  const lock = waitLock_();
  try {
    const tb = readTable_('核銷預算', ['預算編號']);
    deleteRows_(tb.sheet, tb.rows.filter(function (r) { return String(r['預算編號']).trim() === id; }).map(function (r) { return r._row; }));
  } finally {
    lock.releaseLock();
  }
  return hxBudgets_();
}

/** 等別人存完再存：最多等 30 秒，等不到就請使用者稍等再按（不要顯示 Google 的英文／技術訊息） */
function waitLock_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('系統正在儲存別的資料（可能是另一台平板或手機），請等幾秒再按一次。');
  return lock;
}

function hxDeleteInvoice_(id) {
  id = clean_(id, 40);
  const lock = waitLock_();
  try {
    ['核銷分配', '核銷發票明細', '核銷另外叫料', '核銷發票'].forEach(function (n) {
      if (!ss_().getSheetByName(n)) return;
      const t = readTable_(n, ['發票編號']);
      deleteRows_(t.sheet, t.rows.filter(function (r) { return String(r['發票編號']).trim() === id; }).map(function (r) { return r._row; }));
    });
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** 核銷的廠商名稱統一：把「旺來興」都改成「E烘焙乾貨」之類（只改核銷發票，不動銷貨單）。回傳改了幾筆 */
function hxRenameVendor_(from, to) {
  from = clean_(from, 30); to = clean_(to, 30);
  if (!from || !to || from === to) throw new Error('請選要改的名稱和改成的名稱。');
  const lock = waitLock_();
  let n = 0;
  try {
    const t = readTable_('核銷發票', ['發票編號', '廠商']);
    t.rows.forEach(function (r) { if (String(r['廠商']).trim() === from) { setCell_(t, r._row, '廠商', to); n++; } });
  } finally {
    lock.releaseLock();
  }
  return { n: n };
}

/** 某張發票的某一類：經手人確認「已核銷」（done=false 改回待核銷） */
function hxSigns_(v) { return String(v || '').split(/\n+/).filter(Boolean).map(function (l) { const p = l.split('|'); return { label: hxStepName_(p[0] || ''), by: p[1] || '', at: p[2] || '' }; }); }
/**
 * 一筆分配要經過哪幾關：① 經手人（用到的經費編號有設經手人就用那幾位，沒有就用類別的經手人；好幾位誰按都可以）
 * ② 類別「再確認」照順序（例如組長、主任）。全部確認完才算已核銷
 */
const HX_FIRST_STEP = '餐飲科行政助理';   // 送簽第一關的名稱
/** 舊紀錄裡的「經手人」＝現在的第一關 */
function hxStepName_(label) { return label === '經手人' ? HX_FIRST_STEP : label; }
function hxSteps_(a, catMap, codeMap) {
  const split = function (v) { return String(v || '').split(/[、,，\/\s]+/).map(function (x) { return x.trim(); }).filter(Boolean); };
  let who = [];
  (a.codes || []).forEach(function (x) { const c = codeMap[x.code]; if (c && c.handler) split(c.handler).forEach(function (n) { if (who.indexOf(n) < 0) who.push(n); }); });
  if (!who.length) who = split((catMap[a.cat] || {}).handler || a.handler);
  const steps = [{ label: HX_FIRST_STEP, who: who }];   // 第一關（以前叫「經手人」）
  split((catMap[a.cat] || {}).review).forEach(function (n) { steps.push({ label: n, who: [n] }); });
  return steps;
}
function hxStepMaps_(codes) {
  const catMap = {}, codeMap = {};
  hxCats_().forEach(function (c) { catMap[c.name] = c; });
  (codes || hxCodes_([])).forEach(function (c) { codeMap[c.code] = c; });
  return { cat: catMap, code: codeMap };
}
function hxSetDone_(id, cat, done) {
  ensureSheet_('核銷分配', HX_ALLOC_HEADERS);
  const t = readTable_('核銷分配', ['發票編號', '類別']);
  const r = t.rows.filter(function (x) { return String(x['發票編號']).trim() === id && hxCat_(x['類別']) === hxCat_(cat); })[0];
  if (!r) throw new Error('找不到這筆。');
  const mp = hxStepMaps_();
  const codes = String(r['經費編號'] || '').split(/[、,，\n]+/).map(function (x) { const m = x.trim().match(/^([A-Za-z0-9-]+)=([\d.]+)$/); return m ? { code: m[1], amount: Number(m[2]) } : null; }).filter(Boolean);
  const steps = hxSteps_({ cat: hxCat_(r['類別']), handler: String(r['經手人'] || ''), codes: codes }, mp.cat, mp.code);
  const signs = hxSigns_(r['簽核紀錄']), now = Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd HH:mm');
  if (done) {
    if (String(r['狀態']) === '已核銷') return true;
    const st = steps[Math.min(signs.length, steps.length - 1)];
    signs.push({ label: st.label, by: CURRENT_USER_ || '', at: now });
  } else if (signs.length) signs.pop();
  const all = done && signs.length >= steps.length;
  if (done && !all) { try { signEnqueue_(id, hxCat_(r['類別']), signs.length, steps[signs.length].label, Number(r['金額']) || 0); } catch (e) { console.error('signEnqueue_ ' + e.message); } }
  setCell_(t, r._row, '簽核紀錄', signs.map(function (x) { return [x.label, x.by, x.at].join('|'); }).join('\n'));
  setCell_(t, r._row, '狀態', all ? '已核銷' : '待核銷');
  setCell_(t, r._row, '核銷日期', all ? new Date() : '');
  setCell_(t, r._row, '核銷人', all ? CURRENT_USER_ : '');
  return true;
}

/** 統計表：from、to 是 'yyyy-MM'。照發票日期的月份 × 類別 × 廠商加總，分已核銷／待核銷 */
function hxStats_(from, to) {
  const cats = hxCats_().map(function (c) { return c.name; });
  const rows = {};
  hxReadInvoices_().forEach(function (inv) {
    const ym = inv.date.slice(0, 7);
    if ((from && ym < from) || (to && ym > to)) return;
    inv.allocs.forEach(function (a) {
      if (cats.indexOf(a.cat) < 0) cats.push(a.cat);
      const k = [ym, a.cat, inv.vendor].join('|');
      const o = rows[k] = rows[k] || { ym: ym, cat: a.cat, vendor: inv.vendor, amount: 0, done: 0, n: 0 };
      o.amount = round2_(o.amount + a.amount); o.n++;
      if (a.status === '已核銷') o.done = round2_(o.done + a.amount);
    });
  });
  // ↓ 細項：經費編號、預算執行率、發票逐張、付款方式（都只算這段月份）
  const all = hxReadInvoices_(), inR = function (d) { const ym = String(d || '').slice(0, 7); return ym && !(from && ym < from) && !(to && ym > to); };
  const invs = all.filter(function (inv) { return inR(inv.date); });
  const codes = hxCodes_(all).map(function (c) {
    const u = c.uses.filter(function (x) { return inR(x.date); });
    return { code: c.code, name: c.name, cat: c.cat, group: c.group, handler: c.handler, amount: c.amount, usedAll: c.used, left: c.left,
      used: round2_(u.reduce(function (n, x) { return n + x.amount; }, 0)), done: round2_(u.filter(function (x) { return x.status === '已核銷'; }).reduce(function (n, x) { return n + x.amount; }, 0)), n: u.length };
  }).filter(function (c) { return c.n || c.amount; });
  const fd = from ? from + '-01' : '', td = to ? to + '-31' : '';
  const budgets = hxBudgets_(all).filter(function (b) { return (!td || b.from <= td) && (!fd || b.to >= fd); });
  const pays = {};
  invs.forEach(function (inv) {
    inv.lines.forEach(function (l) {
      const k = (l.pay || '（沒填）') + '|' + (l.payee || '');
      const o = pays[k] = pays[k] || { pay: l.pay || '（沒填）', payee: l.payee || '', amount: 0, n: 0, guess: 0 };
      o.amount = round2_(o.amount + l.amount); o.n++; if (l.guess) o.guess++;
    });
  });
  const list = invs.map(function (inv) {
    return { id: inv.id, date: inv.date, vendor: inv.vendor, nos: inv.lines.map(function (l) { return l.no; }).filter(Boolean), amount: inv.amount,
      allocs: inv.allocs.map(function (a) { return { cat: a.cat, amount: a.amount, status: a.status, handler: a.handler, doneDate: a.doneDate, codes: (a.codes || []).map(function (x) { return x.code; }) }; }),
      pays: inv.lines.map(function (l) { return (l.pay || '') + (l.payee ? '→' + l.payee : ''); }).filter(Boolean), note: inv.note };
  });
  return { cats: cats, rows: Object.keys(rows).map(function (k) { return rows[k]; }), codes: codes, budgets: budgets,
    pays: Object.keys(pays).map(function (k) { return pays[k]; }).sort(function (a, b) { return b.amount - a.amount; }), invoices: list };
}

// ---------------------------------------------------------------------
// 試算表小工具（跟訂貨系統一樣，照表頭名稱讀寫）
// ---------------------------------------------------------------------

let SS_CACHE_ = null;
function ss_() {
  if (!SS_CACHE_) SS_CACHE_ = retry_(function () { return SpreadsheetApp.openById(SPREADSHEET_ID); });
  return SS_CACHE_;
}

// 同一次動作裡同一個分頁只讀一次（月結、核銷會一週一週重複讀，讀太多次 Google 會回 RESOURCE_EXHAUSTED）；有寫入就清掉重讀
let TABLE_MEMO_ = {};
function tableMemoClear_() { TABLE_MEMO_ = {}; SLIPS_MEMO_ = null; }
function readTable_(name, required) {
  const hit = TABLE_MEMO_[name];
  if (hit) {
    (required || []).forEach(function (k) { if (hit.cols[k] === undefined) throw new Error('分頁「' + name + '」缺少「' + k + '」欄位。'); });
    return { sheet: hit.sheet, cols: hit.cols, rows: hit.rows.map(function (o) { return Object.assign({}, o); }) };
  }
  const t = readTableNow_(name, required);
  TABLE_MEMO_[name] = t;
  return { sheet: t.sheet, cols: t.cols, rows: t.rows.map(function (o) { return Object.assign({}, o); }) };
}
function readTableNow_(name, required) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('試算表找不到「' + name + '」分頁。');
  const lastRow = sh.getLastRow(), lastCol = Math.max(sh.getLastColumn(), 1);
  const values = lastRow ? retry_(function () { return sh.getRange(1, 1, lastRow, lastCol).getValues(); }) : [[]];
  const cols = {};
  values[0].forEach(function (h, i) { const k = String(h).trim(); if (k && cols[k] === undefined) cols[k] = i + 1; });
  (required || []).forEach(function (k) { if (cols[k] === undefined) throw new Error('分頁「' + name + '」缺少「' + k + '」欄位。'); });
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i].every(function (v) { return v === '' || v === null; })) continue;
    const o = { _row: i + 1 };
    Object.keys(cols).forEach(function (k) { o[k] = values[i][cols[k] - 1]; });
    rows.push(o);
  }
  return { sheet: sh, cols: cols, rows: rows };
}

function ensureSheet_(name, headers) {
  tableMemoClear_();
  let sh = ss_().getSheetByName(name);
  if (!sh) {
    sh = ss_().insertSheet(name);
    wrSet_(sh.getRange(1, 1, 1, headers.length), [headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn()) {
    // 舊的分頁缺新欄位：補在最後面
    const have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
    const miss = headers.filter(function (h) { return have.indexOf(h) < 0; });
    if (miss.length) wrSet_(sh.getRange(1, have.length + 1, 1, miss.length), [miss]).setFontWeight('bold');
  }
  return sh;
}

// ---- ✍️ 寫入口：寫進「訂貨表」試算表的動作全部走這兩個（appendRows_、setCell_、deleteRows_ 也都是靠它們）----
// 搬家第三階段只要改這裡。規則：不要在別的地方直接呼叫 setValue(s)／deleteRow(s)／appendRow（寫別的檔案除外，那一行後面要註明「別的檔案」）。
// 要「寫完之後」才記。WR_SHEETS_ 記下這次執行改了哪幾張（之後讓訂貨網知道，Supabase 才會馬上同步）。
let WR_SHEETS_ = {};
function wrTouch_(sh) { try { WR_SHEETS_[sh.getName()] = Date.now(); } catch (e) {} tableMemoClear_(); }
function wrSet_(range, values, fmt) {
  if (fmt) range.setNumberFormat(fmt);
  try { range.setValues(values); } finally { wrTouch_(range.getSheet()); }
  return range;
}
function wrDeleteBlock_(sh, start, n) { try { sh.deleteRows(start, n); } finally { wrTouch_(sh); } }

function appendRows_(name, objs) {
  tableMemoClear_();
  if (!objs.length) return;
  const sh = ss_().getSheetByName(name);
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  const data = objs.map(function (o) { return headers.map(function (h) { return o[h] === undefined ? '' : o[h]; }); });
  const start = sh.getLastRow() + 1;
  const dst = sh.getRange(start, 1, data.length, headers.length);
  retry_(function () { wrSet_(dst, data); });
}

function setCell_(table, row, header, value) {
  tableMemoClear_();
  const c = table.cols[header];
  if (c === undefined) throw new Error('分頁缺少「' + header + '」欄位。');
  wrSet_(table.sheet.getRange(row, c), [[value]]);
}

/** 從下往上刪，列號才不會跑掉 */
function deleteRows_(sh, rows) {
  tableMemoClear_();
  // 連在一起的列一次刪（一列一列刪很慢，存檔時會一直佔著鎖）
  const list = rows.slice().sort(function (a, b) { return b - a; });
  for (let i = 0; i < list.length;) {
    let j = i;
    while (j + 1 < list.length && list[j + 1] === list[j] - 1) j++;
    wrDeleteBlock_(sh, list[j], j - i + 1);
    i = j + 1;
  }
}

function retry_(fn) {
  let lastErr;
  for (let i = 0; i < 3; i++) {
    try { return fn(); } catch (e) {
      lastErr = e;
      const m = String(e && e.message || e);
      if (!/Service|服務|無法正常運作|timed out|逾時|Internal error|內部錯誤|try again|稍後再試|RESOURCE_EXHAUSTED|儲存空間|storage/i.test(m)) throw e;
      if (/RESOURCE_EXHAUSTED|儲存空間|storage/i.test(m) && i >= 1) break;   // Google 忙碌：只再試一次，不要卡很久
      Utilities.sleep(800 * (i + 1));
    }
  }
  throw new Error('Google 試算表暫時沒有回應，請稍等一下再試一次。（' + (lastErr && lastErr.message) + '）');
}

function tz_() { return Session.getScriptTimeZone() || 'Asia/Taipei'; }
function today_() {
  const s = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd').split('-');
  return new Date(Number(s[0]), Number(s[1]) - 1, Number(s[2]));
}
function addDays_(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function mondayOf_(d) { return addDays_(d, -((d.getDay() + 6) % 7)); }
function parseDate_(s) {
  const m = String(s || '').trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return d.getMonth() === Number(m[2]) - 1 ? d : null;
}
function toDate_(v) { return v instanceof Date ? new Date(v.getFullYear(), v.getMonth(), v.getDate()) : parseDate_(v); }
function dateStr_(d) { return d ? d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2) : ''; }
function purchaseDate_(v) { const d = toDate_(v); return d ? dateStr_(d) : String(v || '').trim(); }
function fmtDateTime_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy/MM/dd HH:mm') : String(v || ''); }
function rangeText_(from, to) {
  const f = function (s) { const p = s.split('-'); return Number(p[1]) + '/' + Number(p[2]); };
  return f(from) + (to && to !== from ? '～' + f(to) : '');
}
function clean_(v, maxLen) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().replace(/^[=+\-@]+/, '').trim().slice(0, maxLen);
}
function escHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}

// ---------------------------------------------------------------------
// 送簽單 QR code、LINE 通知下一關：不用進系統也能確認「這一關簽好了」
// ---------------------------------------------------------------------
/** 核銷編號（給人看的）：HX20261110081234 56 → 1110-0812（建立的月日-時分）。舊的 ID 格式不同就原樣 */
function hxNo_(id) { const m = String(id || '').match(/^HX\d{4}(\d{4})(\d{4})/); return m ? m[1] + '-' + m[2] : String(id || ''); }
const SIGN_VCO = { 'G統清': '統清', 'A菜商': '杰善', 'B肉商': '進億', 'D海鮮': '海鑫晟', 'C蛋商': '開勛蛋行', 'E中餐乾貨': '銘哲', 'E烘焙乾貨': '旺來興', 'F飲調': '五洲', 'H消耗品': '旺來興' };
/** H消耗品（要買的消耗器材）：跟旺來興叫，但一律算器材，跟食材分開核銷 */
function isGearV_(v) { return /^H/.test(String(v || '').trim()); }
const SIGN_LINE_HEADERS = ['關卡', 'LINE ID', '綁定時間', '綁定碼', '綁定碼期限', '主動通知'];   // 主動通知：「是」才主動推播（算 LINE 則數）；預設不推，在 LINE 傳「待簽」查（免費）
const SIGN_LINE_RESERVE = 20;   // 本月剩下的則數少於這個，就不再主動推播
function signSecret_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('SIGN_SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SIGN_SECRET', k); }
  return k;
}
function signMac_(body) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, signSecret_())).replace(/=+$/, '').slice(0, 22); }
/** 一筆（發票編號＋類別）的第 step 關（0＝經手人）專用的連結碼；改不了、猜不到 */
function signToken_(id, cat, step) {
  const body = Utilities.base64EncodeWebSafe(id + '|' + cat + '|' + step, Utilities.Charset.UTF_8).replace(/=+$/, '');
  return body + '.' + signMac_(body);
}
function signParse_(tok) {
  const m = String(tok || '').match(/^([A-Za-z0-9_-]{4,600})\.([A-Za-z0-9_-]{22})$/);
  if (!m || signMac_(m[1]) !== m[2]) return null;
  const b = m[1] + '==='.slice((m[1].length + 3) % 4);
  const p = Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString('UTF-8').split('|');
  if (p.length < 3) return null;
  return { id: p[0], cat: p.slice(1, -1).join('|'), step: Number(p[p.length - 1]) };
}
function signUrl_(id, cat, step) { return ScriptApp.getService().getUrl() + '?sign=' + signToken_(id, cat, step); }
/** 找那一筆分配、發票，算出關卡和已簽的紀錄 */
function signState_(id, cat) {
  if (!ss_().getSheetByName('核銷分配')) return null;
  const t = readTable_('核銷分配', ['發票編號', '類別']);
  const r = t.rows.filter(function (x) { return String(x['發票編號']).trim() === id && hxCat_(x['類別']) === hxCat_(cat); })[0];
  if (!r) return null;
  const mp = hxStepMaps_();
  const codes = String(r['經費編號'] || '').split(/[、,，\n]+/).map(function (x) { const m = x.trim().match(/^([A-Za-z0-9-]+)=([\d.]+)$/); return m ? { code: m[1], amount: Number(m[2]) } : null; }).filter(Boolean);
  const steps = hxSteps_({ cat: hxCat_(r['類別']), handler: String(r['經手人'] || ''), codes: codes }, mp.cat, mp.code);
  let inv = {};
  if (ss_().getSheetByName('核銷發票')) inv = readTable_('核銷發票', ['發票編號']).rows.filter(function (x) { return String(x['發票編號']).trim() === id; })[0] || {};
  const vendor = String(inv['廠商'] || '');
  return { t: t, r: r, steps: steps, signs: hxSigns_(r['簽核紀錄']), done: String(r['狀態']) === '已核銷',
    info: { hxno: hxNo_(id), vendor: vendor, co: SIGN_VCO[vendor] || '', no: String(inv['發票號碼'] || '').replace(/^'/, ''), date: inv['發票日期'] instanceof Date ? dateStr_(inv['發票日期']) : String(inv['發票日期'] || '').replace(/^'/, ''),
      amount: Number(r['金額']) || 0, cat: hxCat_(r['類別']) } };
}
function signView_(st, step) {
  const label = (st.steps[step] || {}).label || '';
  const k = st.signs.length;
  const status = st.done || k >= st.steps.length ? 'finished' : k > step ? 'done' : k < step ? 'waiting' : 'ready';
  return Object.assign({ ok: true, label: label, step: step, total: st.steps.length, status: status,
    waitFor: k < st.steps.length ? st.steps[k].label : '', mine: st.signs[step] || null,
    signs: st.signs.map(function (x) { return { label: x.label, at: x.at }; }), steps: st.steps.map(function (x) { return x.label; }) }, st.info);
}
/** 送簽頁按「我已簽好」（不用登入：連結碼本身就是憑證，只能按那一筆的那一關，而且要照順序） */
function signByToken(tok, confirm) {
  const p = signParse_(tok);
  if (!p) return { ok: false, error: '這個連結不正確或已經失效，請找承辦人。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const st = signState_(p.id, p.cat);
    if (!st) return { ok: false, error: '找不到這筆核銷（可能已經刪掉或改過），請找承辦人。' };
    if (!confirm || st.done || st.signs.length !== p.step || p.step >= st.steps.length) return signView_(st, p.step);
    const now = Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd HH:mm');
    st.signs.push({ label: st.steps[p.step].label, by: st.steps[p.step].label + '（掃碼）', at: now });
    const all = st.signs.length >= st.steps.length;
    setCell_(st.t, st.r._row, '簽核紀錄', st.signs.map(function (x) { return [x.label, x.by, x.at].join('|'); }).join('\n'));
    setCell_(st.t, st.r._row, '狀態', all ? '已核銷' : '待核銷');
    setCell_(st.t, st.r._row, '核銷日期', all ? new Date() : '');
    setCell_(st.t, st.r._row, '核銷人', all ? st.steps[p.step].label + '（掃碼）' : '');
    if (!all) { try { signEnqueue_(p.id, st.info.cat, st.signs.length, st.steps[st.signs.length].label, st.info.amount); } catch (e) { console.error('signEnqueue_ ' + e.message); } }
    st.done = all;
    const v = signView_(st, p.step);
    v.justSigned = true;
    return v;
  } finally {
    lock.releaseLock();
  }
}
function signEsc_(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
/** 掃 QR 打開的頁面（伺服器先把內容畫好，按鈕再呼叫 signByToken） */
function signPageHtml_(tok) {
  let v;
  try { v = signByToken(tok, false); } catch (e) { v = { ok: false, error: '系統忙碌，請稍後再掃一次。' }; }
  const css = '<style>body{font-family:"Noto Sans TC","Microsoft JhengHei",sans-serif;margin:0;background:#f5f5f4;color:#1c1917}.c{max-width:460px;margin:24px auto;background:#fff;border-radius:16px;padding:20px 18px;box-shadow:0 2px 10px #0001}' +
    'h1{font-size:20px;margin:0 0 12px}.big{font-size:26px;font-weight:700}.m{color:#78716c;font-size:14px}.st{margin:14px 0;padding:12px;border-radius:12px;font-size:17px}.ok{background:#ecfdf3;color:#067647}.wait{background:#fffaeb;color:#b54708}.bad{background:#fef3f2;color:#b42318}' +
    'button{width:100%;font-size:20px;padding:16px;border:0;border-radius:12px;background:#8b1a1a;color:#fff;font-weight:700;margin-top:10px}button:disabled{opacity:.5}ol{padding-left:22px;margin:8px 0}li{margin:3px 0}.done{color:#067647}.now{font-weight:700;color:#8b1a1a}</style>';
  const foot = '<div style="text-align:center;color:#a8a29e;font-size:12px;line-height:1.7;padding:4px 16px 20px">© 2026 翁煒程 版權所有<br>僅供三信家商餐飲科內部使用，禁止重製、散佈程式碼及網址</div>';
  if (!v.ok) return css + '<div class="c"><h1>核銷送簽</h1><div class="st bad">' + signEsc_(v.error) + '</div></div>' + foot;
  const list = '<ol>' + v.steps.map(function (lb, i) {
    const sg = v.signs[i];
    return '<li class="' + (sg ? 'done' : i === v.signs.length ? 'now' : '') + '">' + signEsc_(lb) + (sg ? ' ✓ <span class="m">' + signEsc_(sg.at) + '</span>' : i === v.signs.length ? '　← 現在在這裡' : '') + '</li>';
  }).join('') + '</ol>';
  const head = '<h1>核銷送簽確認</h1><div style="font-size:18px;margin:-4px 0 6px">核銷編號 <b>' + signEsc_(v.hxno) + '</b></div><div class="m">' + signEsc_(v.vendor) + (v.co ? '（' + signEsc_(v.co) + '）' : '') + (v.no ? '・發票 ' + signEsc_(v.no) : '') + (v.date ? '・' + signEsc_(v.date) : '') + '</div>' +
    '<div class="big">$' + Number(v.amount || 0).toLocaleString('en-US') + '</div><div>' + signEsc_(v.cat) + '</div>';
  let body;
  if (v.status === 'ready') body = '<div class="st wait">這一關：<b>' + signEsc_(v.label) + '</b>（第 ' + (v.step + 1) + '／' + v.total + ' 關）<br>紙本簽好後，按下面的按鈕。</div>' +
    '<button id="go">✓ ' + signEsc_(v.label) + ' 已簽好</button><div id="msg" class="m" style="margin-top:8px"></div>' +
    '<script>document.getElementById("go").onclick=function(){var b=this;b.disabled=true;b.textContent="記錄中…";google.script.run.withSuccessHandler(function(r){' +
    'if(r&&r.ok&&(r.status==="done"||r.status==="finished")){document.body.innerHTML=' + JSON.stringify(css) + '+"<div class=\\"c\\"><h1>✓ 已記錄</h1><div class=\\"st ok\\">"+(r.status==="finished"?"全部關卡都簽好了，這筆核銷完成。":"已記錄，下一關是「"+r.waitFor.replace(/[<>&]/g,"")+"」，請把文件送過去。")+"</div></div>"+' + JSON.stringify(foot) + ';}' +
    'else{b.disabled=false;b.textContent="再試一次";document.getElementById("msg").textContent=(r&&r.error)||"沒有記錄成功，可能前一關還沒簽，請重新整理看看。";}' +
    '}).withFailureHandler(function(){b.disabled=false;b.textContent="再試一次";document.getElementById("msg").textContent="網路不穩，請再按一次。";}).signByToken(' + JSON.stringify(tok) + ',true);};<\/script>';
  else if (v.status === 'done') body = '<div class="st ok">「' + signEsc_(v.label) + '」已經確認過了' + (v.mine ? '（' + signEsc_(v.mine.at) + '）' : '') + '。' + (v.waitFor ? '<br>現在在「' + signEsc_(v.waitFor) + '」。' : '') + '</div>';
  else if (v.status === 'finished') body = '<div class="st ok">這筆核銷已經全部簽好了。</div>';
  else body = '<div class="st wait">還沒輪到「' + signEsc_(v.label) + '」：文件現在在「' + signEsc_(v.waitFor) + '」，等前面簽好再按。</div>';
  return css + '<div class="c">' + head + body + list + '</div>' + foot;
}
/** 下一關要簽了：那一關有綁定 LINE、而且打開「主動通知」才推播（算則數）；平常在 LINE 傳「待簽」查（免費） */
function signEnqueue_(id, cat, step, label, amount) {
  if (!label || step === 0 || label === HX_FIRST_STEP || !signLineToken_() || !ss_().getSheetByName('簽核LINE')) return;
  const row = readTable_('簽核LINE', ['關卡']).rows.filter(function (x) { return String(x['關卡']).trim() === label && String(x['LINE ID'] || '').trim() && String(x['主動通知'] || '').trim() === '是'; })[0];
  if (!row) return;
  const q = signLineQuota_();
  if (q && q.limit && q.limit - q.used - 1 < SIGN_LINE_RESERVE) return;
  const st = signState_(id, cat), inf = st ? st.info : {};
  signLinePush_(String(row['LINE ID']).trim(), '【核銷送簽】有一份文件輪到「' + label + '」簽：\n・核銷編號 ' + hxNo_(id) + '　' + (inf.co || inf.vendor || '') + ' $' + (Number(amount) || 0).toLocaleString('en-US') + '（' + cat + '）' + (inf.no ? ' 發票 ' + inf.no : '') +
    '\n簽好後按這裡：' + signUrl_(id, cat, step) + '\n\n（傳「待簽」可以看全部輪到您的文件）');
}
// ---- 核銷專用的 LINE 官方帳號（跟訂貨系統分開）：Webhook 填這個網站的網址 ----
function signLineToken_() { return PropertiesService.getScriptProperties().getProperty('SIGN_LINE_TOKEN') || ''; }
function signLineApi_(path, payload) {
  const opt = { method: payload ? 'post' : 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + signLineToken_() } };
  if (payload) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(payload); }
  return UrlFetchApp.fetch('https://api.line.me/v2/bot/' + path, opt);
}
function signLinePush_(to, text) { try { return signLineApi_('message/push', { to: to, messages: [{ type: 'text', text: String(text).slice(0, 4900) }] }).getResponseCode() === 200; } catch (e) { return false; } }
function signLineReply_(tok, text) { signLineReplyMsgs_(tok, [{ type: 'text', text: String(text).slice(0, 4900) }]); }
/** 回覆（可以是文字或卡片），回覆不算則數；最多 5 則 */
function signLineReplyMsgs_(tok, msgs) {
  try {
    const res = signLineApi_('message/reply', { replyToken: tok, messages: msgs.slice(0, 5) });
    if (res.getResponseCode() !== 200) console.error('reply ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
  } catch (e) { console.error('reply ' + e.message); }
}
function signLineQuota_() {
  try {
    const a = signLineApi_('message/quota'), b = signLineApi_('message/quota/consumption');
    if (a.getResponseCode() !== 200 || b.getResponseCode() !== 200) return null;
    const qa = JSON.parse(a.getContentText()), qb = JSON.parse(b.getContentText());
    return { limit: qa.type === 'limited' ? Number(qa.value) : 0, used: Number(qb.totalUsage) || 0 };
  } catch (e) { return null; }
}
/** 管理者：存核銷用 LINE 官方帳號的 Channel access token（空白＝清掉）；會先試一下對不對 */
function signLineSetToken_(tok) {
  tok = String(tok || '').trim();
  const p = PropertiesService.getScriptProperties();
  if (!tok) { p.deleteProperty('SIGN_LINE_TOKEN'); return signLineList_(); }
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('這個 Channel access token 不能用（LINE 回覆 ' + res.getResponseCode() + '），請確認是「核銷用」官方帳號的長期 token。');
  p.setProperty('SIGN_LINE_TOKEN', tok);
  try { p.setProperty('SIGN_LINE_BOT', JSON.parse(res.getContentText()).displayName || ''); } catch (e) {}
  return signLineList_();
}
/** LINE webhook：只處理核銷（「簽核 123456」綁定、「待簽」查清單）。回覆都不算則數 */
function doPost(e) {
  try {
    const body = JSON.parse(e && e.postData && e.postData.contents || '{}');
    if (!signLineToken_()) return ContentService.createTextOutput('ok');
    (body.events || []).forEach(function (ev) {
      if (ev.type === 'follow') { signLineReply_(ev.replyToken, '您好！這是核銷送簽通知。\n第一次使用：請傳承辦人給您的「簽核 綁定碼」。\n之後想看輪到您簽的文件，傳「待簽」。'); return; }
      if (ev.type !== 'message' || !ev.message || ev.message.type !== 'text') return;
      const src = ev.source || {}, text = String(ev.message.text).trim();
      if (src.type !== 'user' || !src.userId) return;   // 群組裡不回
      const m = text.match(/^簽核\s*(\d{6})$/);
      if (m) { signLineReply_(ev.replyToken, signLineBind_(m[1], src.userId)); return; }
      const pm = text.match(/^(進度|核銷進度|全部進度|卡住|卡住的)(?:\s+(.{1,40}))?$/);
      if (pm) {
        if (!signRolesOf_(src.userId).some(signIsAdmin_)) { signLineReply_(ev.replyToken, '這個功能只有管理者可以用。'); return; }
        signLineReplyMsgs_(ev.replyToken, signProgressMsgs_(/卡住/.test(pm[1]), (pm[2] || '').trim()));
        return;
      }
      if (/^(已簽|已簽紀錄|我簽過的)$/.test(text)) { signLineReply_(ev.replyToken, signDoneText_(src.userId)); return; }
      if (/^(說明|使用說明|怎麼用)$/.test(text)) { signLineReply_(ev.replyToken, SIGN_HELP_TEXT + (signRolesOf_(src.userId).some(signIsAdmin_) ? SIGN_ADMIN_HELP : '')); return; }
      if (/待簽|簽核|核銷|清單/.test(text) && text.length <= 10) { signLineReplyMsgs_(ev.replyToken, signPendingMsgs_(src.userId)); return; }
      signLineReply_(ev.replyToken, '傳「待簽」可以看輪到您簽的文件。\n第一次使用請傳「簽核 綁定碼」（綁定碼請找承辦人拿）。');
    });
  } catch (err) { console.error('doPost ' + err.message); }
  return ContentService.createTextOutput('ok');
}
function signLineBind_(code, userId) {
  if (!ss_().getSheetByName('簽核LINE')) return '綁定碼不正確或已過期，請找承辦人重新產生。';
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = readTable_('簽核LINE', ['關卡']);
    const r = t.rows.filter(function (x) {
      const c = String(x['綁定碼'] || '').replace(/^'/, '').trim(), until = x['綁定碼期限'] instanceof Date ? x['綁定碼期限'].getTime() : 0;
      return c === code && until > Date.now();
    })[0];
    if (!r) return '綁定碼不正確或已過期，請找承辦人重新產生。';
    setCell_(t, r._row, 'LINE ID', userId);
    setCell_(t, r._row, '綁定時間', new Date());
    setCell_(t, r._row, '綁定碼', '');
    setCell_(t, r._row, '綁定碼期限', '');
    if (signIsAdmin_(r['關卡'])) { signLinkAdminMenu_(userId); return '綁定完成！您是「' + String(r['關卡']).trim() + '」。\n下方選單的「📊 核銷進度」可以看全部送簽中的文件在哪一關、「⏰ 卡住的」看超過 7 天沒動的（選單沒換的話，關掉聊天室再打開）。'; }
    return '綁定完成！您是「' + String(r['關卡']).trim() + '」。\n之後按下方選單「📋 我的待簽」（或傳「待簽」），就會列出輪到您簽的文件，每一份都有「已簽好」的連結。';
  } finally { lock.releaseLock(); }
}
const SIGN_HELP_TEXT = '【核銷送簽 使用說明】\n1. 文件送到您這裡時，先在紙本上簽名。\n2. 按下方「📋 我的待簽」，找到那一份，按「簽好後按」的連結，再按「✓ 已簽好」。\n   （也可以用手機相機掃送簽單上您那一關的 QR code）\n3. 把文件送到下一關。\n\n・「✅ 我簽過的」：看最近 30 天您確認過的文件。\n・按錯了請找承辦人退回。\n\n© 2026 翁煒程 版權所有｜僅供三信家商餐飲科內部使用';
const SIGN_ADMIN_HELP = '\n\n【管理者】\n・「📊 核銷進度」：全部還沒核銷完的，現在在哪一關、等了幾天。\n・「⏰ 卡住的」：超過 7 天沒動的。';
/** 「管理者」開頭的關卡＝管理者：LINE 可以看全部進度 */
function signIsAdmin_(role) { return /^管理者/.test(String(role || '')); }
/** 管理者在 LINE 看全部進度（stuckOnly：只看超過 7 天沒動的） */
function signProgressList_(stuckOnly) {
  if (!ss_().getSheetByName('核銷分配')) return [];
  const mp = hxStepMaps_(), inv = {}, list = [], now = Date.now();
  if (ss_().getSheetByName('核銷發票')) readTable_('核銷發票', ['發票編號']).rows.forEach(function (x) { inv[String(x['發票編號']).trim()] = x; });
  const ts = function (v) { if (v instanceof Date) return v.getTime(); const m = String(v || '').match(/(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/); return m ? new Date(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)).getTime() : null; };
  readTable_('核銷分配', ['發票編號', '類別']).rows.forEach(function (r) {
    if (String(r['狀態']) === '已核銷') return;
    const id = String(r['發票編號']).trim(), cat = hxCat_(r['類別']);
    if (!id || !inv[id]) return;
    const codes = String(r['經費編號'] || '').split(/[、,，\n]+/).map(function (x) { const m = x.trim().match(/^([A-Za-z0-9-]+)=([\d.]+)$/); return m ? { code: m[1], amount: Number(m[2]) } : null; }).filter(Boolean);
    const steps = hxSteps_({ cat: cat, handler: String(r['經手人'] || ''), codes: codes }, mp.cat, mp.code), signs = hxSigns_(r['簽核紀錄']), k = signs.length;
    if (k >= steps.length) return;
    const t0 = ts(k ? signs[k - 1].at : inv[id]['建立時間']), days = t0 === null ? null : Math.floor((now - t0) / 864e5);
    if (stuckOnly && !(days > 7)) return;
    const v = String(inv[id]['廠商'] || '');
    list.push({ hxno: hxNo_(id), co: SIGN_VCO[v] || v, amount: Number(r['金額']) || 0, cat: cat, at: steps[k].label, k: k + 1, n: steps.length, days: days });
  });
  return list.sort(function (a, b) { return (b.days || 0) - (a.days || 0); });
}
// ---- LINE 卡片（Flex Message）：比一大段文字好讀，回覆一樣不算則數 ----
const FX_RED = '#8b1a1a', FX_GRAY = '#78716c', FX_WARN = '#b42318';
function fxText_(t, o) { return Object.assign({ type: 'text', text: String(t == null || t === '' ? ' ' : t).slice(0, 2000), wrap: true }, o || {}); }
function fxMoney_(n) { return '$' + (Number(n) || 0).toLocaleString('en-US'); }
function fxBubble_(title, sub, rows, footer, color) {
  const b = { type: 'bubble', size: 'mega',
    header: { type: 'box', layout: 'vertical', backgroundColor: color || FX_RED, paddingAll: '14px', contents: [fxText_(title, { color: '#ffffff', weight: 'bold', size: 'lg' })].concat(sub ? [fxText_(sub, { color: '#ffffffcc', size: 'sm', margin: 'xs' })] : []) },
    body: { type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '14px', contents: rows.length ? rows : [fxText_('（沒有）', { color: FX_GRAY })] } };
  if (footer && footer.length) b.footer = { type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '10px', contents: footer };
  return b;
}
function fxFlex_(alt, bubbles) {
  return { type: 'flex', altText: String(alt).slice(0, 380), contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles.slice(0, 12) } };
}
/** 一筆文件的一列：編號＋廠商＋金額，下面一行小字（類別、第幾關、幾天） */
function fxDocRow_(x, line2, warn) {
  return { type: 'box', layout: 'vertical', spacing: 'xs', contents: [
    { type: 'box', layout: 'horizontal', contents: [fxText_(x.hxno + '　' + x.co, { weight: 'bold', size: 'sm', flex: 5 }), fxText_(fxMoney_(x.amount), { size: 'sm', align: 'end', flex: 3, weight: 'bold' })] },
    fxText_(line2, { size: 'xs', color: warn ? FX_WARN : FX_GRAY })] };
}
function fxShortCat_(c) { return String(c || '').replace(/國中技藝班（(.+)）/, '技藝$1').replace(/國中生涯實作（(.+)）/, '生涯$1'); }
/** 管理者：全部進度（一張總覽卡＋按關卡看明細），或某一關的明細，或卡住的 */
function signProgressMsgs_(stuckOnly, station) {
  const all = signProgressList_(stuckOnly);
  if (!all.length) return [{ type: 'text', text: stuckOnly ? '✓ 沒有超過 7 天沒動的文件。' : '✓ 全部都核銷完了，沒有送簽中的文件。' }];
  const total = all.reduce(function (t, x) { return t + x.amount; }, 0);
  const detail = function (list, title, color) {
    const bubbles = [], per = 10;
    for (let i = 0; i < list.length && bubbles.length < 10; i += per) {
      const part = list.slice(i, i + per);
      bubbles.push(fxBubble_(title, list.length > per ? (i + 1) + '～' + (i + part.length) + '／共 ' + list.length + ' 筆' : '共 ' + list.length + ' 筆・' + fxMoney_(list.reduce(function (t, x) { return t + x.amount; }, 0)),
        part.map(function (x) { return fxDocRow_(x, fxShortCat_(x.cat) + '・' + (station ? '' : '在「' + x.at + '」') + '第 ' + x.k + '／' + x.n + ' 關' + (x.days === null ? '' : '・' + x.days + ' 天'), x.days > 7); }), null, color));
    }
    const more = list.length > 100 ? [{ type: 'text', text: '還有 ' + (list.length - 100) + ' 筆，請到系統「送簽進度」看。' }] : [];
    return [fxFlex_(title + '：' + list.length + ' 筆', bubbles)].concat(more);
  };
  if (stuckOnly) return detail(all, '⏰ 卡住的（超過 7 天）', '#b54708');
  if (station) {
    const list = all.filter(function (x) { return x.at === station; });
    if (!list.length) return [{ type: 'text', text: '「' + station + '」現在沒有文件。' }];
    return detail(list, '📍 ' + station, FX_RED);
  }
  // 總覽：每一關幾筆、多少錢、最久幾天；下面按鈕看那一關的明細
  const by = {}, order = [];
  all.forEach(function (x) { const g = by[x.at] = by[x.at] || (order.push(x.at), { n: 0, amt: 0, max: 0 }); g.n++; g.amt += x.amount; g.max = Math.max(g.max, x.days || 0); });
  order.sort(function (a, b) { return by[b].n - by[a].n; });
  const stuck = all.filter(function (x) { return x.days > 7; }).length;
  const rows = [{ type: 'box', layout: 'horizontal', contents: [fxText_('在哪一關', { size: 'xs', color: FX_GRAY, flex: 5 }), fxText_('筆數', { size: 'xs', color: FX_GRAY, align: 'end', flex: 2 }), fxText_('最久', { size: 'xs', color: FX_GRAY, align: 'end', flex: 2 })] }, { type: 'separator' }]
    .concat(order.map(function (a) {
      const g = by[a];
      return { type: 'box', layout: 'horizontal', contents: [
        { type: 'box', layout: 'vertical', flex: 5, contents: [fxText_(a, { size: 'sm', weight: 'bold' }), fxText_(fxMoney_(g.amt), { size: 'xs', color: FX_GRAY })] },
        fxText_(g.n + ' 筆', { size: 'sm', align: 'end', flex: 2, gravity: 'center' }),
        fxText_(g.max + ' 天', { size: 'sm', align: 'end', flex: 2, gravity: 'center', color: g.max > 7 ? FX_WARN : '#111111', weight: g.max > 7 ? 'bold' : 'regular' })] };
    }));
  if (stuck) rows.push({ type: 'separator' }, fxText_('🔴 超過 7 天沒動：' + stuck + ' 筆', { size: 'sm', color: FX_WARN, weight: 'bold' }));
  const buttons = order.slice(0, 5).map(function (a) {
    return { type: 'button', style: 'link', height: 'sm', action: { type: 'message', label: ('看「' + a + '」' + by[a].n + ' 筆').slice(0, 20), text: '進度 ' + a } };
  });
  if (stuck) buttons.push({ type: 'button', style: 'link', height: 'sm', color: FX_WARN, action: { type: 'message', label: ('看卡住的 ' + stuck + ' 筆').slice(0, 20), text: '卡住' } });
  return [fxFlex_('📊 送簽中 ' + all.length + ' 筆，共 ' + fxMoney_(total), [fxBubble_('📊 核銷進度', '送簽中 ' + all.length + ' 筆・' + fxMoney_(total), rows, buttons, FX_RED)])];
}
/** 「待簽」：輪到他的文件，一份一張卡片，按鈕直接打開「已簽好」頁 */
function signPendingMsgs_(userId) {
  const roles = signRolesOf_(userId);
  if (!roles.length) return [{ type: 'text', text: '您還沒綁定。請找承辦人拿綁定碼，傳「簽核 123456」（換成您的綁定碼）。' }];
  const list = signPendingFor_(roles);
  if (!list.length) return [{ type: 'text', text: '✓ 目前沒有文件等「' + roles.join('、') + '」簽。' }];
  const bubbles = list.slice(0, 12).map(function (x) {
    return fxBubble_(x.hxno + '　' + x.co, fxShortCat_(x.cat), [
      fxText_(fxMoney_(x.amount), { size: 'xxl', weight: 'bold' }),
      { type: 'box', layout: 'vertical', spacing: 'xs', contents: [
        fxText_('第 ' + x.k + '／' + x.n + ' 關' + (x.since ? '・' + x.since.slice(5, 10) + ' 送到' : ''), { size: 'sm', color: FX_GRAY }),
        fxText_(x.no ? '發票 ' + x.no : ' ', { size: 'sm', color: FX_GRAY })] },
      fxText_('紙本簽好後，按下面的按鈕。', { size: 'xs', color: FX_GRAY })],
      [{ type: 'button', style: 'primary', color: FX_RED, action: { type: 'uri', label: '✓ 簽好了，按這裡', uri: x.url } }]);
  });
  return [{ type: 'text', text: '輪到「' + roles.join('、') + '」簽的有 ' + list.length + ' 份' + (list.length > 1 ? '，左右滑動看每一份' : '') + '：' },
    fxFlex_('輪到您簽的有 ' + list.length + ' 份', bubbles)].concat(list.length > 12 ? [{ type: 'text', text: '還有 ' + (list.length - 12) + ' 份，簽完這些再按一次「我的待簽」。' }] : []);
}
function signRolesOf_(userId) {
  const roles = [];
  if (ss_().getSheetByName('簽核LINE')) readTable_('簽核LINE', ['關卡']).rows.forEach(function (x) { if (String(x['LINE ID'] || '').trim() === userId) roles.push(String(x['關卡']).trim()); });
  return roles;
}
/** 「我簽過的」：最近 30 天，這個 LINE 綁定的關卡確認過的 */
function signDoneText_(userId) {
  const roles = signRolesOf_(userId);
  if (!roles.length) return '您還沒綁定。請找承辦人拿綁定碼，傳「簽核 123456」（換成您的綁定碼）。';
  if (!ss_().getSheetByName('核銷分配')) return '最近 30 天沒有您確認過的文件。';
  const inv = {}, out = [], since = Utilities.formatDate(new Date(Date.now() - 30 * 86400000), tz_(), 'yyyy/MM/dd');
  if (ss_().getSheetByName('核銷發票')) readTable_('核銷發票', ['發票編號']).rows.forEach(function (x) { inv[String(x['發票編號']).trim()] = x; });
  readTable_('核銷分配', ['發票編號', '類別']).rows.forEach(function (r) {
    const id = String(r['發票編號']).trim(), v = inv[id] ? String(inv[id]['廠商'] || '') : '';
    hxSigns_(r['簽核紀錄']).forEach(function (g) {
      if (roles.indexOf(g.label) >= 0 && g.at >= since) out.push({ at: g.at, hxno: hxNo_(id), co: SIGN_VCO[v] || v, amount: Number(r['金額']) || 0, cat: hxCat_(r['類別']), done: String(r['狀態']) === '已核銷' });
    });
  });
  if (!out.length) return '最近 30 天沒有「' + roles.join('、') + '」確認過的文件。';
  out.sort(function (a, b) { return a.at < b.at ? 1 : -1; });
  return '「' + roles.join('、') + '」最近 30 天確認過 ' + out.length + ' 份：\n' + out.slice(0, 20).map(function (x) {
    return '・' + x.at.slice(5, 16) + ' 【' + x.hxno + '】' + x.co + ' $' + x.amount.toLocaleString('en-US') + '（' + x.cat + '）' + (x.done ? ' ✓已核銷' : '');
  }).join('\n');
}
/** 建一個圖文選單（圖片在瀏覽器畫好傳上來）。回傳 richMenuId */
function signMakeMenu_(name, png, rows, items) {
  const b64 = String(png || '').replace(/^data:image\/png;base64,/, '');
  if (b64.length < 1000 || b64.length > 1300000) throw new Error('選單圖片不正確，請再按一次。');
  const w = 2500, h = rows === 2 ? 1686 : 843, cols = Math.ceil(items.length / rows), cw = Math.floor(w / cols), rh = Math.floor(h / rows);
  const areas = items.map(function (a, i) {
    const c = i % cols, r = Math.floor(i / cols);
    return { bounds: { x: c * cw, y: r * rh, width: c === cols - 1 ? w - c * cw : cw, height: r === rows - 1 ? h - r * rh : rh }, action: { type: 'message', label: a.label, text: a.text } };
  });
  const auth = { Authorization: 'Bearer ' + signLineToken_() };
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: auth,
    payload: JSON.stringify({ size: { width: w, height: h }, selected: true, name: name, chatBarText: '核銷選單', areas: areas }) });
  if (res.getResponseCode() !== 200) throw new Error('建立選單失敗：' + res.getContentText().slice(0, 200));
  const id = JSON.parse(res.getContentText()).richMenuId;
  const up = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + id + '/content', { method: 'post', contentType: 'image/png', muteHttpExceptions: true, headers: auth, payload: Utilities.base64Decode(b64) });
  if (up.getResponseCode() !== 200) throw new Error('上傳選單圖片失敗：' + up.getContentText().slice(0, 200));
  return id;
}
/** 管理者：建立核銷官方帳號的圖文選單：一般（一排 3 個）＋管理者（2×2，多了核銷進度、卡住的） */
function signLineMenu_(png, pngAdmin) {
  if (!signLineToken_()) throw new Error('請先連接核銷用官方帳號。');
  const auth = { Authorization: 'Bearer ' + signLineToken_() }, p = PropertiesService.getScriptProperties();
  const id = signMakeMenu_('核銷送簽選單', png, 1, [{ text: '待簽', label: '我的待簽' }, { text: '已簽', label: '我簽過的' }, { text: '說明', label: '使用說明' }]);
  const def = UrlFetchApp.fetch('https://api.line.me/v2/bot/user/all/richmenu/' + id, { method: 'post', muteHttpExceptions: true, headers: auth });
  if (def.getResponseCode() !== 200) throw new Error('設定預設選單失敗：' + def.getContentText().slice(0, 200));
  let aid = '';
  if (pngAdmin) aid = signMakeMenu_('核銷管理者選單', pngAdmin, 2, [{ text: '進度', label: '核銷進度' }, { text: '卡住', label: '卡住的' }, { text: '待簽', label: '我的待簽' }, { text: '說明', label: '使用說明' }]);
  [['SIGN_RICH_MENU_ID', id], ['SIGN_RICH_MENU_ADMIN_ID', aid]].forEach(function (x) {
    const old = p.getProperty(x[0]);
    if (old && old !== x[1]) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + old, { method: 'delete', muteHttpExceptions: true, headers: auth });
    if (x[1]) p.setProperty(x[0], x[1]); else p.deleteProperty(x[0]);
  });
  if (aid && ss_().getSheetByName('簽核LINE')) readTable_('簽核LINE', ['關卡']).rows.forEach(function (x) { const u = String(x['LINE ID'] || '').trim(); if (u && signIsAdmin_(x['關卡'])) signLinkAdminMenu_(u); });
  return signLineList_();
}
/** 管理者的 LINE 換成管理者選單 */
function signLinkAdminMenu_(userId) {
  const aid = PropertiesService.getScriptProperties().getProperty('SIGN_RICH_MENU_ADMIN_ID');
  if (!aid || !userId) return;
  try { UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + userId + '/richmenu/' + aid, { method: 'post', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + signLineToken_() } }); } catch (e) {}
}
/** 傳「待簽」的回覆：這個 LINE 綁定的關卡，現在輪到他的文件 */
function signPendingFor_(roles) {
  if (!ss_().getSheetByName('核銷分配')) return [];
  const mp = hxStepMaps_(), inv = {}, out = [];
  if (ss_().getSheetByName('核銷發票')) readTable_('核銷發票', ['發票編號']).rows.forEach(function (x) { inv[String(x['發票編號']).trim()] = x; });
  readTable_('核銷分配', ['發票編號', '類別']).rows.forEach(function (r) {
    if (String(r['狀態']) === '已核銷') return;
    const id = String(r['發票編號']).trim(), cat = hxCat_(r['類別']);
    if (!id || !inv[id]) return;
    const codes = String(r['經費編號'] || '').split(/[、,，\n]+/).map(function (x) { const m = x.trim().match(/^([A-Za-z0-9-]+)=([\d.]+)$/); return m ? { code: m[1], amount: Number(m[2]) } : null; }).filter(Boolean);
    const steps = hxSteps_({ cat: cat, handler: String(r['經手人'] || ''), codes: codes }, mp.cat, mp.code), signs = hxSigns_(r['簽核紀錄']), k = signs.length;
    if (k === 0 || k >= steps.length || roles.indexOf(steps[k].label) < 0) return;   // 經手人還沒好＝文件還沒送出去
    const v = String(inv[id]['廠商'] || '');
    out.push({ hxno: hxNo_(id), co: SIGN_VCO[v] || v, amount: Number(r['金額']) || 0, cat: cat, no: String(inv[id]['發票號碼'] || '').replace(/^'/, ''), k: k + 1, n: steps.length, since: signs[k - 1].at, url: signUrl_(id, cat, k) });
  });
  return out.sort(function (a, b) { return a.since < b.since ? -1 : 1; });
}
/** 送簽單：每一關一個 QR code（給管理者列印） */
function hxSignSheet_(id, cat) {
  const st = signState_(id, cat);
  if (!st) throw new Error('找不到這筆核銷。');
  const v = signView_(st, 0);
  v.id = id;
  v.urls = st.steps.map(function (x, i) { return signUrl_(id, v.cat, i); });
  v.signs = st.signs;
  return v;
}
/** LINE 簽核通知：各關卡（再確認裡的人／處室）綁定了沒有 */
function signLineList_() {
  const roles = [];
  hxCats_().forEach(function (c) { String(c.review || '').split(/[、,，\/\s]+/).forEach(function (n) { n = n.trim(); if (n && roles.indexOf(n) < 0) roles.push(n); }); });
  const bound = {};
  if (ss_().getSheetByName('簽核LINE')) readTable_('簽核LINE', ['關卡']).rows.forEach(function (x) {
    const k = String(x['關卡']).trim(); if (!k) return;
    bound[k] = { bound: !!String(x['LINE ID'] || '').trim(), push: String(x['主動通知'] || '').trim() === '是', at: fmtDateTime_(x['綁定時間']), code: String(x['綁定碼'] || '').replace(/^'/, ''), until: x['綁定碼期限'] instanceof Date ? x['綁定碼期限'].getTime() : 0 };
    if (roles.indexOf(k) < 0) roles.push(k);
  });
  const list = roles.map(function (k) { const b = bound[k] || {}; return { role: k, admin: signIsAdmin_(k), bound: !!b.bound, push: !!b.push, at: b.at || '', code: b.until > Date.now() ? b.code : '' }; });
  const p = PropertiesService.getScriptProperties();
  return { list: list, tokenSet: !!signLineToken_(), bot: p.getProperty('SIGN_LINE_BOT') || '', webhook: ScriptApp.getService().getUrl(), menu: !!p.getProperty('SIGN_RICH_MENU_ID'), adminMenu: !!p.getProperty('SIGN_RICH_MENU_ADMIN_ID') };
}
/** 某一關要不要主動推播（算 LINE 則數） */
function signLineSetPush_(role, on) {
  role = clean_(role, 40);
  ensureSheet_('簽核LINE', SIGN_LINE_HEADERS);
  const t = readTable_('簽核LINE', ['關卡']);
  t.rows.filter(function (x) { return String(x['關卡']).trim() === role; }).forEach(function (r) { setCell_(t, r._row, '主動通知', on ? '是' : ''); });
  return signLineList_();
}

/** 產生綁定碼：那一關的人用 LINE 傳「簽核 123456」給學校的官方帳號（30 分鐘內） */
function signLineCode_(role) {
  role = clean_(role, 40);
  if (!role) throw new Error('請選關卡。');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  const until = new Date(Date.now() + 30 * 60 * 1000);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    ensureSheet_('簽核LINE', SIGN_LINE_HEADERS);
    const t = readTable_('簽核LINE', ['關卡']);
    const r = t.rows.filter(function (x) { return String(x['關卡']).trim() === role; })[0];
    if (r) { setCell_(t, r._row, '綁定碼', "'" + code); setCell_(t, r._row, '綁定碼期限', until); }
    else appendRows_('簽核LINE', [{ '關卡': role, 'LINE ID': '', '綁定時間': '', '綁定碼': "'" + code, '綁定碼期限': until }]);
  } finally { lock.releaseLock(); }
  return { role: role, code: code, minutes: 30 };
}
function signLineUnbind_(role) {
  role = clean_(role, 40);
  if (!ss_().getSheetByName('簽核LINE')) return signLineList_();
  const t = readTable_('簽核LINE', ['關卡']);
  t.rows.filter(function (x) { return String(x['關卡']).trim() === role; }).forEach(function (r) {
    const u = String(r['LINE ID'] || '').trim();
    if (u && signIsAdmin_(role) && signLineToken_()) { try { UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + u + '/richmenu', { method: 'delete', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + signLineToken_() } }); } catch (e) {} }   // 換回一般選單
    setCell_(t, r._row, 'LINE ID', ''); setCell_(t, r._row, '綁定時間', '');
  });
  return signLineList_();
}


/** 單子上的寫法拿掉規格、括號，剩下的跟食材名稱不一樣＝牌子（「大師父藍莓果醬900g」→ 大師父藍莓果醬）；一樣就回傳空白 */
function brandOf_(sn, it) {
  const f = function (v) { return String(v || '').replace(/[(（<＜\[【][^)）>＞\]】]*([)）>＞\]】]|$)/g, '').replace(/\d+(?:\.\d+)?\s*(kg|公斤|g|公克|ml|cc|公升|l|台斤|斤)(?![a-z])/gi, '').replace(/\s/g, '').toLowerCase(); };
  const a = f(sn); return a && a !== f(it) ? a : '';
}
/**
 * 同一樣東西、不同規格或牌子（中筋麵粉 22 公斤一袋 $655、1 公斤一包 $48、廠商補差價送的小包；藍莓果醬每次牌子不同）分開算漲跌，不互相比。
 * rows＝[{ u 單位, p 單價, w 1 個單位幾 g（不知道＝0）, b 牌子（不知道＝空白） }]，照時間先後；回傳 [{ u, w, b, rows }]。
 * 牌子不一樣＝不同種。牌子一樣：重量一樣，或單價差 15% 以內（以前沒填重量、重量打錯的）＝同一種。一邊沒寫牌子：單價差 15% 以內才算同一種。
 * 訂貨、驗收兩邊各一份，改的時候一起改。
 */
function specSplit_(rows) {
  const out = [];
  const near = function (a, b, t) { return a > 0 && b > 0 && Math.abs(a - b) <= Math.max(a, b) * t; };
  rows.forEach(function (x) {
    const xb = x.b || '', c = out.filter(function (y) { return y.u === x.u && (!xb || !y.b || xb === y.b); });
    const y = c.filter(function (z) { return xb === z.b && x.w > 0 && near(z.w, x.w, 0.05); })[0] || c.filter(function (z) { return xb === z.b && near(z.p, x.p, 0.15); })[0] || c.filter(function (z) { return near(z.p, x.p, 0.15) && (!(x.w > 0 && z.w > 0) || near(z.w, x.w, 0.05)); })[0];
    const g = y || { u: x.u, w: 0, b: '', ws: {}, rows: [] };
    if (!y) out.push(g);
    g.p = x.p; g.b = g.b || xb; g.rows.push(x);
    if (x.w > 0) {   // 打過最多次的重量才算（22 公斤打成 2200 g 的不算）
      const k = Math.round(x.w); g.ws[k] = (g.ws[k] || 0) + 1;
      if (!g.w || g.ws[k] >= (g.ws[Math.round(g.w)] || 0)) g.w = k;
    }
  });
  return out;
}
function specText_(w) { return w > 0 ? (w >= 1000 ? Math.round(w / 10) / 100 + ' 公斤' : w + ' g') : ''; }
/**
 * 🔎 查單價：從「銷貨單明細」找食材（名稱或銷貨單品名有關鍵字，空白隔開＝都要有）。
 * 同一樣、同一家一組：最近一次單價、每週單價（近 26 週）、最高最低。回傳最多 40 組，最近買的排前面。
 * 訂貨系統和驗收系統都用同一份（兩邊程式各一份，改的時候兩邊一起改）。
 */
function priceSearch_(q, vendor) {
  const words = String(q || '').toLowerCase().replace(/[（）()]/g, ' ').split(/\s+/).filter(Boolean);
  vendor = String(vendor || '').trim();
  if (!ss_().getSheetByName('銷貨單明細')) return { groups: [], vendors: [] };
  const tz = tz_();
  const toD = function (v) {
    if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    const m = String(v || '').replace(/^'/, '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
    return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
  };
  const ds = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
  const monOf = function (d) { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - (x.getDay() + 6) % 7); return ds(x); };
  const G = { 'g': 1, '公克': 1, '克': 1, '公斤': 1000, 'kg': 1000, 'KG': 1000, 'Kg': 1000, '斤': 600, '台斤': 600, '兩': 37.5 };
  const groups = {}, vens = {};
  readTable_('銷貨單明細', ['廠商', '食材名稱', '單價']).rows.forEach(function (r) {
    if (String(r['類型'] || '').trim() === '器材') return;
    const vv = String(r['廠商'] || '').trim();
    if (vv && Number(r['單價']) > 0) vens[vv] = (vens[vv] || 0) + 1;
    if (vendor && vv !== vendor) return;
    if (!words.length && !vendor) return;
    const name = String(r['食材名稱'] || '').trim(), sn = String(r['銷貨單品名'] || '').trim();
    const hay = (name + ' ' + sn).toLowerCase();
    if (!name || !words.every(function (w) { return hay.indexOf(w) >= 0; })) return;
    const p = Number(r['單價']);
    if (!(p > 0)) return;
    const d = toD(r['銷貨單日期']) || toD(r['送貨日期（起）']);
    if (!d) return;
    const v = String(r['廠商'] || '').trim(), u = String(r['單位'] || '').trim(), qn = Number(r['數量']) > 0 ? Number(r['數量']) : 0;
    const k = name + '|' + v;
    const g = groups[k] = groups[k] || { name: name, vendor: v, alias: {}, rows: [] };
    if (sn && sn !== name) g.alias[sn] = true;
    g.rows.push({ d: d, u: u, p: p, q: qn, a: Number(r['金額']) > 0 ? Number(r['金額']) : p * qn, w: G[u] || String(r['件數'] || '') !== '' ? 0 : (Number(r['每單位重量']) || 0) * (G[String(r['重量單位'] || '').trim()] || 0), b: brandOf_(sn, name) });
  });
  // 同一樣有兩種以上規格、牌子：一種一組，漲跌只跟同一種比
  Object.keys(groups).forEach(function (k) {
    const g = groups[k], cnt = g.rows.filter(function (x) { return !G[x.u]; }).sort(function (a, b) { return a.d - b.d; });
    const sp = specSplit_(cnt); if (sp.length < 2) return;
    const wr = g.rows.filter(function (x) { return G[x.u]; });
    delete groups[k];
    sp.forEach(function (s, i) { groups[k + '|' + i] = { name: g.name, vendor: g.vendor, alias: g.alias, rows: s.rows, spec: [s.b, specText_(s.w)].filter(Boolean).join(' ') || '沒寫牌子規格' }; });
    if (wr.length) groups[k + '|w'] = { name: g.name, vendor: g.vendor, alias: g.alias, rows: wr };
  });
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  const since = new Date(); since.setDate(since.getDate() - 7 * 26);
  const out = Object.keys(groups).map(function (k) {
    const g = groups[k];
    // 主要單位：重量單位算一組（換成最常用的那個），其他照單位；用金額最多的一組
    const byU = {};
    g.rows.forEach(function (x) { const key = G[x.u] ? '#w' : x.u; byU[key] = (byU[key] || 0) + (x.a || x.p) + 0.001; });
    const main = Object.keys(byU).sort(function (a, b) { return byU[b] - byU[a]; })[0];
    let rows = g.rows.filter(function (x) { return (G[x.u] ? '#w' : x.u) === main; });
    let pu = rows[0].u;
    if (main === '#w') { const c = {}; rows.forEach(function (x) { c[x.u] = (c[x.u] || 0) + 1; }); pu = Object.keys(c).sort(function (a, b) { return c[b] - c[a]; })[0]; }
    const unitP = function (x) { return main === '#w' ? x.p * G[pu] / G[x.u] : x.p; };
    const qty = function (x) { return main === '#w' ? x.q * G[x.u] / G[pu] : x.q; };
    rows.sort(function (a, b) { return a.d - b.d; });
    const wk = {};
    rows.forEach(function (x) { const w = monOf(x.d); (wk[w] = wk[w] || []).push(x); });
    const weeks = Object.keys(wk).sort().map(function (w) {
      const xs = wk[w], wq = xs.filter(function (x) { return x.q > 0 && x.a > 0; });
      let p;
      if (wq.length) { let a = 0, q = 0; wq.forEach(function (x) { a += x.a; q += qty(x); }); p = a / q; }
      else p = xs.reduce(function (t, x) { return t + unitP(x); }, 0) / xs.length;
      return { wk: w, p: r2(p), n: xs.length, q: r2(xs.reduce(function (t, x) { return t + qty(x); }, 0)) };
    });
    const last = rows[rows.length - 1], ps = rows.map(unitP);
    const recent = weeks.filter(function (w) { return w.wk >= ds(since); });
    return {
      name: g.name, vendor: g.vendor, alias: Object.keys(g.alias).slice(0, 5), unit: pu + (g.spec ? '（' + g.spec + '）' : ''),
      last: { p: r2(unitP(last)), date: ds(last.d) },
      lo: r2(Math.min.apply(null, ps)), hi: r2(Math.max.apply(null, ps)), n: rows.length,
      other: g.rows.length - rows.length,   // 用別的單位買的筆數（例如有時候用箱）
      weeks: (recent.length ? recent : weeks.slice(-6))
    };
  });
  out.sort(function (a, b) { return a.last.date < b.last.date ? 1 : a.last.date > b.last.date ? -1 : a.name.localeCompare(b.name, 'zh-Hant'); });
  const vendors = Object.keys(vens).sort(function (a, b) { return a.localeCompare(b, 'zh-Hant'); });
  if (!words.length && !vendor) return { groups: [], vendors: vendors };
  const lim = vendor ? 400 : 40;   // 選廠商＝看這家全部品項的時價
  return { groups: out.slice(0, lim), more: Math.max(0, out.length - lim), vendors: vendors, vendor: vendor };
}
