/**
 * 三信家商餐飲科訂貨系統：Google Apps Script 後端
 *
 * © 2026 翁煒程 版權所有。
 * 本系統之程式碼、介面設計與內容均受中華民國著作權法保護，僅供三信家商餐飲科教職員內部使用。
 * 未經著作權人書面同意，禁止以任何形式重製、拷貝、修改、轉載或散佈本系統之程式碼、畫面及網址，
 * 亦不得提供予校外人士使用。違者將依法追究相關法律責任。
 *
 * 資料全部存在試算表「訂貨表2.0」：
 *   帳號設定   老師帳號、密碼、啟用
 *   登入資訊   每次登入的紀錄
 *   食材總表   可訂購的食材
 *   廠商設定   廠商的送貨組別與星期代碼
 *   訂單總表   老師送出的訂單，一個食材一列
 *   待審核食材 老師提交、食材總表裡沒有的食材
 *   範本       老師各自的配方範本
 *   單位       老師新增的單位（管理者審核）
 *
 * 程式依「標題名稱」找欄位，欄位順序調整不影響，但請不要改標題文字。
 * 部署方式見 README.md。
 */

// 試算表 ID（網址 /d/ 與 /edit 之間那段）。
const SPREADSHEET_ID = '1qIQe4STafrhzQk4I7NLkZQxJGe5hozf0g04zvJ-qZ_I';

const SITE_TITLE = '三信家商餐飲科訂貨系統';
const ADMIN_ACCOUNTS = ['管理者'];          // 這些帳號登入後會看到管理功能（其他老師可以在網站上設成管理者，存在「帳號設定」的「管理者」欄）
const DEPARTMENTS = ['中餐', '西餐', '日料', '烘焙', '飲調', '果雕', '刀功'];
// 上課時間：只選時段「上午／下午／晚上」（夜間＝晚上）；以前的訂單有「下午 1:05」這種幾點幾分，也還是看得懂
const CLASS_TIME_PATTERN = /^(上午|下午|晚上)( (1[0-2]|[1-9]):[0-5][05])?$/;
const SESSIONS = ['上午', '下午', '晚上'];
// 課表類別：總課表分頁籤；空白＝日間部。彈性課程可以設開始、結束日期（只有那幾週）
const SCHEDULE_KINDS = ['日間部', '夜間部', '彈性課程'];
const SCHEDULE_HEADERS = ['星期', '時段', '教室', '課程', '節次', '班級', '老師', '需要訂貨', '備註', '類別', '開始日期', '結束日期', '隔週'];
/** 隔週上課：「隔週」欄填有上課那週的週一（空白＝每週都上）。ds 那週跟它差奇數週＝這週不上 */
function altWeekOff_(anchor, ds) {
  if (!anchor) return false;
  const mon = function (s) { const d = parseDate_(s); return d ? addDays_(d, -((d.getDay() + 6) % 7)) : null; };
  const a = mon(anchor), b = mon(ds);
  if (!a || !b) return false;
  return Math.abs(Math.round((b - a) / (7 * 86400000))) % 2 === 1;
}
// 鎖單：每週一 12:00 截止「下週」的訂單；截止後最早只能訂下下週的課。管理者不受限制。
// 這三個是預設值；管理者可以在「系統設定 → 訂貨截止時間」改（存在指令碼屬性 LOCK_RULE），程式裡一律用 lockRule_()
const LOCK_WEEKDAY = 1;                     // 截止星期（1 = 星期一 … 5 = 星期五）
const LOCK_HOUR = 12;
const LOCK_MINUTE = 0;
const TOOL_ID = '器具';                     // 使用器具在訂單總表的「食材ID」與「廠商」
const ITEMS_CACHE_MINUTES = 10;             // 食材清單暫存時間（加快登入）；核准新食材時會立即更新
const MINE_DAYS = 60;                       // 「我的訂單」預設顯示最近幾天
const MAX_DAYS_AHEAD = 30;                  // 上課日期最晚可選幾天後
const MAX_ITEMS_PER_ORDER = 80;
const SESSION_HOURS = 6;                    // 登入有效時間
const MAX_LOGIN_FAILS = 5;
const DEFAULT_PASSWORD = '0000';            // 用這個密碼登入時，要先改密碼才能使用
const MIN_PASSWORD_LENGTH = 4;                  // 連續輸錯幾次就暫停登入
const LOCK_MINUTES = 10;
const ORDER_STATUSES = ['待處理', '已審核', '已叫貨', '已到貨', '已取消'];
// 單位選單：叫貨單位、配方單位。老師只能從這些單位選，避免同一個單位有好幾種寫法。
// 同義的單位合併成一種（個、粒→顆；根、支→條；附→付；cc→ml），選單只列合併後的
const ORDER_UNITS = ['斤', '兩', '公斤', 'g', '顆', '條', '把', '朵', '片', '塊', '隻', '尾', '付', '打', '包', '袋', '盒', '罐', '瓶', '桶', '箱', '公升'];
const RECIPE_UNITS = ['T', 't', '杯', 'ml'];
const UNIT_SYNONYMS = { '公克': 'g', '克': 'g', 'G': 'g', 'kg': '公斤', 'KG': '公斤', 'Kg': '公斤', '台斤': '斤', '大匙': 'T', '小匙': 't', 'CC': 'ml', 'cc': 'ml', '毫升': 'ml', 'L': '公升',
  '個': '顆', '粒': '顆', '根': '條', '支': '條', '附': '付', '副': '付' };
const MAX_GROUPS = 99;

// ---- 自動化（排程）----
const NOTIFY_EMAILS = [];                    // 收通知的 Email；空白就寄給部署這個網站的帳號
const AUTO_FOLDER_NAME = '三信家商餐飲科訂貨單';   // 自動產生的廠商訂貨單存在雲端硬碟這個資料夾
const DIGEST_HOUR = 7;                       // 每日摘要信幾點寄
const LINE_BIND_MINUTES = 30;                // LINE 綁定碼有效時間
const LINE_RESERVE = 20;                     // LINE 本月剩下的則數少於這個數字時，不再私訊老師（留給管理者通知）
const REMIND_HOUR = 15;                     // 截止前一個上課日（截止週一＝週五）幾點用 LINE 提醒還沒訂貨的老師
const MAINT_HOUR = 23;                       // 每週日幾點做每週維護（先備份、再封存舊訂單）
const PUR_ARCHIVE_DAYS = 30;                // 送貨日期過了幾天的叫貨紀錄搬到「歷史叫貨紀錄」（驗收、成本、週報表常回頭看上個月，留久一點）
const ARCHIVE_AFTER_DAYS = 14;               // 上課日期過了幾天的訂單搬到「歷史訂單」
const BACKUP_KEEP = 4;                       // 試算表備份保留幾份（每週一份）
const BACKUP_FOLDER_NAME = '三信家商餐飲科訂貨系統備份';
const BACKUP_PREFIX = '訂貨表備份 ';
const HISTORY_FOLDER_NAME = '三信家商餐飲科歷史訂單';   // 每個月一個檔案
const HISTORY_KEEP_DAYS = 400;               // 「歷史訂單」分頁保留約 13 個月（更早的已存在資料夾的月份檔案）
const IMPORT_MAX_MB = 10;                    // 上傳檔案大小上限
const PENDING_ID = '待審核';
// 廠商寫「自備」的食材（例如水、冰塊）：學校自己有，不跟廠商叫貨，但請料單上一定要印出來
const SELF_VENDOR = '自備';
// 要買的消耗器材（鋁箔杯、竹籤、包裝袋…）：跟旺來興叫，但叫貨單、銷貨單、核銷都跟食材（E烘焙乾貨）分開
const CONSUM_VENDOR = 'H消耗品';
// 消耗品一週（看上課日期，星期一～日）全部科別加起來最多訂多少錢；超過就不能送出
const CONSUM_WEEK_MAX = 2000;
// 消耗品的包裝、款式、每款尺寸（給廠商看的 Email、LINE 叫貨單用）。不要手改：改 Index.html 的 CONSUM_INFO，再跑 node tools/consum-spec.js write
/*CONSUM_SPEC*/const CONSUM_SPEC = {
  '捲口烤杯44mm（紅點）': '4.4×高3.5cm・1條50個',
  '捲口烤杯50mm（紅點）': '5×高3.9cm・1條50個',
  '213鋁箔模（蛋塔型）': '口徑7.8×底5×高2.4cm・1包125個',
  '211鋁箔模': '口徑8×底4.9×高2.1cm・1包100個',
  '201鋁箔模（小橢圓）': '11×6.5×高1.5cm・1包125個',
  '555鋁箔模（圓）': '口徑8.8×底5.5×高6.2cm・1包50個',
  '602鋁箔模（圓）': '口徑15×底12×高4.3cm・1包50個',
  '231鋁箔模': '長方形 21×11×高5.1cm・1包50個',
  '4吋鋁紙盤': '直徑約10cm・1包100個',
  '6吋鋁紙盤': '直徑約15cm・1包100個',
  '8吋鋁紙盤': '直徑約20cm・1包100個',
  '烘焙紙杯中 43×27mm': '4.3×高2.7cm・1條100個|白,紅,黃,橘,綠',
  '烘焙紙杯小 33×23mm': '3.3×高2.3cm・1條100個|白,紅,黃',
  '烘焙紙杯大 47×37mm': '4.7×高3.7cm・1條100個|白,紅,黃,橘,綠',
  '烘焙紙杯小（600個）': '3.8×高2.1cm・1條600個|白,紅,黃,桔,綠,棕',
  '烘焙紙杯中（600個）': '4.7×高3.7cm・1條600個|白,紅,黃,桔,綠,棕',
  '烘焙紙杯大（600個）': '7.8×高3.1cm・1條600個|白,紅,黃,綠,棕',
  '牛皮烤盤紙': '42×62cm・1捲20張',
  '白報紙': '|8K,6K,4K,2K,全開|27×39.5cm,30×39.5cm,39.5×54cm,54.5×79cm,79×109cm',
  '油紙（捲）': '寬30cm×長8公尺|白色,牛皮色',
  '牛皮紙（大張）': '全開約79×109cm',
  '通花紙墊（250張）': '1包250張|4.5吋,5.5吋,6.5吋,7.5吋,8.5吋,9.5吋|直徑約11cm,直徑約14cm,直徑約16.5cm,直徑約19cm,直徑約21.5cm,直徑約24cm',
  '通花紙墊圓形 8.5吋': '直徑21.5cm・1包40張',
  'OPP平板紙': '月餅包裝紙・1包250g|14×14,15×15,20×20|14×14cm,15×15cm,20×20cm',
  '5吋紙盤': '直徑約13cm・1包100個',
  '5吋蛋糕盤叉組': '直徑約13cm・1包4組',
  '塑膠蛋糕盒': '1包10個|虎皮蛋糕盒,乳酪蛋糕盒|23.5×14.5×高10cm,24.3×13.3×高8cm',
  '6K手提野餐盒': '21.5×11.5×高9cm・1包5個',
  '派對手提盒': '22×7.5×高8cm・含內襯・1包2個',
  '牛皮船型盒': '7.5×5×高3cm・1包100個',
  '木皮船 4吋': '11.5×6.5cm・1包50個',
  '三明治袋': '三角形・1包約130～140個・只有一種尺寸',
  '耐熱袋（俏媽咪）': '|六兩180個,半斤140個,一斤70個|17×22cm,20×25cm,24×31cm',
  '耐熱捲袋': '|半斤,1斤,2斤,3斤,5斤,10斤|22×27cm 約950個,24×31cm 約800個,27×38cm 約540個,32×43cm 約390個,36×50cm 約250個,43×60cm 約120個',
  '背心塑膠袋': '1包約180g|小半斤,半斤,1斤,2斤|寬18＋側13×高34cm,寬21＋側17×高37cm,寬24＋側19×高41cm,寬26＋側21×高45cm 約25個',
  '背心塑膠袋（大）': '1包約250g|3斤,5斤|寬28＋側20×高49cm 約27個,寬34.5＋側24×高60cm 約16個',
  '飲料杯袋': '1包約300g|1杯袋,2杯袋,3杯袋|寬11.5＋側8.5×高34cm,寬11.5＋側8.5×高41cm,寬11.5＋側8.5×高49.5cm',
  '麵包袋（1公斤）': '20×16.5cm・1包約830個',
  '生吐司袋（白）': '底12×11×高30cm・開窗附鐵絲・1包10個',
  '12兩吐司袋': '31.5×29.8＋底11cm・1包100個|白,橘',
  '防油袋（大）': '1包100個|8兩,1斤,漢堡L袋,816|20.5×14.5cm,25.6×15.2cm,18.8×18.8cm,17×18.3cm',
  '防油袋（小）': '1包100個|6兩,4兩,蛋餅袋,玉米袋,薯條袋,雞排袋|19×12.5cm,17×13.8cm,19.5×12cm,只有一種尺寸,13.1×10.8cm,17×14.5cm',
  'PP夾鏈袋': '1包100個|6號12×17cm,7號14×20cm,8號17×24cm,9號20×28cm',
  '牛皮夾鏈立袋 四兩': '12×20＋底3.5cm・1包50個',
  '牛皮夾鏈立袋 半斤': '16.5×25＋底4.5cm・正面透明・1包50個',
  '藍色夾鏈立袋 半斤（20個）': '16×25＋底4.5cm・手提開窗・1包20個',
  '藍色夾鏈立袋 半斤（50個）': '16×25＋底4.5cm・手提開窗・1包50個',
  '抱袋小 S4-1': '寬19×高35×側12cm・1包50個',
  '抱袋大 S7-1': '寬22×高36.5×側12cm・1包50個',
  '透明自黏袋': '1包100個|9×9cm,11×11cm,12×12cm,13×13cm,14×14cm,17×18cm,26×11cm',
  '透明自黏袋 7×7cm': '1包100個',
  '花色自黏袋（保利）': '封口另加3cm・1包100個|貓咪時光,粉色花,蝴蝶結,貓爪混4款,瓶子混3款,小朋友混4款|10×10cm,10×10cm,10×10cm,7×7cm,10×10cm,7×7cm',
  '小蛋糕自黏袋（楓丹）': '10×10＋封口4cm・1包100個',
  '小蛋糕自黏袋（漫步香榭）': '10×8＋封口4cm・1包100個',
  '磨砂餅乾袋（白）': '15×7＋折邊2.8cm・1包100個',
  '櫻花霧面餅乾袋': '9.5×6.4cm・1包100個',
  '可愛貓西點袋': '14.7×7.5＋折邊2.5cm・1包50個',
  '豆塔袋（鐵塔）': '12×6.5＋折邊2.5cm・1包100個|白色,金色',
  '雪花蛋捲袋': '24×5.5cm・要用封口機・1包100個',
  '西點袋連底（大）': '25×8.5＋折邊5.1cm・1包100個',
  '西點袋連底（小）': '21×7.5＋折邊4.8cm・1包100個',
  '土鳳梨酥棉袋（寬）': '12.5×5cm・1包100個',
  '土鳳梨酥棉袋（長）': '13×4cm・1包100個',
  '鳳梨酥棉袋（米蘭花）': '12.5×5cm・1包100個',
  '鳳梨酥鋁箔袋（金）': '11×8cm・1包100個',
  '土鳳梨酥盒': '1包5個|盒子可裝10粒,手提紙袋|20.3×10.2×高6cm,寬20.6×側10.3×高20.2cm',
  '單粒塑膠盒': '底內徑5.5×高4.8cm・1包100個',
  '蛋黃酥圓盒（單粒）': '6.2×6.2×高3cm・1束50個|黑色,金色',
  '蛋黃酥方盒中（咖啡色）': '外7.6×7.6×高5cm・內5.5×5.5×高3.9cm・單粒・1條100個',
  '小香味禮盒組': '15.3×21.3×高6cm・一格7×7.5cm・含提袋',
  '牛皮手提夾鏈袋（百福）': '|半斤20個,一斤50個|18×28＋底4cm,21×32＋底4cm',
  '牛軋糖袋（透明）': '9×4cm・1包100個',
  '牛軋糖袋（貓咪貓爪）': '4.3×10cm・1包100個',
  '牛軋糖玻璃紙': '12.2×9cm・1包500張',
  '蛋糕圍邊條': '長72cm・1包10片|高5cm,高6cm',
  '魔帶（封口鐵絲）': '0.4×10cm・1包1000條|金,銀,紅,綠,藍,紫',
  '易撕膠帶': '寬1.1cm×12公尺|紅色,白色,綠色',
  '真珠帶': '長約228公尺（250碼）|單色,雙色',
  '金蔥條 50cm': '長50cm・1包100條',
  '防油手套': '1盒100隻（50雙）・一次性、無粉|紫色S,紫色M,紫色L,黑色S,黑色M,黑色L',
  '手扒雞手套': '1包50雙',
  '廚房紙巾': '1張22×21.4cm・1袋6捲',
  '擦手紙': '1張23×21cm・1包150抽',
  '抽取式衛生紙': '1張18.5×20cm・1包100抽',
  '濕紙巾': '單片包裝|扁的,圓的|21×15cm,21×19cm',
  '瓦斯罐（卡式爐）': '1瓶220g・不能裝噴槍',
  '拋棄式圍裙': '1包6件|成人（橘）,兒童（藍）|90×60cm,64×55cm',
  '乾燥劑 2g': '1包100個',
  '櫻葉（裝飾）': '1包200片',
  '包子饅頭紙 10×10cm': '10×10cm・1包100張',
  '包子饅頭紙（1000張）': '1包1000張|9×9cm,10×10cm',
  '防油紙墊（圓形）': '1包200張|6吋,7吋,8吋|直徑19cm,直徑21cm,直徑22cm',
  '炸物吸油紙': '20×23cm・1包50張',
  '炸物吸油紙（厚）': '20.3×22.7cm・1包50張',
  '蛋糕圍邊紙': '7×62cm・6～8吋用・1包50張',
  '萬用調理紙': '30cm×5m',
  '五星紙盤': '|7吋10個,9吋6個|直徑約18cm,直徑約23cm',
  '環保紙盤': '|橢圓4個,9吋5個,10吋4個|26×19.5cm,直徑約23cm,直徑約25cm',
  '八角紙碗': '約口徑11.5×高4cm・1包100個',
  '餐巾紙': '1包100張|小,大|打開22×22.5cm,打開32×33.5cm',
  '免洗湯匙': '長約10cm・單支包裝・1包100支|黑色,透明',
  '免洗餐匙（厚）': '長15.5cm・1包10支',
  '免洗餐叉（厚）': '長16cm・1包10支',
  '點心叉（圈圈叉叉）': '長14cm・1包104支|紫,藍',
  '彩色果叉': '長9cm・1包80支',
  '蛋糕刀（單支包裝）': '1包20支|巧克力黑,珍珠白',
  '餐墊紙': '41.5×28cm・1包100張',
  '飲料杯套': '口徑9cm紙杯用・1包25個',
  '月餅提盒 12蛋（花暖日式）': '26×19.5×高6.5cm・附內襯・1組10個',
  '月餅提盒 12蛋（花暖）': '25.5×19×高5.3cm・附內襯・1組10個',
  '月餅提盒 6蛋（暮光）': '19×12.5×高6cm・附內襯・1組10個',
  '月餅提盒 6蛋（玉兔）': '19×12.5×高6cm・附內襯・1組10個',
  '月餅提盒 6蛋（龜兔）': '22.4×14.8×高5.5cm・一格7.2×7.2cm',
  '月餅提盒（憶念）': '附內襯・1組10個|6蛋,8蛋,12蛋',
  '藥膳滷包袋': '|2號8個,3號6個,4號5個,5號4個|8×11.5cm,10.5×13cm,11×16cm,14×21cm',
  '湯汁吸油布 8吋': '圓形直徑20cm・1包25張',
  '咖啡濾紙（錐型）': '1～4人・1包100張・只有一種尺寸',
  '咖啡濾紙（掛耳）': '7.5×8cm・1盒30張',
  '虹吸壺濾布': '圓形直徑約10cm・1包10片',
  '酒精燈燈蕊': '虹吸壺酒精燈用・1包10條',
  '竹籤20公分': '1包約750g'
};/*END*/
/** 消耗品給廠商看的規格：款式後面補尺寸，再加包裝（「8K 2包」→「8K（27×39.5cm） 2包」） */
function consumNote_(name, note) {
  const f = String(CONSUM_SPEC[name] || '').split('|'), vs = (f[1] || '').split(',').filter(Boolean), sz = (f[2] || '').split(',');
  const segs = String(note || '').split('；').map(function (t) {
    t = t.trim();
    const i = vs.findIndex(function (v) { return t === v || t.indexOf(v + ' ') === 0; });
    return i >= 0 && sz[i] ? vs[i] + '（' + sz[i] + '）' + t.slice(vs[i].length) : t;
  }).filter(Boolean);
  return segs.concat(f[0] ? [f[0]] : []).join('；');
}
// 旺來興網站價（每個「單位」多少錢；款式價格不同的寫 款式=價格）。跟 Index.html 的 CONSUM_INFO 同一份，要一起改
const CONSUM_PRICE = {
  '捲口烤杯44mm（紅點）': '66',
  '捲口烤杯50mm（紅點）': '74',
  '烘焙紙杯中 43×27mm': '33',
  '烘焙紙杯小 33×23mm': '28',
  '烘焙紙杯大 47×37mm': '39',
  '烘焙紙杯小（600個）': '白=64,紅=74,黃=74,桔=74,綠=74,棕=74',
  '烘焙紙杯中（600個）': '白=116,紅=138,黃=138,桔=138,綠=138,棕=138',
  '烘焙紙杯大（600個）': '白=145,紅=175,黃=175,綠=175,棕=175',
  '牛皮烤盤紙': '71',
  '通花紙墊（250張）': '4.5吋=49,5.5吋=58,6.5吋=74,7.5吋=97,8.5吋=112,9.5吋=152',
  '通花紙墊圓形 8.5吋': '51',
  'OPP平板紙': '14×14=137,15×15=142,20×20=147',
  '5吋紙盤': '100',
  '5吋蛋糕盤叉組': '5',
  '塑膠蛋糕盒': '虎皮蛋糕盒=104,乳酪蛋糕盒=121',
  '6K手提野餐盒': '45',
  '派對手提盒': '47',
  '牛皮船型盒': '158',
  '木皮船 4吋': '82',
  '三明治袋': '96',
  '耐熱袋（俏媽咪）': '55',
  '背心塑膠袋': '32',
  '飲料杯袋': '49',
  '麵包袋（1公斤）': '347',
  '生吐司袋（白）': '74',
  '12兩吐司袋': '251',
  '防油袋（大）': '8兩=58,1斤=83,漢堡L袋=65,816=55',
  '防油袋（小）': '6兩=50,4兩=42,蛋餅袋=47,玉米袋=51,薯條袋=40,雞排袋=53',
  'PP夾鏈袋': '6號12×17cm=87,7號14×20cm=96,8號17×24cm=121,9號20×28cm=161',
  '牛皮夾鏈立袋 四兩': '158',
  '牛皮夾鏈立袋 半斤': '242',
  '藍色夾鏈立袋 半斤（20個）': '108',
  '藍色夾鏈立袋 半斤（50個）': '238',
  '抱袋小 S4-1': '126',
  '抱袋大 S7-1': '162',
  '透明自黏袋': '9×9cm=42,11×11cm=55,12×12cm=57,13×13cm=64,14×14cm=71,17×18cm=85,26×11cm=96',
  '花色自黏袋（保利）': '貓咪時光=60,粉色花=60,蝴蝶結=60,貓爪混4款=49,瓶子混3款=60,小朋友混4款=49',
  '小蛋糕自黏袋（楓丹）': '89',
  '小蛋糕自黏袋（漫步香榭）': '89',
  '磨砂餅乾袋（白）': '110',
  '櫻花霧面餅乾袋': '61',
  '可愛貓西點袋': '54',
  '豆塔袋（鐵塔）': '74',
  '雪花蛋捲袋': '147',
  '西點袋連底（大）': '261',
  '西點袋連底（小）': '244',
  '土鳳梨酥棉袋（寬）': '110',
  '土鳳梨酥棉袋（長）': '110',
  '鳳梨酥棉袋（米蘭花）': '110',
  '鳳梨酥鋁箔袋（金）': '98',
  '土鳳梨酥盒': '盒子可裝10粒=122,手提紙袋=77',
  '單粒塑膠盒': '181',
  '蛋黃酥圓盒（單粒）': '128',
  '蛋黃酥方盒中（咖啡色）': '331',
  '小香味禮盒組': '69',
  '牛皮手提夾鏈袋（百福）': '半斤20個=99,一斤50個=272',
  '牛軋糖袋（透明）': '34',
  '牛軋糖袋（貓咪貓爪）': '43',
  '牛軋糖玻璃紙': '76',
  '蛋糕圍邊條': '高5cm=86,高6cm=107',
  '魔帶（封口鐵絲）': '59',
  '易撕膠帶': '56',
  '真珠帶': '87',
  '金蔥條 50cm': '123',
  '手扒雞手套': '35',
  '拋棄式圍裙': '29',
  '乾燥劑 2g': '66',
  '櫻葉（裝飾）': '104',
  '包子饅頭紙 10×10cm': '43',
  '包子饅頭紙（1000張）': '90',
  '防油紙墊（圓形）': '6吋=98,7吋=154,8吋=187',
  '炸物吸油紙': '33',
  '炸物吸油紙（厚）': '37',
  '蛋糕圍邊紙': '45',
  '萬用調理紙': '51',
  '五星紙盤': '40',
  '環保紙盤': '橢圓4個=29,9吋5個=29,10吋4個=32',
  '八角紙碗': '74',
  '免洗湯匙': '76',
  '免洗餐匙（厚）': '27',
  '免洗餐叉（厚）': '27',
  '點心叉（圈圈叉叉）': '105',
  '彩色果叉': '48',
  '蛋糕刀（單支包裝）': '54',
  '餐墊紙': '112',
  '飲料杯套': '39',
  '月餅提盒 12蛋（花暖日式）': '273',
  '月餅提盒 12蛋（花暖）': '221',
  '月餅提盒 6蛋（暮光）': '116',
  '月餅提盒 6蛋（玉兔）': '116',
  '月餅提盒 6蛋（龜兔）': '55',
  '月餅提盒（憶念）': '6蛋=112,8蛋=180,12蛋=214',
  '藥膳滷包袋': '32',
  '湯汁吸油布 8吋': '36',
  '咖啡濾紙（錐型）': '125',
  '咖啡濾紙（掛耳）': '114',
  '虹吸壺濾布': '131',
  '酒精燈燈蕊': '104'
};
// 同一家廠商依訂單科別分開叫貨：食材總表照舊寫「E乾貨」「C蛋商」，
// 烘焙科的訂單算「E烘焙乾貨」「C烘焙蛋」，其他科算「E中餐乾貨」「C中餐蛋」。
const VENDOR_SPLIT = {
  'E乾貨': { baking: 'E烘焙乾貨', other: 'E中餐乾貨' },
  'C蛋商': { baking: 'C烘焙蛋', other: 'C中餐蛋' },
};
const BAKING_DEPTS = ['烘焙'];
const DRINK_DEPTS = ['飲調'], DRINK_VENDOR = 'F飲調';
// 五洲有賣的乾貨（管理者 2026/12/30 對著五洲的單子一樣一樣勾的）。食材總表寫 F飲調 的本來就跟五洲叫，不用列在這裡
const DRINK_F_ITEMS = ['黑糖粉', '二砂糖', '細砂糖', '即溶咖啡粉', '桂花釀', '桂圓', '可可粉', '抹茶粉'];
let DRINK_F_MAP_ = null;
/** 管理者在 ② 訂貨單換廠商時記下來的：{ 食材: 1＝五洲有賣、0＝沒賣 }，比上面的清單優先 */
function drinkFMap_() {
  if (DRINK_F_MAP_) return DRINK_F_MAP_;
  try { DRINK_F_MAP_ = JSON.parse(PropertiesService.getScriptProperties().getProperty('DRINK_F_MAP') || '{}') || {}; } catch (e) { DRINK_F_MAP_ = {}; }
  return DRINK_F_MAP_;
}
function drinkFSells_(name) {
  name = String(name || '').trim();
  const m = drinkFMap_();
  return Object.prototype.hasOwnProperty.call(m, name) ? !!m[name] : DRINK_F_ITEMS.indexOf(name) >= 0;
}

const SHEET = {
  accounts: '帳號設定',
  logins: '登入資訊',
  items: '食材總表',
  vendors: '廠商設定',
  orders: '訂單總表',
  pending: '待審核食材',
  templates: '範本',
  bingji: '丙級題庫',
  units: '單位',
  history: '歷史訂單',
  schedule: '課表',
  myLessons: '老師課表',
  skips: '不用訂貨',
  errors: '錯誤紀錄',
  edits: '修改紀錄',
  guoji: '國技排班',
  purchase: '叫貨紀錄',
  purchaseHist: '歷史叫貨紀錄',
  prints: '列印紀錄',
  flags: '訂單異常',
  contacts: '廠商聯絡',
  holidays: '放假日',
  subs: '科別替換',
  pickups: '跨教室領料',
  places: '放置位置',
  hidden: '老師刪除',
};
// 科別替換：同一個叫法不同科是不同東西（例如烘焙課的「牛奶」是保久乳、飲調課的是鮮奶(全)）
const SUB_HEADERS = ['科別', '食材', '換成', '備註'];
// 跨教室領料單：管理者自己加的（系統自動抓不到的，例如臨時跟別間教室借的食材）
const PICKUP_PLACES = ['烘焙教室', '中餐教室', '飲調教室'];   // 跨教室領料只有這三間
const PICKUP_HEADERS = ['使用日期', '上課時間', '班級', '老師', '科別', '教室', '領取地點', '食材名稱', '數量', '單位', '備註', '建立者', '建立時間'];
// 放置位置：校隊分好貨後登記每張訂單的東西放在哪裡（同一張訂單可以登記好幾次，以最後一次為準）
const PLACE_VENDORS = /^[ABCD]/;   // 要冰的才登記：A 菜、B 肉、C 蛋、D 海鮮（E 乾貨、F 飲調不用）
const PLACE_HEADERS = ['訂單編號', '上課日期', '班級', '老師', '放置位置', '照片', '登記人', '登記時間'];
const PLACE_FOLDER_NAME = '三信家商餐飲科放置照片';
// 老師刪除：老師從「我的訂單」刪掉的訂單（老師看不到，管理者照樣看得到、標「老師已刪除」）
const HIDDEN_HEADERS = ['訂單編號', '老師', '刪除時間', '原狀態'];
// 叫貨紀錄：學生扣完庫存後，管理者確定的「實際叫貨量」（老師訂的量不變）
const PURCHASE_HEADERS = ['送貨日期', '送貨組別', '廠商', '訂單編號', '上課班級', '老師', '食材名稱', '食材ID', '需求量', '需求單位', '叫貨量', '叫貨單位', '類型', '備註', '狀態', '確定時間', '確認人'];
const PURCHASE_MAX_ROWS = 3000;
const GUOJI_HEADERS = ['日期', '時段', '班級', '核心主題', '實作名稱', '老師', '教室', '備註', '需要訂貨', '匯入時間'];
const EDIT_HEADERS = ['時間', '訂單編號', '修改人', '內容'];
// 列印紀錄：管理者在訂單彙整印過的料單，每張訂單一列（最後一次列印）
const PRINT_HEADERS = ['訂單編號', '列印時間', '列印人'];
const FLAG_HEADERS = ['訂單編號', '說明', '標記人', '標記時間', '狀態', '解決時間', '解決人', '食材'];   // 狀態：異常／已解決；食材空白＝整張訂單
// 廠商聯絡：傳真、電話，印在叫貨單上
const CONTACT_HEADERS = ['廠商', '傳真', '電話', '聯絡人', '備註', '電子郵件'];
// 放假日（國定假日、補假、校慶補假…）：這幾天的課不算未訂貨、不提醒
const HOLIDAY_HEADERS = ['開始日期', '結束日期', '名稱'];
const ERROR_HEADERS = ['時間', '帳號', '功能', '類型', '訊息', '畫面'];
const ERROR_KEEP = 2000;                      // 錯誤紀錄最多保留幾列
const MY_LESSON_HEADERS = ['老師', '類型', '星期', '日期', '時段', '課程', '班級', '教室', '建立時間'];
// 「不用訂貨」分頁也放管理者手動標的「已叫料」（標記欄）
const SKIP_HEADERS = ['老師', '日期', '時段', '課程', '標記時間', '標記', '備註', '標記人'];

// 需要你在試算表手動新增的欄位（沒有的話網站照常運作，只是對應功能不會存檔）
const OPTIONAL_COLUMNS = {
  '訂單總表': ['組數', '不叫貨', '段落', '審核人'],
  '食材總表': ['舊編號'],
};
const UNIT_HEADERS = ['單位', '類型', '狀態', '提交老師', '提交時間', '審核人'];

const WEEKDAY = ['日', '一', '二', '三', '四', '五', '六'];
// 試算表標題的別名：訂單總表用「使用日期」或「上課日期」都可以
const HEADER_ALIASES = { '上課日期': '使用日期', '使用日期': '上課日期' };

function doGet(e) {
  // 一鍵更新後的自動測試：程式讀得到、畫面產生得出來就回 OK（不含任何資料）
  if (e && e.parameter && e.parameter.health) {
    let ok = false;
    try { ok = HtmlService.createHtmlOutputFromFile('Index').getContent().length > 1000; } catch (err) { ok = false; }
    return ContentService.createTextOutput(ok ? 'ORDER_SITE_OK' : 'ORDER_SITE_FAIL');
  }
  // 🏫 即時教室看板：?board=1，不用登入（走廊螢幕、平板一直開著）；&view=week 這週總課表（第二台電視）
  // 📝 老師的待辦頁：?todo=1&k=…，不用登入（網址要保密；管理者可以在系統設定換新網址）
  if (e && e.parameter && e.parameter.todo) return todoPage_(e.parameter.k, e.parameter);
  if (e && e.parameter && e.parameter.live) return livePage_(e.parameter.k);   // 📡 即時狀態＋聊聊（管理者手機用，要有鑰匙）
  if (e && e.parameter && e.parameter.lights) return lightsPage_(e.parameter.k);
  if (e && e.parameter && e.parameter.nact) return ntfyActPage_(e.parameter);   // 🔔 Bark 通知點進來的按鈕頁   // 📱 平板警示燈：一件事一格
  if (e && e.parameter && e.parameter.board) return boardPage_(e.parameter.room, e.parameter.big === '1', e.parameter.tv === '1', e.parameter.led === '1', e.parameter.style, e.parameter.view, e.parameter.k, e.parameter.s);
  // 網頁沒有用到範本語法，直接送出（不經過範本處理，比較快）
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(SITE_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // 「加到主畫面」後像 App 一樣全螢幕打開（Apps Script 不允許設定主畫面名稱，加的時候可以自己改）
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes');
}

// =====================================================================
// 登入
// =====================================================================

function login(account, password) {
  account = clean_(account, 30);
  password = String(password == null ? '' : password);
  if (!account || !password) throw new Error('請輸入帳號和密碼。');

  const cache = CacheService.getScriptCache();
  const failKey = 'fail:' + account;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_LOGIN_FAILS) {
    throw new Error('密碼錯誤次數過多，請 ' + LOCK_MINUTES + ' 分鐘後再試。');
  }

  const accRows = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']).rows;
  let acc = accRows.find(function (r) { return String(r['帳號']).trim() === account; });
  if (!acc) {
    // 打字差一點也找得到：異體字（尙／尚）、空白、全形字
    const key = accountKey_(account);
    const same = accRows.filter(function (r) { return isTrue_(r['啟用']) && accountKey_(r['帳號']) === key; });
    if (same.length === 1) acc = same[0];
  }
  if (acc) account = String(acc['帳號']).trim();   // 之後一律用試算表上的寫法
  const ok = acc && isTrue_(acc['啟用']) && pwIs_(acc['密碼'], password);
  logLogin_(account, ok ? '成功' : '失敗');

  if (!ok) {
    cache.put(failKey, String(fails + 1), LOCK_MINUTES * 60);
    // 剛申請帳號、管理者還沒同意（密碼打對才說，免得被拿來猜名字）
    if (!(acc && isTrue_(acc['啟用'])) && accReqs_().some(function (x) { return accountKey_(x.n) === accountKey_(account) && pwIs_(x.p, password); })) throw new Error('你的帳號申請已經收到，還在等管理者同意。同意後就能用這個密碼登入。');
    throw new Error(acc && isTrue_(acc['啟用'])
      ? '密碼不正確（有分大小寫）。忘記密碼請找管理者重設。'
      : '找不到這個帳號，或帳號未啟用。帳號是你的名字，請確認有沒有打錯字或異體字（例如「尚／尙」「黃／黄」）。');
  }
  cache.remove(failKey);
  const token = Utilities.getUuid();
  cache.put('session:' + token, account, SESSION_HOURS * 3600);
  const mustChange = password === DEFAULT_PASSWORD;
  if (mustChange) cache.put('mustchange:' + token, '1', SESSION_HOURS * 3600);
  return { token: token, account: account, isAdmin: isAdmin_(account), mustChange: mustChange };
}

// 常見的異體字、簡體字 → 台灣常用寫法（只用來比對帳號，不會改試算表）
const NAME_VARIANTS_ = {
  '尙': '尚', '黄': '黃', '吴': '吳', '吕': '呂', '温': '溫', '峯': '峰', '啓': '啟', '眞': '真', '淸': '清', '靑': '青',
  '姸': '妍', '羣': '群', '綫': '線', '着': '著', '裏': '裡', '敎': '教', '衞': '衛', '册': '冊', '爲': '為', '恒': '恆',
  '晋': '晉', '凉': '涼', '叙': '敘', '庄': '莊', '甯': '寧', '邨': '村', '鄕': '鄉', '冲': '沖', '刘': '劉', '陈': '陳',
  '张': '張', '杨': '楊', '赵': '趙', '许': '許', '郑': '鄭', '谢': '謝', '叶': '葉', '苏': '蘇',
};
function accountKey_(name) {
  return String(name == null ? '' : name)
    .replace(/[\uFF01-\uFF5E]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })   // 全形英數 → 半形
    .replace(/[\s\u3000]+/g, '').toLowerCase()
    .replace(/./g, function (c) { return NAME_VARIANTS_[c] || c; });
}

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
/** 鑰匙放在指令碼屬性（make＝沒有就產生一把） */
function pwKey_(make) {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('PW_KEY') || '';
  if (!k && make) { k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); p.setProperty('PW_KEY', k); }
  return k;
}
function pwEncOn_() { return PropertiesService.getScriptProperties().getProperty('PW_ENC') === '1'; }
/** 密碼 → 要寫進試算表的字（還沒打開加密就原樣） */
function pwEnc_(plain, force) {
  plain = String(plain);
  if (!force && !pwEncOn_()) return plain;
  const key = pwKey_(true), nonce = Utilities.getUuid().replace(/-/g, '').slice(0, 16), b = [];
  encodeURIComponent(plain).replace(/%([0-9A-F]{2})|[^%]/g, function (m, h) { b.push(h ? parseInt(h, 16) : m.charCodeAt(0)); return ''; });
  if (b.length > 200) throw new Error('密碼太長。');
  b.unshift(b.length);
  while (b.length % 32) b.push(0);   // 補滿，看不出密碼有幾個字
  const ct = pwHex_(pwXor_(key, nonce, b));
  return PW_MARK_ + nonce + ':' + ct + ':' + pwHex_(pwBlock_(key, 'mac|' + nonce + '|' + ct)).slice(0, 32);
}
/** 管理者：密碼加密的狀態 */
function adminGetPwState(token) {
  auth_(token, true);
  const p = PropertiesService.getScriptProperties(), out = { on: pwEncOn_(), ready: !p.getProperty('RECEIVE_URL') || p.getProperty('RECEIVE_PW') === '1', plain: 0, bad: [] };
  readTable_(SHEET.accounts, ['帳號', '密碼']).rows.forEach(function (r) {
    const s = String(r['密碼'] == null ? '' : r['密碼']).trim(); if (!s || !String(r['帳號']).trim()) return;
    if (s.indexOf(PW_MARK_) !== 0) out.plain++; else if (pwDec_(s) === null) out.bad.push(String(r['帳號']).trim());
  });
  return out;
}
/** 管理者：把全部密碼加密（on）／改回看得懂的字（off）。要打自己的密碼 */
function adminSetPwEnc(token, on, myPassword) {
  const me = auth_(token, true), p = PropertiesService.getScriptProperties();
  on = on === true;
  if (on && p.getProperty('RECEIVE_URL') && p.getProperty('RECEIVE_PW') !== '1') throw new Error('請先按「⟳ 更新程式」裡的「⟳ 更新進貨驗收」，不然驗收網會登不進去。更新好再按一次加密。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  let n = 0, bad = 0;
  try {
    const t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
    const mine = t.rows.find(function (x) { return String(x['帳號']).trim() === me; });
    if (!mine || !pwIs_(mine['密碼'], myPassword)) { logError_(me, '密碼加密', '操作紀錄', '密碼打錯，沒有改', '系統設定'); throw new Error('你的密碼不正確，沒有改。'); }
    const jobs = [];
    t.rows.forEach(function (r) {
      const raw = String(r['密碼'] == null ? '' : r['密碼']), isEnc = raw.trim().indexOf(PW_MARK_) === 0;
      if (!raw || !String(r['帳號']).trim() || isEnc === on) return;
      const plain = pwDec_(raw);
      if (plain === null) { bad++; return; }
      const next = on ? pwEnc_(plain, true) : plain;
      if (pwDec_(next) !== plain) throw new Error('加密後讀回來不一樣，全部都沒有改。');   // 先全部算好、對過，才開始寫
      jobs.push([r._row, next]);
    });
    if (on) p.setProperty('PW_ENC', '1');
    // 連在一起的列一次寫完
    for (let i = 0; i < jobs.length;) {
      let j = i + 1; while (j < jobs.length && jobs[j][0] === jobs[j - 1][0] + 1) j++;
      wrSet_(t.sheet.getRange(jobs[i][0], t.cols['密碼'], j - i, 1), jobs.slice(i, j).map(function (x) { return [x[1]]; }), '@');
      i = j;
    }
    n = jobs.length;
    SpreadsheetApp.flush();
    if (!on) p.deleteProperty('PW_ENC');
  } finally { lock.releaseLock(); }
  logError_(me, '密碼加密', '操作紀錄', (on ? '加密了 ' : '改回不加密 ') + n + ' 個帳號的密碼', '系統設定');
  const out = adminGetPwState(token); out.n = n; return out;
}
/** 要換上的程式看不懂加密的密碼：擋下來，不然大家都登不進去 */
function pwGuard_(src) {
  if (pwEncOn_() && !/function pwDec_\s*\(/.test(String(src || ''))) throw new Error('這一版的程式看不懂加密的密碼，換上去大家會登不進去。請先到「系統設定 → 老師帳號」按「改回不加密」。');
}

/**
 * 老師自己改密碼。
 * 規則：至少 MIN_PASSWORD_LENGTH 碼、不能跟舊密碼一樣、不能是預設密碼。
 */
function changePassword(token, oldPassword, newPassword) {
  const account = auth_(token, false, true, true);
  if (CUR_STUDENT_) throw new Error('校隊學生用 LINE 登入的不能改組別帳號的密碼，請找管理者。');
  oldPassword = String(oldPassword == null ? '' : oldPassword);
  newPassword = String(newPassword == null ? '' : newPassword);
  if (/\s/.test(newPassword)) throw new Error('新密碼不能有空白。');
  if (newPassword.length < MIN_PASSWORD_LENGTH) throw new Error('新密碼至少要 ' + MIN_PASSWORD_LENGTH + ' 碼。');
  if (newPassword.length > 30) throw new Error('新密碼最多 30 碼。');
  if (newPassword === DEFAULT_PASSWORD) throw new Error('新密碼不能是預設密碼 ' + DEFAULT_PASSWORD + '。');
  if (newPassword === oldPassword) throw new Error('新密碼不能跟目前的密碼一樣。');

  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
    const r = t.rows.find(function (x) { return String(x['帳號']).trim() === account; });
    if (!r || !isTrue_(r['啟用'])) throw new Error('找不到你的帳號，請聯絡管理者。');
    const viaReset = !!CacheService.getScriptCache().get('pwresettok:' + token);   // LINE「忘記密碼」連結登入的：不用舊密碼
    if (!viaReset && !pwIs_(r['密碼'], oldPassword)) throw new Error('目前的密碼不正確。');
    if (viaReset && pwIs_(r['密碼'], newPassword)) throw new Error('新密碼不能跟原本的密碼一樣。');
    // 純文字格式，避免「0123」被試算表變成數字 123
    wrSet_(t.sheet.getRange(r._row, t.cols['密碼']), [[pwEnc_(newPassword)]], '@');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const wasReset = !!CacheService.getScriptCache().get('pwresettok:' + token);
  CacheService.getScriptCache().remove('mustchange:' + token);
  CacheService.getScriptCache().remove('pwresettok:' + token);
  logLogin_(account, wasReset ? '改密碼（LINE 忘記密碼）' : '改密碼');
  return true;
}

/** 登入並一次載入網站資料（少一次來回，登入比較快）。 */
function loginAndLoad(account, password) { return prof_('loginAndLoad', function () { return loginAndLoad0_(account, password); }); }
function loginAndLoad0_(account, password) {
  const t0 = Date.now(), res = login(account, password);
  profStep_('檢查帳號密碼（全部）', Date.now() - t0);
  if (!res.mustChange) res.data = getBootstrap(res.token);   // 要先改密碼的，改完才載入資料
  return res;
}

/**
 * LINE 管理者選單的「補訂貨」「訂貨系統」：官方帳號回一個一次性的登入連結（10 分鐘內、只能用一次），
 * 打開就直接登入，不用打帳號密碼。連結只會傳給綁定 LINE 的管理者。
 */
const LINE_LOGIN_MINUTES = 10;
function lineLoginLink_(account, page) {
  const code = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  CacheService.getScriptCache().put('llink:' + code, account, LINE_LOGIN_MINUTES * 60);
  const u = lineUrl_(page || '');
  return u ? u + '&lt=' + code : '';
}
/** 驗收系統的一次性登入碼：兩個網站是不同的程式，透過試算表「LINE登入碼」分頁交給驗收系統（10 分鐘、用一次） */
function rcvLoginCode_(account) {
  const code = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const sh = ensureSheet_('LINE登入碼', ['碼', '帳號', '系統', '期限']);
    const t = readTable_('LINE登入碼', ['碼', '期限']), now = Date.now();
    const old = t.rows.filter(function (r) { return !(r['期限'] instanceof Date) || r['期限'].getTime() < now; }).map(function (r) { return r._row; });
    if (old.length) deleteRows_(sh, old);   // 過期的順便清掉
    appendRows_('LINE登入碼', [{ '碼': code, '帳號': account, '系統': '驗收', '期限': new Date(now + LINE_LOGIN_MINUTES * 60000) }]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return code;
}
function loginByLink(code) {
  code = String(code || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 64);
  const cache = CacheService.getScriptCache(), account = code ? cache.get('llink:' + code) : null;
  if (!account) throw new Error('這個登入連結已經過期或用過了，請在 LINE 再按一次，或用帳號密碼登入。');
  cache.remove('llink:' + code);
  if (!isAdmin_(account)) throw new Error('只有管理者可以用 LINE 連結登入。');
  const token = Utilities.getUuid();
  cache.put('session:' + token, account, SESSION_HOURS * 3600);
  try { logLogin_(account, '成功（LINE 連結）'); } catch (e) {}
  return { token: token, account: account, isAdmin: true, mustChange: false, data: getBootstrap(token) };
}

function logout(token) {
  CacheService.getScriptCache().remove('session:' + token);
  return true;
}

function logLogin_(account, result) {
  // ⚡ 只跟 Google 來回一次（appendRow）；欄位順序記在暫存 6 小時。以前 appendRows_ 要讀標題、最後一列、設格式…來回好幾次
  try {
    const t0 = Date.now(), c = CacheService.getScriptCache(), sh = sheet_(SHEET.logins);
    let hd = null; try { hd = JSON.parse(c.get('loginHdr') || 'null'); } catch (e) {}
    if (!hd) { hd = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (h) { return String(h).trim(); }); c.put('loginHdr', JSON.stringify(hd), 21600); }
    const v = { '登入時間': Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd HH:mm:ss'), '帳號': account, '結果': result };
    if (hd.indexOf('登入時間') < 0 || hd.indexOf('帳號') < 0) { c.remove('loginHdr'); throw new Error('登入資訊標題不對'); }
    wrAppendRow_(sh, hd.map(function (h) { return v[h] !== undefined ? v[h] : ''; }));
    profStep_('寫登入紀錄', Date.now() - t0);
  } catch (e) {
    console.error('登入紀錄寫入失敗：' + e.message);
  }
}

/** 檢查登入狀態，回傳帳號名稱。 */
/** 是不是管理者：內建的「管理者」帳號，或「帳號設定」裡「管理者」欄打勾、而且啟用的老師 */
function isAdmin_(account) {
  if (!account) return false;
  if (ADMIN_ACCOUNTS.indexOf(account) >= 0) return true;
  return extraAdmins_().indexOf(account) >= 0;
}
function extraAdmins_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('extraAdmins');
  if (hit) return JSON.parse(hit);
  const t = readTable_(SHEET.accounts, ['帳號']);
  const list = t.cols['管理者'] === undefined ? [] : t.rows.filter(function (r) {
    return isTrue_(r['管理者']) && isTrue_(r['啟用']);
  }).map(function (r) { return String(r['帳號']).trim(); }).filter(Boolean);
  cache.put('extraAdmins', JSON.stringify(list), 300);
  return list;
}

/** 管理者：目前的管理者和可以設定的老師 */
function adminListAdmins(token) {
  return listAdmins_(auth_(token, true));
}
function listAdmins_(me) {
  const t = readTable_(SHEET.accounts, ['帳號', '啟用']);
  const teachers = t.rows.filter(function (r) { return isTrue_(r['啟用']); }).map(function (r) { return String(r['帳號']).trim(); })
    .filter(function (a) { return a && ADMIN_ACCOUNTS.indexOf(a) < 0 && crewAccounts_().indexOf(a) < 0; });
  return { builtin: ADMIN_ACCOUNTS.slice(), extra: extraAdmins_(), teachers: teachers, me: me };
}

/** 管理者：把某位老師設成管理者（on = true）或取消 */
function adminSetAdmin(token, account, on) {
  const me = auth_(token, true);
  account = clean_(account, 30);
  if (ADMIN_ACCOUNTS.indexOf(account) >= 0) throw new Error('「' + account + '」是內建的管理者，不能取消。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(sheet_(SHEET.accounts), ['管理者']);
    const t = readTable_(SHEET.accounts, ['帳號']);
    const r = t.rows.find(function (x) { return String(x['帳號']).trim() === account; });
    if (!r) throw new Error('「帳號設定」裡找不到「' + account + '」。');
    if (on && !isTrue_(r['啟用'])) throw new Error('「' + account + '」的帳號沒有啟用。');
    setCell_(t, r._row, '管理者', !!on);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  CacheService.getScriptCache().remove('extraAdmins');
  const out = listAdmins_(me);
  out.selfRemoved = !on && account === me;
  return out;
}

// 校隊學生用 LINE 連結登入組別共用帳號（中餐校隊…）時，這次請求是哪個學生（訂單、修改紀錄記名字）
var CUR_STUDENT_ = '';
function auth_(token, needAdmin, allowMustChange, allowCrew) {
  const cache = CacheService.getScriptCache();
  const account = token ? cache.get('session:' + token) : null;
  if (!account) throw new Error('SESSION_EXPIRED');
  CUR_STUDENT_ = cache.get('sessstu:' + token) || '';
  // 還在用預設密碼的，除了改密碼以外什麼都不能做
  if (!allowMustChange && cache.get('mustchange:' + token)) throw new Error('MUST_CHANGE_PASSWORD');
  if (needAdmin && !isAdmin_(account)) throw new Error('只有管理者可以使用這個功能。');
  // 校隊帳號只能登記放置位置、改密碼，不能訂貨、看訂單
  // 「可訂貨」打勾的校隊可以幫老師代訂（送出時一定要選代訂對象老師）
  if (!needAdmin && !allowCrew && !isAdmin_(account) && isCrew_(account) && !crewCanOrder_(account)) throw new Error('校隊帳號只能使用「放置登記」。');
  return account;
}

/** 校隊帳號：「帳號設定」的「校隊」欄打勾、而且啟用 */
function isCrew_(account) {
  return !!account && crewAccounts_().indexOf(account) >= 0;
}
function crewAccounts_() { return crewInfo_().all; }
/** 校隊帳號而且「可訂貨」打勾：可以登入訂貨網幫老師代訂 */
function crewCanOrder_(account) { return !!account && crewInfo_().order.indexOf(account) >= 0; }
function crewInfo_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('crewAccounts2');
  if (hit) return JSON.parse(hit);
  const t = readTable_(SHEET.accounts, ['帳號']);
  const rows = t.cols['校隊'] === undefined ? [] : t.rows.filter(function (r) { return isTrue_(r['校隊']) && isTrue_(r['啟用']) && String(r['帳號']).trim(); });
  const info = {
    all: rows.map(function (r) { return String(r['帳號']).trim(); }),
    order: rows.filter(function (r) { return isTrue_(r['可訂貨']); }).map(function (r) { return String(r['帳號']).trim(); })
  };
  cache.put('crewAccounts2', JSON.stringify(info), 300);
  return info;
}

// =====================================================================
// 老師：讀取資料、下單、查詢、取消
// =====================================================================

/** 登入後一次載入網站需要的資料。 */
// 打開網站時要讀的、不常變的資料（老師名單、單位、科別替換、廠商聯絡、放假日）：暫存 5 分鐘，
// 網站上改到這幾張分頁時自動清掉（appendRows_／setCell_／deleteRows_）；直接在試算表改的，最慢 5 分鐘後生效
const BOOT_CACHE_KEY = 'boot:static:v1';
const BOOT_SHEETS = ['帳號設定', '單位', '科別替換', '廠商聯絡', '放假日', '班級人數', '單位換算'];
function bootStatic_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(BOOT_CACHE_KEY);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  mirrorPrefetch_(BOOT_SHEETS);
  const u = unitLists_();
  const st = {
    teachers: readTable_(SHEET.accounts, ['帳號', '啟用']).rows
      .filter(function (r) { return isTrue_(r['啟用']); })
      .map(function (r) { return String(r['帳號']).trim(); })
      .filter(function (a) { return a && ADMIN_ACCOUNTS.indexOf(a) < 0 && crewAccounts_().indexOf(a) < 0; }),
    units: { order: u.order, recipe: u.recipe, pending: u.pending },
    deptSubs: readDeptSubs_(),
    missingSetup: missingSetup_(),
    vendorContacts: readVendorContacts_(),
    holidays: holidaysBetween_(addDays_(today_(), -7), addDays_(today_(), MAX_DAYS_AHEAD + 30)),
    prices: orderPrices_(),
    classSizes: readClassSizes_(),
    budget: readBudget_(),
    unitConv: readUnitConv_(),
    unitHist: itemUnitHist_(),
  };
  try { const j = JSON.stringify(st); if (j.length < 90000) cache.put(BOOT_CACHE_KEY, j, 1800); } catch (e) {}   // 30 分鐘；網站上改設定會馬上清掉，直接改試算表的按「清除暫存」
  return st;
}
/**
 * 單價表（進貨驗收網站記的）：{ 食材名稱: [{ v: 廠商, u: 單位, p: 單價, c: { q, u } 換算（1 個單位＝多少）, d: 更新日期 }] }
 * 老師訂貨時顯示單價和大約金額。同一家同一單位只留最新的。
 */
function orderPrices_() {
  const out = {};
  try {
    if (!ss_().getSheetByName('單價表')) return out;
    const seen = {};
    readTable_('單價表', ['廠商', '食材名稱', '單價']).rows.forEach(function (r) {
      const n = String(r['食材名稱']).trim(), v = String(r['廠商']).trim(), u = String(r['單位'] || '').trim(), p = Number(r['單價']);
      if (!n || !(p > 0)) return;
      const d = r['更新日期'] instanceof Date ? dateStr_(toDate_(r['更新日期'])) : String(r['更新日期'] || '').trim();
      const m = String(r['換算'] || '').trim().match(/^([\d.]+)\s*([^\d\s].*)$/);
      const x = { v: v, u: u, p: p, c: m && Number(m[1]) > 0 ? { q: Number(m[1]), u: m[2].trim() } : null, d: d };
      if (/^手動/.test(String(r['驗收編號'] || ''))) x.m = 1;   // 管理者在成本頁自己填的
      const k = v + '|' + n + '|' + u;
      if (seen[k] && seen[k].d >= d) return;
      if (seen[k]) out[n].splice(out[n].indexOf(seen[k]), 1);
      seen[k] = x;
      (out[n] = out[n] || []).push(x);
    });
  } catch (e) { console.error('orderPrices_ ' + e.message); }
  return out;
}

function bootDirty_(name) {
  tblCacheDrop_(name);
  mirrorDirty_(name);
  if (DATA_VER_SHEETS_.indexOf(String(name)) >= 0) dataBump_();
  if (BOOT_SHEETS.indexOf(String(name)) < 0) return;
  try { CacheService.getScriptCache().remove(BOOT_CACHE_KEY); } catch (e) {}
}

function getBootstrap(token) { return prof_('getBootstrap', function () { const r = getBootstrap0_(token); r.supa = supaPublic_(); return r; }); }
/** ⚡ 登入後網頁在背景另外叫這個，把這次登入登記到 Supabase（才讀得到快照）。以前包在登入裡，登入要多等 1～2 秒 */
function supaReg(token) { const a = auth_(token, false, true, true); const t0 = Date.now(); supaSess_(token, a); return Date.now() - t0; }
function getBootstrap0_(token) {
  fastReads_();
  const account = auth_(token, false, false, true);
  if (!isAdmin_(account) && isCrew_(account) && !crewCanOrder_(account)) return { account: account, isCrew: true, isAdmin: false, items: [], today: dateStr_(today_()), placeEnabled: placeEnabled_() };
  const items = cachedItems_();
  const vendors = [];
  items.forEach(function (it) { if (it.vendor && vendors.indexOf(it.vendor) < 0) vendors.push(it.vendor); });
  if (vendors.indexOf(CONSUM_VENDOR) < 0) vendors.push(CONSUM_VENDOR);
  vendors.sort();

  const st = bootStatic_();
  const teachers = st.teachers;

  const depts = DEPARTMENTS.slice();
  items.forEach(function (it) { if (it.dept !== '通用' && depts.indexOf(it.dept) < 0) depts.push(it.dept); });

  const isAdmin = isAdmin_(account);
  const now = new Date();
  return {
    account: account,
    isAdmin: isAdmin,
    crewOrder: !isAdmin && crewCanOrder_(account),
    student: (token && CacheService.getScriptCache().get('sessstu:' + token)) || '',
    isOwner: ADMIN_ACCOUNTS.indexOf(account) >= 0,
    menuSeason: isAdmin ? PropertiesService.getScriptProperties().getProperty('MENU_SEASON') : undefined,   // LINE 選單圖是哪個季節畫的（null＝還沒記過）
    accReq: isAdmin ? accReqs_().length : undefined,   // 🙋 幾位老師申請帳號在等同意
    boardUrl: webAppUrl_() ? webAppUrl_() + '?board=1' : '',   // 🏫 教室看板（不用登入）
    receiveUrl: isAdmin ? PropertiesService.getScriptProperties().getProperty('RECEIVE_URL') || '' : '',   // 🔍 找功能：驗收網的項目
    items: items,
    vendors: vendors,
    vendorSplit: VENDOR_SPLIT,
    selfVendor: SELF_VENDOR,
    bakingDepts: BAKING_DEPTS,
    teachers: teachers,
    departments: depts,
    minDate: dateStr_(isAdmin ? today_() : earliestClassDate_(now)),
    maxDate: dateStr_(addDays_(today_(), MAX_DAYS_AHEAD)),
    opens: isAdmin ? [] : myOpens_(account),   // 🔓 臨時開放
    lockRule: lockRuleText_(),
    deadline: nextDeadline_(now),
    statuses: ORDER_STATUSES,
    orderUnits: st.units.order,
    recipeUnits: st.units.recipe,
    pendingUnits: st.units.pending,
    unitMerge: unitMerge_(),
    deptSubs: st.deptSubs,
    missingSetup: isAdmin ? st.missingSetup : [],
    vendorContacts: isAdmin ? st.vendorContacts : {},
    holidays: st.holidays,
    prices: st.prices || {},
    placeEnabled: placeEnabled_(),
    classSizes: st.classSizes || {},
    budget: st.budget || [],
    unitConv: st.unitConv || {},
    unitHist: st.unitHist || {},
    notes: notesFor_(account),
  };
}

// ---- 單位換算（算料單成本用）：老師訂「把、支、包」，銷貨單是「斤」時，管理者填 1 把 ＝ 幾斤 ----
const UNIT_CONV_SHEET = '單位換算', UNIT_CONV_HEADERS = ['食材名稱', '單位', '等於', '換算單位', '更新時間', '更新人'];
/** { 食材名稱: [{ u: '把', q: 0.3, u2: '斤' }] }（1 u ＝ q u2） */
function readUnitConv_() {
  const out = {};
  if (!ss_().getSheetByName(UNIT_CONV_SHEET)) return out;
  readTable_(UNIT_CONV_SHEET, ['食材名稱', '單位', '等於', '換算單位']).rows.forEach(function (r) {
    const n = String(r['食材名稱']).trim(), u = String(r['單位']).trim(), q = Number(r['等於']), u2 = String(r['換算單位']).trim();
    if (n && u && u2 && q > 0) (out[n] = out[n] || []).push({ u: u, q: q, u2: u2 });
  });
  return out;
}
/**
 * 管理者：自己找到的單價直接填進單價表（例如廠商報價單、網路價格）。
 * 同一家同一樣同一單位只留一筆；price 空白＝刪掉手填的那筆（銷貨單記的不動）。
 * 之後那家廠商的銷貨單有這一樣，成本會自動改用銷貨單的單價。回傳最新的單價表（給畫面用）
 */
function adminSavePrice(token, vendor, name, unit, price, spec) {
  const admin = auth_(token, true);
  vendor = clean_(vendor, 30); name = clean_(name, 40); unit = clean_(unit, 10);
  // 規格（選填）：一個單位有多少，例如「1000 g」「25 包」，算成本時用來換老師訂的單位
  spec = String(spec == null ? '' : spec).replace(/\s+/g, ' ').trim().slice(0, 20);
  if (spec && !/^[\d.]+\s*[^\d\s.]+/.test(spec)) throw new Error('規格請寫「數字＋單位」，例如 1000 g、25 包。');
  if (spec) spec = spec.replace(/^([\d.]+)\s*/, '$1 ');
  if (!vendor || !name || !unit) throw new Error('資料不完整（廠商、品名、單位都要有）。');
  const raw = String(price == null ? '' : price).replace(/[,，$＄\s]/g, ''), p = Number(raw);
  if (raw !== '' && !(p > 0 && p < 1000000)) throw new Error('單價請填大於 0 的數字。');
  const H = ['廠商', '食材名稱', '單位', '單價', '銷貨單品名', '更新日期', '驗收編號', '貨品編號', '換算'];
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_('單價表', H);
    const t = readTable_('單價表', ['廠商', '食材名稱', '單價']);
    const same = t.rows.filter(function (r) { return String(r['廠商']).trim() === vendor && String(r['食材名稱']).trim() === name && String(r['單位'] || '').trim() === unit; });
    const tag = '手動（' + admin + '）', today = dateStr_(new Date());
    if (raw === '') {
      const del = same.filter(function (r) { return /^手動/.test(String(r['驗收編號'] || '')); }).map(function (r) { return r._row; });
      if (del.length) deleteRows_(sh, del);
    } else if (same.length) {
      const r = same[same.length - 1];
      setCell_(t, r._row, '單價', p); setCell_(t, r._row, '更新日期', today); setCell_(t, r._row, '驗收編號', tag);
      if (spec && t.cols['換算']) setCell_(t, r._row, '換算', spec);
    } else appendRows_('單價表', [{ '廠商': vendor, '食材名稱': name, '單位': unit, '單價': p, '更新日期': today, '驗收編號': tag, '換算': spec }]);
    SpreadsheetApp.flush();
    try { CacheService.getScriptCache().remove(BOOT_CACHE_KEY); } catch (e) {}
  } finally {
    lock.releaseLock();
  }
  return orderPrices_();
}

/** 管理者：存一筆換算（q 空白＝刪掉）。回傳全部換算 */
function adminSaveUnitConv(token, name, unit, q, unit2) {
  const admin = auth_(token, true);
  name = clean_(name, 40); unit = clean_(unit, 10); unit2 = clean_(unit2, 10);
  if (!name || !unit || !unit2) throw new Error('資料不完整。');
  const raw = String(q == null ? '' : q).trim(), n = Number(raw);
  if (raw !== '' && !(n > 0 && n < 100000)) throw new Error('請填大於 0 的數字。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(UNIT_CONV_SHEET, UNIT_CONV_HEADERS);
    const t = readTable_(UNIT_CONV_SHEET, ['食材名稱', '單位']);
    // 同一樣、同一個單位的重量換算只留一筆（改成「1 袋＝22 公斤」時，舊的「1 袋＝22 g」要一起刪掉，不然會用到舊的）
    const isW = function (u) { return !!UNIT_G_[String(u || '').trim()]; };
    const old = t.rows.filter(function (r) { const u2 = String(r['換算單位'] || '').trim(); return String(r['食材名稱']).trim() === name && String(r['單位']).trim() === unit && (u2 === unit2 || (isW(u2) && isW(unit2))); }).map(function (r) { return r._row; });
    if (old.length) deleteRows_(sh, old);
    if (raw !== '') appendRows_(UNIT_CONV_SHEET, [{ '食材名稱': name, '單位': unit, '等於': n, '換算單位': unit2, '更新時間': new Date(), '更新人': admin }], { '更新時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
    bootDirty_(UNIT_CONV_SHEET);
  } finally {
    lock.releaseLock();
  }
  return readUnitConv_();
}

/** 管理者：一次存好幾筆單位換算 list: [{ name, unit, q, unit2 }] */
function adminSaveUnitConvs(token, list) {
  const admin = auth_(token, true);
  list = (list || []).map(function (x) { return { n: clean_(x && x.name, 40), u: clean_(x && x.unit, 10), q: Number(x && x.q), u2: clean_(x && x.unit2, 10) }; })
    .filter(function (x) { return x.n && x.u && x.u2 && x.q > 0 && x.q < 100000; });
  if (!list.length) throw new Error('沒有要存的換算（數字要大於 0）。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(UNIT_CONV_SHEET, UNIT_CONV_HEADERS);
    const t = readTable_(UNIT_CONV_SHEET, ['食材名稱', '單位']);
    const wk = function (u2) { return UNIT_G_[u2] ? '#w' : u2; };   // 重量單位當同一種：新的「＝22 公斤」會蓋掉舊的「＝22 g」
    const want = {}; list.forEach(function (x) { want[x.n + '|' + x.u + '|' + wk(x.u2)] = true; });
    const old = t.rows.filter(function (r) { return want[String(r['食材名稱']).trim() + '|' + String(r['單位']).trim() + '|' + wk(String(r['換算單位'] || '').trim())]; }).map(function (r) { return r._row; });
    if (old.length) deleteRows_(sh, old);
    const now = new Date();
    appendRows_(UNIT_CONV_SHEET, list.map(function (x) { return { '食材名稱': x.n, '單位': x.u, '等於': x.q, '換算單位': x.u2, '更新時間': now, '更新人': admin }; }), { '更新時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
    bootDirty_(UNIT_CONV_SHEET);
  } finally {
    lock.releaseLock();
  }
  return readUnitConv_();
}

// ---- 班級人數：管理者設定，老師在我的課、訂貨頁、料單看得到（不能改） ----
const CLASS_SIZE_SHEET = '班級人數', CLASS_SIZE_HEADERS = ['班級', '人數', '備註', '更新時間', '更新人', '隱藏', '課程'];   // 隱藏：管理者刪掉的班級；課程：選修課同一班不同課程人數不同（空白＝整班）

function classSizeKey_(cls, course) { return String(cls || '').replace(/\s+/g, '') + '|' + String(course || '').trim(); }

/** { 班級: 人數 }；選修課另外放在 courseSizes：{ 「314/316|創意饅頭製作」: 36 } */
// ---- 材料費預算（材料費試算匯入）：每班每門課每次上課可用的食材錢；老師訂貨時顯示、超過提醒，週報表比對 ----
const BUDGET_SHEET = '材料費預算';
/** [[班級, 課程, 授課老師, 人數, 每人每次食材, 每次可用食材, 上課期間, 學期], …] */
function readBudget_() {
  if (!ss_().getSheetByName(BUDGET_SHEET)) return [];
  return readTable_(BUDGET_SHEET, ['班級', '課程']).rows.map(function (r) {
    return [String(r['班級']).trim(), String(r['課程']).trim(), String(r['授課老師'] || '').trim(), Number(r['人數']) || 0,
      Number(r['每人每次食材(元)']) || 0, Number(r['每次可用食材(元)']) || 0, String(r['上課期間'] || '').trim(), String(r['學期'] || '').trim(),
      (String(r['備註'] || '').match(/含原(\d{3})/) || [])[1] || ''];   // 最後一格：併進來的班（208 含原207）
  }).filter(function (x) { return x[0] && x[5] > 0; });
}

function readClassSizes_() {
  const out = {}, course = {};
  if (ss_().getSheetByName(CLASS_SIZE_SHEET)) readTable_(CLASS_SIZE_SHEET, ['班級', '人數']).rows.forEach(function (r) {
    const c = String(r['班級']).trim(), n = Number(r['人數']), co = String(r['課程'] || '').trim();
    if (!c || !(n > 0)) return;
    if (co) course[classSizeKey_(c, co)] = n; else out[c] = n;
  });
  out.__course = course;
  return out;
}

/**
 * 管理者：班級人數清單＋課表、國技排班、最近訂單裡出現過、還沒設定的班級。
 * 課表上同一個班有好幾門課（選修，例如 314/316 有創意饅頭製作、巧克力製作…）：每門課各列一行。
 */
function adminGetClassSizes(token) {
  auth_(token, true);
  const rows = {}, hidden = {};
  const put = function (c, co, size, note) { const k = classSizeKey_(c, co); if (!rows[k]) rows[k] = { className: c, course: co || '', size: '', note: '' }; if (size !== undefined) { rows[k].size = size; rows[k].note = note || ''; } };
  if (ss_().getSheetByName(CLASS_SIZE_SHEET)) readTable_(CLASS_SIZE_SHEET, ['班級', '人數']).rows.forEach(function (r) {
    const c = String(r['班級']).trim(), co = String(r['課程'] || '').trim(); if (!c) return;
    if (isTrue_(r['隱藏'])) { hidden[classSizeKey_(c, co)] = true; return; }
    put(c, co, Number(r['人數']) || '', String(r['備註'] || ''));
  });
  const add = function (v) { String(v || '').split(/[\/、,，\s]+/).forEach(function (c) { c = c.trim(); if (c && c.length <= 12) put(c, ''); }); };
  const sched = readSchedule_(), byCls = {};
  sched.forEach(function (x) { add(x.className); const c = String(x.className || '').trim(); if (c && x.course) (byCls[c] = byCls[c] || {})[x.course] = true; });
  Object.keys(byCls).forEach(function (c) { const cs = Object.keys(byCls[c]); if (cs.length > 1) cs.forEach(function (co) { put(c, co); }); });   // 選修：同一班好幾門課
  readGuoji_().forEach(function (g) { add(g.className); });
  const from = addDays_(today_(), -60);
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) { const d = toDate_(r['使用日期']); if (d && d >= from) add(r['上課班級']); });
  Object.keys(hidden).forEach(function (k) { delete rows[k]; });
  return Object.keys(rows).map(function (k) { return rows[k]; });
}

/** 管理者：存班級人數。list = [{ className, course, size, note }]，人數空白＝不存；deleted = [{ className, course }]：刪掉（課表上有也不再列出來） */
function adminSaveClassSizes(token, list, deleted) {
  const admin = auth_(token, true);
  const rows = [], seen = {};
  (deleted || []).forEach(function (x) {
    if (typeof x === 'string') x = { className: x, course: '' };
    const c = clean_(x.className, 20), co = clean_(x.course, 40), k = classSizeKey_(c, co);
    if (c && !seen[k]) { seen[k] = true; rows.push({ '班級': c, '課程': co, '人數': '', '備註': '', '更新時間': new Date(), '更新人': admin, '隱藏': true }); }
  });
  (list || []).forEach(function (x) {
    const c = clean_(x.className, 20), co = clean_(x.course, 40), k = classSizeKey_(c, co), raw = String(x.size == null ? '' : x.size).trim();
    if (!c || seen[k]) return;
    if (raw === '') return;
    const n = Number(raw);
    if (!Number.isInteger(n) || n < 1 || n > 200) throw new Error('「' + c + (co ? ' ' + co : '') + '」的人數要是 1～200 的整數。');
    seen[k] = true;
    rows.push({ '班級': c, '課程': co, '人數': n, '備註': clean_(x.note, 50), '更新時間': new Date(), '更新人': admin });
  });
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(CLASS_SIZE_SHEET, CLASS_SIZE_HEADERS);
    ensureHeaders_(sh, CLASS_SIZE_HEADERS);
    const old = readTable_(CLASS_SIZE_SHEET, ['班級']).rows.map(function (r) { return r._row; });
    if (old.length) deleteRows_(sh, old);
    if (rows.length) appendRows_(CLASS_SIZE_SHEET, rows, { '班級': '@', '更新時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
    bootDirty_(CLASS_SIZE_SHEET);
  } finally {
    lock.releaseLock();
  }
  return { saved: rows.filter(function (r) { return !r['隱藏']; }).length, deleted: rows.filter(function (r) { return r['隱藏']; }).length };
}

/** 訂單是哪一門課（對課表：同老師、同一天、同時段），料單的選修人數用 */
function attachCourse_(list, teacher) {
  if (!list.length) return;
  const ds = list.map(function (o) { return o.useDate; }).filter(Boolean).sort();
  const from = parseDate_(ds[0]), to = parseDate_(ds[ds.length - 1]);
  if (!from || !to) return;
  const les = lessonsBetween_(from, to, teacher || null), by = {};
  les.forEach(function (x) { const k = x.teacher + '|' + x.date + '|' + x.session; if (!by[k]) by[k] = x.course; });
  list.forEach(function (o) { if (!o.course) o.course = by[(o.onBehalfOf || o.teacher) + '|' + o.useDate + '|' + sessionOf_(o.classTime)] || ''; });
}

// ---- 教學影片：放在雲端硬碟「訂貨系統教學影片」資料夾；檔名開頭「管理者」只有管理者看得到 ----
const HELP_FOLDER = '訂貨系統教學影片';

/** 教學影片清單（登入頁也可以看，不用 token；管理者多看管理者教學和分享狀態）。refresh：管理者重新讀資料夾 */
function getHelpVideos(token, refresh) {
  let admin = false;
  if (token) { try { admin = isAdmin_(auth_(token)); } catch (e) { admin = false; } }
  const cache = CacheService.getScriptCache();
  let list = admin && refresh ? null : JSON.parse(cache.get('helpVideos') || 'null');
  if (!list) {
    list = [];
    const it = DriveApp.getFoldersByName(HELP_FOLDER);
    if (it.hasNext()) {
      const files = it.next().getFiles();
      while (files.hasNext()) {
        const f = files.next();
        if (!/^video\//.test(f.getMimeType())) continue;
        let shared = true;
        try { shared = f.getSharingAccess() !== DriveApp.Access.PRIVATE; } catch (e) { /* 共用雲端硬碟 */ }
        list.push({ id: f.getId(), name: f.getName().replace(/\.[^.]+$/, ''), shared: shared });
      }
    }
    list.sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : 0; });
    cache.put('helpVideos', JSON.stringify(list), 600);
  }
  return {
    admin: admin, folder: HELP_FOLDER,
    videos: list.filter(function (v) { return admin || !/^管理者/.test(v.name); })
      .map(function (v) { return admin ? v : { id: v.id, name: v.name }; }),
  };
}

/** 廠商聯絡資料：{ 廠商: { fax, phone, person, note } } */
function readVendorContacts_() {
  const sh = ss_().getSheetByName(SHEET.contacts);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  readTable_(SHEET.contacts, ['廠商']).rows.forEach(function (r) {
    const v = String(r['廠商']).trim();
    if (v) out[v] = { fax: String(r['傳真'] || '').trim(), phone: String(r['電話'] || '').trim(), person: String(r['聯絡人'] || '').trim(), note: String(r['備註'] || '').trim(), email: String(r['電子郵件'] || '').trim() };
  });
  return out;
}

/**
 * ➕ 快速補訂貨（LINE 管理者選單打開的小網頁）：某一天送貨多叫一兩樣，加到那天那家廠商的叫貨單（類型「補庫存」，不算哪位老師）。
 * rows: [{ id, name, vendor, qty, unit, note }]。那天那家已經「確定叫貨」的，補的也直接是已確定（叫貨單看得到，要另外通知廠商）；
 * 還沒確定的存成草稿，跟著「② 訂貨單」一起確定。回傳每家廠商補了什麼、要不要打電話。
 */
function adminQuickPurchase(token, date, rows) {
  const admin = auth_(token, true);
  const d = parseDate_(date);
  if (!d) throw new Error('請選送貨日期。');
  if (d < addDays_(today_(), -1) || d > addDays_(today_(), 60)) throw new Error('送貨日期只能選今天起兩個月內。');
  if (d.getDay() === 0 || d.getDay() === 6) throw new Error('送貨日期是週末，廠商不送貨。');
  const ds = dateStr_(d);
  if (!Array.isArray(rows) || !rows.length) throw new Error('請至少填一樣。');
  if (rows.length > 30) throw new Error('一次最多 30 樣。');
  const items = {};
  readItems_().forEach(function (it) { items[it.id] = it; });
  const okVendors = orderVendors_().concat(Object.keys(VENDOR_SPLIT).reduce(function (a, k) { return a.concat([VENDOR_SPLIT[k].baking, VENDOR_SPLIT[k].other]); }, []));
  const list = rows.map(function (x, i) {
    const it = items[String(x && x.id || '').trim()];
    const name = it ? it.name : clean_(x && x.name, 40);
    if (!name) throw new Error('第 ' + (i + 1) + ' 行沒有選食材。');
    let vendor = clean_(x.vendor, 30) || (it ? it.vendor : '');
    if (VENDOR_SPLIT[vendor]) throw new Error('「' + name + '」要選跟哪一家叫（' + VENDOR_SPLIT[vendor].other + '／' + VENDOR_SPLIT[vendor].baking + '）。');
    if (!vendor || okVendors.indexOf(vendor) < 0) throw new Error('「' + name + '」的廠商不正確。');
    const qty = Number(x.qty);
    if (!(qty > 0 && qty <= 99999)) throw new Error('「' + name + '」的數量不正確。');
    const unit = clean_(x.unit, 10);
    if (!unit) throw new Error('「' + name + '」沒有填單位。');
    return { id: it ? it.id : '', name: name, vendor: vendor, qty: Math.round(qty * 100) / 100, unit: unit, note: clean_(x.note, 40), addItem: !it && !!x.addItem };
  });
  const vg = readVendorGroups_(), contacts = readVendorContacts_(), now = new Date(), out = {};
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.purchase, PURCHASE_HEADERS);
    // 食材總表沒有的：勾了「也加到食材總表」就新增（以後可以直接選）
    list.forEach(function (x) {
      if (!x.addItem) return;
      try { x.id = createItem_({ name: x.name, vendor: x.vendor, unit: x.unit }); x.added = true; } catch (e) { x.addErr = e.message; }
    });
    const have = {};
    readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (r) {
      if (purchaseDate_(r['送貨日期']) !== ds) return;
      const v = String(r['廠商'] || '').trim(), st = String(r['狀態'] || '').trim() === '草稿' ? '草稿' : '已確定';
      if (!have[v] || st === '已確定') have[v] = st;
    });
    const add = list.map(function (x) {
      const st = have[x.vendor] === '已確定' ? '已確定' : '草稿';
      const o = out[x.vendor] = out[x.vendor] || { vendor: x.vendor, status: st, phone: (contacts[x.vendor] || {}).phone || '', items: [] };
      o.items.push(x.name + ' ' + x.qty + ' ' + x.unit + (x.added ? '（已加到食材總表）' : x.addErr ? '（' + x.addErr + '）' : ''));
      return { '送貨日期': ds, '送貨組別': deliveryGroup_(x.vendor, d.getDay(), vg), '廠商': x.vendor, '訂單編號': '', '上課班級': '', '老師': '',
        '食材名稱': x.name, '食材ID': x.id, '需求量': '', '需求單位': '', '叫貨量': x.qty, '叫貨單位': x.unit, '類型': '補庫存',
        '備註': ('補訂貨' + (x.note ? '：' + x.note : '')).slice(0, 60), '狀態': st, '確定時間': now, '確認人': admin };
    });
    appendRows_(SHEET.purchase, add);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { date: ds, vendors: Object.keys(out).map(function (k) { return out[k]; }) };
}

/** 管理者儲存一家廠商的傳真、電話、聯絡人、備註，回傳全部廠商的聯絡資料 */
function adminSaveVendorContact(token, vendor, f) {
  auth_(token, true);
  const v = clean_(vendor, 40);
  if (!v) throw new Error('沒有廠商名稱。');
  f = f || {};
  const email = clean_(f.email, 200).replace(/\s+/g, '');
  if (email && !email.split(/[,;，；]/).every(function (x) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x); })) throw new Error('電子郵件格式不對（好幾個請用逗號隔開）。');
  const set = { '傳真': clean_(f.fax, 30), '電話': clean_(f.phone, 30), '聯絡人': clean_(f.person, 30), '備註': clean_(f.note, 100), '電子郵件': email.replace(/[;，；]/g, ',') };
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SHEET.contacts, CONTACT_HEADERS);
    ensureHeaders_(sh, CONTACT_HEADERS);
    sh.getRange('B:C').setNumberFormat('@');   // 電話號碼開頭的 0 不要被吃掉
    const t = readTable_(SHEET.contacts, ['廠商']);
    const r = t.rows.find(function (x) { return String(x['廠商']).trim() === v; });
    if (r) Object.keys(set).forEach(function (k) { setCell_(t, r._row, k, set[k]); });
    else { set['廠商'] = v; appendRows_(SHEET.contacts, [set]); }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return readVendorContacts_();
}

/** 檢查試算表是否已加上新功能需要的欄位和分頁，回傳缺少的項目（只給管理者看）。 */
function missingSetup_() {
  const out = [];
  Object.keys(OPTIONAL_COLUMNS).forEach(function (name) {
    let cols = {};
    try { cols = readHeaders_(name); } catch (e) { out.push('分頁「' + name + '」'); return; }
    OPTIONAL_COLUMNS[name].forEach(function (c) { if (cols[c] === undefined) out.push('「' + name + '」的「' + c + '」欄'); });
  });
  if (!ss_().getSheetByName(SHEET.templates)) out.push('「範本」分頁');
  if (!ss_().getSheetByName(SHEET.units)) out.push('「單位」分頁');
  return out;
}

function readHeaders_(name) {
  const sh = sheet_(name);
  const cols = {};
  sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].forEach(function (h, i) {
    const k = String(h).trim();
    if (k && cols[k] === undefined) cols[k] = i + 1;
  });
  return cols;
}

/** 食材清單（暫存在伺服器，避免每次登入都讀整張食材總表）。 */
function cachedItems_() {
  const cache = CacheService.getScriptCache();
  const meta = cache.get('items:n');
  if (meta) {
    const keys = [];
    for (let i = 0; i < Number(meta); i++) keys.push('items:' + i);
    const parts = cache.getAll(keys);
    if (keys.every(function (k) { return parts[k] != null; })) {
      try { return JSON.parse(keys.map(function (k) { return parts[k]; }).join('')); } catch (e) {}
    }
  }
  const items = readItems_();
  const json = JSON.stringify(items);
  const CHUNK = 90000;   // 每個暫存值上限 100KB
  const put = {};
  let n = 0;
  for (let i = 0; i < json.length; i += CHUNK) put['items:' + (n++)] = json.slice(i, i + CHUNK);
  put['items:n'] = String(n);
  try { cache.putAll(put, ITEMS_CACHE_MINUTES * 60); } catch (e) { console.error(e.message); }
  return items;
}

/** 管理者：全部食材（含停用的），停用／恢復用。回傳 [{ id, name, alias, vendor, dept, active, n }]（n＝最近 60 天被訂幾次） */
function adminItemsAll(token) {
  auth_(token, true);
  const since = addDays_(today_(), -60), cnt = {};
  readTable_(SHEET.orders, ['食材ID']).rows.forEach(function (r) {
    const d = r['使用日期'] instanceof Date ? toDate_(r['使用日期']) : parseDate_(String(r['使用日期'] || ''));
    if (d && d >= since) { const id = String(r['食材ID']).trim(); cnt[id] = (cnt[id] || 0) + 1; }
  });
  return readTable_(SHEET.items, ['食材ID', '食材名稱']).rows.filter(function (r) { return String(r['食材ID']).trim() && String(r['食材名稱']).trim(); }).map(function (r) {
    const id = String(r['食材ID']).trim();
    return { id: id, name: String(r['食材名稱']).trim(), alias: String(r['別名'] || '').trim(), vendor: String(r['廠商'] || '').trim(), dept: String(r['科別'] || '').trim(),
      active: r['啟用'] === undefined || isTrue_(r['啟用']), n: cnt[id] || 0 };
  });
}
/** 管理者：停用／恢復食材（ids 可以好幾個）。停用的老師搜不到、不能訂；舊訂單、成本不受影響 */
function adminSetItemsActive(token, ids, on) {
  auth_(token, true);
  ids = [].concat(ids || []).map(function (x) { return String(x || '').trim(); }).filter(Boolean).slice(0, 300);
  if (!ids.length) throw new Error('請選食材。');
  const lock = scriptLock_();
  lock.waitLock(30000);
  try {
    ensureHeaders_(sheet_(SHEET.items), ['啟用']);
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱']);
    let n = 0;
    t.rows.forEach(function (r) { if (ids.indexOf(String(r['食材ID']).trim()) >= 0) { setCell_(t, r._row, '啟用', !!on); n++; } });
    if (!n) throw new Error('找不到這些食材，請重新整理。');
    SpreadsheetApp.flush();
    clearItemsCache_();
  } finally {
    lock.releaseLock();
  }
  return adminItemsAll(token);
}
function clearItemsCache_() {
  CacheService.getScriptCache().remove('items:n');
}

/**
 * 每樣食材老師平常用什麼單位訂：{ 食材ID: { 單位: 次數 } }（訂單總表＋歷史訂單，取消的不算）。
 * 訂貨畫面用來提醒打錯單位（小黃瓜 3 片 → 平常是條）
 */
/**
 * 管理者：每樣食材的單位建議。照訂單（含歷史）用過的單位（同義的合併），挑最常用的 1～3 個：
 * 用過 2 次以上、而且佔這樣食材 10% 以上的；預設單位一定放進去。回傳 [{ id, name, vendor, current, hist: [[單位, 次數]], suggest }]
 */
function adminSuggestItemUnits(token, mode) {
  auth_(token, true);
  // mode＝'cost'（成本好算）：菜、肉、海鮮（A、B、D 開頭，銷貨單照斤算）只留重量單位＋已經有換算的個數單位，老師就不會再訂「顆、條」換不過去
  const conv = mode === 'cost' ? readUnitConv_() : null;
  const hist = {};
  [SHEET.orders, SHEET.history].forEach(function (name) {
    if (!ss_().getSheetByName(name)) return;
    readTable_(name, ['食材ID', '單位']).rows.forEach(function (r) {
      const id = String(r['食材ID'] || '').trim(), u = normUnit_(r['單位']);
      if (!id || !u || String(r['狀態'] || '').trim() === '已取消') return;
      const h = hist[id] = hist[id] || {};
      h[u] = (h[u] || 0) + 1;
    });
  });
  return readTable_(SHEET.items, ['食材ID', '食材名稱']).rows.filter(function (r) {
    return String(r['食材ID']).trim() && (r['啟用'] === undefined || isTrue_(r['啟用']));
  }).map(function (r) {
    const id = String(r['食材ID']).trim(), h = hist[id] || {}, total = Object.keys(h).reduce(function (t, u) { return t + h[u]; }, 0);
    const list = Object.keys(h).map(function (u) { return [u, h[u]]; }).sort(function (a, b) { return b[1] - a[1]; });
    const def = normUnit_(r['單位']);
    let sug = list.filter(function (x) { return x[1] >= 2 && x[1] >= total * 0.1; }).slice(0, 3).map(function (x) { return x[0]; });
    if (def && sug.indexOf(def) < 0) sug = [def].concat(sug).slice(0, 3);
    if (!sug.length && list.length) sug = [list[0][0]];
    const vend = String(r['廠商'] || '').trim();
    if (conv && /^[ABD]/.test(vend)) {
      const nm = String(r['食材名稱']).trim(), cv = conv[nm] || [];
      const hasConv = function (u) { return cv.some(function (c) { return normUnit_(c.u) === u && UNIT_G_[c.u2]; }); };
      let w = list.map(function (x) { return x[0]; }).filter(function (u) { return UNIT_G_[u] || hasConv(u); }).slice(0, 4);
      if (!w.some(function (u) { return UNIT_G_[u]; })) w = ['斤'].concat(w).slice(0, 4);   // 至少要有一個重量單位
      if (w.indexOf('g') < 0 && w.length < 4) w.push('g');
      sug = w;
    }
    return { id: id, name: String(r['食材名稱']).trim(), vendor: String(r['廠商'] || '').trim(), current: itemUnits_(r['可用單位']), hist: list, total: total, suggest: sug };
  }).sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name, 'zh-Hant'); });
}
/** 管理者：存「可用單位」changes: [{ id, units: '顆、斤' }]（空白＝不限制） */
function adminSetItemUnits(token, changes) {
  auth_(token, true);
  const ok = unitLists_().all, want = {};
  (changes || []).forEach(function (c) {
    const id = String(c && c.id || '').trim(); if (!id) return;
    const us = itemUnits_(c.units);
    us.forEach(function (u) { if (ok.indexOf(u) < 0) throw new Error('沒有「' + u + '」這個單位（先到單位管理新增）。'); });
    want[id] = us.join('、');
  });
  const lock = scriptLock_(); lock.waitLock(30000);
  let n = 0;
  try {
    ensureHeaders_(sheet_(SHEET.items), ['可用單位']);
    const t = readTable_(SHEET.items, ['食材ID', '可用單位']);
    const col = t.cols['可用單位'], range = t.sheet.getRange(2, col, Math.max(t.sheet.getLastRow() - 1, 1), 1), vals = range.getValues();
    t.rows.forEach(function (r) {
      const id = String(r['食材ID']).trim();
      if (!(id in want) || String(r['可用單位'] || '') === want[id]) return;
      vals[r._row - 2][0] = want[id]; n++;
    });
    if (n) { wrSet_(range, vals); clearItemsCache_(); }
  } finally { lock.releaseLock(); }
  return { saved: n };
}

function itemUnitHist_() {
  // 只是「大家常用哪個單位」的提示，要讀訂單總表＋歷史訂單（登入多 2 秒），所以另外暫存 6 小時
  const c = CacheService.getScriptCache();
  try { const hit = c.get('unitHist:v1'); if (hit) return JSON.parse(hit); } catch (e) {}
  const out = itemUnitHist0_();
  try { const j = JSON.stringify(out); if (j.length < 95000) c.put('unitHist:v1', j, 21600); } catch (e) {}
  return out;
}
function itemUnitHist0_() {
  const out = {};
  try {
    [SHEET.orders, SHEET.history].forEach(function (name) {
      if (!ss_().getSheetByName(name)) return;
      readTable_(name, ['食材ID', '單位']).rows.forEach(function (r) {
        const id = String(r['食材ID'] || '').trim(), u = String(r['單位'] || '').trim();
        if (!id || !u || String(r['狀態'] || '').trim() === '已取消') return;
        const h = out[id] = out[id] || {};
        h[u] = (h[u] || 0) + 1;
      });
    });
  } catch (e) { console.error('itemUnitHist_ ' + e.message); }
  return out;
}

function readItems_() {
  return readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']).rows
    .filter(function (r) {
      return String(r['食材ID']).trim() && (r['啟用'] === undefined || isTrue_(r['啟用']));
    })
    .map(function (r) {
      return {
        id: String(r['食材ID']).trim(),
        name: String(r['食材名稱']).trim(),
        alias: String(r['別名'] || '').trim(),
        vendor: String(r['廠商'] || '').trim(),
        dept: String(r['科別'] || '通用').trim() || '通用',
        unit: String(r['單位'] || '').trim(),
        units: itemUnits_(r['可用單位'] || consumUnit_(r)),
        group: String(r['適用組別'] || '全部').trim() || '全部',
        code: String(r['舊編號'] || '').trim(),
        prefer: String(r['建議改用'] || '').trim(),   // 學校統一用別樣（例如酥油→羅亞無鹽）：老師加入時提醒，一定要用要填原因
        // 這些科別／課程不用改（例如西餐、異國料理一定要用安佳無鹽奶油）：逗號分開，比對科別或課程名稱
        preferSkip: String(r['不用改的科別'] || '').split(/[,，、\s]+/).map(function (x) { return x.trim(); }).filter(Boolean),
      };
    });
}

/** 訂貨截止規則 { wd: 星期(1～5), h: 時, m: 分 }：系統設定存的，沒有就用預設 */
function lockRule_() {
  return memo_('lockRule', function () {
    try {
      const r = JSON.parse(PropertiesService.getScriptProperties().getProperty('LOCK_RULE') || 'null');
      if (r && r.wd >= 1 && r.wd <= 5 && r.h >= 0 && r.h <= 23 && r.m >= 0 && r.m <= 59) return { wd: r.wd, h: r.h, m: r.m };
    } catch (e) {}
    return { wd: LOCK_WEEKDAY, h: LOCK_HOUR, m: LOCK_MINUTE };
  });
}
function lockTime_() { const r = lockRule_(); return r.h + ':' + ('0' + r.m).slice(-2); }
// 截止那天整點產生訂貨單：12:00 截止就 12 點跑；12:30 截止就 13 點跑（不要在截止前就產生）
function vendorOrderHour_() { const r = lockRule_(); return r.m > 0 ? Math.min(23, r.h + 1) : r.h; }
// 訂貨提醒在截止前一個上課日（截止週一 → 週五，截止週三 → 週二）
function remindWeekday_() { const wd = lockRule_().wd; return wd === 1 ? 5 : wd - 1; }

function lockRuleText_() {
  return '每週' + WEEKDAY[lockRule_().wd] + ' ' + lockTime_() + ' 截止下週的訂單';
}

/** 管理者：設定訂貨截止時間（星期一～五、幾點幾分）；有啟用排程的話，訂貨單和提醒的排程跟著改 */
function adminSetLockRule(token, rule) {
  auth_(token, true);
  const wd = Number(rule && rule.wd), h = Number(rule && rule.h), m = Number(rule && rule.m);
  if (!(wd >= 1 && wd <= 5 && Math.floor(wd) === wd)) throw new Error('截止星期只能選星期一～星期五。');
  if (!(h >= 0 && h <= 23 && Math.floor(h) === h) || !(m >= 0 && m <= 59 && Math.floor(m) === m)) throw new Error('截止時間不正確。');
  const props = PropertiesService.getScriptProperties();
  if (wd === LOCK_WEEKDAY && h === LOCK_HOUR && m === LOCK_MINUTE) props.deleteProperty('LOCK_RULE');
  else props.setProperty('LOCK_RULE', JSON.stringify({ wd: wd, h: h, m: m }));
  memoClear_();
  const handlers = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  if (handlers.indexOf('autoVendorOrders') >= 0 || handlers.indexOf('remindTeachers') >= 0) setTriggers_(true);
  return automationStatus_();
}

/**
 * 送出訂單。
 * payload: {
 *   useDate: 'yyyy-MM-dd', dept, classTime, room, className, project, onBehalfOf,
 *   items: [{ id, qty, unit, note }],                       // 食材總表內的食材
 *   newItems: [{ name, vendor, qty, unit, note }]           // 找不到、需審核的食材
 * }
 */
/**
 * 送出前檢查重複：同一位老師（代訂就看被代訂的）、同一天、同一時段、同一班已經有沒取消的訂單。
 * list: [{ useDate, classTime, className, onBehalfOf }]，回傳 [{ orderNo, useDate, session, className, project, submitted }]
 */
function checkDuplicateOrders(token, list) {
  const account = auth_(token);
  const want = {};
  (list || []).slice(0, 20).forEach(function (x) {
    const who = clean_(x.onBehalfOf, 30) || account;
    want[[who, String(x.useDate || '').trim(), sessionOf_(x.classTime), String(x.className || '').trim()].join('|')] = true;
  });
  const out = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    if (String(r['狀態']).trim() === '已取消') return;
    const no = String(r['訂單編號']).trim();
    if (out[no]) return;
    const who = String(r['代訂對象老師'] || '').trim() || String(r['操作老師'] || '').trim();
    const d = toDate_(r['使用日期']), ses = sessionOf_(r['上課時間']), cls = String(r['上課班級'] || '').trim();
    if (!d || !want[[who, dateStr_(d), ses, cls].join('|')]) return;
    out[no] = { orderNo: no, useDate: dateStr_(d), session: ses, className: cls, project: String(r['實作項目'] || ''), submitted: fmtDateTime_(r['送出時間']) };
  });
  return Object.keys(out).map(function (k) { return out[k]; });
}

function submitOrder(token, payload) {
  const account = auth_(token);
  const o = validateOrder_(payload, account, isAdmin_(account));

  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    consumCheck_(o, '');
    const orderNo = nextOrderNo_();
    const res = writeOrder_(o, orderNo, new Date(), account, account, {});
    res.rounded = o.rounded;
    SpreadsheetApp.flush();
    res.line = lineSyncInfo_(account);   // 送出成功畫面：告訴老師可以在 LINE 查看這張料單
    if (!isAdmin_(account)) try { ntfyNewOrder_(o, res, account); } catch (e) { console.error('ntfy：' + e.message); }
    // 平板大字報：老師自己送的，還有管理者幫老師代訂的（老師欄寫「（管理者代訂）」）
    if (!isAdmin_(account) || o.onBehalfOf) try { subLog_(o, res, account, isAdmin_(account)); } catch (e) { console.error('新料單播報：' + e.message); }
    return res;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 老師修改自己還沒截止、還是「待處理」的訂單（整張重寫，訂單編號不變），並用 LINE 通知管理者。
 * payload 跟 submitOrder 一樣。
 */
function updateOrder(token, orderNo, payload) {
  const account = auth_(token);
  const isAdmin = isAdmin_(account);
  orderNo = String(orderNo || '').trim();
  const lock = scriptLock_();
  lock.waitLock(20000);
  let res, before;
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '狀態']);
    const rows = t.rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo; });
    if (!rows.length) throw new Error('找不到訂單 ' + orderNo + '，可能已被封存或刪除。');
    const r0 = rows[0];
    const operator = String(r0['操作老師'] || '').trim();
    const forWho = String(r0['代訂對象老師'] || '').trim();
    if (!isAdmin && operator !== account && forWho !== account) throw new Error('只能修改自己的訂單。');
    const active = rows.filter(function (r) { return String(r['狀態']).trim() !== '已取消'; });
    if (!active.length) throw new Error('這張訂單已取消，請重新訂一張。');
    if (active.some(function (r) { return String(r['狀態']).trim() !== '待處理'; })) {
      throw new Error('這張訂單已經在處理，無法修改，請聯絡管理者。');
    }
    if (!isAdmin && isLocked_(toDate_(r0['使用日期']), account)) throw new Error('這張訂單的上課週已過訂貨截止時間，無法修改，請聯絡管理者。');

    // 代訂對象老師自己改的時候，保留原本的操作老師和代訂對象
    const p = Object.assign({}, payload);
    p.keepStudent = String(r0['操作學生'] || '').trim();   // 校隊學生訂的單，管理者改了也保留是誰訂的
    if (operator !== account && !isAdmin) p.onBehalfOf = '';
    const o = validateOrder_(p, operator === account || isAdmin ? account : operator, isAdmin);
    o.keepStudent = p.keepStudent;
    if (operator !== account && !isAdmin) o.onBehalfOf = forWho;

    consumCheck_(o, orderNo);

    before = groupOrders_(rows, null)[0];
    const pendingNames = {};
    readTable_(SHEET.pending, ['食材名稱']).rows.forEach(function (x) {
      if (String(x['對應訂單編號'] || '').trim() === orderNo) pendingNames[String(x['食材名稱']).trim()] = true;
    });
    deleteRows_(t.sheet, rows.map(function (r) { return r._row; }));
    const submitted = r0['送出時間'] instanceof Date ? r0['送出時間'] : new Date();
    res = writeOrder_(o, orderNo, submitted, operator || account, account, pendingNames);
    res.rounded = o.rounded;
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  try {
    const changes = diffOrders_(before, orderOf_(orderNo));
    if (!changes.length) return Object.assign(res, { updated: true });
    const text = (before ? before.className + '「' + before.project + '」：' : '') + changes.join('、');
    logOrderEdit_(orderNo, account, changes);
    if (!isAdmin) try { actOrderEdit_(before, 'edit', changes); } catch (e) { console.error('動態：' + e.message); }
    // 不馬上傳 LINE（省則數），記下來寫進隔天的每日摘要
    const props = PropertiesService.getScriptProperties();
    const edits = JSON.parse(props.getProperty('ORDER_EDITS') || '[]');
    edits.push({ t: fmtDateTime_(new Date()), who: account, text: text, no: orderNo });
    props.setProperty('ORDER_EDITS', JSON.stringify(edits.slice(-50)));
  } catch (e) {
    console.error(e.message);
  }
  res.updated = true;
  return res;
}

// ---- 🧻 消耗品每週上限（全部科別一起算）----
/** 一個單位多少錢：款式價格不同的看備註開頭的款式（沒寫就用最貴的）；其他先看最近的銷貨單單價，沒有才用網站價。算不出來回 null */
function consumUnitPrice_(name, unit, note, catUnit, prices) {
  const web = CONSUM_PRICE[name] || '', u = vendUnit_(unit), sameU = !!catUnit && vendUnit_(catUnit) === u;
  if (web.indexOf('=') >= 0) {
    if (!sameU) return null;
    const vs = web.split(',').map(function (x) { const k = x.split('='); return { n: k[0], p: Number(k[1]) }; });
    const t = String(note || ''), hit = vs.find(function (x) { return t === x.n || t.indexOf(x.n + ' ') === 0; });
    return hit ? hit.p : Math.max.apply(null, vs.map(function (x) { return x.p; }));
  }
  const slip = ((prices || {})[name] || []).filter(function (x) { return (x.v === CONSUM_VENDOR || x.v === 'E烘焙乾貨') && vendUnit_(x.u) === u; })
    .sort(function (a, b) { return String(b.d).localeCompare(String(a.d)); })[0];
  if (slip) return slip.p;
  return web && sameU ? Number(web) : null;
}
/** 那一週（星期一～日）的消耗品：{ from, to, used 其他訂單的錢, none 沒有單價的項數, old exceptNo 那張原本的錢 } */
function consumWeek_(useDate, exceptNo) {
  const mon = addDays_(useDate, -((useDate.getDay() + 6) % 7)), a = dateStr_(mon), z = dateStr_(addDays_(mon, 6));
  const units = {}, prices = orderPrices_(), out = { from: a, to: dateStr_(addDays_(mon, 4)), used: 0, none: 0, old: 0 };
  readTable_(SHEET.items, ['食材ID', '食材名稱']).rows.forEach(function (r) { units[String(r['食材名稱']).trim()] = r['單位']; });
  const price = function (l) { return consumUnitPrice_(l.name, l.unit, l.note, units[l.name], prices); };
  readTable_(SHEET.orders, ['訂單編號', '使用日期', '廠商', '狀態']).rows.forEach(function (r) {
    if (String(r['廠商']).trim() !== CONSUM_VENDOR || String(r['狀態']).trim() === '已取消' || isTrue_(r['不叫貨'])) return;
    const d = toDate_(r['使用日期']), ds = d ? dateStr_(d) : '';
    if (!ds || ds < a || ds > z) return;
    const p = price({ name: String(r['食材名稱']).trim(), unit: r['單位'], note: String(r['備註'] || '').trim() }), mine = !!exceptNo && String(r['訂單編號']).trim() === exceptNo;
    if (p === null) { if (!mine) out.none++; return; }
    out[mine ? 'old' : 'used'] += p * (Number(r['數量']) || 0);
  });
  out.price = price;
  return out;
}
/** 送出、修改訂單前：這張加上那一週其他訂單超過上限就擋下來（修改時，錢沒有變多就放行） */
function consumCheck_(o, exceptNo) {
  const ls = o.lines.filter(function (l) { return l.vendor === CONSUM_VENDOR && !l.noOrder; });
  if (!ls.length) return;
  const w = consumWeek_(o.useDate, exceptNo);
  const mine = ls.reduce(function (s, l) { return s + (w.price(l) || 0) * l.qty; }, 0), all = w.used + mine;
  if (!mine || all <= CONSUM_WEEK_MAX + 0.001 || (exceptNo && mine <= w.old)) return;
  const m = function (n) { return '$' + Math.ceil(n); }, md = function (s) { return s.slice(5).split('-').map(Number).join('/'); };
  throw new Error('消耗品每週全部科別加起來最多 $' + CONSUM_WEEK_MAX + '。' + md(w.from) + '～' + md(w.to) + ' 其他訂單約 ' + m(w.used) + '，這張約 ' + m(mine) + '，超過 ' + m(all - CONSUM_WEEK_MAX) + '。請把消耗品減少一點再送出。');
}
/** 網頁：這一週消耗品已經訂多少（只有金額，不給老師看是誰訂的） */
function getConsumWeek(token, date, orderNo) {
  auth_(token);
  const d = parseDate_(date); if (!d) throw new Error('請選擇上課日期。');
  const w = consumWeek_(d, String(orderNo || '').trim());
  return { max: CONSUM_WEEK_MAX, from: w.from, to: w.to, used: w.used, none: w.none };
}

/** 寫入一張訂單的各列（新訂單和修改共用）。skipPending：已經在待審核清單裡的新食材名稱。 */
function writeOrder_(o, orderNo, submittedAt, operator, account, skipPending) {
  const now = new Date();
  registerUnits_(o.newUnits, account);
  const base = {
    '訂單編號': orderNo,
    '送出時間': submittedAt,
    '使用日期': o.useDate,
    '星期': '星期' + WEEKDAY[o.useDate.getDay()],
    '操作老師': operator,
    '代訂對象老師': o.onBehalfOf,
    '科別': o.dept,
    '上課時間': o.classTime,
    '上課教室': o.room,
    '上課班級': o.className,
    '實作項目': o.project,
    '組數': o.groups || '',
    '狀態': '待處理',
  };
  const student = CUR_STUDENT_ || o.keepStudent || '';
  if (student) { ensureHeaders_(sheet_(SHEET.orders), ['操作學生']); base['操作學生'] = student; }
  const rows = o.lines.map(function (l) {
    return Object.assign({}, base, {
      '食材ID': l.id, '食材名稱': l.name, '廠商': l.vendor, '送貨組別': l.group,
      '數量': l.qty, '單位': l.unit, '備註': l.note,
      '不叫貨': l.noOrder ? true : '', '段落': l.section || '',
    });
  });
  appendRows_(SHEET.orders, rows, { '送出時間': 'yyyy/mm/dd hh:mm:ss', '使用日期': 'yyyy-mm-dd' });

  const newOnes = o.lines.filter(function (l) { return l.id === PENDING_ID; });
  const pending = newOnes.filter(function (l) { return !skipPending[l.name]; }).map(function (l) {
    return {
      '新增時間': now, '提交老師': account, '食材名稱': l.name, '廠商': l.catVendor || l.vendor,
      '單位': l.unit, '對應訂單編號': orderNo, '審核狀態': '待審核',
    };
  });
  if (pending.length) appendRows_(SHEET.pending, pending, { '新增時間': 'yyyy/mm/dd hh:mm:ss' });
  const tools = o.lines.filter(function (l) { return l.id === TOOL_ID; }).length;
  return { orderNo: orderNo, useDate: dateStr_(o.useDate), count: o.lines.length - tools, tools: tools, pending: newOnes.length, learned: o.learned || [] };
}

function validateOrder_(p, account, isAdmin) {
  if (!p || typeof p !== 'object') throw new Error('訂單資料不完整。');
  const useDate = parseDate_(p.useDate);
  if (!useDate) throw new Error('請選擇上課日期。');
  const min = isAdmin ? today_() : earliestClassDate_(new Date());
  const max = addDays_(today_(), MAX_DAYS_AHEAD);
  const opened = !isAdmin && useDate < min ? openFor_(account, useDate) : null;   // 🔓 管理者臨時開放
  if (useDate < min && !opened) {
    throw new Error(isAdmin ? '上課日期不能早於今天。'
      : '已過訂貨截止（' + lockRuleText_() + '），目前最早只能訂 ' + dateStr_(min) + ' 的課。');
  }
  if (useDate > max) throw new Error('上課日期最晚只能選 ' + dateStr_(max) + '（30 天內）。');
  const dow = useDate.getDay();
  if (dow === 0 || dow === 6) throw new Error('上課日期是週末，廠商不送貨，請改選平日。');

  const dept = clean_(p.dept, 20);
  const classTime = clean_(p.classTime, 12);
  const className = normClassList_(clean_(p.className, 30));
  const project = clean_(p.project, 60);
  if (!dept) throw new Error('請選擇科別。');
  if (!CLASS_TIME_PATTERN.test(classTime)) throw new Error('請選擇上課時間（上午／下午／夜間）。');
  if (!className) throw new Error('請填寫上課班級。');
  if (!project) throw new Error('請填寫實作項目。');
  let groups = '';
  if (p.groups !== '' && p.groups !== null && p.groups !== undefined) {
    groups = Number(p.groups);
    if (!Number.isInteger(groups) || groups < 1 || groups > MAX_GROUPS) throw new Error('組數需為 1 到 ' + MAX_GROUPS + ' 的整數。');
  }

  let onBehalfOf = clean_(p.onBehalfOf, 30);
  if (onBehalfOf === account) onBehalfOf = '';
  // 🔀 那天停課的課擋下來；換教室的自動改成新教室
  const room = classMoveCheck_({ useDate: useDate, classTime: classTime, className: className, room: clean_(p.room, 30) }, onBehalfOf || account, isAdmin);
  if (!isAdmin_(account) && isCrew_(account)) {
    if (!onBehalfOf) throw new Error('校隊是幫老師代訂，請在「代訂對象老師」選是哪位老師的課。');
    if (isCrew_(onBehalfOf)) throw new Error('代訂對象要選老師，不能選校隊帳號。');
  }
  if (onBehalfOf) {
    const valid = readTable_(SHEET.accounts, ['帳號', '啟用']).rows.some(function (r) {
      return String(r['帳號']).trim() === onBehalfOf && isTrue_(r['啟用']);
    });
    if (!valid) throw new Error('代訂對象「' + onBehalfOf + '」不在帳號名單中。');
  }

  const catalog = {};
  readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']).rows.forEach(function (r) {
    const id = String(r['食材ID']).trim();
    if (id && (r['啟用'] === undefined || isTrue_(r['啟用']))) catalog[id] = r;
  });
  const vendorGroups = readVendorGroups_();

  const newUnits = checkNewUnits_(p.newUnits);
  const lines = [];
  (Array.isArray(p.items) ? p.items : []).forEach(function (it) {
    const id = String(it && it.id || '').trim();
    const r = catalog[id];
    if (!r) throw new Error('食材「' + id + '」已停用或不存在，請重新整理頁面。');
    const name = String(r['食材名稱']).trim();
    const vendor = String(r['廠商']).trim();
    lines.push({
      id: id, name: name, vendor: orderVendor_(vendor, dept, name), catVendor: vendor,
      qty: qty_(it.qty, name), unit: allowUnit_(r, unit_(it.unit, r['單位'], name, newUnits), name), note: clean_(it.note, 100),
      group: deliveryGroup_(vendor, dow, vendorGroups),
      noOrder: !!it.noOrder || vendor === SELF_VENDOR, section: clean_(it.section, 20),
    });
  });
  const learn = learnIndex_(catalog), learned = [];
  (Array.isArray(p.newItems) ? p.newItems : []).forEach(function (it) {
    const name = clean_(it && it.name, 40);
    const vendor = clean_(it && it.vendor, 20);
    if (!name) throw new Error('新增食材請填寫名稱。');
    // 自動學習：名稱和正式食材一樣，或是管理者以前對應過的叫法（只對到一種食材），直接換成正式食材，不用再審核。
    // 老師在確認視窗按過「不是，我要新的」（keepNew）就照老師的。
    const hit = it.keepNew ? null : learnMatch_(learn, name);
    if (hit) {
      const r = catalog[hit], realVendor = String(r['廠商']).trim(), realName = String(r['食材名稱']).trim();
      if (learnKey_(name) !== learnKey_(realName)) learned.push({ from: name, to: realName });
      lines.push({
        id: hit, name: realName, vendor: orderVendor_(realVendor, dept, realName), catVendor: realVendor,
        qty: qty_(it.qty, realName), unit: allowUnit_(r, unit_(it.unit, r['單位'], realName, newUnits), realName), note: clean_(it.note, 100),
        group: deliveryGroup_(realVendor, dow, vendorGroups),
        noOrder: !!it.noOrder || realVendor === SELF_VENDOR, section: clean_(it.section, 20),
      });
      return;
    }
    if (!vendor) throw new Error('請選擇「' + name + '」的廠商。');
    lines.push({
      id: PENDING_ID, name: name, vendor: orderVendor_(vendor, dept, name), catVendor: vendor,
      qty: qty_(it.qty, name), unit: unit_(it.unit, '', name, newUnits), note: clean_(it.note, 100),
      group: deliveryGroup_(vendor, dow, vendorGroups),
      noOrder: !!it.noOrder || vendor === SELF_VENDOR, section: clean_(it.section, 20),
    });
  });

  // 科別替換：這一科老師選的（或新增的）食材換成另一項（例如烘焙課的牛奶 → 保久乳）
  const subs = readDeptSubs_()[dept];
  if (subs) {
    const byName = {};
    Object.keys(catalog).forEach(function (id) { byName[learnKey_(catalog[id]['食材名稱'])] = id; });
    lines.forEach(function (l, i) {
      if (l.id === TOOL_ID) return;
      const to = subs[learnKey_(l.name)], id = to && byName[learnKey_(to)];
      if (!id || id === l.id) return;
      const r = catalog[id], realVendor = String(r['廠商']).trim(), realName = String(r['食材名稱']).trim();
      const prev = learned.find(function (x) { return x.to === l.name; });   // 牛奶 → 鮮奶(全) → 保久乳：合成一筆
      if (prev) { prev.to = realName; prev.dept = dept; } else learned.push({ from: l.name, to: realName, dept: dept });
      lines[i] = Object.assign({}, l, { id: id, name: realName, vendor: orderVendor_(realVendor, dept, realName), catVendor: realVendor,
        group: deliveryGroup_(realVendor, dow, vendorGroups), noOrder: l.noOrder || realVendor === SELF_VENDOR });
    });
  }
  (Array.isArray(p.tools) ? p.tools : []).forEach(function (t) {
    const name = clean_(t && t.name, 40);
    if (!name) throw new Error('請填寫使用器具的名稱。');
    lines.push({
      id: TOOL_ID, name: name, vendor: TOOL_ID, group: '',
      qty: qty_(t.qty, name), unit: '', note: clean_(t.note, 100),
    });
  });

  if (!lines.length) throw new Error('請至少選擇一項食材或器具。');
  if (lines.length > MAX_ITEMS_PER_ORDER) throw new Error('一張訂單最多 ' + MAX_ITEMS_PER_ORDER + ' 項食材。');
  const rounded = roundUpCountable_(lines);

  return {
    useDate: useDate, dept: dept, classTime: classTime, room: room,
    className: className, project: project, onBehalfOf: onBehalfOf, groups: groups, lines: lines, learned: learned, rounded: rounded,
    newUnits: newUnits.filter(function (u) { return lines.some(function (l) { return l.unit === u; }); }),
  };
}

// 一個一個算的單位（顆、條、包、盒…）：廠商不會賣半個，小數無條件進位（2.5 塊 → 3 塊）。
// 重量、容量（斤、g、公斤、ml、T…）和「打」不進位；勾「有貨」的（用庫存）也不進位。
const CEIL_UNITS = ['顆', '條', '把', '朵', '片', '塊', '隻', '尾', '付', '包', '袋', '盒', '罐', '瓶', '桶', '箱', '張', '串', '捆', '卷', '捲', '球'];
/** 直接改 lines 的 qty；回傳改了哪些：['黑豆乾 2.5塊→3塊', …] */
function roundUpCountable_(lines) {
  const out = [];
  lines.forEach(function (l) {
    if (l.noOrder) return;
    const tool = l.id === TOOL_ID;
    if (!tool && CEIL_UNITS.indexOf(normUnit_(l.unit)) < 0) return;
    const c = Math.ceil(l.qty - 1e-9);
    if (c === l.qty) return;
    out.push((tool ? '器具「' + l.name + '」' : l.name + ' ') + l.qty + (l.unit || '') + '→' + c + (l.unit || ''));
    l.qty = c;
  });
  return out;
}

function qty_(v, name) {
  const n = Number(v);
  if (!isFinite(n) || n <= 0 || n > 99999) throw new Error('「' + name + '」的數量需大於 0。');
  return Math.round(n * 100) / 100;
}

function normUnit_(u) {
  u = String(u == null ? '' : u).trim();
  return UNIT_SYNONYMS[u] || u;
}
/** 給廠商、算成本用的單位：再套管理者設的合併（老師打「隻」，廠商訂貨單看到「條」） */
function vendUnit_(u) { u = normUnit_(u); return unitMerge_()[u] || u; }
/** 管理者自己設的單位合併（例如 隻 → 支）：存在指令碼屬性 UNIT_MERGE，{ 被合併的: 留下來的 } */
let UNIT_MERGE_ = null;
function unitMerge_() {
  if (UNIT_MERGE_) return UNIT_MERGE_;
  try { UNIT_MERGE_ = JSON.parse(PropertiesService.getScriptProperties().getProperty('UNIT_MERGE') || '{}') || {}; } catch (e) { UNIT_MERGE_ = {}; }
  return UNIT_MERGE_;
}
/** 管理者：單位合併清單（內建的＋自己設的） */
function adminGetUnitMerge(token) {
  auth_(token, true);
  return { builtin: UNIT_SYNONYMS, custom: unitMerge_() };
}
/**
 * 管理者：設定「from 當成 to」（remove＝true 取消）。fixOrders＝true：還沒叫貨的訂單（待處理、已審核）、範本裡的 from 一起改成 to。
 * 改完清掉開網頁的快取，老師重新整理就只看得到 to。
 */
function adminSetUnitMerge(token, from, to, remove, fixOrders) {
  const admin = auth_(token, true);
  from = clean_(from, 10); to = clean_(to, 10);
  const lock = scriptLock_(); lock.waitLock(20000);
  const out = { orders: 0, templates: 0 };
  try {
    const m = Object.assign({}, unitMerge_());
    if (remove) { delete m[from]; }
    else {
      if (!from || !to) throw new Error('請選兩個單位。');
      if (from === to) throw new Error('兩個單位一樣。');
      if (UNIT_SYNONYMS[from]) throw new Error('「' + from + '」系統已經當成「' + UNIT_SYNONYMS[from] + '」了。');
      const t2 = UNIT_SYNONYMS[to] || m[to] || to;   // 留下來的如果也被合併過，直接指到最後那個
      if (t2 === from) throw new Error('「' + to + '」已經合併到「' + from + '」，不能反過來再合併。');
      m[from] = t2;
      Object.keys(m).forEach(function (k) { if (m[k] === from) m[k] = t2; });   // 以前合併到 from 的，改指到新的
    }
    PropertiesService.getScriptProperties().setProperty('UNIT_MERGE', JSON.stringify(m));
    UNIT_MERGE_ = m; UNIT_CACHE_ = null;
    try { CacheService.getScriptCache().remove(BOOT_CACHE_KEY); } catch (e) {}
    if (false && !remove && fixOrders) {   // 現在不改老師的訂單：老師打什麼就是什麼，廠商訂貨單、成本才換
      const target = m[from];
      const o = readTable_(SHEET.orders, ['訂單編號', '單位']);
      o.rows.forEach(function (x) {
        const st = String(x['狀態'] || '').trim();
        if ((st === '待處理' || st === '已審核') && String(x['單位'] || '').trim() === from) { setCell_(o, x._row, '單位', target); out.orders++; }
      });
      const tsh = ss_().getSheetByName(SHEET.templates);
      if (tsh && tsh.getLastRow() >= 2) {
        const t = readTable_(SHEET.templates, ['名稱']);
        if (t.cols['單位'] !== undefined) t.rows.forEach(function (x) { if (String(x['單位'] || '').trim() === from) { setCell_(t, x._row, '單位', target); out.templates++; } });
      }
      if (out.orders && ss_().getSheetByName(SHEET.edits)) { try { appendRows_(SHEET.edits, [{ '時間': new Date(), '訂單編號': '（單位合併）', '修改人': admin, '內容': '單位「' + from + '」合併到「' + target + '」，還沒叫貨的 ' + out.orders + ' 行一起改' }]); } catch (e) {} }
    }
  } finally { lock.releaseLock(); }
  out.custom = unitMerge_();
  return out;
}

/** 食材總表「可用單位」（、隔開，空白＝不限制）→ 合併同義後的陣列 */
function itemUnits_(v) {
  const out = [];
  String(v || '').split(/[、,，\/\s]+/).forEach(function (u) { u = normUnit_(u); if (u && out.indexOf(u) < 0) out.push(u); });
  return out;
}
/** 有價格的消耗品：只能用食材總表那個單位訂（1 包、1 條），才算得出錢 */
function consumUnit_(r) { return r && String(r['廠商']).trim() === CONSUM_VENDOR && CONSUM_PRICE[String(r['食材名稱']).trim()] ? r['單位'] : ''; }
/** 這樣食材有設「可用單位」：單位要在裡面 */
function allowUnit_(r, unit, name) {
  const ok = itemUnits_(r && (r['可用單位'] || consumUnit_(r)));
  if (ok.length && ok.indexOf(unit) < 0) throw new Error('「' + name + '」只能用這些單位：' + ok.join('、') + '（管理者在「🥕 食材管理 → 每樣食材的單位」設定）。');
  return unit;
}
function unit_(v, fallback, name, extra) {
  const u = normUnit_(clean_(v, 10)) || normUnit_(fallback);
  if (!u) throw new Error('請選擇「' + name + '」的單位。');
  const ok = unitLists_();
  if (ok.all.indexOf(u) < 0 && (!extra || extra.indexOf(u) < 0)) {
    throw new Error('「' + name + '」的單位「' + u + '」不在選單中，請重新選擇，或用「＋ 新增單位」。');
  }
  return u;
}

// ---- 老師新增的單位（「單位」分頁，管理者審核） ----

let UNIT_CACHE_ = null;   // 同一次執行內重複使用

/** { order: [...], recipe: [...], pending: [...], all: [...] }：內建單位＋核准的單位；審核中的也可以用 */
function unitLists_() {
  if (UNIT_CACHE_) return UNIT_CACHE_;
  const order = ORDER_UNITS.slice(), recipe = RECIPE_UNITS.slice(), pending = [];
  readCustomUnits_().forEach(function (r) {
    const u = r.unit;
    if (!u || order.indexOf(u) >= 0 || recipe.indexOf(u) >= 0 || pending.indexOf(u) >= 0) return;
    if (r.status === '核准') (r.type === '配方' ? recipe : order).push(u);
    else if (r.status === '待審核') pending.push(u);
  });
  UNIT_CACHE_ = { order: order, recipe: recipe, pending: pending, all: order.concat(recipe, pending) };   // 合併的單位老師照樣可以選（後端換算）
  return UNIT_CACHE_;
}

function readCustomUnits_() {
  if (!ss_().getSheetByName(SHEET.units)) return [];
  return readTable_(SHEET.units, ['單位', '狀態']).rows.map(function (r) {
    return {
      row: r._row, unit: normUnit_(r['單位']), type: String(r['類型'] || '').trim(),
      status: String(r['狀態'] || '').trim() || '待審核', teacher: String(r['提交老師'] || ''),
      time: fmtDateTime_(r['提交時間']),
    };
  });
}

/** 檢查老師這次新增的單位，回傳整理過的清單（還沒寫入試算表）。 */
function checkNewUnits_(list) {
  const out = [];
  (Array.isArray(list) ? list : []).forEach(function (v) {
    const u = normUnit_(clean_(v, 10));
    if (!u || out.indexOf(u) >= 0) return;
    if (/[0-9０-９]/.test(u)) throw new Error('新增的單位「' + u + '」不能包含數字。');
    if (unitLists_().all.indexOf(u) >= 0) return;   // 已經有了
    if (readCustomUnits_().some(function (r) { return r.unit === u && (r.status === '退回' || r.status === '停用'); })) {
      throw new Error('單位「' + u + '」已被管理者退回或停用，請改用清單中的單位。');
    }
    out.push(u);
  });
  if (out.length && !ss_().getSheetByName(SHEET.units)) throw new Error('試算表還沒有「單位」分頁，暫時不能新增單位，請聯絡管理者。');
  return out;
}

function registerUnits_(units, account) {
  if (!units.length) return;
  appendRows_(SHEET.units, units.map(function (u) {
    return { '單位': u, '類型': '', '狀態': '待審核', '提交老師': account, '提交時間': new Date() };
  }), { '提交時間': 'yyyy/mm/dd hh:mm' });
  UNIT_CACHE_ = null;
}

function adminGetPendingUnits(token) {
  auth_(token, true);
  return readCustomUnits_().filter(function (r) { return r.status === '待審核'; });
}

/** decision: 'approve'（type: '叫貨' 或 '配方'）或 'reject' */
function adminReviewUnit(token, row, decision, type) {
  const admin = auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.units, ['單位', '狀態']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    if (!r) throw new Error('找不到這個單位，請重新整理。');
    if (String(r['狀態'] || '').trim() && String(r['狀態']).trim() !== '待審核') throw new Error('這個單位已經審核過了。');
    if (decision === 'approve') {
      setCell_(t, r._row, '類型', type === '配方' ? '配方' : '叫貨');
      setCell_(t, r._row, '狀態', '核准');
    } else if (decision === 'reject') {
      setCell_(t, r._row, '狀態', '退回');
    } else {
      throw new Error('審核動作不正確。');
    }
    if (t.cols['審核人'] !== undefined) setCell_(t, r._row, '審核人', admin);
    UNIT_CACHE_ = null;
    return decision === 'approve' ? '已核准' : '已退回';
  } finally {
    lock.releaseLock();
  }
}

/** 管理者：所有單位（內建＋自訂，含停用的），給「單位管理」用 */
function adminListUnits(token) {
  auth_(token, true);
  return { order: ORDER_UNITS.slice(), recipe: RECIPE_UNITS.slice(),
    custom: readCustomUnits_().filter(function (r) { return r.status !== '待審核'; }) };
}

/** 管理者直接新增單位（不用審核）。type: '叫貨' | '配方' */
function adminAddUnit(token, unit, type) {
  const admin = auth_(token, true);
  const u = normUnit_(clean_(unit, 10));
  if (!u) throw new Error('請輸入單位。');
  if (/[0-9０-９]/.test(u)) throw new Error('單位不能包含數字。');
  if (u.length > 4) throw new Error('單位最多 4 個字。');
  type = type === '配方' ? '配方' : '叫貨';
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    UNIT_CACHE_ = null;
    const typed = clean_(unit, 10);
    if (ORDER_UNITS.indexOf(u) >= 0 || RECIPE_UNITS.indexOf(u) >= 0) {
      throw new Error(typed !== u ? '「' + typed + '」就是系統內建的「' + u + '」，老師打「' + typed + '」會自動換成「' + u + '」，不用新增。' : '「' + u + '」是系統內建的單位，已經可以用了。');
    }
    const sh = ensureSheet_(SHEET.units, UNIT_HEADERS);
    const t = readTable_(SHEET.units, ['單位', '狀態']);
    const same = t.rows.filter(function (r) { return normUnit_(r['單位']) === u; });
    if (same.some(function (r) { return String(r['狀態']).trim() === '核准'; })) throw new Error('「' + u + '」已經在單位清單裡了。');
    if (same.length) {
      // 老師提交過（待審核／退回／停用）：直接改成核准
      const r = same[0];
      setCell_(t, r._row, '類型', type);
      setCell_(t, r._row, '狀態', '核准');
      if (t.cols['審核人'] !== undefined) setCell_(t, r._row, '審核人', admin);
    } else {
      appendRows_(SHEET.units, [{ '單位': u, '類型': type, '狀態': '核准', '提交老師': admin, '提交時間': new Date(), '審核人': admin }],
        { '提交時間': 'yyyy/mm/dd hh:mm' });
    }
    SpreadsheetApp.flush();
    UNIT_CACHE_ = null;
  } finally {
    lock.releaseLock();
  }
  return { unit: u, type: type };
}

/** 管理者停用／恢復自訂單位（內建單位不能停用）。舊訂單不受影響。 */
function adminSetUnitActive(token, row, active) {
  const admin = auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.units, ['單位', '狀態']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    if (!r) throw new Error('找不到這個單位，請重新整理。');
    setCell_(t, r._row, '狀態', active ? '核准' : '停用');
    if (active && !String(r['類型'] || '').trim()) setCell_(t, r._row, '類型', '叫貨');
    if (t.cols['審核人'] !== undefined) setCell_(t, r._row, '審核人', admin);
    SpreadsheetApp.flush();
    UNIT_CACHE_ = null;
  } finally {
    lock.releaseLock();
  }
  return adminListUnits(token);
}

/** 讀「廠商設定」：{ 廠商: [星期代碼, ...] } */
let VENDOR_GROUPS_CACHE_ = null;   // 同一次執行只讀一次
function readVendorGroups_() {
  if (VENDOR_GROUPS_CACHE_) return VENDOR_GROUPS_CACHE_;
  const map = {};
  try {
    readTable_(SHEET.vendors, ['廠商', '星期代碼']).rows.forEach(function (r) {
      const v = String(r['廠商']).trim();
      const code = String(r['星期代碼']).trim();
      if (!v || !code) return;
      (map[v] = map[v] || []).push(code);
    });
  } catch (e) {
    console.error(e.message);
    return map;   // 讀不到時不快取，下次再試
  }
  VENDOR_GROUPS_CACHE_ = map;
  return map;
}

/** 訂單上要寫的廠商：E乾貨、C蛋商依科別分成烘焙／中餐兩種。 */
function orderVendor_(vendor, dept, name) {
  // 🧋 飲調課的乾貨（E乾貨、E烘焙乾貨、E中餐乾貨）：五洲（F飲調）有賣的跟五洲叫，沒賣的留在原本的乾貨廠商
  if (DRINK_DEPTS.indexOf(String(dept || '').trim()) >= 0 && /^E/.test(String(vendor || '').trim()) && drinkFSells_(name)) return DRINK_VENDOR;
  const split = VENDOR_SPLIT[String(vendor || '').trim()];
  if (!split) return vendor;
  return BAKING_DEPTS.indexOf(String(dept || '').trim()) >= 0 ? split.baking : split.other;
}

/**
 * 依上課日期的星期決定送貨組別，照「廠商設定」分頁（目前菜商、肉商、海鮮分一二／三四五）。
 * 廠商設定沒有列的廠商不分組別（回傳空白），進貨單一週合在一起。
 */
function deliveryGroup_(vendor, dow, vendorGroups) {
  const ch = WEEKDAY[dow];
  const codes = vendorGroups[String(vendor || '').trim()] || [];
  for (let i = 0; i < codes.length; i++) {
    if (codes[i].indexOf(ch) >= 0) return codes[i];
  }
  return '';
}

/**
 * 好幾班一起上：「308.309.110」「308、309、110」「308 309 110」「308，309」都統一成「308/309/110」。
 * 每一段都要像班級（3 位數字，前面可以有 夜／國技／輪調… 幾個字）才合併，其他照原樣（例如「國技26」「選手培訓」）。
 */
function normClassList_(s) {
  s = String(s || '').trim();
  const parts = s.split(/[\/.．。、,，;；\s+＋&]+/).map(function (x) { return x.trim(); }).filter(Boolean);
  if (parts.length < 2 || !parts.every(function (x) { return /^[一-鿿]{0,3}\d{2,3}班?$/.test(x); })) return s;
  return parts.map(function (x) { return x.replace(/班$/, ''); }).join('/');
}

function nextOrderNo_() {
  // 編號是送出的秒數；同一秒有兩張訂單時，等到下一秒再編號（呼叫端已持有鎖）
  const props = PropertiesService.getScriptProperties();
  const last = props.getProperty('lastOrderNo');
  let no = 'O' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMddHHmmss');
  for (let i = 0; i < 20 && no <= (last || ''); i++) {
    Utilities.sleep(200);
    no = 'O' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMddHHmmss');
  }
  if (no <= (last || '')) throw new Error('系統忙碌中，請稍後再送出一次。');
  props.setProperty('lastOrderNo', no);
  return no;
}

/** 我送出的、或別人代我訂的訂單（預設最近 60 天的上課日期起；days 最多 400，「顯示更早的訂單」用）。 */
function getMyOrders(token, days) { return prof_('getMyOrders', function () { const r = getMyOrders0_(token, days); const t = Date.now(); supaSnap_(token, 'M', String(days || ''), r); profStep_('存快照', Date.now() - t); return r; }); }
function getMyOrders0_(token, days) {
  let t0 = Date.now();
  const step = function (label) { profStep_(label, Date.now() - t0); t0 = Date.now(); };
  const account = auth_(token);
  step('檢查登入');
  days = Math.min(Math.max(Number(days) || MINE_DAYS, MINE_DAYS), 400);
  const since = addDays_(today_(), -days);
  const rows = withHistory_(readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows, since).filter(function (r) {
    if (String(r['操作老師']).trim() !== account && String(r['代訂對象老師'] || '').trim() !== account) return false;
    const d = toDate_(r['使用日期']);
    return !d || d >= since;
  });
  step('讀訂單（' + days + ' 天）');
  const list = groupOrders_(rows, account).sort(function (a, b) { return a.orderNo < b.orderNo ? 1 : -1; });
  step('整理成一張張訂單（' + rows.length + ' 列）');
  // 管理者改過、退單的紀錄（含原因），給老師看
  const edits = orderEditsFor_(list.map(function (o) { return o.orderNo; }));
  list.forEach(function (o) {
    o.adminNotes = (edits[o.orderNo] || []).filter(function (e) { return isAdmin_(e.who); });
  });
  step('管理者修改紀錄');
  const hidden = hiddenOrders_();
  const shown = list.filter(function (o) { return !hidden[o.orderNo]; });
  const places = placesFor_(shown.map(function (o) { return o.orderNo; }));
  shown.forEach(function (o) { o.place = places[o.orderNo] || null; });
  step('放置位置');
  try { attachSlipPrices_(shown); } catch (e) { console.error('attachSlipPrices_ ' + e.message); }
  step('銷貨單單價');
  try { attachCourse_(shown, account); } catch (e) { console.error('attachCourse_ ' + e.message); }
  step('課程名稱');
  try { attachDeducted_(shown); } catch (e) { console.error('attachDeducted_ ' + e.message); }
  step('扣款');
  try { attachShort_(shown); } catch (e) { console.error('attachShort_ ' + e.message); }
  step('缺貨');
  return shown;
}

/**
 * ⭐ 我常訂的、🔎 以前的料單：這位老師一年內的料單（精簡版，不含單價、驗收…，比 getMyOrders 快很多）。
 * 最近 60 天的畫面本來就有（getMyOrders），這裡放 3 小時的快取就好。
 * 回傳 [{ n: 編號, d: 上課日期, w: 老師, p: 實作項目, c: 班級, t: 時段, e: 科別, g: 組數, i: [[食材ID, 名稱, 數量, 單位, 段落, 備註, 有貨, 廠商（只有還沒審核的新食材）]] }]
 */
function getMyHist(token) {
  return prof_('getMyHist', function () {
    const account = auth_(token), cache = CacheService.getScriptCache(), key = 'myhist1:' + account;
    try { const c = cache.get(key); if (c) return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(c), 'application/x-gzip')).getDataAsString()); } catch (e) { console.warn('getMyHist 快取 ' + e.message); }
    const since = addDays_(today_(), -400), map = {}, out = [];
    const rows = withHistory_(readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows, since);
    rows.forEach(function (r) {
      const t = String(r['操作老師'] || '').trim(), f = String(r['代訂對象老師'] || '').trim();
      if (t !== account && f !== account) return;
      if (String(r['狀態'] || '').trim() === '已取消') return;
      const no = String(r['訂單編號'] || '').trim(), d = toDate_(r['使用日期']);
      if (!no || !d || d < since) return;
      if (!map[no]) {
        map[no] = { n: no, d: dateStr_(d), w: f || t, p: String(r['實作項目'] || ''), c: String(r['上課班級'] || ''), t: String(r['上課時間'] || ''), e: String(r['科別'] || ''), g: Number(r['組數']) || 0, i: [] };
        out.push(map[no]);
      }
      const id = String(r['食材ID'] || '').trim(), it = [id, String(r['食材名稱'] || ''), Number(r['數量']) || 0, String(r['單位'] || ''), String(r['段落'] || ''), String(r['備註'] || ''), isTrue_(r['不叫貨']) ? 1 : 0];
      if (id === PENDING_ID) it.push(String(r['廠商'] || ''));
      map[no].i.push(it);
    });
    out.sort(function (a, b) { return a.d < b.d ? 1 : a.d > b.d ? -1 : 0; });
    try { const z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(out))).getBytes()); if (z.length < 95000) cache.put(key, z, 10800); } catch (e) { console.warn('getMyHist 快取 ' + e.message); }
    return out;
  });
}

/**
 * 料單成本：每個品項帶上「那一週、那家廠商銷貨單上的單價」it.sp = { u: 單位, p: 單價 }（驗收網站填的「銷貨單明細」）。
 * 那週沒填的不帶，畫面再用單價表最新的估。
 */
function attachSlipPrices_(list) {
  if (!list.length || !ss_().getSheetByName('銷貨單明細')) return;
  const mon = function (d) { return d ? dateStr_(addDays_(d, -((d.getDay() + 6) % 7))) : ''; };
  const weeks = {};
  list.forEach(function (o) { weeks[mon(parseDate_(o.useDate))] = true; });
  const np = {}, slipG = {}, last = {}, cmap = readCostMap_(), map = slipPriceMap_(weeks, np, slipG, last), match = slipMatcher_(map, np, cmap);
  const ac = autoUnitConv_(weeks, match, slipG, mon);
  // 別週算得出來的「1 條 ≈ 幾公克」：同一家、同一樣，好幾週平均（那週分攤不出來時用）
  const acHist = {};
  Object.keys(ac).forEach(function (k) {
    const vk = k.split('|').slice(1).join('|');
    Object.keys(ac[k]).forEach(function (u) { const h = (acHist[vk] = acHist[vk] || {}); h[u] = h[u] || { g: 0, n: 0 }; h[u].g += ac[k][u]; h[u].n++; });
  });
  list.forEach(function (o) {
    const wk = mon(parseDate_(o.useDate));
    (o.items || []).forEach(function (it) {
      const r = match(wk, it.vendor, it.name);
      if (!r || r.np || r.sug) {
        const sub = cmap[String(it.vendor || '').trim() + '|' + it.name] || cmap['|' + it.name] || '';
        const lp = last[String(it.name || '').trim()] || (sub && sub !== '✗' ? last[sub] : null);
        if (lp) it.lp = lp;
      }
      if (!r) return;
      if (r.np) { it.spNP = r.np; return; }
      if (r.sug) { it.spSug = r.sug; return; }
      it.sp = { u: r.u, p: r.p, wk: wk, sn: r.k.split('|').slice(2).join('|'), sv: r.k.split('|')[1] };
      if (r.via) it.sp.via = r.via;
      if (r.src) it.sp.src = r.src;
      if (r.c) it.sp.c = r.c;
      // 菜商用台斤算、老師用條／隻／盒訂：照那週銷貨單分攤出來的「1 條 ≈ 幾斤」
      const c = ac[r.k], gu = UNIT_G_[r.u];
      const iu = unitSyn_(it.unit);
      if (c && gu && !UNIT_G_[iu] && c[iu]) it.sp.ac = { u: String(it.unit).trim(), n: c[iu] / gu };
      else if (gu && !UNIT_G_[iu]) {
        const h = (acHist[r.k.split('|').slice(1).join('|')] || {})[iu];
        if (h && h.n) it.sp.ac = { u: String(it.unit).trim(), n: h.g / h.n / gu, hist: h.n };
      }
    });
  });
}

/** 同義的個數單位當成同一種（算成本用）：個、粒、顆 → 顆；支、根、隻、尾、條 → 條 */
const UNIT_SYN_ = { '個': '顆', '粒': '顆', '顆': '顆', '支': '條', '根': '條', '隻': '條', '尾': '條', '條': '條', '附': '付', '副': '付', 'cc': 'ml', 'CC': 'ml' };
function unitSyn_(u) { u = String(u || '').trim(); u = unitMerge_()[u] || u; return UNIT_SYN_[u] || u; }   // 管理者設的合併（隻 → 支）也算同一個
const UNIT_G_ = { 'g': 1, '公克': 1, '克': 1, '公斤': 1000, 'kg': 1000, 'KG': 1000, 'Kg': 1000, '斤': 600, '台斤': 600, '兩': 37.5 };

/** 找訂單品項對到哪一樣銷貨單品項：回傳 { k: 「週|廠商|銷貨單品名」, u, p, via } 或 { np: 單價空白的說明 } 或 null */
function slipMatcher_(map, np, cmap) {
  const byVend = {}, byName = {};   // 那週各廠商銷貨單上有哪些品名、同一個品名在哪幾家
  Object.keys(map).forEach(function (k) {
    const a = k.split('|'), wv = a[0] + '|' + a[1], wn = a[0] + '|' + a.slice(2).join('|');
    (byVend[wv] = byVend[wv] || []).push(a.slice(2).join('|'));
    (byName[wn] = byName[wn] || []).push(a[1]);
  });
  // 訂單上的廠商跟銷貨單上的不一定一樣：蛋分烘焙／中餐，銷貨單是同一家
  // 乾貨：E中餐乾貨（銘哲）、E烘焙乾貨（旺來興）是不同家；訂單上「E乾貨」（通用的）兩家都可能送，兩家都找
  const alias = function (v) { return /^C.*蛋/.test(v) ? ['C蛋商', v] : v === 'E乾貨' ? ['E乾貨', 'E中餐乾貨', 'E烘焙乾貨'] : /^E/.test(v) ? [v, 'E乾貨'] : [v]; };
  const hit = function (k, via) { const x = map[k]; return { k: k, u: x.u, p: x.p, via: via || '', src: x.src, c: x.c }; };
  const memo = {};
  return function (wk, vendor, name) {
    name = String(name || '').trim();
    const mk = wk + '|' + vendor + '|' + name;
    if (mk in memo) return memo[mk];
    const vs = alias(String(vendor || '').trim());
    // 設定的成本對應（訂單廠商、同一家乾貨／蛋商的別家、或「每家」都算）
    let sub = '';
    for (let i = 0; i < vs.length && !sub; i++) sub = cmap[vs[i] + '|' + name] || '';
    sub = sub || cmap['|' + name] || '';
    const noAuto = sub === '✗';   // 管理者標了「✗ 不要自動對應」
    let r = null;
    for (let i = 0; i < vs.length && !r; i++) {
      if (map[wk + '|' + vs[i] + '|' + name]) r = hit(wk + '|' + vs[i] + '|' + name);
      // 成本對應：廠商送的是別樣（叫中薑、送嫩薑），用那一樣的單價
      else if (sub && !noAuto && map[wk + '|' + vs[i] + '|' + sub]) r = hit(wk + '|' + vs[i] + '|' + sub, sub);
    }
    // 訂單上的廠商跟銷貨單不一樣：那週只有一家廠商的銷貨單有「一模一樣」的名稱，就用那一家的單價
    if (!r && !noAuto) {
      const others = (byName[wk + '|' + name] || []).filter(function (v) { return vs.indexOf(v) < 0; });
      if (others.length === 1) r = hit(wk + '|' + others[0] + '|' + name, '自動（' + others[0] + '）');
    }
    // 那週銷貨單有這一樣，只是單價沒填：告訴管理者去補
    for (let i = 0; i < vs.length && !r; i++) {
      if (np[wk + '|' + vs[i] + '|' + name] || (sub && np[wk + '|' + vs[i] + '|' + sub])) r = { np: vs[i] + '｜' + wk };
    }
    // 名稱相近的（叫「蔥」、銷貨單是「青蔥」）只當「建議」，管理者按 ✓ 才算成本，免得對錯
    if (!r && !noAuto) {
      for (let i = 0; i < vs.length; i++) {
        const info = {}, nm = guessSlipName_(name, byVend[wk + '|' + vs[i]] || [], info);
        // 有把握的（同義詞、只差括號）直接算，標「自動相近」讓管理者核對；沒把握的才當建議
        if (nm && info.sure) { r = hit(wk + '|' + vs[i] + '|' + nm, '自動相近：' + nm); break; }
        if (nm) { const x = map[wk + '|' + vs[i] + '|' + nm]; r = { sug: { to: nm, sv: vs[i], u: x.u, p: x.p } }; break; }
      }
    }
    return (memo[mk] = r);
  };
}

/**
 * 自動單位換算：菜商銷貨單用台斤，老師用條／隻／盒訂。
 * 同一週、同一樣（對到同一個銷貨單品項）：銷貨單總重 − 老師用重量單位訂的，剩下的照「條」數平分，
 * 得到「1 條 ≈ 幾公克」。那週用重量以外的單位只有一種才算（條、顆混在一起分不出來）。
 * 回傳 { 銷貨單key: { 條: 公克 } }
 */
function autoUnitConv_(weeks, match, slipG, mon) {
  const agg = {}, uc = readUnitConv_();
  // 條、付、片混在一起：先換成同一種再分。來源：品名裡寫的「(1付=2片)」、系統設定「單位換算」裡兩邊都不是重量的（1 付 ＝ 2 片）
  const toBase = function (name, u) {
    name = String(name || '');
    const m = name.match(/1\s*([^\d\s=＝()（）]+?)\s*[=＝]\s*([\d.]+)\s*([^\d\s()（）]+)/);
    if (m && m[1] === u && Number(m[2]) > 0) return { b: m[3], f: Number(m[2]) };
    const c = (uc[name.trim()] || []).filter(function (x) { return unitSyn_(x.u) === u && !UNIT_G_[x.u2]; })[0];
    return c ? { b: unitSyn_(c.u2), f: c.q } : { b: u, f: 1 };
  };
  readTable_(SHEET.orders, ['使用日期', '食材名稱', '廠商', '數量', '單位']).rows.forEach(function (r) {
    const d = r['使用日期'] instanceof Date ? toDate_(r['使用日期']) : parseDate_(String(r['使用日期'] || ''));
    const wk = mon(d);
    if (!weeks[wk]) return;
    if (/取消|退/.test(String(r['狀態'] || '')) || String(r['不叫貨'] || '').trim()) return;
    const q = Number(r['數量']), u = unitSyn_(r['單位']);
    if (!(q > 0) || !u) return;
    const m = match(wk, String(r['廠商'] || '').trim(), r['食材名稱']);
    if (!m || m.np || !slipG[m.k]) return;
    const a = agg[m.k] = agg[m.k] || { g: 0, n: {}, alias: {} };
    if (UNIT_G_[u]) { a.g += q * UNIT_G_[u]; return; }
    const t = toBase(r['食材名稱'], u);
    a.n[t.b] = (a.n[t.b] || 0) + q * t.f;
    if (t.b !== u) a.alias[u] = t;
  });
  const out = {};
  Object.keys(agg).forEach(function (k) {
    const a = agg[k], us = Object.keys(a.n), left = slipG[k] - a.g;
    if (us.length !== 1 || !(left > 0)) return;
    const per = left / a.n[us[0]];
    out[k] = { [us[0]]: per };
    Object.keys(a.alias).forEach(function (u) { out[k][u] = per * a.alias[u].f; });   // 1 付＝2 片：付的重量＝片的兩倍
  });
  return out;
}

/** 常見的同義叫法（老師叫的 → 銷貨單上可能的名稱），自動對應時優先用 */
const COST_SYN = {
  // 菜商銷貨單的簡寫、錯字
  '紅蘿蔔': ['紅K', '紅k'], '白蘿蔔': ['白K', '白k', '菜頭'], '馬鈴薯': ['馬K', '馬k', '洋芋'], '紅辣椒': ['大辣椒', '大辣', '辣椒'], '辣椒': ['大辣椒', '大辣', '紅辣椒'],
  '杏鮑菇': ['杏包菇'], '金桔': ['金秸', '金吉'], '大黑豆干': ['大黑干', '黑豆乾', '黑豆干'], '紅色火龍果': ['紅龍果'], '白色火龍果': ['白龍果'],
  '板豆腐': ['大漢板豆腐'], '中華嫩豆腐': ['中華豆腐'], '新鮮豆包': ['生豆包', '豆包'], '乾魷魚身': ['乾魷魚'], '大蒜苗': ['蒜苗'], '青蒜苗': ['蒜苗'],
  '豆芽菜': ['綠豆芽'], '綠豆芽': ['豆芽菜'], '新鮮香菇': ['香菇'], '山東大白菜': ['大白菜'], '結球白菜': ['大白菜'],
  // 常見的同義叫法
  '蔥': ['青蔥'], '青蔥': ['蔥'], '嫩薑': ['子薑', '薑'], '中薑': ['子薑', '嫩薑', '老薑', '薑'], '生薑': ['老薑', '子薑', '薑'], '老薑': ['薑'], '薑': ['老薑', '子薑', '嫩薑'],
  '蒜': ['蒜頭', '蒜仁'], '蒜頭': ['蒜仁', '蒜'], '蒜仁': ['蒜頭', '蒜'], '香菜': ['芫荽'], '芫荽': ['香菜'], '高麗菜': ['甘藍'], '甘藍': ['高麗菜'], '地瓜': ['番薯'], '番薯': ['地瓜'],
  '洋芋': ['馬鈴薯'], '番茄': ['牛番茄', '蕃茄'], '蕃茄': ['牛番茄', '番茄'], '玉米粒': ['罐頭玉米粒'], '雞蛋': ['蛋'], '蛋': ['雞蛋'],
  '雞腿肉': ['去骨雞腿肉'], '大雞腿': ['雞腿'], '細砂糖': ['特砂糖', '白砂糖', '砂糖'], '砂糖': ['細砂糖', '特砂糖', '白砂糖'], '白糖': ['白砂糖', '細砂糖'],
  '核桃': ['核桃仁', '碎核桃'], '胡桃仁': ['核桃仁'], '雞粉': ['康寶雞粉'], '味醂': ['味之琳', '味霖'], '奶水': ['三花奶水'], '粗柴魚片': ['粗柴魚'], '咖哩塊': ['日本咖喱片']
};
/** 自動對應：在同一週、同一家廠商銷貨單的品名裡，找跟老師叫的名稱最像、而且只有一個的；找不到回傳 '' */
function guessSlipName_(name, cands, info) {
  info = info || {};
  info.sure = false;
  if (!cands.length) return '';
  const core = function (t) { return learnKey_(String(t || '').replace(/[(（\[【][^)）\]】]*[)）\]】]/g, '')); };
  const o = core(name);
  if (!o) return '';
  const syn = (COST_SYN[o] || []);
  for (let i = 0; i < syn.length; i++) { const hit = cands.filter(function (c) { return core(c) === syn[i]; }); if (hit.length) { info.sure = true; return hit[0]; } }
  const same = cands.filter(function (c) { return core(c) === o; });   // 只差括號、空白（無鹽奶油(安佳) ↔ 無鹽奶油）
  if (same.length === 1) { info.sure = true; return same[0]; }
  if (same.length) return '';
  const near = cands.filter(function (c) { const k = core(c); return k && (k.indexOf(o) >= 0 || o.indexOf(k) >= 0) && Math.min(k.length, o.length) >= 2; });
  return near.length === 1 ? near[0] : '';
}

/** 成本對應：{ 「廠商|訂的品項」: 銷貨單品項 }（廠商空白＝每家都適用） */
const COST_MAP_SHEET = '成本對應', COST_MAP_HEADERS = ['廠商', '訂的品項', '銷貨單品項', '更新時間', '更新人'];
function readCostMap_() {
  const out = {};
  if (!ss_().getSheetByName(COST_MAP_SHEET)) return out;
  readTable_(COST_MAP_SHEET, ['訂的品項', '銷貨單品項']).rows.forEach(function (r) {
    const a = String(r['訂的品項']).trim(), b = String(r['銷貨單品項']).trim();
    if (a && b) out[String(r['廠商'] || '').trim() + '|' + a] = b;
  });
  return out;
}
/** 管理者：存／刪一筆成本對應（slipName 空白＝刪掉）。回傳全部 [{ vendor, order, slip }] */
function adminSaveCostMap(token, vendor, orderName, slipName) {
  const admin = auth_(token, true);
  vendor = clean_(vendor, 30); orderName = clean_(orderName, 40); slipName = clean_(slipName, 40);
  if (!orderName) throw new Error('資料不完整。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(COST_MAP_SHEET, COST_MAP_HEADERS);
    const t = readTable_(COST_MAP_SHEET, ['訂的品項']);
    const old = t.rows.filter(function (r) { return String(r['廠商'] || '').trim() === vendor && String(r['訂的品項']).trim() === orderName; }).map(function (r) { return r._row; });
    if (old.length) deleteRows_(sh, old);
    if (slipName) appendRows_(COST_MAP_SHEET, [{ '廠商': vendor, '訂的品項': orderName, '銷貨單品項': slipName, '更新時間': new Date(), '更新人': admin }], { '更新時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return adminGetCostMap(token);
}
/** 管理者：一次存好幾筆成本對應 list: [{ vendor, order, slip }]（slip＝'✗' 代表不要自動對應） */
function adminSaveCostMaps(token, list) {
  const admin = auth_(token, true);
  list = (list || []).map(function (x) { return { v: clean_(x && x.vendor, 30), o: clean_(x && x.order, 40), s: clean_(x && x.slip, 40) }; }).filter(function (x) { return x.o && x.s; });
  if (!list.length) throw new Error('沒有要存的對應。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(COST_MAP_SHEET, COST_MAP_HEADERS);
    const t = readTable_(COST_MAP_SHEET, ['訂的品項']);
    const want = {}; list.forEach(function (x) { want[x.v + '|' + x.o] = true; });
    const old = t.rows.filter(function (r) { return want[String(r['廠商'] || '').trim() + '|' + String(r['訂的品項']).trim()]; }).map(function (r) { return r._row; });
    if (old.length) deleteRows_(sh, old);
    const now = new Date();
    appendRows_(COST_MAP_SHEET, list.map(function (x) { return { '廠商': x.v, '訂的品項': x.o, '銷貨單品項': x.s, '更新時間': now, '更新人': admin }; }), { '更新時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { saved: list.length };
}
function adminGetCostMap(token) {
  auth_(token, true);
  const m = readCostMap_();
  return Object.keys(m).map(function (k) { const p = k.split('|'); return { vendor: p[0], order: p.slice(1).join('|'), slip: m[k] }; })
    .sort(function (a, b) { return (a.vendor + a.order).localeCompare(b.vendor + b.order, 'zh-Hant'); });
}
/** 管理者：這幾週每家廠商銷貨單上有哪些品項（給「沒有成本」挑對應用）：{ 廠商: [{ n, u, p }] } */
function adminSlipItems(token, from, to) {
  auth_(token, true);
  const f = parseDate_(from), t = parseDate_(to);
  if (!f || !t || !ss_().getSheetByName('銷貨單明細')) return {};
  const weeks = {};
  for (let d = addDays_(f, -((f.getDay() + 6) % 7)); d <= t; d = addDays_(d, 7)) weeks[dateStr_(d)] = true;
  const map = slipPriceMap_(weeks), out = {};
  Object.keys(map).forEach(function (k) {
    const p = k.split('|'), v = p[1], n = p.slice(2).join('|');
    if (!out[v]) out[v] = {};
    out[v][n] = { n: n, u: map[k].u, p: map[k].p };
  });
  Object.keys(out).forEach(function (v) { out[v] = Object.keys(out[v]).sort(function (a, b) { return a.localeCompare(b, 'zh-Hant'); }).map(function (n) { return out[v][n]; }); });
  return out;
}

/**
 * 💰 成本「依銷貨單總額分攤」：每週每家廠商銷貨單的食材金額合計（器材不算）。
 * 週＝銷貨單日期（沒有就用送貨日期）那週的週一。回傳 [{ wk, v, amt, n }]
 */
function adminSlipTotals(token, from, to) {
  auth_(token, true);
  const f = parseDate_(from), t = parseDate_(to);
  if (!f || !t || !ss_().getSheetByName('銷貨單明細')) return [];
  const mon = function (d) { return d ? dateStr_(addDays_(d, -((d.getDay() + 6) % 7))) : ''; };
  const lo = mon(f), hi = mon(t), out = {};
  readTable_('銷貨單明細', ['送貨日期（起）', '廠商']).rows.forEach(function (r) {
    if (String(r['類型'] || '').trim() === '器材') return;
    const sd = r['銷貨單日期'] instanceof Date ? toDate_(r['銷貨單日期']) : parseDate_(String(r['銷貨單日期'] || '').replace(/^'/, '')), d0 = toDate_(r['送貨日期（起）']);
    // 算成本照「這批貨是哪一週的課用的」：叫貨單的銷貨單（R 開頭）照叫貨那週（週五先送下週的貨也算下週）；臨時銷貨單照銷貨單日期
    const wk = /^R\d{8}-/.test(String(r['驗收編號'] || '')) && d0 ? mon(d0) : mon(sd || d0);
    if (!wk || wk < lo || wk > hi) return;
    const a = Number(r['金額']), q = Number(r['數量']), p = Number(r['單價']);
    const amt = a > 0 ? a : (q > 0 && p > 0 ? q * p : 0);
    const v = String(r['廠商'] || '').trim(), k = wk + '|' + v;
    if (!out[k]) out[k] = { wk: wk, v: v, amt: 0, n: 0, blank: 0, cls: {} };
    out[k].amt += amt; out[k].n++; if (!amt) out[k].blank++;
    // 菜商一班一張：驗收時有選班級的，記那一班的金額（成本直接算給那一班）
    const cls = String(r['上課班級'] || '').replace(/^'/, '').trim();
    if (cls) { const ck = cls + '|' + String(r['老師'] || '').trim(); out[k].cls[ck] = (out[k].cls[ck] || 0) + amt; }
  });
  return Object.keys(out).map(function (k) { const x = out[k]; x.amt = Math.round(x.amt); Object.keys(x.cls).forEach(function (c) { x.cls[c] = Math.round(x.cls[c]); }); return x; });
}

/** 銷貨單的單價：{ 「週一|廠商|品名（換成食材總表正式名稱）」: { u, p } }，只讀 weeks 裡的週 */
function slipPriceMap_(weeks, noPrice, grams, last) {
  const mon = function (d) { return d ? dateStr_(addDays_(d, -((d.getDay() + 6) % 7))) : ''; };
  // 銷貨單上的品名（廠商的叫法，例如「大骨高湯罐」）用食材總表的別名換成正式名稱（高湯罐），才對得到老師的訂單
  const official = {}, itemRows = readTable_(SHEET.items, ['食材名稱']).rows;
  itemRows.forEach(function (r) { const n = String(r['食材名稱'] || '').trim(); if (n) official[learnKey_(n)] = n; });   // 正式名稱優先
  itemRows.forEach(function (r) {
    const n = String(r['食材名稱'] || '').trim(); if (!n) return;
    String(r['別名'] || '').split(/[,，、]+/).forEach(function (a) { const k = learnKey_(a); if (k && !official[k]) official[k] = n; });
  });
  const toName = function (v) {
    const k = learnKey_(v); if (!k) return '';
    const k2 = learnKey_(String(v).replace(/[(（\[【][^)）\]】]*[)）\]】]/g, ''));   // 紅龍果(紅肉) → 紅龍果
    return official[k] || (k2 && official[k2]) || '';
  };
  const map = {}, rows = {};
  readTable_('銷貨單明細', ['送貨日期（起）', '廠商', '食材名稱', '單價']).rows.forEach(function (r) {
    const raw = String(r['食材名稱'] || '').trim(), p = Number(r['單價']);
    const name = toName(raw) || toName(r['銷貨單品名']) || raw;
    if (!name) return;
    const sd = r['銷貨單日期'] instanceof Date ? toDate_(r['銷貨單日期']) : parseDate_(String(r['銷貨單日期'] || '').replace(/^'/, '')), d0 = toDate_(r['送貨日期（起）']);
    // 算成本照「這批貨是哪一週的課用的」：叫貨單的銷貨單（R 開頭）照叫貨那週（週五先送下週的貨也算下週）；臨時銷貨單照銷貨單日期
    const wk = /^R\d{8}-/.test(String(r['驗收編號'] || '')) && d0 ? mon(d0) : mon(sd || d0);
    // 最近一次的單價（任何一週、任何一家）：那週銷貨單沒有這一樣時拿來估
    if (last && p > 0 && wk) {
      const lp = last[name];
      if (!lp || wk >= lp.wk) last[name] = { p: p, u: unitSyn_(r['單位']), wk: wk, v: String(r['廠商']).trim() };
    }
    if (!weeks[wk]) return;
    const key = wk + '|' + String(r['廠商']).trim() + '|' + name;
    const sq = Number(r['數量']), sg = UNIT_G_[String(r['單位'] || '').trim()];
    if (grams && sq > 0 && sg) grams[key] = (grams[key] || 0) + sq * sg;   // 那週銷貨單上這一樣總共幾公克（自動單位換算用）
    if (!(p > 0)) { if (noPrice) noPrice[key] = true; return; }   // 有這一樣、單價沒填
    const amt = Number(r['金額']);
    const pw = Number(r['每單位重量']), pwu = String(r['重量單位'] || '').trim();
    (rows[key] = rows[key] || []).push({ ref: { row: r._row, id: String(r['驗收編號'] || ''), n: raw, q: r['數量'] === '' ? '' : sq, u: String(r['單位'] || '').trim(), p: p, a: r['金額'] === '' ? '' : amt, d: sd ? dateStr_(sd) : '' },   // 成本頁可以直接改這幾行
      u: unitSyn_(r['單位']), p: p, q: sq > 0 ? sq : 0, a: amt > 0 ? amt : (sq > 0 ? p * sq : 0),
      c: pw > 0 && UNIT_G_[pwu] && !UNIT_G_[String(r['單位'] || '').trim()] ? { u: pwu, q: pw } : null });   // 1 罐＝100 g（銷貨單填的規格），老師用 g 訂也算得到
  });
  // 同一週同一樣常常有好幾筆（每班一筆、有的單價是金額÷數量算的有小數）：
  // 單價＝那週加總的金額 ÷ 加總的數量（重量單位先換成公克再換回最常用的單位），不是隨便拿最後一筆
  Object.keys(rows).forEach(function (key) { map[key] = weekPrice_(rows[key]); });
  return map;
}
/**
 * 管理者：成本頁直接改銷貨單明細的數量／單價／金額（不用跳到驗收網）。
 * edits = [{ row, id, name, qty, price, amount }]：先核對那一行的驗收編號、品名還一樣才改（別人剛好改過、行數移動就不改）。
 * 改完重算那張銷貨單的「銷貨單金額」，記到修改紀錄。
 */
function adminEditSlipRows(token, edits) {
  const who = auth_(token, true);
  edits = (edits || []).slice(0, 60);
  if (!edits.length) throw new Error('沒有要改的。');
  const numOrBlank = function (v) { const s = String(v === undefined || v === null ? '' : v).replace(/[,，\s]/g, ''); if (s === '') return ''; const n = Number(s); if (isNaN(n) || n < 0) throw new Error('「' + v + '」不是數字。'); return Math.round(n * 10000) / 10000; };
  const lock = scriptLock_(); lock.waitLock(20000);
  const done = [], ids = {}, logs = [];
  try {
    memoClear_();
    const t = readTable_('銷貨單明細', ['驗收編號', '食材名稱', '數量', '單價', '金額']);
    const byRow = {}; t.rows.forEach(function (r) { byRow[r._row] = r; });
    edits.forEach(function (e) {
      const r = byRow[Number(e.row)];
      if (!r || String(r['驗收編號']).trim() !== String(e.id || '').trim() || String(r['食材名稱']).trim() !== String(e.name || '').trim()) throw new Error('「' + e.name + '」那一行剛被改過或移動了，請按「查詢」重新整理再改。');
      const q = numOrBlank(e.qty), p = numOrBlank(e.price), a = numOrBlank(e.amount);
      const old = [r['數量'], r['單價'], r['金額']].map(function (v) { return v === '' ? '空白' : String(v); });
      if (String(r['數量']) === String(q) && String(r['單價']) === String(p) && String(r['金額']) === String(a)) return;
      setCells_(t, r._row, { '數量': q, '單價': p, '金額': a === '' ? '' : Math.round(a) });
      ids[String(r['驗收編號']).trim()] = 1;
      logs.push({ '時間': new Date(), '訂單編號': String(r['驗收編號']).trim(), '修改人': who, '內容': '成本頁改銷貨單「' + e.name + '」數量 ' + old[0] + '→' + (q === '' ? '空白' : q) + '、單價 ' + old[1] + '→' + (p === '' ? '空白' : p) + '、金額 ' + old[2] + '→' + (a === '' ? '空白' : Math.round(a)) });
      done.push(e.name);
    });
    // 那張銷貨單的金額合計跟著更新（驗收網、核銷看到的才一致）
    if (Object.keys(ids).length && ss_().getSheetByName('銷貨單紀錄')) {
      memoClear_();
      const t2 = readTable_('銷貨單明細', ['驗收編號', '金額']), sum = {};
      t2.rows.forEach(function (r) { const id = String(r['驗收編號']).trim(); if (ids[id]) sum[id] = (sum[id] || 0) + (Number(r['金額']) || 0); });
      const rec = readTable_('銷貨單紀錄', ['驗收編號']);
      if (rec.cols['銷貨單金額']) rec.rows.forEach(function (r) { const id = String(r['驗收編號']).trim(); if (ids[id] && sum[id] !== undefined) setCell_(rec, r._row, '銷貨單金額', Math.round(sum[id] * 100) / 100); });
    }
    if (logs.length && ss_().getSheetByName(SHEET.edits)) { try { appendRows_(SHEET.edits, logs); } catch (e) {} }
  } finally { lock.releaseLock(); }
  return { n: done.length, names: done };
}
/** 一週同一樣的好幾筆 → { u, p, src: { n 筆數, q 總量, a 總金額, lo 最低, hi 最高 } } */
function weekPrice_(list) {
  const groups = {};   // 重量單位一組（換成公克），其他照單位分組
  list.forEach(function (x) { const g = UNIT_G_[x.u] ? '#w' : x.u; (groups[g] = groups[g] || []).push(x); });
  const amtOf = function (xs) { return xs.reduce(function (t, x) { return t + x.a; }, 0); };
  const gk = Object.keys(groups).sort(function (a, b) { return amtOf(groups[b]) - amtOf(groups[a]) || groups[b].length - groups[a].length; })[0];
  const xs = groups[gk];
  let pu = xs[0].u;
  if (gk === '#w') {   // 用金額最多的那個重量單位當單價單位（菜商通常是斤／台斤）
    const by = {}; xs.forEach(function (x) { by[x.u] = (by[x.u] || 0) + x.a + 0.001; });
    pu = Object.keys(by).sort(function (a, b) { return by[b] - by[a]; })[0];
  }
  const toPu = function (x) { return gk === '#w' ? x.q * UNIT_G_[x.u] / UNIT_G_[pu] : x.q; };
  const unitP = function (x) { return gk === '#w' ? x.p * UNIT_G_[pu] / UNIT_G_[x.u] : x.p; };
  const withQ = xs.filter(function (x) { return x.q > 0 && x.a > 0; });
  const ps = xs.map(unitP);
  let p, q = 0, a = 0;
  if (withQ.length) {
    withQ.forEach(function (x) { q += toPu(x); a += x.a; });
    p = a / q;
  } else p = ps.reduce(function (t, v) { return t + v; }, 0) / ps.length;   // 都沒填數量：單價平均
  const r2 = function (v) { return Math.round(v * 100) / 100; };
  const cv = xs.filter(function (x) { return x.c; }).pop();
  return { u: pu, p: r2(p), c: cv ? cv.c : null, src: { n: xs.length, q: r2(q), a: Math.round(a), lo: r2(Math.min.apply(null, ps)), hi: r2(Math.max.apply(null, ps)),
    rows: list.filter(function (x) { return x.ref; }).slice(0, 40).map(function (x) { return x.ref; }) } };
}

/**
 * 「上次這堂課訂了什麼」：同一位老師、同一個班級、同一個時段，上課日期在 date 之前最近的一張訂單（含歷史訂單、一年內）。
 * 同一個星期幾的優先。找不到回傳 null。
 */
function findLastLessonOrder(token, date, session, className) {
  const account = auth_(token);
  const before = parseDate_(date);
  if (!before || SESSIONS.indexOf(session) < 0) return null;
  const classes = classKeys_(className);
  if (!classes.length) return null;
  const since = addDays_(before, -365);
  const rows = withHistory_(readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows, since).filter(function (r) {
    if (String(r['操作老師']).trim() !== account && String(r['代訂對象老師'] || '').trim() !== account) return false;
    const d = toDate_(r['使用日期']);
    return d && d >= since && d < before;
  });
  const cands = groupOrders_(rows, account).filter(function (o) {
    if (o.status === '已取消' || sessionOf_(o.classTime) !== session) return false;
    if (!o.items.some(function (it) { return it.status !== '已取消'; })) return false;
    return classKeys_(o.className).some(function (c) { return classes.indexOf(c) >= 0; });
  });
  if (!cands.length) return null;
  const wd = before.getDay();
  cands.sort(function (a, b) {
    const sa = parseDate_(a.useDate).getDay() === wd ? 1 : 0, sb = parseDate_(b.useDate).getDay() === wd ? 1 : 0;
    return sa !== sb ? sb - sa : (a.useDate < b.useDate ? 1 : -1);
  });
  return cands[0];
}

/** 班級「109/110」「109、110」→ ['109','110']（全形數字轉半形） */
function classKeys_(s) {
  return String(s || '').replace(/[\uFF10-\uFF19]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .split(/[\/、,，\s]+/).map(function (x) { return x.trim(); }).filter(Boolean);
}

function cancelOrder(token, orderNo, reason) {
  const account = auth_(token);
  const isAdmin = isAdmin_(account);
  reason = clean_(reason, 80);
  let o0 = null; if (!isAdmin) try { o0 = orderOf_(String(orderNo || '').trim()); } catch (e) {}
  const res = cancelOrderChecked_(account, isAdmin, orderNo);
  if (!isAdmin) try { actOrderEdit_(o0, 'cancel', reason ? ['原因：' + reason] : []); } catch (e) { console.error('動態：' + e.message); }
  const what = ['取消整張訂單' + (reason ? '（原因：' + reason + '）' : '')];
  try { logOrderEdit_(String(orderNo || '').trim(), account, what); } catch (e) { console.error(e.message); }
  if (isAdmin) notifyTeacherOfEdit_(String(orderNo || '').trim(), account, what);
  return res;
}

// ---- 📜 老師操作紀錄：老師說有訂、系統卻沒有時，查他到底做了什麼 ----

/**
 * 管理者：某位老師 from～to（操作的日期）做過的事，照時間排：登入、送出失敗（沒填完整、錯誤）、送出訂單、修改、取消、刪除、退單。
 * 資料來源：登入資訊、錯誤紀錄、訂單總表＋歷史訂單、修改紀錄、老師刪除（都是系統自動寫的，老師改不到）。
 */
function adminTeacherTrail(token, teacher, from, to) {
  fastReads_();
  auth_(token, true);
  teacher = clean_(teacher, 30);
  if (!teacher) throw new Error('請選老師。');
  const start = parseDate_(from) || addDays_(today_(), -14), end = addDays_(parseDate_(to) || today_(), 1);
  if (end <= start) throw new Error('結束日期要在開始日期之後。');
  if ((end - start) / 86400000 > 120) throw new Error('一次最多查 120 天。');
  const out = [], has = function (name) { const sh = ss_().getSheetByName(name); return sh && sh.getLastRow() >= 2; };
  const tm = function (v) { const d = v instanceof Date ? v : errTime_(v); return d instanceof Date && !isNaN(d) ? d : null; };
  const add = function (d, type, text, extra) {
    if (!d || d < start || d >= end) return;
    out.push(Object.assign({ t: d.getTime(), time: Utilities.formatDate(d, tz_(), 'yyyy/MM/dd HH:mm:ss'), type: type, text: text }, extra || {}));
  };
  const mine = function (v) { return String(v || '').trim() === teacher; };
  if (has(SHEET.logins)) readTable_(SHEET.logins, ['登入時間', '帳號']).rows.forEach(function (r) {
    if (mine(r['帳號'])) add(tm(r['登入時間']), /成功/.test(String(r['結果'])) ? '登入' : '登入失敗', String(r['結果'] || ''));
  });
  if (has(SHEET.errors)) readTable_(SHEET.errors, ['時間', '帳號']).rows.forEach(function (r) {
    if (!mine(r['帳號'])) return;
    const fn = String(r['功能'] || ''), msg = String(r['訊息'] || '').replace(/^Error:\s*/, '');
    const send = /送出訂單|submitOrder/.test(fn), unsent = fn === '料單沒送出';
    add(tm(r['時間']), unsent ? '📝 填了沒送出' : send ? '⚠ 送出失敗' : '系統訊息', (send || unsent ? '' : fn + '：') + msg, { page: String(r['畫面'] || '').split('｜')[0] });
  });
  // 訂單：送出時間在這段期間的（也列上課日期在這段期間、但比較早送出的，方便對）
  const orders = groupOrders_(withHistory_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows, addDays_(start, -60)), null)
    .filter(function (o) { return mine(o.teacher) || mine(o.onBehalfOf); });
  const byNo = {};
  orders.forEach(function (o) {
    byNo[o.orderNo] = o;
    const live = o.items.filter(function (i) { return i.status !== '已取消'; }).length;
    const desc = '上課 ' + shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.classTime || '') + '・' + (o.className || '') + '・' + (o.project || '（沒填實作項目）') + '・' + (live || o.items.length) + ' 項・現在狀態：' + o.status +
      (o.onBehalfOf ? (mine(o.teacher) ? '（幫 ' + o.onBehalfOf + ' 代訂）' : '（' + o.teacher + ' 代訂）') : '') + (o.student ? '・訂的學生：' + o.student : '');
    add(parseDateTime_(o.submitted) || tm(o.submitted), '✅ 送出訂單', desc, { orderNo: o.orderNo });
  });
  if (has(SHEET.edits)) readTable_(SHEET.edits, ['時間', '訂單編號']).rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim(), who = String(r['修改人'] || ''), text = String(r['內容'] || '');
    if (!mine(who) && !byNo[no]) return;
    const type = /(^|；)退單/.test(text) ? '退單' : /取消整張訂單|整張取消/.test(text) ? '取消訂單' : /老師刪除訂單/.test(text) ? '刪除訂單' : '修改訂單';
    add(tm(r['時間']), type, (mine(who) ? '' : who + '：') + text, { orderNo: no });
  });
  if (has(SHEET.skips)) readTable_(SHEET.skips, ['老師', '日期', '時段']).rows.forEach(function (r) {
    if (!mine(r['老師']) || String(r['標記'] || '').trim() === '已叫料') return;
    const by = String(r['標記人'] || '').trim();
    add(tm(r['標記時間']), '不用訂貨', '上課 ' + shortDateTw_(toDate_(r['日期'])) + ' ' + String(r['時段'] || '') + ' ' + String(r['課程'] || '') + (String(r['備註'] || '').trim() ? '・' + String(r['備註']).trim() : '・（沒寫原因）') + (by && by !== teacher ? '（' + by + ' 標記）' : ''));
  });
  if (has(SHEET.hidden)) readTable_(SHEET.hidden, ['訂單編號']).rows.forEach(function (r) {
    if (mine(r['老師'])) add(tm(r['刪除時間']), '刪除訂單', '老師自己刪除（刪除時狀態：' + String(r['原狀態'] || '') + '）', { orderNo: String(r['訂單編號']).trim() });
  });
  out.sort(function (a, b) { return a.t - b.t; });
  const n = function (ty) { return out.filter(function (x) { return x.type === ty; }).length; };
  return { teacher: teacher, from: dateStr_(start), to: dateStr_(addDays_(end, -1)), events: out,
    summary: { logins: n('登入'), sent: n('✅ 送出訂單'), failed: n('⚠ 送出失敗'), unsent: n('📝 填了沒送出'), edits: n('修改訂單'), cancels: n('取消訂單') + n('刪除訂單') } };
}




/** 老師刪掉的訂單：{ 訂單編號: { by, time } } */
function hiddenOrders_() {
  return memo_('hiddenOrders', function () {
    const out = {};
    const sh = ss_().getSheetByName(SHEET.hidden);
    if (!sh || sh.getLastRow() < 2) return out;
    readTable_(SHEET.hidden, ['訂單編號']).rows.forEach(function (r) {
      out[String(r['訂單編號']).trim()] = { by: String(r['老師'] || ''), time: fmtDateTime_(r['刪除時間']) };
    });
    return out;
  });
}

/**
 * 老師刪除自己的訂單（老師那邊看不到，管理者照樣看得到）。
 * 待處理、還沒截止 → 先取消再刪（規則跟取消一樣）；已取消 → 直接刪；已審核、已叫貨 → 不能刪，請找管理者。
 */
function deleteMyOrder(token, orderNo) {
  const account = auth_(token);
  orderNo = clean_(orderNo, 30);
  const rows = readTable_(SHEET.orders, ['訂單編號']).rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo; });
  if (!rows.length) throw new Error('找不到這張訂單（上課日期太久以前的訂單不能刪除）。');
  const r0 = rows[0];
  if (String(r0['操作老師']).trim() !== account && String(r0['代訂對象老師'] || '').trim() !== account) throw new Error('只能刪除自己的訂單。');
  if (hiddenOrders_()[orderNo]) return { ok: true };
  const live = rows.filter(function (x) { return String(x['狀態']).trim() !== '已取消'; });
  const was = live.length ? String(live[0]['狀態']).trim() : '已取消';
  if (live.length) {
    if (live.some(function (x) { return String(x['狀態']).trim() !== '待處理'; })) throw new Error('這張訂單已經在處理（已審核或已叫貨），不能自己刪除，請聯絡管理者。');
    cancelOrderChecked_(account, false, orderNo);   // 已過截止會擋下來
    try { logOrderEdit_(orderNo, account, ['老師刪除訂單']); } catch (e) { console.error(e.message); }
  }
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(ensureSheet_(SHEET.hidden, HIDDEN_HEADERS), HIDDEN_HEADERS);
    appendRows_(SHEET.hidden, [{ '訂單編號': orderNo, '老師': account, '刪除時間': new Date(), '原狀態': was }], { '刪除時間': 'yyyy/mm/dd hh:mm' });
  } finally {
    lock.releaseLock();
  }
  return { ok: true, cancelled: !!live.length };
}

/** 老師：把自己所有「已取消」的訂單一次從我的訂單移除（管理者照樣看得到） */
function deleteMyCancelled(token) {
  const account = auth_(token);
  const hidden = hiddenOrders_();
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    return String(r['操作老師']).trim() === account || String(r['代訂對象老師'] || '').trim() === account;
  });
  const nos = groupOrders_(rows, account).filter(function (o) { return o.status === '已取消' && !hidden[o.orderNo]; }).map(function (o) { return o.orderNo; });
  if (!nos.length) return { count: 0 };
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(ensureSheet_(SHEET.hidden, HIDDEN_HEADERS), HIDDEN_HEADERS);
    const now = new Date();
    appendRows_(SHEET.hidden, nos.map(function (no) { return { '訂單編號': no, '老師': account, '刪除時間': now, '原狀態': '已取消' }; }), { '刪除時間': 'yyyy/mm/dd hh:mm' });
  } finally {
    lock.releaseLock();
  }
  return { count: nos.length };
}

function cancelOrderChecked_(account, isAdmin, orderNo) {
  return updateOrderStatus_(orderNo, '已取消', function (rows) {
    if (isAdmin) return;
    const r = rows[0];
    if (String(r['操作老師']).trim() !== account && String(r['代訂對象老師'] || '').trim() !== account) {
      throw new Error('只能取消自己的訂單。');
    }
    if (rows.some(function (x) { return String(x['狀態']).trim() !== '待處理'; })) {
      throw new Error('這張訂單已經在處理，無法自行取消，請聯絡管理者。');
    }
    if (isLocked_(toDate_(r['使用日期']), account)) {
      throw new Error('這張訂單的上課週已過訂貨截止時間，無法取消，請聯絡管理者。');
    }
  });
}

// =====================================================================
// 管理者
// =====================================================================

/** 指定上課日期的所有訂單。 */
/** lite：廠商訂貨單（①②③④）用，不需要課表比對、修改紀錄、列印紀錄，少讀幾個分頁比較快 */
function adminGetOrders(token, from, to, lite) { return prof_('adminGetOrders', function () { const r = adminGetOrders0_(token, from, to, lite); if (!lite) supaSnap_(token, 'O', String(from) + '|' + String(to || ''), r); return r; }); }
function adminGetOrders0_(token, from, to, lite) {
  fastReads_();
  auth_(token, true);
  if (!lite) { const T7 = [SHEET.orders, SHEET.purchase, SHEET.prints, '銷貨單明細', SHEET.items, SHEET.flags, '驗收扣除']; mirrorPrefetch_(T7); prefetchTables_(T7); }
  let start = parseDate_(from);
  let end = parseDate_(to) || start;
  if (!start) throw new Error('請選擇日期。');
  if (end < start) { const t = start; start = end; end = t; }
  const all = readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows;
  const rows = withHistory_(all, start).filter(function (r) {
    const d = toDate_(r['使用日期']);
    return d && d >= start && d <= end;
  });
  const list = groupOrders_(rows, null).sort(function (a, b) {
    return a.useDate === b.useDate ? (a.orderNo < b.orderNo ? -1 : 1) : (a.useDate < b.useDate ? -1 : 1);
  });
  if (lite) return list;
  try { markOddQty_(list, all); } catch (e) { console.error('markOddQty_ ' + e.message); }
  const nos = list.map(function (o) { return o.orderNo; });
  const edits = orderEditsFor_(nos), printed = printedFor_(nos), flags = flagsFor_(nos), places = placesFor_(nos), hidden = hiddenOrders_();
  list.forEach(function (o) { o.edits = edits[o.orderNo] || []; o.printed = printed[o.orderNo] || null; o.flag = flags.orders[o.orderNo] || null; o.itemFlags = flags.items[o.orderNo] || {}; o.place = places[o.orderNo] || null; o.deleted = hidden[o.orderNo] || null; });
  try { matchLessons_(list, start, end); } catch (e) { console.error('matchLessons_ ' + e.message); }
  try { attachSlipPrices_(list); } catch (e) { console.error('attachSlipPrices_ ' + e.message); }
  try { attachCourse_(list, null); } catch (e) { console.error('attachCourse_ ' + e.message); }
  try { attachDeducted_(list); } catch (e) { console.error('attachDeducted_ ' + e.message); }
  try { attachShort_(list); } catch (e) { console.error('attachShort_ ' + e.message); }
  return list;
}

/**
 * 每張訂單對照課表：o.lesson = { match: [課], near: [同一週這位老師的其他課（含叫料狀態）], known: 課表上有沒有這位老師 }。
 * 老師的日期、時段、班級填錯時，管理者一眼就看得出來是哪一堂課。other＝同時段有課但班級不一樣；near 裡 guess＝班級一樣，應該是這堂。
 */
function matchLessons_(list, start, end) {
  if (!list.length) return;
  const mon = addDays_(start, -((start.getDay() + 6) % 7)), fri = addDays_(end, (5 - end.getDay() + 7) % 7);
  const lessons = lessonsBetween_(mon, fri, null);
  const st = lessonStatusMaps_(mon, fri);
  const teachers = {};
  readSchedule_().forEach(function (x) { teachers[x.teacher] = true; });
  readMyLessonRows_().forEach(function (x) { teachers[x.teacher] = true; });
  lessons.forEach(function (x) { teachers[x.teacher] = true; });
  const weekOf = function (ds) { const d = parseDate_(ds); return dateStr_(addDays_(d, -((d.getDay() + 6) % 7))); };
  const brief = function (x) {
    const k = x.teacher + '|' + x.date + '|' + x.session;
    return { date: x.date, session: x.session, course: x.course, room: x.room, className: x.className, source: x.source,
      status: st.have[k] ? 'ordered' : st.manual[k] ? 'manual' : st.skip[k] ? 'skipped' : holidayFor_(x.date, x.className, x.course) ? 'holiday' : mergedOrderOf_(x, st.list) ? 'ordered' : 'todo' };
  };
  list.forEach(function (o) {
    if (isReturn_(o.project)) { o.lesson = null; return; }   // 還料單不對課表
    if (o.status === '已取消') return;
    const who = o.onBehalfOf || o.teacher, ses = sessionOf_(o.classTime), wk = weekOf(o.useDate);
    const mine = lessons.filter(function (x) { return x.teacher === who; });
    const slot = mine.filter(function (x) { return x.date === o.useDate && x.session === ses; }), on = classNums_(o.className);
    // 同一個時段有課、但班級完全不一樣（109 班的單寫成 1/6，那個時段其實是 309/310）→ 不算對到
    const same = function (x) { const ln = classNums_(x.className); return !on.length || !ln.length || ln.some(function (c) { return on.indexOf(c) >= 0; }); };
    const match = slot.filter(same);
    o.lesson = { teacher: who, session: ses, known: !!teachers[who], match: match.map(brief), other: match.length ? [] : slot.map(brief),
      near: match.length ? [] : mine.filter(function (x) { return weekOf(x.date) === wk; }).map(function (x) { const b = brief(x); if (on.length && classNums_(x.className).length && same(x)) b.guess = true; return b; }) };
  });
}

/**
 * 數量、單位可能打錯（例如 5 顆打成 35 顆、2 斤打成 2 公斤）：跟這項食材以前的訂單比。
 * 比平常（中位數）多 3 倍以上，或大家幾乎都用別的單位 → it.qtyWarn 寫原因，o.qtyWarn＝幾項。只提醒管理者，不擋老師送單。
 */
const QTY_GRAMS_ = { 'g': 1, '公斤': 1000, '斤': 600, '兩': 37.5 };
function markOddQty_(list, rows) {
  const stat = {};
  rows.forEach(function (r) {
    if (String(r['狀態']).trim() === '已取消') return;
    const name = String(r['食材名稱'] || '').trim(), unit = String(r['單位'] || '').trim(), q = Number(r['數量']) || 0;
    if (!name || !unit || q <= 0) return;
    const s = stat[name] || (stat[name] = { units: {}, n: 0, vals: {} });
    s.n++;
    s.units[unit] = (s.units[unit] || 0) + 1;
    const g = QTY_GRAMS_[unit], k = g ? 'g' : unit;
    (s.vals[k] || (s.vals[k] = [])).push(g ? q * g : q);
  });
  const median = function (a) { a = a.slice().sort(function (x, y) { return x - y; }); const m = a.length >> 1; return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; };
  const fmt = function (v) { return String(Math.round(v * 100) / 100); };
  list.forEach(function (o) {
    if (o.status === '已取消') return;
    let n = 0;
    o.items.forEach(function (it) {
      const s = stat[String(it.name).trim()];
      if (!s || it.status === '已取消' || !(it.qty > 0)) return;
      const why = [];
      // 單位：至少 5 筆、8 成以上用同一種單位，這張卻用別的
      const top = Object.keys(s.units).sort(function (a, b) { return s.units[b] - s.units[a]; })[0];
      if (s.n >= 5 && top !== it.unit && s.units[top] / s.n >= 0.8) why.push('平常用「' + top + '」');
      // 數量：同一種單位（重量換成克比）至少 3 筆，超過中位數 3 倍
      const g = QTY_GRAMS_[it.unit], vals = s.vals[g ? 'g' : it.unit];
      if (vals && vals.length >= 3) {
        const m = median(vals), v = g ? it.qty * g : it.qty;
        if (m > 0 && v >= m * 3) why.push('平常約 ' + fmt(g ? m / g : m) + ' ' + it.unit);
      }
      if (why.length) { it.qtyWarn = why.join('，'); n++; }
    });
    if (n) o.qtyWarn = n;
  });
}

/** 這些訂單最後一次在訂單彙整列印的時間和列印人：{ 訂單編號: { time, who } } */
/** 還沒解決的異常標記：{ orders: { 訂單編號: { note, by, time } }, items: { 訂單編號: { 食材名稱: { note, by, time } } } } */
function flagsFor_(orderNos) {
  const out = { orders: {}, items: {} };
  const sh = ss_().getSheetByName(SHEET.flags);
  if (!sh || sh.getLastRow() < 2 || !orderNos.length) return out;
  const want = {};
  orderNos.forEach(function (n) { want[n] = true; });
  readTable_(SHEET.flags, ['訂單編號', '狀態']).rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim();
    if (!want[no] || String(r['狀態']).trim() !== '異常') return;
    const f = { note: String(r['說明'] || ''), by: String(r['標記人'] || ''), time: fmtDateTime_(r['標記時間']) }, item = String(r['食材'] || '').trim();
    if (item) (out.items[no] = out.items[no] || {})[item] = f; else out.orders[no] = f;
  });
  return out;
}

/** 管理者：某一張訂單的某一樣食材勾「異常」（on）或取消，只有管理者看得到、不影響叫貨 */
function adminSetItemFlag(token, orderNo, item, on, note) {
  const who = auth_(token, true);
  orderNo = clean_(orderNo, 30); item = clean_(item, 40); note = clean_(note, 200);
  if (!orderNo || !item) throw new Error('缺少訂單編號或食材。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(ensureSheet_(SHEET.flags, FLAG_HEADERS), FLAG_HEADERS);
    const t = readTable_(SHEET.flags, ['訂單編號', '狀態', '食材']);
    const open = t.rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo && String(r['食材']).trim() === item && String(r['狀態']).trim() === '異常'; });
    if (!on) { open.forEach(function (r) { setCells_(t, r._row, { '狀態': '已解決', '解決時間': new Date(), '解決人': who }); }); return { flag: null }; }
    if (open.length) setCells_(t, open[0]._row, { '說明': note, '標記人': who, '標記時間': new Date() });
    else appendRows_(SHEET.flags, [{ '訂單編號': orderNo, '食材': item, '說明': note, '標記人': who, '標記時間': new Date(), '狀態': '異常' }], { '標記時間': 'yyyy/mm/dd hh:mm' });
    return { flag: { note: note, by: who, time: fmtDateTime_(new Date()) } };
  } finally {
    lock.releaseLock();
  }
}

/** 管理者：標記訂單異常（note）或解除（resolve = true）。不改訂單狀態，叫貨照常 */
function adminSetFlag(token, orderNo, note, resolve) {
  const who = auth_(token, true);
  orderNo = clean_(orderNo, 30);
  if (!orderNo) throw new Error('缺少訂單編號。');
  note = clean_(note, 200);
  if (!resolve && !note) throw new Error('請寫異常說明，例如：數量看起來不對、要問老師。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.flags, FLAG_HEADERS);
    ensureHeaders_(sheet_(SHEET.flags), FLAG_HEADERS);
    const t = readTable_(SHEET.flags, ['訂單編號', '狀態']);
    const open = t.rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo && !String(r['食材'] || '').trim() && String(r['狀態']).trim() === '異常'; });
    if (resolve) {
      open.forEach(function (r) { setCells_(t, r._row, { '狀態': '已解決', '解決時間': new Date(), '解決人': who }); });
      if (note) open.forEach(function (r) { setCell_(t, r._row, '說明', String(r['說明'] || '') + '（解決：' + note + '）'); });
      return { flag: null };
    }
    if (open.length) {
      setCells_(t, open[0]._row, { '說明': note, '標記人': who, '標記時間': new Date() });
    } else {
      appendRows_(SHEET.flags, [{ '訂單編號': orderNo, '說明': note, '標記人': who, '標記時間': new Date(), '狀態': '異常' }], { '標記時間': 'yyyy/mm/dd hh:mm' });
    }
    return { flag: { note: note, by: who, time: fmtDateTime_(new Date()) } };
  } finally {
    lock.releaseLock();
  }
}

function printedFor_(orderNos) {
  const out = {};
  const sh = ss_().getSheetByName(SHEET.prints);
  if (!sh || sh.getLastRow() < 2 || !orderNos.length) return out;
  const want = {};
  orderNos.forEach(function (n) { want[n] = true; });
  readTable_(SHEET.prints, ['訂單編號', '列印時間']).rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim();
    if (want[no]) out[no] = { time: fmtDateTime_(r['列印時間']), who: String(r['列印人'] || '') };
  });
  return out;
}

/** 管理者在訂單彙整按了列印：記下這幾張訂單的列印時間（同一張只留最後一次） */
function adminMarkPrinted(token, orderNos) {
  const admin = auth_(token, true);
  const nos = (Array.isArray(orderNos) ? orderNos : []).map(function (n) { return String(n || '').trim(); }).filter(Boolean);
  if (!nos.length) return {};
  if (nos.length > 500) throw new Error('一次最多記錄 500 張。');
  const now = new Date();
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.prints, PRINT_HEADERS);
    const t = readTable_(SHEET.prints, ['訂單編號']);
    const at = {};
    t.rows.forEach(function (r) { at[String(r['訂單編號']).trim()] = r._row; });
    const add = [];
    nos.forEach(function (no) {
      if (at[no]) { setCell_(t, at[no], '列印時間', now); setCell_(t, at[no], '列印人', admin); }
      else { add.push({ '訂單編號': no, '列印時間': now, '列印人': admin }); at[no] = -1; }
    });
    if (add.length) appendRows_(SHEET.prints, add, { '列印時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const out = {};
  nos.forEach(function (no) { out[no] = { time: fmtDateTime_(now), who: admin }; });
  return out;
}

/** 管理者改上課資訊：{ teacher（這張是哪位老師的課）, className, room, project, groups, classTime, useDate }，只改有給的欄位。沒有要改的回傳 null。 */
function orderInfoSet_(info) {
  if (!info || typeof info !== 'object') return null;
  const set = {};
  if (info.teacher !== undefined) {
    const v = clean_(info.teacher, 30);
    if (!v || !readTable_(SHEET.accounts, ['帳號', '啟用']).rows.some(function (r) { return String(r['帳號']).trim() === v && isTrue_(r['啟用']); })) throw new Error('請從清單選老師（帳號要是啟用的）。');
    set['代訂對象老師'] = v;   // 是誰送的（操作老師）不改，只改「這張是誰的課」
  }
  if (info.classTime !== undefined) {
    const v = clean_(info.classTime, 12);
    if (!CLASS_TIME_PATTERN.test(v)) throw new Error('請選擇上課時間（上午／下午／夜間）。');
    set['上課時間'] = v;
  }
  if (info.useDate !== undefined) {
    const d = parseDate_(info.useDate);
    if (!d) throw new Error('上課日期不正確。');
    if (d.getDay() === 0 || d.getDay() === 6) throw new Error('上課日期是週末，廠商不送貨，請改選平日。');
    set['使用日期'] = d;
    set['星期'] = '星期' + WEEKDAY[d.getDay()];
  }
  if (info.className !== undefined) {
    const v = clean_(info.className, 30);
    if (!v) throw new Error('上課班級不能空白。');
    set['上課班級'] = v;
  }
  if (info.room !== undefined) set['上課教室'] = clean_(info.room, 20);
  if (info.project !== undefined) {
    const v = clean_(info.project, 60);
    if (!v) throw new Error('實作項目不能空白。');
    set['實作項目'] = v;
  }
  if (info.groups !== undefined) {
    if (info.groups === '' || info.groups === null) set['組數'] = '';
    else {
      const g = Number(info.groups);
      if (!Number.isInteger(g) || g < 1 || g > MAX_GROUPS) throw new Error('組數需為 1 到 ' + MAX_GROUPS + ' 的整數。');
      set['組數'] = g;
    }
  }
  return Object.keys(set).length ? set : null;
}

// ---- 修改紀錄：老師修改／取消訂單、管理者修改明細，每次記一列（時間、修改人、改了什麼） ----

/** 讀一張訂單（目前的訂單總表） */
function orderOf_(orderNo) {
  const rows = readTable_(SHEET.orders, ['訂單編號']).rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo; });
  return rows.length ? groupOrders_(rows, null)[0] : null;
}

/** 比對修改前後：上課資訊、刪除／新增的品項、數量、有貨。回傳每一項變更的文字。 */
function diffOrders_(a, b) {
  if (!a || !b) return [];
  const lines = [];
  const day = function (v) { const d = parseDate_(v); return d ? shortDateTw_(d) : String(v || ''); };
  const ta = a.onBehalfOf || a.teacher, tb = b.onBehalfOf || b.teacher;
  if (ta !== tb) lines.push('老師 ' + ta + ' → ' + tb);
  [['useDate', '日期', day], ['classTime', '上課時間'], ['className', '班級'], ['room', '教室'], ['project', '實作項目'], ['groups', '組數'], ['dept', '科別']]
    .forEach(function (f) {
      const x = String(a[f[0]] == null ? '' : a[f[0]]), y = String(b[f[0]] == null ? '' : b[f[0]]);
      if (x !== y) lines.push(f[1] + ' ' + (f[2] ? f[2](x) : x || '（空白）') + ' → ' + (f[2] ? f[2](y) : y || '（空白）'));
    });
  const num = function (n) { return String(Math.round(n * 100) / 100); };
  const q = function (e, n) { return e.tool ? '×' + num(n) : ' ' + num(n) + e.unit; };
  const agg = function (o) {
    const m = {};
    o.items.forEach(function (it) {
      if (it.status === '已取消') return;
      const tool = it.id === TOOL_ID;
      const k = (tool ? '器具|' : '') + it.name + '|' + (tool ? '' : it.unit);
      const e = m[k] = m[k] || { label: (tool ? '器具「' + it.name + '」' : it.name), unit: tool ? '' : it.unit, tool: tool, qty: 0, noOrder: it.noOrder };
      e.qty += it.qty;
    });
    return m;
  };
  const A = agg(a), B = agg(b);
  const removed = [], added = [];
  Object.keys(A).forEach(function (k) {
    const x = A[k], y = B[k];
    if (!y) { removed.push(x); return; }
    if (x.qty !== y.qty) lines.push(x.label + q(x, x.qty) + ' →' + q(y, y.qty));
    if (!x.noOrder !== !y.noOrder) lines.push(x.label + (y.noOrder ? ' 改成有貨' : ' 改成要叫貨'));
  });
  Object.keys(B).forEach(function (k) { if (!A[k]) added.push(B[k]); });
  // 同一樣食材只換了單位：寫成「洋蔥 3斤 → 3公斤」
  removed.forEach(function (x) {
    const i = added.findIndex(function (y) { return !x.tool && !y.tool && y.label === x.label; });
    if (i >= 0) { lines.push(x.label + q(x, x.qty) + ' → ' + q(added[i], added[i].qty).trim()); added.splice(i, 1); }
    else lines.push('刪除 ' + x.label + q(x, x.qty));
  });
  added.forEach(function (y) { lines.push('新增 ' + y.label + q(y, y.qty)); });
  return lines;
}

function logOrderEdit_(orderNo, who, changes, reason) {
  if (!changes.length) return;   // 按了儲存但沒改東西，不記
  reason = clean_(reason, 100);
  ensureSheet_(SHEET.edits, EDIT_HEADERS);
  appendRows_(SHEET.edits, [{ '時間': new Date(), '訂單編號': orderNo, '修改人': who, '內容': (CUR_STUDENT_ ? '［' + CUR_STUDENT_ + '］' : '') + (reason ? '原因：' + reason + '；' : '') + changes.join('；') }],
    { '時間': 'yyyy/mm/dd hh:mm:ss' });
}

/** { 訂單編號: [{ time, who, text }] }，依時間排序 */
function orderEditsFor_(orderNos) {
  const out = {};
  const sh = ss_().getSheetByName(SHEET.edits);
  if (!sh || sh.getLastRow() < 2 || !orderNos.length) return out;
  const want = {};
  orderNos.forEach(function (n) { want[n] = true; });
  readTable_(SHEET.edits, ['時間', '訂單編號']).rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim();
    if (!want[no]) return;
    (out[no] = out[no] || []).push({ time: fmtDateTime_(errTime_(r['時間'])), who: String(r['修改人'] || ''), text: String(r['內容'] || '') });
  });
  Object.keys(out).forEach(function (k) { out[k].sort(function (x, y) { return x.time < y.time ? -1 : 1; }); });
  return out;
}

function adminSetStatus(token, orderNo, status) {
  const admin = auth_(token, true);
  if (ORDER_STATUSES.indexOf(status) < 0) throw new Error('狀態不正確。');
  const res = updateOrderStatus_(orderNo, status, null, status === '已審核' ? admin : null);
  if (status === '已取消') {
    try { logOrderEdit_(String(orderNo || '').trim(), admin, ['取消整張訂單']); } catch (e) { console.error(e.message); }
    return { result: res, notify: notifyTeacherOfEdit_(String(orderNo || '').trim(), admin, ['取消整張訂單']) };
  }
  return { result: res, notify: '' };
}

/** 管理者：勾選的訂單一次審核（只改還是「待處理」的品項；別人剛改過狀態的不動） */
function adminApproveMany(token, orderNos) {
  const admin = auth_(token, true);
  return approveOrderNos_(orderNos, admin);
}

function approveOrderNos_(orderNos, admin) {
  const want = {};
  (orderNos || []).slice(0, 300).forEach(function (no) { want[String(no).trim()] = true; });
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '狀態']);
    const done = {};
    const nums = t.rows.filter(function (r) {
      const no = String(r['訂單編號']).trim();
      if (!want[no] || String(r['狀態']).trim() !== '待處理') return false;
      done[no] = true;
      return true;
    }).map(function (r) { return r._row; }).sort(function (a, b) { return a - b; });
    if (!nums.length) return { done: [] };
    memoClear_();
    // 同一張訂單的列通常連在一起：連續的列一次寫，比一格一格快很多
    const writeCol = function (h, v) {
      const c = t.cols[h];
      if (c === undefined) return;
      for (let i = 0; i < nums.length;) {
        let j = i;
        while (j + 1 < nums.length && nums[j + 1] === nums[j] + 1) j++;
        wrSet_(t.sheet.getRange(nums[i], c, j - i + 1, 1), nums.slice(i, j + 1).map(function () { return [v]; }));
        i = j + 1;
      }
    };
    writeCol('狀態', '已審核');
    writeCol('審核人', admin);
    SpreadsheetApp.flush();
    return { done: Object.keys(done) };
  } finally {
    lock.releaseLock();
  }
}

// ---- 廠商不賣的東西（跟網頁 NO_SELL_RULES 一樣）：老師加入時跳提醒，一樣要訂就讓他訂；自動審核會留給管理者看 ----
const NO_SELL_RULES = [{ vendor: /肉商/, name: /牛(?!奶|油|番茄|蒡|乳|軋)/, text: '肉商沒有賣牛肉' }];
function noSellText_(name, vendor) {
  const r = NO_SELL_RULES.find(function (x) { return x.vendor.test(String(vendor || '')) && x.name.test(String(name || '')); });
  return r ? r.text : '';
}

// ---- 數量檢查：跟同一樣食材以前的料單比（換成一組的量），差太多、單位怪、一組／全班搞混就提醒 ----
const QTY_W_ = { 'g': 1, '兩': 37.5, '斤': 600, '公斤': 1000 };
const QTY_V_ = { 'ml': 1, '公升': 1000, 'T': 15, 't': 5, '杯': 240 };
const QTY_HI_GROUP = 4, QTY_HI_CLASS = 6;   // 一組的量差 4 倍、整班的量差 6 倍以上才提醒
/** 單位分類：重量（換成 g）、容量（換成 ml），其他每個單位自己一類（顆、包…） */
function qtyFam_(unit) {
  const u = normUnit_(unit);
  return QTY_W_[u] ? { fam: '重量', f: QTY_W_[u] } : QTY_V_[u] ? { fam: '容量', f: QTY_V_[u] } : { fam: u || '（沒有單位）', f: 1 };
}
function median_(a) {
  const s = a.slice().sort(function (x, y) { return x - y; }), m = s.length >> 1;
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}
/**
 * 每樣食材以前（約 13 個月）的常見量：{ 食材ID: { n, fams: { 單位分類: 次數 }, pg: { 分類: 一組的量中位數 }, raw: { 分類: 一張訂單的量中位數 } } }
 * 只算有 4 筆以上的；結果存快取 1 小時。
 */
let QTY_STATS_ = null;   // 同一次執行只算一次（快取放不下時也不會重算）
function qtyStats_() {
  if (QTY_STATS_) return QTY_STATS_;
  const cache = CacheService.getScriptCache();
  try { const c = cache.get('qtyStats1'); if (c) return QTY_STATS_ = JSON.parse(c); } catch (e) {}
  const since = addDays_(today_(), -400);
  const acc = {};
  withHistory_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows, since).forEach(function (r) {
    const d = toDate_(r['使用日期']);
    if (!d || d < since || String(r['狀態']).trim() === '已取消' || isTrue_(r['不叫貨'])) return;
    const id = String(r['食材ID'] || '').trim(), q = Number(r['數量']), g = Number(r['組數']);
    if (!id || id === TOOL_ID || id === PENDING_ID || !(q > 0)) return;
    const f = qtyFam_(r['單位']), v = q * f.f;
    const a = acc[id] = acc[id] || { n: 0, fams: {}, pg: {}, raw: {} };
    a.n++;
    a.fams[f.fam] = (a.fams[f.fam] || 0) + 1;
    (a.raw[f.fam] = a.raw[f.fam] || []).push(v);
    if (g > 0) (a.pg[f.fam] = a.pg[f.fam] || []).push(v / g);
  });
  const out = {}, r4 = function (x) { return Math.round(x * 10000) / 10000; };
  Object.keys(acc).forEach(function (id) {
    const a = acc[id], o = { n: a.n, fams: a.fams, pg: {}, raw: {} };
    Object.keys(a.raw).forEach(function (k) { if (a.raw[k].length >= 4) o.raw[k] = r4(median_(a.raw[k])); });
    Object.keys(a.pg).forEach(function (k) { if (a.pg[k].length >= 4) o.pg[k] = r4(median_(a.pg[k])); });
    out[id] = o;
  });
  try { cache.put('qtyStats1', JSON.stringify(out), 3600); } catch (e) {}   // 太大（超過 100KB）放不進快取就算了
  return QTY_STATS_ = out;
}
/**
 * 檢查一張訂單的數量。lines：[{ id, name, qty, unit, noOrder }]；groups：組數。
 * 回傳 [{ name, kind: 'unit'｜'qty'｜'big', text }]（沒問題回傳 []）
 */
function qtyWarnings_(lines, groups, stats) {
  const out = [];
  groups = Number(groups) || 0;
  const fmt = function (x) { return String(Math.round(x * 100) / 100); };
  (lines || []).forEach(function (l) {
    if (!l || !l.id || l.id === TOOL_ID || l.noOrder) return;
    const q = Number(l.qty);
    if (!(q > 0)) return;
    const unit = String(l.unit || ''), f = qtyFam_(unit), v = q * f.f, s = l.id === PENDING_ID ? null : stats[l.id];
    const head = l.name + ' ' + fmt(q) + unit + '：';
    // 1. 單位：以前 8 成以上都用別種單位，這次的單位一次都沒出現過（檸檬 3g、小黃瓜 7g）
    if (s && s.n >= 4 && !s.fams[f.fam]) {
      const top = Object.keys(s.fams).sort(function (a, b) { return s.fams[b] - s.fams[a]; })[0];
      if (s.fams[top] / s.n >= 0.8) {
        out.push({ name: l.name, kind: 'unit', text: head + '以前都用「' + (top === '重量' ? '斤、兩、g' : top === '容量' ? 'ml、T' : top) + '」，單位是不是選錯了？' });
        return;
      }
    }
    // 2. 數量：跟以前一組（或一張訂單）的量比
    let ratio = 0, usual = '', perGroup = false;
    if (s && groups > 0 && s.pg[f.fam]) { ratio = v / groups / s.pg[f.fam]; usual = '平常一組約 ' + fmt(s.pg[f.fam] / f.f) + unit; perGroup = true; }
    else if (s && s.raw[f.fam]) { ratio = v / s.raw[f.fam]; usual = '平常一張約 ' + fmt(s.raw[f.fam] / f.f) + unit; }
    if (ratio) {
      const hi = perGroup ? QTY_HI_GROUP : QTY_HI_CLASS;
      if (ratio < hi && ratio > 1 / hi) return;
      let hint = '';
      if (perGroup && groups >= 3 && Math.abs(ratio - groups) / groups <= 0.35) hint = '是不是全班的量又乘了組數？';
      else if (perGroup && groups >= 3 && Math.abs(1 / ratio - groups) / groups <= 0.35) hint = '是不是只填了一組的量？全班要再乘 ' + groups + ' 組。';
      else if (ratio >= 8 && f.fam !== '重量' && f.fam !== '容量' && q >= 50) hint = '是不是想打「' + fmt(q) + ' g（克）」，單位沒改到？';
      else if (ratio >= 8) hint = '是不是多打了 0，或單位選錯（g／公斤／斤）？';
      out.push({ name: l.name, kind: 'qty', text: head + (ratio > 1 ? '比平常多約 ' + Math.round(ratio) + ' 倍' : '只有平常的約 1/' + Math.round(1 / ratio)) +
        '（' + usual + (perGroup ? '，這次 ' + groups + ' 組' : '') + '）' + (hint ? '，' + hint : '') });
      return;
    }
    // 3. 沒有以前的紀錄：只擋很誇張的（超過 30 公斤、30 公升、300 個）
    if ((f.fam === '重量' && v > 30000) || (f.fam === '容量' && v > 30000) || (f.f === 1 && f.fam !== '重量' && f.fam !== '容量' && q > 300)) {
      out.push({ name: l.name, kind: 'big', text: head + '數量很大' + (f.fam === '重量' ? '（約 ' + fmt(v / 1000) + ' 公斤）' : f.fam === '容量' ? '（約 ' + fmt(v / 1000) + ' 公升）' : '') + '，請確認沒有多打 0 或選錯單位。' });
    }
  });
  return out;
}
/** 老師送出前檢查數量（不擋送出，只回傳提醒）。payload：{ groups, items: [{ id, name, qty, unit, noOrder }] } */
function checkOrderQty(token, payload) {
  auth_(token);
  const p = payload || {};
  const lines = (Array.isArray(p.items) ? p.items : []).slice(0, MAX_ITEMS_PER_ORDER).map(function (it) {
    return { id: String(it && it.id || '').trim(), name: clean_(it && it.name, 40), qty: Number(it && it.qty), unit: clean_(it && it.unit, 10), noOrder: !!(it && it.noOrder) };
  });
  try { return qtyWarnings_(lines, p.groups, qtyStats_()); } catch (e) { console.error('數量檢查 ' + e.message); return []; }
}
/** 管理者：用最近 days 天的訂單試算，看數量檢查會提醒幾張（調整門檻用） */
function adminQtyCheckTrial(token, days) {
  auth_(token, true);
  days = Math.min(Math.max(Number(days) || 28, 7), 120);
  const stats = qtyStats_();
  const from = addDays_(today_(), -days), to = addDays_(today_(), 30);
  const orders = ordersBetween_(from, to).filter(function (o) { return o.status !== '已取消'; });
  const hits = [];
  orders.forEach(function (o) {
    const w = qtyWarnings_(o.items.filter(function (i) { return i.status !== '已取消'; }), o.groups, stats);
    if (w.length) hits.push({ orderNo: o.orderNo, date: o.useDate, teacher: o.onBehalfOf || o.teacher, className: o.className, project: o.project, warnings: w.map(function (x) { return x.text; }) });
  });
  return { days: days, orders: orders.length, flagged: hits.length, items: hits.reduce(function (s, h) { return s + h.warnings.length; }, 0), list: hits };
}

/** 一張料單要人確認的地方 [{ k: 種類, t: 說明 }]（自動審核、問題總整理共用）。seen＝dupKey_ 出現幾次 */
function dupKey_(o) { return (o.onBehalfOf || o.teacher) + '|' + o.useDate + '|' + o.classTime + '|' + o.className; }
function orderWhy_(o, flags, seen, stats) {
  const act = o.items.filter(function (i) { return i.status !== '已取消'; });
  const food = act.filter(function (i) { return i.id !== TOOL_ID; });
  const why = [], add = function (k, t) { why.push({ k: k, t: t }); };
  if (act.some(function (i) { return i.id === PENDING_ID; })) add('new', '有新食材待審核');
  if (flags.orders[o.orderNo] || flags.items[o.orderNo]) add('flag', '有異常標記');
  if (!food.length) add('empty', '沒有食材');
  // 數量、單位跟以前差很多（以前是「食材 5 樣以下」就留下來，太多單要人看）
  const ns = act.filter(function (i) { return !i.noOrder && noSellText_(i.name, i.vendor); });
  if (ns.length) add('nosell', ns.map(function (i) { return noSellText_(i.name, i.vendor) + '：' + i.name; }).join('、'));
  const qw = stats ? qtyWarnings_(act, o.groups, stats) : [];
  if (qw.length) add('qty', '數量要確認：' + qw.map(function (x) { return x.text; }).join('；'));
  if (!stats && food.length <= 5) add('few', '食材只有 ' + food.length + ' 樣');   // 數量統計失敗時照舊
  if (seen[dupKey_(o)] > 1) add('dup', '同一堂課有重複訂單');
  return why;
}

/** 自動審核：期間內「待處理」且沒有問題的訂單直接審核，有疑問的留給管理者看。
 *  留下來的：有待審核新食材、有異常標記、品項太少（5 樣以下）、同老師同天同班重複 */
function autoApproveOrders_(from, to, who) {
  const orders = ordersBetween_(from, to).filter(function (o) { return o.status === '待處理' && !o.archived; });
  if (!orders.length) return { done: [], held: [] };
  const flags = flagsFor_(orders.map(function (o) { return o.orderNo; }));
  const seen = {};
  orders.forEach(function (o) {
    const k = dupKey_(o);
    seen[k] = (seen[k] || 0) + 1;
  });
  const ok = [], held = [];
  let stats = null;
  try { stats = qtyStats_(); } catch (e) { console.error('數量統計 ' + e.message); }
  orders.forEach(function (o) {
    const why = orderWhy_(o, flags, seen, stats).map(function (x) { return x.t; });
    const label = shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.onBehalfOf || o.teacher) + ' ' + o.className + ' ' + o.project;
    if (why.length) held.push({ no: o.orderNo, text: label, why: why.join('、') });
    else ok.push({ no: o.orderNo, text: label });
  });
  if (ok.length) approveOrderNos_(ok.map(function (x) { return x.no; }), who || '系統自動審核');
  return { done: ok, held: held };
}

/** 管理者：手動按「⚡ 自動審核沒問題的」 */
function adminAutoApprove(token, from, to) {
  const admin = auth_(token, true);
  const r = purchaseRange_(from, to);
  const end = parseDate_(r.to); end.setHours(23, 59, 59);
  return autoApproveOrders_(parseDate_(r.from), end, admin + '（自動審核）');
}

// ---- 確定訂貨（實際叫貨量） ----

function purchaseRange_(from, to) {
  let start = parseDate_(from), end = parseDate_(to) || start;
  if (!start) throw new Error('請選擇日期。');
  if (end < start) { const t = start; start = end; end = t; }
  if ((end - start) / 86400000 > 62) throw new Error('日期範圍太長，請選兩個月以內。');
  return { from: dateStr_(start), to: dateStr_(end) };
}

/** 期間是不是剛好一整週：起日星期一、迄日同一週的星期五～日 */
function purchaseFullWeek_(from, to) {
  const a = parseDate_(from), b = parseDate_(to);
  if (!a || !b || a.getDay() !== 1) return false;
  const days = Math.round((b - a) / 86400000);
  return days >= 4 && days <= 6;
}

function purchaseDate_(v) {
  const d = toDate_(v);
  return d ? dateStr_(d) : String(v || '').trim();
}
/**
 * 叫貨紀錄再加上「歷史叫貨紀錄」裡送貨日期在 since（'yyyy-MM-dd'）以後的列（標記 _archived，不能拿來改）。
 * 要查的日期都還在叫貨紀錄裡（比裡面最早的送貨日期晚）就不讀歷史，省時間。since 空白＝全部。
 */
function purWithHist_(rows, since) {
  if (since) {
    let min = '';
    rows.forEach(function (r) { const d = purchaseDate_(r['送貨日期']); if (/^\d{4}-/.test(d) && (!min || d < min)) min = d; });
    if (min && since >= min) return rows;
  }
  const sh = ss_().getSheetByName(SHEET.purchaseHist);
  if (!sh || sh.getLastRow() < 2) return rows;
  const hist = readTable_(SHEET.purchaseHist, ['送貨日期']).rows.filter(function (r) { return !since || purchaseDate_(r['送貨日期']) >= since; });
  hist.forEach(function (r) { r._archived = true; });
  return rows.concat(hist);
}
/** 訂單編號 O20261015132142 → '2026-10-15'（送出那天；叫貨一定在這之後） */
function orderNoDate_(no) { const m = String(no || '').match(/^\D*(\d{4})(\d{2})(\d{2})/); return m ? m[1] + '-' + m[2] + '-' + m[3] : ''; }
/** 一批訂單最早的上課日期往前 14 天（叫貨送貨日一定在這之後） */
function ordersPurSince_(orders) {
  let min = null;
  (orders || []).forEach(function (o) { const d = parseDate_(o.useDate); if (d && (!min || d < min)) min = d; });
  return min ? dateStr_(addDays_(min, -14)) : '';
}
/** 送貨日期早於 (今天 − PUR_ARCHIVE_DAYS) 的叫貨紀錄搬到「歷史叫貨紀錄」 */
function archiveOldPurchases_() {
  const before = dateStr_(addDays_(today_(), -PUR_ARCHIVE_DAYS));
  if (!ss_().getSheetByName(SHEET.purchase)) return { rows: 0, before: before };
  const lock = scriptLock_();
  lock.waitLock(30000);
  try {
    const t = readTable_(SHEET.purchase, ['送貨日期', '廠商']);
    const old = t.rows.filter(function (r) { const d = purchaseDate_(r['送貨日期']); return /^\d{4}-\d{2}-\d{2}$/.test(d) && d < before; });
    if (!old.length) return { rows: 0, before: before };
    const keys = t.sheet.getRange(1, 1, 1, Math.max(t.sheet.getLastColumn(), 1)).getValues()[0].map(function (h) { return String(h).trim(); }).filter(Boolean);
    const hsh = ensureSheet_(SHEET.purchaseHist, PURCHASE_HEADERS);
    ensureHeaders_(hsh, keys);
    // 上次搬到一半（已寫進歷史、還沒刪）的不重複寫
    const sig = function (r) { return keys.map(function (k) { const v = r[k]; return v instanceof Date ? v.getTime() : String(v == null ? '' : v); }).join('\u0001'); };
    const have = {};
    if (hsh.getLastRow() >= 2) readTable_(SHEET.purchaseHist, ['送貨日期']).rows.forEach(function (r) { have[sig(r)] = (have[sig(r)] || 0) + 1; });
    const toWrite = [];
    old.forEach(function (r) {
      const k = sig(r);
      if (have[k]) { have[k]--; return; }
      const o = {}; keys.forEach(function (c) { o[c] = r[c]; }); toWrite.push(o);
    });
    if (toWrite.length) appendRows_(SHEET.purchaseHist, toWrite, { '確定時間': 'yyyy/MM/dd HH:mm' });
    SpreadsheetApp.flush();
    deleteRows_(t.sheet, old.map(function (r) { return r._row; }));
    SpreadsheetApp.flush();
    PropertiesService.getScriptProperties().setProperty('PUR_ARCH_BEFORE', before);
    return { rows: old.length, before: before };
  } finally { lock.releaseLock(); }
}

/** 讀這段期間的叫貨（草稿和已確定）：[{ date, group, vendor, orderNo, className, teacher, name, id, need, needUnit, qty, unit, kind, note, status, time, by }] */
function adminGetPurchase(token, from, to) {
  auth_(token, true);
  const r = purchaseRange_(from, to);
  const sh = ss_().getSheetByName(SHEET.purchase);
  if (!sh || sh.getLastRow() < 2) return [];
  return purWithHist_(readTable_(SHEET.purchase, ['送貨日期', '廠商', '食材名稱', '叫貨量']).rows, r.from).filter(function (x) {
    const d = purchaseDate_(x['送貨日期']);
    return d >= r.from && d <= r.to;
  }).map(function (x) {
    return {
      date: purchaseDate_(x['送貨日期']), group: String(x['送貨組別'] || ''), vendor: String(x['廠商'] || ''),
      orderNo: String(x['訂單編號'] || ''), className: String(x['上課班級'] || ''), teacher: String(x['老師'] || ''),
      name: String(x['食材名稱'] || ''), id: String(x['食材ID'] || ''),
      need: x['需求量'] === '' ? '' : Number(x['需求量']), needUnit: String(x['需求單位'] || ''),
      qty: Number(x['叫貨量']) || 0, unit: String(x['叫貨單位'] || ''), kind: String(x['類型'] || '訂單'),
      note: String(x['備註'] || ''), status: String(x['狀態'] || '').trim() === '草稿' ? '草稿' : '已確定',
      time: fmtDateTime_(x['確定時間']), by: String(x['確認人'] || ''),
    };
  });
}

/**
 * 儲存一家廠商的實際叫貨量：這段期間這家廠商的叫貨紀錄整批換成 rows（可以重複修改）。
 * confirm = false：先存草稿，不改訂單狀態、不通知。
 * confirm = true：正式確定；訂單裡所有要叫貨的廠商都確定了，訂單（待處理、已審核）才改成「已叫貨」；
 *                 並用 LINE／Email 傳這家廠商的叫貨摘要給管理者。
 * rows: [{ date, group, vendor, orderNo, className, teacher, name, id, need, needUnit, qty, unit, kind: '訂單'|'補庫存'|'合計', note }]
 * kind '合計'：在 ③ 叫貨單直接改的合計（這個送貨組別這個食材給廠商的總量，0 ＝ 不叫），各班明細不變。
 * quiet：只是在 ③ 改合計，不再傳 LINE／Email。
 */
function adminSavePurchase(token, from, to, vendor, rows, confirm, quiet, mailVendor) {
  const admin = auth_(token, true);
  const r = purchaseRange_(from, to);
  vendor = clean_(vendor, 30);
  if (!vendor) throw new Error('缺少廠商。');
  // 防呆：菜商、肉商、海鮮（廠商設定有分送貨組別）可以只叫一二或三四五；其他廠商一次要叫整週（星期一～五），
  // 不然只叫半週會把這週其他天的叫貨紀錄蓋掉
  if (!purchaseFullWeek_(r.from, r.to) && !(readVendorGroups_()[vendor] || []).length)
    throw new Error(vendor + ' 不分送貨組別，只能整週叫貨：請在廠商訂貨單選「全部（一～五）」（星期一到星期五）再存。');
  if (!Array.isArray(rows)) throw new Error('叫貨資料不正確。');
  if (rows.length > PURCHASE_MAX_ROWS) throw new Error('品項太多，請縮短日期範圍。');
  const status = confirm ? '已確定' : '草稿';
  const archBefore = PropertiesService.getScriptProperties().getProperty('PUR_ARCH_BEFORE') || '';
  if (archBefore && r.from < archBefore) throw new Error(archBefore + ' 以前的叫貨紀錄已經搬到「' + SHEET.purchaseHist + '」，不能再改。');
  const now = new Date();
  const out = rows.map(function (x, i) {
    const date = String(x && x.date || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date < r.from || date > r.to) throw new Error('第 ' + (i + 1) + ' 筆的送貨日期不在這段期間。');
    const name = clean_(x.name, 40);
    if (!name) throw new Error('第 ' + (i + 1) + ' 筆沒有食材名稱。');
    if (clean_(x.vendor, 30) !== vendor) throw new Error('「' + name + '」不是' + vendor + '的品項。');
    const qty = Number(x.qty);
    if (!isFinite(qty) || qty < 0 || qty > 99999) throw new Error('「' + name + '」的叫貨量不正確。');
    const unit = clean_(x.unit, 10);
    if (qty > 0 && !unit) throw new Error('「' + name + '」沒有填叫貨單位。');
    const need = x.need === '' || x.need === null || x.need === undefined ? '' : Number(x.need);
    const add = x.kind === '補庫存' || x.kind === '合計';
    return {
      '送貨日期': date, '送貨組別': clean_(x.group, 20), '廠商': vendor,
      '訂單編號': add ? '' : clean_(x.orderNo, 30), '上課班級': add ? '' : clean_(x.className, 30), '老師': add ? '' : clean_(x.teacher, 30),
      '食材名稱': name, '食材ID': clean_(x.id, 20),
      '需求量': isFinite(need) ? need : '', '需求單位': clean_(x.needUnit, 10),
      '叫貨量': Math.round(qty * 100) / 100, '叫貨單位': unit, '類型': add ? x.kind : '訂單',
      '備註': clean_(x.note, 60), '狀態': status, '確定時間': now, '確認人': admin,
    };
  });

  const lock = scriptLock_();
  lock.waitLock(20000);
  let changedOrders = 0, waitLeft;
  try {
    // 1. 叫貨紀錄：這段期間這家廠商的舊紀錄刪掉，換成這次的
    const sh = ensureSheet_(SHEET.purchase, PURCHASE_HEADERS);
    ensureHeaders_(sh, PURCHASE_HEADERS);
    let confirmed = {};   // 這段期間已確定的廠商
    if (sh.getLastRow() >= 2) {
      const all = readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.filter(function (x) {
        const d = purchaseDate_(x['送貨日期']);
        return d >= r.from && d <= r.to;
      });
      all.forEach(function (x) {
        const v = String(x['廠商']).trim();
        if (v !== vendor && String(x['狀態'] || '').trim() !== '草稿') confirmed[v] = true;
      });
      const old = all.filter(function (x) { return String(x['廠商']).trim() === vendor; }).map(function (x) { return x._row; });
      if (old.length) deleteRows_(sh, old);
    }
    appendRows_(SHEET.purchase, out, { '確定時間': 'yyyy/MM/dd HH:mm', '需求量': '0.##', '叫貨量': '0.##' });
    if (confirm) confirmed[vendor] = true;

    // 2. 確定時：訂單裡要叫貨的廠商全部確定了，待處理、已審核的訂單才改成「已叫貨」（個別取消的品項保持取消）
    if (confirm) {
      const t = readTable_(SHEET.orders, ['訂單編號', '使用日期', '狀態']);
      const start = parseDate_(r.from), end = parseDate_(r.to);
      const byNo = {};
      waitLeft = 0;
      t.rows.forEach(function (x) {
        const d = toDate_(x['使用日期']);
        if (!d || d < start || d > end) return;
        (byNo[String(x['訂單編號']).trim()] = byNo[String(x['訂單編號']).trim()] || []).push(x);
      });
      const col = t.cols['狀態'];
      const lastRow = t.sheet.getLastRow();
      const statusVals = lastRow >= 2 ? t.sheet.getRange(2, col, lastRow - 1, 1).getValues() : [];
      Object.keys(byNo).forEach(function (no) {
        const live = byNo[no].filter(function (x) { return String(x['狀態']).trim() !== '已取消'; });
        const isWait = live.some(function (x) { return String(x['狀態']).trim() === '待處理'; });
        if (isWait) waitLeft++;
        if (!live.some(function (x) { return ['待處理', '已審核'].indexOf(String(x['狀態']).trim()) >= 0; })) return;
        const need = {};
        live.forEach(function (x) {
          if (String(x['食材ID']).trim() === TOOL_ID || isTrue_(x['不叫貨'])) return;
          need[String(x['廠商']).trim()] = true;
        });
        const vs = Object.keys(need);
        if (!vs.length || vs.indexOf(vendor) < 0 || !vs.every(function (v) { return confirmed[v]; })) return;
        live.forEach(function (x) { statusVals[x._row - 2][0] = '已叫貨'; });
        if (isWait) waitLeft--;
        changedOrders++;
      });
      if (changedOrders) { wrSet_(t.sheet.getRange(2, col, statusVals.length, 1), statusVals); dataBump_(); }
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (!confirm || quiet) return { saved: out.length, orders: changedOrders, notify: null, status: status, wait: waitLeft };

  // 3. 叫貨摘要傳給管理者
  const range = shortDateTw_(parseDate_(r.from)) + (r.from !== r.to ? '～' + shortDateTw_(parseDate_(r.to)) : '');
  const c = { n: 0, diff: 0, add: 0, zero: 0 };
  out.forEach(function (x) {
    if (x['類型'] === '合計') return;
    if (x['叫貨量'] > 0) c.n++; else c.zero++;
    if (x['類型'] === '補庫存') c.add++;
    else if (x['叫貨量'] > 0 && (x['叫貨量'] !== x['需求量'] || x['叫貨單位'] !== x['需求單位'])) c.diff++;
  });
  const line = vendor + '：叫 ' + c.n + ' 筆' + [c.diff ? '跟老師訂的不同 ' + c.diff + ' 筆' : '', c.add ? '補庫存 ' + c.add + ' 筆' : '', c.zero ? '不叫（用庫存）' + c.zero + ' 筆' : '']
    .filter(Boolean).map(function (x) { return '，' + x; }).join('');
  let notify = null;
  try {
    // 傳到手機（Bark／ntfy，不花 LINE 則數）；沒設定或傳不出去才寄 Email
    if (pushOn_() && ntfySend_('📦 ' + vendor + ' 叫貨確定了', range + '\n' + line + (changedOrders ? '\n' + changedOrders + ' 張料單改成「已叫貨」' : ''), 2, ['inbox_tray'], [], true)) notify = { email: '', line: '摘要已傳到你的手機。' };
    else notify = notify_('【叫貨確定】' + vendor + ' ' + range,
      '<p>' + escHtml_(admin) + ' 已確定 ' + escHtml_(range) + ' 的叫貨。</p><p>' + escHtml_(line) + '</p>' +
        (changedOrders ? '<p>' + changedOrders + ' 張訂單的廠商都確定了，改成「已叫貨」。</p>' : '') +
        '<p>明細在試算表「' + SHEET.purchase + '」分頁。</p>',
      null /* 只寄 Email，不傳 LINE（省則數）*/);
    if (notify.email) notify.line = '摘要' + (/^已寄到/.test(notify.email) ? '已寄 Email 給你（手機通知沒有傳到）。' : '沒有傳出去。');
  } catch (e) { console.error(e.message); }
  let mailed = '';
  if (mailVendor) { try { mailed = mailVendorOrder_(vendor, range, out); } catch (e) { mailed = '寄給廠商失敗：' + e.message; } }
  return { saved: out.length, orders: changedOrders, notify: notify, status: status, mailed: mailed, wait: waitLeft };
}

/** 📧 確定叫貨後把叫貨單（合計＋備註）用 Email 寄給廠商。廠商聯絡要有「電子郵件」。回傳結果文字 */
function mailVendorOrder_(vendor, range, out) {
  const cs = readVendorContacts_(), c = cs[vendor] || (vendor === CONSUM_VENDOR && cs['E烘焙乾貨']) || cs[groupVendor_(vendor === CONSUM_VENDOR ? 'E烘焙乾貨' : vendor)] || {};
  if (!c.email) return '「' + vendor + '」沒有設定電子郵件，沒有寄';
  const by = {}, order = [];
  out.forEach(function (x) {
    if (x['類型'] === '合計' || !(x['叫貨量'] > 0)) return;
    // 消耗品：不同款式（尺寸）各一行，備註補上尺寸、包裝，廠商才知道是哪一種
    const cs1 = vendor === CONSUM_VENDOR, nt = cs1 ? consumNote_(String(x['食材名稱']).trim(), x['備註']) : String(x['備註'] || '').trim();
    const g = x['送貨組別'] || '', k = g + '|' + x['食材名稱'] + '|' + x['叫貨單位'] + (cs1 ? '|' + nt : '');
    if (!by[k]) { by[k] = { g: g, name: x['食材名稱'], unit: x['叫貨單位'], qty: 0, notes: [] }; order.push(k); }
    by[k].qty += Number(x['叫貨量']) || 0;
    if (nt && by[k].notes.indexOf(nt) < 0) by[k].notes.push(nt);
  });
  out.forEach(function (x) {   // ③ 直接改過的合計：蓋掉各班加總（0 ＝ 不叫）
    if (x['類型'] !== '合計') return;
    const g = x['送貨組別'] || '';
    const old = order.filter(function (k) { return by[k].g === g && by[k].name === x['食材名稱']; }), oldNt = [];
    old.forEach(function (k) { by[k].qty = 0; by[k].notes.forEach(function (n) { if (oldNt.indexOf(n) < 0) oldNt.push(n); }); });
    const k = g + '|' + x['食材名稱'] + '|' + x['叫貨單位'];
    if (!by[k]) { by[k] = { g: g, name: x['食材名稱'], unit: x['叫貨單位'], qty: 0, notes: [] }; order.push(k); }
    by[k].qty = Number(x['叫貨量']) || 0;
    if (vendor === CONSUM_VENDOR) by[k].notes = oldNt.length ? oldNt : [consumNote_(String(x['食材名稱']).trim(), '')].filter(Boolean);
  });
  const groups = [];
  order.forEach(function (k) { if (by[k].qty > 0 && groups.indexOf(by[k].g) < 0) groups.push(by[k].g); });
  if (!groups.length) return '這次沒有要叫的品項，沒有寄';
  const gl = function (g) { const c2 = /生涯$/.test(g), b = g.replace(/生涯$/, ''); return (c2 ? '【生涯實作・請另開單據】' : '') + (b ? '送貨組別 ' + b + '（星期' + b.split('').join('、') + '）' : ''); };
  let html = '<p>' + escHtml_((c.person ? c.person + ' 您好' : '您好')) + '：</p><p>三信家商餐飲科 ' + escHtml_(range) + ' 的叫貨如下，麻煩您了，謝謝！</p>';
  let text = '三信家商餐飲科 ' + range + ' 叫貨\n';
  groups.forEach(function (g) {
    const ks = order.filter(function (k) { return by[k].g === g && by[k].qty > 0; }).sort(function (a, b) { return by[a].name.localeCompare(by[b].name, 'zh-Hant'); });
    if (gl(g)) { html += '<h3 style="margin:14px 0 4px">' + escHtml_(gl(g)) + '</h3>'; text += '\n' + gl(g) + '\n'; }
    html += '<table style="border-collapse:collapse" border="1" cellpadding="6"><tr style="background:#eee"><th>品名</th><th>數量</th><th>單位</th><th>備註</th></tr>' +
      ks.map(function (k) { const t = by[k], q = Math.round(t.qty * 100) / 100; text += t.name + ' ' + q + ' ' + t.unit + (t.notes.length ? '（' + t.notes.join('；') + '）' : '') + '\n';
        return '<tr><td>' + escHtml_(t.name) + '</td><td style="text-align:right">' + q + '</td><td>' + escHtml_(t.unit) + '</td><td>' + escHtml_(t.notes.join('；')) + '</td></tr>'; }).join('') + '</table>';
  });
  const admins = notifyEmails_();
  html += '<p>有缺貨或問題請回信或來電，謝謝。</p><p style="color:#888;font-size:12px">' + SITE_TITLE + ' 自動寄出</p>';
  MailApp.sendEmail({ to: c.email, subject: '【三信家商餐飲科】叫貨單 ' + range + '（' + vendor + '）', htmlBody: html, body: text, replyTo: admins[0] || undefined, cc: admins.join(',') || undefined });
  return '已 Email 給廠商（' + c.email + '）';
}

/** 管理者退單給老師：整張取消，LINE 告訴老師退單原因，請老師用「再訂一次」修改後重新送出 */
/**
 * 管理者退單。noClass＝這堂課不用上（月考、放假…）：通知寫「不用再訂」，這堂課自動標成「不用訂貨」（不會再提醒）。
 */
function adminReturnOrder(token, orderNo, reason, notify, noClass) {
  const admin = auth_(token, true);
  orderNo = String(orderNo || '').trim();
  reason = clean_(reason, 100);
  if (!reason) throw new Error('請填寫退單原因，老師才知道要改什麼。');
  updateOrderStatus_(orderNo, '已取消', function (rows) {
    if (rows.every(function (r) { return String(r['狀態']).trim() === '已取消'; })) throw new Error('這張訂單已經取消了。');
  }, null);
  try { logOrderEdit_(orderNo, admin, [noClass ? '退單（這堂課不用上，不用再訂）' : '退單'], reason); } catch (e) { console.error(e.message); }
  let marked = '';
  if (noClass) {
    try {
      const o = orderOf_(orderNo), d = o && parseDate_(o.useDate), teacher = o && (o.onBehalfOf || o.teacher), session = o && sessionOf_(o.classTime);
      if (d && teacher) {
        const sh = ensureSheet_(SHEET.skips, SKIP_HEADERS);
        ensureHeaders_(sh, SKIP_HEADERS);
        const t = readTable_(SHEET.skips, ['老師', '日期', '時段']);
        const same = t.rows.some(function (r) { const rd = toDate_(r['日期']); return String(r['老師']).trim() === teacher && rd && dateStr_(rd) === dateStr_(d) && String(r['時段']).trim() === session; });
        if (!same) appendRows_(SHEET.skips, [{ '老師': teacher, '日期': d, '時段': session, '課程': clean_(o.project, 40), '標記時間': new Date(), '備註': '不用訂貨原因：' + reason + '（退單）', '標記人': admin }],
          { '日期': 'yyyy-mm-dd', '標記時間': 'yyyy/mm/dd hh:mm' });
        marked = '這堂課已標成「不用訂貨」。';
      }
    } catch (e) { console.error('退單標不用訂貨 ' + e.message); }
  }
  return { ok: true, marked: marked, notify: notify === false ? '沒有通知老師。' : notifyTeacherOfEdit_(orderNo, admin, ['退單'], reason, noClass ? 'return-noclass' : 'return') };
}

// ---- 班別：正規班、輪調班、僑生班…（批次退單照班別挑：月考只停正規班，輪調班照常上實作） ----
const CLASS_TYPES = ['正規班', '輪調班', '僑生班', '僑生輪調', '特教班', '國中技藝班', '國中生涯', '夜間部'];
/** 班級寫法統一：全形數字轉半形、去空白、去括號內容和結尾的「班」（225(中品) → 225、國技3班 → 國技3） */
function classNo_(c) {
  return String(c || '').replace(/[０-９]/g, function (x) { return String.fromCharCode(x.charCodeAt(0) - 0xFEE0); })
    .replace(/[(（][^)）]*[)）]/g, '').replace(/\s+/g, '').replace(/班$/, '').replace(/^日(?=\d{3}$)/, '').trim();   // 日119 → 119
}
/** 從「班級人數」備註找班別：備註「109/110輪調班」→ 109、110 都是輪調班；備註寫僑生、特教也認 */
function classTypeHints_() {
  const out = {};
  if (ss_().getSheetByName(CLASS_SIZE_SHEET)) readTable_(CLASS_SIZE_SHEET, ['班級']).rows.forEach(function (r) {
    const note = String(r['備註'] || '');
    const t = /僑生/.test(note) ? (/輪調/.test(note) ? '僑生輪調' : '僑生班') : /輪調/.test(note) ? '輪調班' : /特教/.test(note) ? '特教班' : '';
    if (!t) return;
    classKeys_(r['班級']).concat(note.match(/\d{3}/g) || []).forEach(function (k) { k = classNo_(k); if (k && !out[k]) out[k] = t; });
  });
  // 課表上課程寫「特教」（例如特教正規班）的班級＝特教班；寫「僑生」的＝僑生班（比備註優先）
  const sh = ss_().getSheetByName(SHEET.schedule);
  if (sh && sh.getLastRow() >= 2) readTable_(SHEET.schedule, ['課程', '班級']).rows.forEach(function (r) {
    const co = String(r['課程'] || '');
    const t = /特教/.test(co) ? '特教班' : /僑生/.test(co) ? (/輪調/.test(co) ? '僑生輪調' : '僑生班') : '';
    if (t) classKeys_(r['班級']).forEach(function (k) { k = classNo_(k); if (k) out[k] = t; });
  });
  return out;
}
/** 管理者手動指定的班別：{ 班級: 班別 }，存在指令碼屬性 CLASS_TYPES */
function classTypeOverrides_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('CLASS_TYPES') || '{}') || {}; } catch (e) { return {}; }
}
function classTypeOf_(className, project, hints, ov) {
  const raw = String(className || '').trim(), all = raw + ' ' + String(project || '');
  const keys = [classNo_(raw)].concat(classKeys_(raw).map(classNo_)).filter(Boolean);
  for (let i = 0; i < keys.length; i++) if (ov[keys[i]]) return ov[keys[i]];
  if (/生涯/.test(all)) return '國中生涯';
  if (/^國技|國技班/.test(raw)) return '國中技藝班';
  if (/特教/.test(all)) return '特教班';
  if (/僑生/.test(all)) return /輪調/.test(all) ? '僑生輪調' : '僑生班';
  for (let i = 0; i < keys.length; i++) if (hints[keys[i]]) return hints[keys[i]];
  if (/輪調/.test(raw)) return '輪調班';
  if (/夜/.test(raw)) return '夜間部';
  return '正規班';
}
/** 管理者：改某個班級的班別（type 空白＝改回自動判斷） */
function adminSetClassType(token, className, type) {
  auth_(token, true);
  const k = classNo_(className);
  if (!k) throw new Error('班級是空白的。');
  if (type && CLASS_TYPES.indexOf(type) < 0) throw new Error('班別不正確。');
  const ov = classTypeOverrides_();
  if (type) ov[k] = type; else delete ov[k];
  PropertiesService.getScriptProperties().setProperty('CLASS_TYPES', JSON.stringify(ov));
  return { className: k, type: type || classTypeOf_(className, '', classTypeHints_(), ov), manual: !!type };
}

/** 管理者：批次退單的預覽：from～to 上課、還沒取消的訂單，每張標班別 */
function adminBatchReturnPreview(token, from, to) {
  auth_(token, true);
  const f = parseDate_(from), t = parseDate_(to || from);
  if (!f || !t) throw new Error('請選擇日期。');
  if (t < f) throw new Error('結束日期不能比開始日期早。');
  if ((t - f) / 864e5 > 31) throw new Error('一次最多選 31 天。');
  t.setHours(23, 59, 59);
  const hints = classTypeHints_(), ov = classTypeOverrides_();
  const list = ordersBetween_(f, t).filter(function (o) { return o.status !== '已取消' && !o.archived; }).map(function (o) {
    const k = classNo_(o.className);
    return { orderNo: o.orderNo, date: o.useDate, session: sessionOf_(o.classTime), className: o.className, classKey: k,
      teacher: o.onBehalfOf || o.teacher, project: o.project, status: o.status,
      type: classTypeOf_(o.className, o.project, hints, ov), manual: !!(k && ov[k]) };
  }).sort(function (a, b) {
    return a.date < b.date ? -1 : a.date > b.date ? 1 : SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session) || String(a.className).localeCompare(String(b.className));
  });
  return { list: list, types: CLASS_TYPES };
}

/** 管理者：批次退單（月考、停課、露營…）。這堂課自動標「不用訂貨」；不傳 LINE（老師在「我的訂單」看得到原因） */
function adminBatchReturn(token, orderNos, reason) {
  auth_(token, true);
  reason = clean_(reason, 100);
  if (!reason) throw new Error('請填寫退單原因（例如：月考），老師在「我的訂單」看得到。');
  const nos = [];
  (orderNos || []).forEach(function (n) { n = String(n || '').trim(); if (n && nos.indexOf(n) < 0) nos.push(n); });
  if (!nos.length) throw new Error('請至少勾一張訂單。');
  if (nos.length > 120) throw new Error('一次最多退 120 張，請分兩次。');
  const done = [], fail = [];
  nos.forEach(function (no) {
    try { adminReturnOrder(token, no, reason, false, true); done.push(no); }
    catch (e) { fail.push(no + '：' + e.message); }
  });
  return { done: done, fail: fail };
}

// =================== 🔀 停課／換教室（選手集訓、借教室…只有某一天的某幾堂） ===================
const PLAIN_ROOM = '普通教室';   // 換到普通教室＝上理論課：不佔專業教室、不催叫料（老師要訂還是可以訂）
const MOVE_SHEET_ = '停課換教室', MOVE_HEADERS_ = ['日期', '時段', '教室', '班級', '老師', '節次', '改成', '原因', '設定人'];
/**
 * 只改那一天那一堂：[{ d 日期, s 時段, t 老師, c 班級, r 原教室, p 節次, to 新教室（空白＝停課）, w 原因, by }]（課表分頁不動）
 * 存在「停課換教室」分頁，一列一堂，「改成」＝停課、照常，或新教室；同一堂寫兩列以下面那列為準。直接在分頁加列也可以（已送的料單不會自動退、教室不會自動改）。
 * 以前存在專案屬性 CLASS_MOVES：還沒搬過來的照樣算，分頁有寫的那一堂以分頁為準；在網頁按一次「確定」就整批搬到分頁。
 */
function classMoves_() {
  return memo_('classMoves', function () {
    let L = [];
    try { const o = JSON.parse(PropertiesService.getScriptProperties().getProperty('CLASS_MOVES') || '[]'); if (Array.isArray(o)) L = o; } catch (e) {}
    if (!ss_().getSheetByName(MOVE_SHEET_)) return L;
    try {
      readTable_(MOVE_SHEET_, MOVE_HEADERS_.slice(0, 7)).rows.forEach(function (r) {
        const g = function (k) { return String(r[k] == null ? '' : r[k]).trim(); }, d = toDate_(r['日期']), to = g('改成');
        const m = { d: d ? dateStr_(d) : '', s: g('時段'), t: g('老師'), c: g('班級'), r: boardRoom_(g('教室')) || g('教室'), p: g('節次'), to: to === '停課' ? '' : to, w: g('原因') || '臨時', by: g('設定人') };
        if (!m.d || !m.t || !m.r || SESSIONS.indexOf(m.s) < 0 || (to !== '停課' && to !== '照常' && to !== PLAIN_ROOM && BOARD_ROOM_ORDER.indexOf(to) < 0)) return;   // 沒寫完整的列不算
        L = L.filter(function (x) { return !(x.d === m.d && x.s === m.s && x.t === m.t && x.r === m.r && sameClass_(x.c, m.c)); });
        if (to !== '照常') L.push(m);
      });
    } catch (e) {}
    return L;
  });
}
/** 整批存到分頁：先加新的再刪舊的，中途斷線也不會不見 */
function classMovesPut_(L) {
  const sh = ensureSheet_(MOVE_SHEET_, MOVE_HEADERS_), old = readTable_(MOVE_SHEET_, MOVE_HEADERS_.slice(0, 7)).rows.map(function (r) { return r._row; });
  appendRows_(MOVE_SHEET_, L.map(function (m) { return { '日期': m.d, '時段': m.s, '教室': m.r, '班級': m.c, '老師': m.t, '節次': m.p || '', '改成': m.to || '停課', '原因': m.w || '', '設定人': m.by || '' }; }));
  if (old.length) deleteRows_(sh, old);
  PropertiesService.getScriptProperties().deleteProperty('CLASS_MOVES');
}
/** 這堂課（room＝原本的教室）那天有沒有停課／換教室 → 那一筆或 null */
function classMoveOf_(date, session, teacher, className, room) {
  const L = classMoves_(); if (!L.length) return null;
  return L.filter(function (m) { return m.d === date && m.s === session && m.t === teacher && sameClass_(m.c, className) && (boardRoom_(room) || room) === m.r; })[0] || null;
}
/** 課的節次 [第幾節, 第幾節]；沒寫就是整個上午 1-4／下午 5-7，晚上 null */
function lessonSpan_(period, session) {
  if (session === '晚上') return null;
  return boardNoticePeriods_(String(period || '').replace(/[\[\]()（）]/g, '')) || (session === '上午' ? [1, 4] : [5, 7]);
}
/** 看板：停課、搬走的那幾節顯示原因（例如「集訓」），不要顯示空閒；別班搬進來用的就不算 */
function classMoveClosed_(from, to) {
  const L = classMoves_(), cut = function (m) { return m.p ? m.p.split('-').map(Number) : null; };
  return L.filter(function (m) {
    const a = cut(m); if (!a || m.d < from || m.d > to || !boardOk_(m.r)) return false;
    return !L.some(function (n) { const b = cut(n); return n.d === m.d && n.to === m.r && b && a[0] <= b[1] && b[0] <= a[1]; });
  }).map(function (m) {
    const a = cut(m);
    return { mv: true, rooms: [m.r], from: m.d, until: m.d, word: m.w.slice(0, 4), text: '', periods: m.p, pa: a[0], pb: a[1], t0: BOARD_PERIODS[a[0]][0], t1: BOARD_PERIODS[a[1]][1] };
  });
}
/** 老師送料單時：停課的擋下來；換教室的自動改成新教室。o 要有 useDate（Date）、classTime、className、room；回傳教室 */
function classMoveCheck_(o, teacher, isAdmin) {
  const ds = dateStr_(o.useDate), ses = sessionOf_(o.classTime), rm = boardRoom_(o.room) || o.room;
  const L = classMoves_().filter(function (m) { return m.d === ds && m.s === ses && m.t === teacher; });
  const mv = L.filter(function (m) { return m.to && (sameClass_(m.c, o.className) || rm === m.r); })[0];
  if (mv) return !rm || rm === mv.r ? mv.to : o.room;
  const st = L.filter(function (m) { return !m.to && sameClass_(m.c, o.className); })[0];
  if (st && !isAdmin) throw new Error(shortDateTw_(o.useDate) + ' ' + ses + '「' + st.c + '」' + st.w + '停課，這堂課不用叫料。有問題請問管理者。');
  return o.room;
}

/** 管理者：from～to 每一堂課（原本的教室）、現在的設定、對得到的料單 */
function adminMovesLoad(token, from, to) {
  auth_(token, true);
  fastReads_();
  const f = parseDate_(from), t = parseDate_(to || from);
  if (!f || !t) throw new Error('請選日期。');
  if (t < f) throw new Error('結束日期不能比開始日期早。');
  if ((t - f) / 864e5 > 13) throw new Error('一次最多選兩個星期。');
  const st = lessonStatusMaps_(f, t), seen = {}, out = [];
  lessonsBetween_(f, t, null).forEach(function (x) {
    if (holidayOf_(x.date) || (holidayFor_(x.date, x.className, x.course) && !st.have[x.teacher + '|' + x.date + '|' + x.session])) return;   // 放假的班不列（也不會算撞課）
    const r0 = x.roomFrom || x.room, r = boardRoom_(r0) || r0, k = [x.date, x.session, x.teacher, x.className, r].join('|');
    if (!r || seen[k]) return; seen[k] = 1;
    const m = classMoveOf_(x.date, x.session, x.teacher, x.className, r), sp = lessonSpan_(x.period, x.session), mine = classTokens_(x.className);
    out.push({ d: x.date, s: x.session, t: x.teacher, c: String(x.className || ''), co: x.course || '', r: r, p: sp ? sp[0] + '-' + sp[1] : '', src: x.source,
      act: m ? (m.to ? 'move' : 'stop') : '', to: m ? m.to : '', w: m ? m.w : '',
      orders: st.list.filter(function (o) { return o.teacher === x.teacher && o.date === x.date && o.session === x.session && (sameClass_(o.className, x.className) || boardRoom_(o.room) === r); }).map(function (o) {
        const tk = classTokens_(o.className);
        return { no: o.orderNo, proj: o.project, cls: o.className, room: o.room, status: o.status, multi: mine.length > 0 && tk.some(function (c) { return mine.indexOf(c) < 0; }) };
      }) });
  });
  out.sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : SESSIONS.indexOf(a.s) - SESSIONS.indexOf(b.s) || BOARD_ROOM_ORDER.indexOf(a.r) - BOARD_ROOM_ORDER.indexOf(b.r); });
  return { from: dateStr_(f), to: dateStr_(t), list: out, rooms: BOARD_ROOM_ORDER.concat([PLAIN_ROOM]) };
}
/** 管理者：存停課／換教室。list = [{ d, s, t, c, r, act: 'stop'|'move'|'', to }]（只送有改的）；停課的料單退掉、換教室的料單改教室；act 空白＝改回照常 */
function adminMovesSave(token, list, why, from, to) {
  const admin = auth_(token, true);
  why = clean_(why, 10) || '停課';
  why = why.replace(/停課$/, '') || '臨時';
  const now = {}; adminMovesLoad(token, from, to).list.forEach(function (x) { now[[x.d, x.s, x.t, x.c, x.r].join('|')] = x; });
  const jobs = (Array.isArray(list) ? list : []).slice(0, 80).map(function (a) {
    const x = now[[a.d, a.s, a.t, a.c, a.r].join('|')];
    if (!x) throw new Error('課表剛剛有變動（' + a.d + ' ' + a.c + '），請重新列出再試一次。');
    if (a.act === 'move' && ((BOARD_ROOM_ORDER.indexOf(a.to) < 0 && a.to !== PLAIN_ROOM) || a.to === x.r)) throw new Error(x.d + ' ' + x.c + ' 請選要換到哪一間教室。');
    return { x: x, act: a.act === 'stop' || a.act === 'move' ? a.act : '', to: a.act === 'move' ? a.to : '' };
  });
  if (!jobs.length) throw new Error('沒有要改的課。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    memoClear_();
    const old = dateStr_(addDays_(today_(), -45));
    let L = classMoves_().filter(function (m) { return m.d >= old && !jobs.some(function (j) { const x = j.x; return m.d === x.d && m.s === x.s && m.t === x.t && m.c === x.c && m.r === x.r; }); });
    jobs.forEach(function (j) { const x = j.x; if (j.act) L.push({ d: x.d, s: x.s, t: x.t, c: x.c, r: x.r, p: x.p, to: j.to, w: why, by: admin }); });
    L.sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : 0; });
    classMovesPut_(L);
    memoClear_();
  } finally { lock.releaseLock(); }
  const res = { returned: [], moved: [], call: [], multi: [], fail: [] };
  jobs.forEach(function (j) {
    const x = j.x, nm = shortDateTw_(parseDate_(x.d)) + x.s + ' ' + x.c;
    if (x.act === 'stop' && j.act !== 'stop') try { classMoveUnskip_(x, admin); } catch (e) { res.fail.push(nm + '：' + e.message); }
    x.orders.forEach(function (o) {
      const lab = nm + '「' + o.proj + '」';
      try {
        if (j.act === 'stop') {
          if (o.multi) { res.multi.push(lab + '（' + o.cls + '）'); return; }
          adminReturnOrder(token, o.no, why + '停課', false, true);
          res.returned.push(lab);
          if (o.status === '已叫貨') res.call.push(lab);
        } else {
          const want = j.act === 'move' ? j.to : x.act === 'move' ? x.r : '';
          if (!want || boardRoom_(o.room) === want || (j.act === 'move' && o.multi)) { if (want && o.multi) res.multi.push(lab + '（' + o.cls + '）'); return; }
          adminUpdateOrder(token, o.no, [], { room: want }, why + (j.act ? '換教室' : '取消，改回原教室'), false);
          res.moved.push(lab + ' → ' + want);
        }
      } catch (e) { res.fail.push(lab + '：' + e.message); }
    });
  });
  memoClear_();
  return { done: res, data: adminMovesLoad(token, from, to) };
}
/** 停課改回照常：停課退單時自動標的「不用訂貨」拿掉（老師自己標的不動） */
function classMoveUnskip_(x) {
  const sh = ss_().getSheetByName(SHEET.skips); if (!sh || sh.getLastRow() < 2) return;
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const hit = readTable_(SHEET.skips, ['老師', '日期', '時段']).rows.filter(function (r) {
      const d = toDate_(r['日期']);
      return d && dateStr_(d) === x.d && String(r['老師']).trim() === x.t && String(r['時段']).trim() === x.s && String(r['備註'] || '').trim() === '不用訂貨原因：' + x.w + '停課（退單）';
    });
    if (hit.length) deleteRows_(sh, hit.map(function (r) { return r._row; }));
  } finally { lock.releaseLock(); }
}

/** 實到只打數字的：補上應到的單位（應到 1 斤、實到 0.5 → 0.5 斤） */
function gotText_(got, expect) {
  const g = String(got === undefined || got === null ? '' : got).trim(), m = String(expect || '').trim().match(/^[\d.\/\s]+([^\d\s.\/]+)$/);
  return /^\d+(\.\d+)?$/.test(g) && m ? g + ' ' + m[1] : g;
}

/**
 * 管理者改到老師的訂單（修改明細、取消）時，LINE 私訊那位老師（代訂的話傳給被代訂的老師）。
 * 老師沒綁定 LINE、管理者改自己的單、本月則數快用完時不傳。回傳結果文字（給畫面顯示）。
 */
function notifyTeacherOfEdit_(orderNo, admin, changes, reason, kind) {
  try {
    if ((!changes || !changes.length) && !reason) return '';
    changes = changes || [];
    let o = orderOf_(orderNo);
    if (!o) {
      const rows = withHistory_([], null).filter(function (r) { return String(r['訂單編號']).trim() === orderNo; });
      o = rows.length ? groupOrders_(rows, null)[0] : null;
    }
    if (!o) return '';
    const teacher = o.onBehalfOf || o.teacher;
    if (!teacher || teacher === admin) return '';
    const uid = lineUserOf_(teacher);
    if (!uid) return teacher + ' 老師沒有綁定 LINE，沒有通知。';
    const q = lineQuota_();
    if (q && q.limit && q.limit - q.used - 1 < LINE_RESERVE) return '本月 LINE 則數快用完，沒有通知 ' + teacher + ' 老師。';
    const d = parseDate_(o.useDate);
    const ret = kind === 'return' || kind === 'return-noclass', noClass = kind === 'return-noclass';
    const text = (ret ? '【退單通知】' + teacher + ' 老師您好，管理者退回了您的訂單：\n' : '【訂單修改通知】' + teacher + ' 老師您好，管理者修改了您的訂單：\n') +
      (d ? shortDateTw_(d) + ' ' : '') + o.className + '「' + o.project + '」\n' +
      (reason ? (ret ? '退單原因：' : '修改原因：') + reason + '\n' : '') +
      (ret ? '' : changes.map(function (c) { return '・' + c; }).join('\n') + '\n') +
      (noClass ? '\n這堂課不用上課，不需要再訂貨，系統已經幫您標成「不用訂貨」，不會再提醒。有問題請找管理者。'
        : ret ? '\n請到「我的訂單」找到這張，按「再訂一次」修改後重新送出（已過截止的話請找管理者）。' : '\n有問題請找管理者。') +
      (!noClass && lineUrl_('mine') ? '\n' + lineUrl_('mine') : '');
    return linePush_(uid, text) ? '已用 LINE 通知 ' + teacher + ' 老師。' : 'LINE 通知 ' + teacher + ' 老師失敗。';
  } catch (e) {
    console.error('通知老師失敗：' + e.message);
    return '';
  }
}

/**
 * 管理者修改訂單明細。
 * changes: [{ row, qty, unit, note, noOrder, cancel, kind, itemId, name }]，row 是訂單總表的列號（由 adminGetOrders 提供）
 *   kind = 'tool'：改成使用器具（name = 器具名稱）；kind = 'food' + itemId：改成食材總表的這樣食材
 */
function adminUpdateOrder(token, orderNo, changes, info, reason, notify) {
  const admin = auth_(token, true);
  orderNo = String(orderNo || '').trim();
  if (!Array.isArray(changes)) changes = [];
  const infoSet = orderInfoSet_(info);
  if (!changes.length && !infoSet) throw new Error('沒有要修改的內容。');
  let changesDone = [], over = '';
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '數量', '單位', '狀態']);
    const byRow = {};
    t.rows.forEach(function (r) { if (String(r['訂單編號']).trim() === orderNo) byRow[r._row] = r; });
    if (!Object.keys(byRow).length) throw new Error('找不到訂單 ' + orderNo + '。');
    const before = groupOrders_(Object.keys(byRow).map(function (k) { return byRow[k]; }), null)[0];
    if (infoSet && infoSet['代訂對象老師'] === before.teacher) infoSet['代訂對象老師'] = '';   // 改回送單的人自己：不算代訂
    let catalog = null, vendorGroups = null;
    // 食材總表沒有的食材：先新增到食材總表，再當一般食材處理
    changes.forEach(function (c) {
      if (c.kind === 'food' && !c.itemId && c.newItem && !c.cancel) c.itemId = createItem_(c.newItem);
    });
    // 新增的品項：先用這張訂單的上課資訊新增一列，再跟其他列一樣套用修改
    const adds = changes.filter(function (c) { return c.add && !c.cancel; });
    if (adds.length) {
      const any = t.rows.find(function (r) { return String(r['訂單編號']).trim() === orderNo; });
      const keep = ['訂單編號', '送出時間', '使用日期', '星期', '操作老師', '代訂對象老師', '科別', '上課時間', '上課教室', '上課班級', '實作項目', '組數', '狀態'];
      const status = ['已取消'].indexOf(String(any['狀態']).trim()) >= 0 ? '待處理' : String(any['狀態']).trim();
      const rowsToAdd = adds.map(function (c) {
        const o = {};
        keep.forEach(function (k) { o[k] = any[k]; });
        o['狀態'] = status;
        o['食材ID'] = TOOL_ID; o['食材名稱'] = clean_(c.name, 40) || '新品項'; o['廠商'] = TOOL_ID; o['數量'] = 1;
        return o;
      });
      const start = t.sheet.getLastRow() + 1;
      appendRows_(SHEET.orders, rowsToAdd, { '送出時間': 'yyyy/mm/dd hh:mm:ss', '使用日期': 'yyyy-mm-dd' });
      SpreadsheetApp.flush();
      const t2 = readTable_(SHEET.orders, ['訂單編號', '數量', '單位', '狀態']);
      adds.forEach(function (c, i) {
        const r = t2.rows.find(function (x) { return x._row === start + i; });
        byRow[r._row] = r; c.row = r._row;
      });
      t.sheet = t2.sheet; t.cols = t2.cols;
    }
    changes.forEach(function (c) {
      if (c.add && c.cancel) return;
      const r = byRow[Number(c.row)];
      if (!r) throw new Error('訂單明細已變動，請重新整理後再改。');
      let name = String(r['食材名稱'] || '');
      if (c.cancel) {
        setCell_(t, r._row, '狀態', '已取消');
        return;
      }
      if (c.restore) {
        // 復原誤刪的品項：狀態改回這張訂單其他品項的狀態
        const other = Object.keys(byRow).map(function (k) { return String(byRow[k]['狀態']).trim(); })
          .find(function (st) { return st && st !== '已取消'; });
        setCell_(t, r._row, '狀態', other || '待處理');
        return;
      }
      let isTool = String(r['食材ID']).trim() === TOOL_ID;
      let catUnit = r['單位'];
      // 食材、器具互換，或換成另一樣食材（例如檔案帶入時對錯）
      if (c.kind === 'tool') {
        const toolName = clean_(c.name, 40) || name;
        if (!isTool || toolName !== name) {
          setCell_(t, r._row, '食材ID', TOOL_ID);
          setCell_(t, r._row, '食材名稱', toolName);
          if (t.cols['廠商'] !== undefined) setCell_(t, r._row, '廠商', TOOL_ID);
          if (t.cols['送貨組別'] !== undefined) setCell_(t, r._row, '送貨組別', '');
          if (t.cols['單位'] !== undefined) setCell_(t, r._row, '單位', '');
          if (t.cols['不叫貨'] !== undefined) setCell_(t, r._row, '不叫貨', '');
        }
        isTool = true; name = toolName;
      } else if (c.kind === 'food' && c.itemId && String(c.itemId).trim() !== String(r['食材ID']).trim()) {
        if (!catalog) {
          catalog = {};
          readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']).rows.forEach(function (x) {
            const id = String(x['食材ID']).trim();
            if (id && (x['啟用'] === undefined || isTrue_(x['啟用']))) catalog[id] = x;
          });
          vendorGroups = readVendorGroups_();
        }
        const it = catalog[String(c.itemId).trim()];
        if (!it) throw new Error('食材「' + c.itemId + '」已停用或不存在。');
        const vendor = String(it['廠商']).trim();
        const d = toDate_(r['使用日期']);
        // 老師打的新叫法（待審核）被改成正式食材：自動記成別名，下次老師這樣打就直接對到
        if (String(r['食材ID']).trim() === PENDING_ID && name) { try { addAlias_(String(c.itemId).trim(), name); } catch (e) { console.error('addAlias_ ' + e.message); } }
        name = String(it['食材名稱']).trim();
        setCell_(t, r._row, '食材ID', String(c.itemId).trim());
        setCell_(t, r._row, '食材名稱', name);
        if (t.cols['廠商'] !== undefined) setCell_(t, r._row, '廠商', orderVendor_(vendor, r['科別'], name));
        if (vendor === SELF_VENDOR) c.noOrder = true;
        if (t.cols['送貨組別'] !== undefined && d) setCell_(t, r._row, '送貨組別', deliveryGroup_(vendor, d.getDay(), vendorGroups));
        isTool = false; catUnit = it['單位'] || '';
      }
      setCell_(t, r._row, '數量', qty_(c.qty, name));
      if (!isTool) setCell_(t, r._row, '單位', unit_(c.unit, catUnit, name));
      if (t.cols['備註'] !== undefined) setCell_(t, r._row, '備註', clean_(c.note, 100));
      if (t.cols['不叫貨'] !== undefined) setCell_(t, r._row, '不叫貨', c.noOrder && !isTool ? true : '');
    });
    if (t.cols['審核人'] !== undefined) {
      Object.keys(byRow).forEach(function (row) { setCell_(t, Number(row), '審核人', admin); });
    }
    if (infoSet) {
      // 上課資訊（班級、教室、實作項目、組數）整張訂單每一列都改，包含剛新增的品項
      SpreadsheetApp.flush();
      const t2 = readTable_(SHEET.orders, ['訂單編號']);
      const vg = readVendorGroups_();
      t2.rows.forEach(function (r) {
        if (String(r['訂單編號']).trim() !== orderNo) return;
        Object.keys(infoSet).forEach(function (k) { if (t2.cols[k] !== undefined) setCell_(t2, r._row, k, infoSet[k]); });
        // 改了上課日期：送貨組別照新的星期重算（菜商、肉商、海鮮分一二／三四五）
        if (infoSet['使用日期'] && t2.cols['送貨組別'] !== undefined && String(r['食材ID']).trim() !== TOOL_ID) {
          setCell_(t2, r._row, '送貨組別', deliveryGroup_(groupVendor_(String(r['廠商'] || '').trim()), infoSet['使用日期'].getDay(), vg));
        }
      });
      if (infoSet['使用日期'] && t2.cols['使用日期'] !== undefined) {
        t2.rows.forEach(function (r) { if (String(r['訂單編號']).trim() === orderNo) t2.sheet.getRange(r._row, t2.cols['使用日期']).setNumberFormat('yyyy-mm-dd'); });
      }
    }
    SpreadsheetApp.flush();
    try { changesDone = diffOrders_(before, orderOf_(orderNo)); logOrderEdit_(orderNo, admin, changesDone, reason); } catch (e) { console.error(e.message); }
    try {   // 管理者改明細不擋，只提醒消耗品超過每週上限
      const now = orderOf_(orderNo), d0 = now && parseDate_(now.useDate);
      if (d0 && (now.items || []).some(function (x) { return x.vendor === CONSUM_VENDOR; })) { const w = consumWeek_(d0, ''); if (w.used > CONSUM_WEEK_MAX) over = '⚠ 這週消耗品約 $' + Math.ceil(w.used) + '，超過 $' + CONSUM_WEEK_MAX + '。'; }
    } catch (e) { console.error('消耗品上限：' + e.message); }
  } finally {
    lock.releaseLock();
  }
  // 傳 LINE 放在鎖外面，不讓別人等；管理者沒勾「LINE 通知老師」就不傳（notify === false）
  return { ok: true, notify: over + (changesDone.length && notify !== false ? notifyTeacherOfEdit_(orderNo, admin, changesDone, clean_(reason, 100)) : changesDone.length ? '沒有通知老師。' : '') };
}

/**
 * 待審核食材，依「食材名稱」合併：同一個新食材在好幾張訂單裡，只要審核一次。
 * 也列出訂單裡還是「待審核」、但審核紀錄已經處理過（之前退回或重複送審）的食材（orphan = true），
 * 讓管理者補對應，不然廠商訂貨單的合計會分成兩項。
 */
function adminGetPending(token) {
  auth_(token, true);
  const groups = {}, list = [];
  const g = function (name) {
    if (!groups[name]) { groups[name] = { name: name, rows: [], teachers: [], orderNos: [], depts: [], uses: [], lines: 0, time: '', vendor: '', unit: '' }; list.push(groups[name]); }
    return groups[name];
  };
  const add = function (arr, v) { if (v && arr.indexOf(v) < 0) arr.push(v); };
  readTable_(SHEET.pending, ['食材名稱', '審核狀態']).rows.forEach(function (r) {
    const st = String(r['審核狀態'] || '').trim();
    if (st && st !== '待審核') return;
    const name = String(r['食材名稱'] || '').trim();
    if (!name) return;
    const x = g(name);
    x.rows.push(r._row);
    add(x.teachers, String(r['提交老師'] || '').trim());
    add(x.orderNos, String(r['對應訂單編號'] || '').trim());
    if (!x.time) { x.time = fmtDateTime_(r['新增時間']); x.vendor = String(r['廠商'] || ''); x.unit = String(r['單位'] || ''); }
  });
  readTable_(SHEET.orders, ['訂單編號', '食材ID', '食材名稱']).rows.forEach(function (r) {
    if (String(r['食材ID']).trim() !== PENDING_ID || String(r['狀態'] || '').trim() === '已取消') return;
    const name = String(r['食材名稱'] || '').trim();
    if (!name) return;
    const x = g(name);
    x.lines++;
    add(x.orderNos, String(r['訂單編號']).trim());
    add(x.depts, String(r['科別'] || '').trim());
    add(x.teachers, String(r['代訂對象老師'] || r['操作老師'] || '').trim());
    if (!x.vendor) { x.vendor = String(r['廠商'] || ''); x.unit = String(r['單位'] || ''); }
    // 每位老師要多少（審核時點開看）
    x.uses.push({
      orderNo: String(r['訂單編號']).trim(), teacher: String(r['代訂對象老師'] || r['操作老師'] || '').trim(),
      date: dateStr_(toDate_(r['使用日期'])), session: String(r['上課時間'] || '').trim(), className: String(r['上課班級'] || '').trim(),
      project: String(r['實作項目'] || '').trim(), groups: String(r['組數'] || '').trim(),
      qty: String(r['數量'] === undefined ? '' : r['數量']).trim(), unit: String(r['單位'] || '').trim(), note: String(r['備註'] || '').trim(),
    });
  });
  return list.map(function (x) {
    x.uses.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    return {
      row: x.rows[0] || 0, name: x.name, time: x.time, teacher: x.teachers.join('、'), vendor: x.vendor, unit: x.unit,
      orderNo: x.orderNos.join('、'), orders: x.orderNos.length, lines: x.lines, records: x.rows.length, orphan: !x.rows.length, depts: x.depts, uses: x.uses,
    };
  }).sort(function (a, b) { return a.orphan === b.orphan ? 0 : a.orphan ? 1 : -1; });
}

/**
 * 審核新食材。
 * decision: 'approve' 加入食材總表；'map' 對應到既有食材（edits.existingId）；'reject' 退回。
 * edits: { name, vendor, unit, existingId }
 */
/** 新增一筆食材到食材總表，回傳新的 I 編號。名稱重複時丟出 dupMessage。 */
function createItem_(it, dupMessage) {
  const name = clean_(it.name, 40);
  const vendor = clean_(it.vendor, 20);
  if (!name) throw new Error('請填寫食材名稱。');
  if (!vendor) throw new Error('請選擇「' + name + '」的廠商。');
  const items = readTable_(SHEET.items, ['食材ID', '食材名稱']);
  if (items.rows.some(function (r) { return String(r['食材名稱']).trim() === name; })) {
    throw new Error(dupMessage || '食材總表已經有「' + name + '」。');
  }
  let max = 0;
  items.rows.forEach(function (r) {
    const m = String(r['食材ID']).match(/^I(\d+)$/);
    if (m) max = Math.max(max, Number(m[1]));
  });
  const id = 'I' + ('0000' + (max + 1)).slice(-4);
  const unit = it.unit ? normUnit_(clean_(it.unit, 10)) : '';
  appendRows_(SHEET.items, [{
    '食材ID': id, '食材名稱': name, '別名': clean_(it.alias, 100), '廠商': vendor,
    '科別': clean_(it.dept, 20) || '通用', '單位': unit, '適用組別': '全部', '啟用': true,
  }]);
  clearItemsCache_();
  return id;
}

/** 管理者在網站上新增食材（不用打開試算表）。item: { name, alias, vendor, dept, unit } */
function adminAddItem(token, item) {
  auth_(token, true);
  item = item || {};
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const id = createItem_(item);
    SpreadsheetApp.flush();
    return cachedItems_().find(function (x) { return x.id === id; }) || { id: id, name: clean_(item.name, 40) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 審核（依食材名稱）：row = 待審核食材的列號；沒有審核紀錄、只在訂單裡的（orphan）用 name。
 * 核准／對應會更新「所有」訂單裡同名的待審核品項，同名的其他審核紀錄也一起標記，不用一張一張審。
 * 核准時食材總表已經有這個名稱，就直接對應過去（不再報錯）。
 */
function adminReviewItem(token, row, decision, edits, name) {
  auth_(token, true);
  edits = edits || {};
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const pend = readTable_(SHEET.pending, ['食材名稱', '審核狀態']);
    const isOpen = function (r) { const st = String(r['審核狀態'] || '').trim(); return !st || st === '待審核'; };
    let origName, first = null;
    if (Number(row)) {
      first = pend.rows.find(function (r) { return r._row === Number(row); });
      if (!first) throw new Error('找不到這筆待審核資料，請重新整理。');
      if (!isOpen(first)) throw new Error('這筆資料已經審核過了，請重新整理。');
      origName = String(first['食材名稱']).trim();
    } else {
      origName = String(name || '').trim();
      if (!origName) throw new Error('缺少食材名稱。');
    }
    const recs = pend.rows.filter(function (r) { return isOpen(r) && String(r['食材名稱']).trim() === origName; });
    let result, lines = 0;

    if (decision === 'reject') {
      if (!recs.length) throw new Error('這個食材已經不在審核清單，請改用「對應既有食材」或到訂單彙整修改。');
      result = '已退回';
    } else if (decision === 'approve') {
      const newName = clean_(edits.name, 40) || origName;
      const vendor = clean_(edits.vendor, 20) || String(first && first['廠商'] || '').trim();
      const unit = clean_(edits.unit, 10) || String(first && first['單位'] || '').trim();
      if (!vendor) throw new Error('請選擇廠商。');
      const exist = readTable_(SHEET.items, ['食材ID', '食材名稱']).rows.find(function (x) { return String(x['食材名稱']).trim() === newName; });
      if (exist) {
        const id = String(exist['食材ID']).trim();
        lines = fixPendingLines_(origName, { id: id, name: newName, vendor: String(exist['廠商'] || '').trim() });
        result = '已對應（' + id + '，食材總表本來就有）' + (addAlias_(id, origName) ? '，「' + origName + '」已加入別名' : '');
      } else {
        const id = createItem_({ name: newName, alias: newName === origName ? '' : origName, vendor: vendor, unit: unit });
        lines = fixPendingLines_(origName, { id: id, name: newName, vendor: vendor });
        result = '已核准（' + id + '）';
      }
    } else if (decision === 'map') {
      const id = String(edits.existingId || '').trim();
      const r = readTable_(SHEET.items, ['食材ID', '食材名稱']).rows.find(function (x) { return String(x['食材ID']).trim() === id; });
      if (!r) throw new Error('找不到食材 ' + id + '。');
      lines = fixPendingLines_(origName, { id: id, name: String(r['食材名稱']).trim(), vendor: String(r['廠商'] || '').trim() });
      result = '已對應（' + id + '）' + (addAlias_(id, origName) ? '，「' + origName + '」已加入別名' : '');
    } else {
      throw new Error('審核動作不正確。');
    }

    recs.forEach(function (r) { setCell_(pend, r._row, '審核狀態', result); });
    return result + (lines ? '，已更新 ' + lines + ' 筆訂單品項' : '');
  } finally {
    lock.releaseLock();
  }
}

/**
 * 管理者：乾貨的進貨科別。食材總表的廠商寫「E乾貨」＝兩科都進（照訂單科別分開叫）；
 * 寫「E烘焙乾貨」＝只有烘焙在進（中餐課訂的也跟烘焙叫、到烘焙教室拿）；「E中餐乾貨」反過來。
 * 也回傳過去（訂單總表＋歷史訂單）烘焙課、其他課各訂過幾次，給管理者參考。
 */
function adminGetDryGoods(token, base) {
  auth_(token, true);
  base = base || 'E乾貨';
  const sp = VENDOR_SPLIT[base];
  if (!sp) throw new Error('「' + base + '」沒有分科。');
  const hist = {};
  [SHEET.orders, SHEET.history].forEach(function (name) {
    if (!ss_().getSheetByName(name)) return;
    readTable_(name, ['食材ID', '科別']).rows.forEach(function (r) {
      const id = String(r['食材ID'] || '').trim();
      if (!id || String(r['狀態'] || '').trim() === '已取消') return;
      const h = hist[id] = hist[id] || { baking: 0, other: 0 };
      if (BAKING_DEPTS.indexOf(String(r['科別'] || '').trim()) >= 0) h.baking++; else h.other++;
    });
  });
  const list = [];
  readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']).rows.forEach(function (r) {
    if (r['啟用'] !== undefined && !isTrue_(r['啟用'])) return;
    const v = String(r['廠商'] || '').trim();
    const mode = v === base ? 'both' : v === sp.baking ? 'baking' : v === sp.other ? 'other' : '';
    if (!mode) return;
    const id = String(r['食材ID']).trim();
    list.push({ id: id, name: String(r['食材名稱']).trim(), mode: mode, hist: hist[id] || { baking: 0, other: 0 } });
  });
  return { base: base, baking: sp.baking, other: sp.other, list: list.sort(function (a, b) { return a.name.localeCompare(b.name, 'zh-Hant'); }) };
}

/** 管理者：改乾貨的進貨科別。changes: [{ id, mode: 'both'|'baking'|'other' }] */
function adminSetDryGoods(token, base, changes) {
  auth_(token, true);
  base = base || 'E乾貨';
  const sp = VENDOR_SPLIT[base];
  if (!sp) throw new Error('「' + base + '」沒有分科。');
  const to = { both: base, baking: sp.baking, other: sp.other };
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']);
    const byId = {};
    t.rows.forEach(function (r) { byId[String(r['食材ID']).trim()] = r; });
    let n = 0;
    (changes || []).forEach(function (c) {
      const r = byId[String(c && c.id || '').trim()], v = to[c && c.mode];
      if (!r || !v) return;
      const cur = String(r['廠商'] || '').trim();
      if ([base, sp.baking, sp.other].indexOf(cur) < 0 || cur === v) return;
      setCell_(t, r._row, '廠商', v);
      n++;
    });
    // 還沒叫貨的訂單（今天以後的課、狀態待處理或已審核）跟著換廠商，不然這週已經送出的還是跟原本那科叫
    let lines = 0;
    const moved = {};
    (changes || []).forEach(function (c) { if (to[c && c.mode]) moved[String(c.id).trim()] = to[c.mode]; });
    if (n) {
      clearItemsCache_();
      const o = readTable_(SHEET.orders, ['訂單編號', '食材ID', '廠商']);
      const today = today_();
      o.rows.forEach(function (r) {
        const v = moved[String(r['食材ID'] || '').trim()];
        const d = toDate_(r['使用日期']);
        const st = String(r['狀態'] || '').trim();
        if (!v || !d || d < today || (st !== '待處理' && st !== '已審核')) return;
        const nv = orderVendor_(v, r['科別'], r['食材名稱']);
        if (String(r['廠商'] || '').trim() === nv) return;
        setCell_(o, r._row, '廠商', nv);
        lines++;
      });
    }
    return { changed: n, lines: lines, data: adminGetDryGoods(token, base) };
  } finally {
    lock.releaseLock();
  }
}

/** 訂單上可以用的廠商（食材總表的廠商，分科的換成兩家：E乾貨 → E烘焙乾貨、E中餐乾貨），不含自備 */
function orderVendors_() {
  const out = [CONSUM_VENDOR];
  cachedItems_().forEach(function (it) {
    const v = String(it.vendor || '').trim();
    if (!v || v === SELF_VENDOR) return;
    (VENDOR_SPLIT[v] ? [VENDOR_SPLIT[v].baking, VENDOR_SPLIT[v].other] : [v]).forEach(function (x) { if (out.indexOf(x) < 0) out.push(x); });
  });
  return out;
}

/** 送貨組別用的廠商名稱（E烘焙乾貨、E中餐乾貨 照 E乾貨 的設定） */
function groupVendor_(v) {
  const base = Object.keys(VENDOR_SPLIT).find(function (k) { return VENDOR_SPLIT[k].baking === v || VENDOR_SPLIT[k].other === v; });
  return base || v;
}

/**
 * 管理者（② 訂貨單）：臨時轉單。某張（orderNo 也可以是陣列：好幾張）訂單的某個食材，原本的廠商沒有賣，改跟別家叫
 * （例如中餐課的乳酪絲改跟烘焙乾貨叫、送到烘焙教室；火腿肉商沒有，改跟菜商或烘焙乾貨叫）。送貨組別跟著新廠商重算。
 * remember：以後這個食材都跟這家叫（食材總表的廠商改掉，還沒叫貨的訂單也跟著改）。
 */
function adminMoveLineVendor(token, orderNo, name, fromVendor, toVendor, remember) {
  auth_(token, true);
  const nos = {};
  (Array.isArray(orderNo) ? orderNo : [orderNo]).forEach(function (n) { n = String(n || '').trim(); if (n) nos[n] = true; });
  name = String(name || '').trim();
  fromVendor = String(fromVendor || '').trim(); toVendor = String(toVendor || '').trim();
  if (!toVendor || toVendor === fromVendor) throw new Error('請選另一家廠商。');
  if (orderVendors_().indexOf(toVendor) < 0) throw new Error('沒有「' + toVendor + '」這家廠商。');
  const vendorGroups = readVendorGroups_();
  let lines = 0, id = '';
  const moved = [];
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '食材名稱', '廠商']);
    t.rows.forEach(function (r) {
      if (!nos[String(r['訂單編號']).trim()] || String(r['食材名稱']).trim() !== name || String(r['廠商']).trim() !== fromVendor) return;
      if (String(r['狀態'] || '').trim() === '已取消') return;
      setCell_(t, r._row, '廠商', toVendor);
      const d = toDate_(r['使用日期']);
      const g = d ? deliveryGroup_(groupVendor_(toVendor), d.getDay(), vendorGroups) : '';
      if (t.cols['送貨組別'] !== undefined) setCell_(t, r._row, '送貨組別', g);
      moved.push({ orderNo: String(r['訂單編號']).trim(), group: g });
      id = id || String(r['食材ID'] || '').trim();
      lines++;
    });
  } finally {
    lock.releaseLock();
  }
  if (!lines) throw new Error('找不到這筆訂單品項（可能已經被修改或取消），請重新產生。');
  // 🧋 從五洲換回乾貨廠商 → 記成五洲沒賣；乾貨換到五洲 → 記成有賣。飲調課以後照這個
  try {
    const sells = fromVendor === DRINK_VENDOR && /^E/.test(toVendor) ? 0 : /^E/.test(fromVendor) && toVendor === DRINK_VENDOR ? 1 : null;
    if (sells !== null) {
      const fm = Object.assign({}, drinkFMap_()); fm[name] = sells;
      PropertiesService.getScriptProperties().setProperty('DRINK_F_MAP', JSON.stringify(fm)); DRINK_F_MAP_ = fm;
    }
  } catch (e) {}
  const keep = !!(remember && id && id !== PENDING_ID);
  const more = keep ? setItemVendor_(id, toVendor) : [];
  return { lines: lines, id: id, moved: moved, remembered: keep, more: more.length, moreMoved: more };
}

/**
 * 管理者：一次改很多食材的廠商（乾貨進貨科別「貼上清單」）。changes: [{ id, vendor }]，
 * vendor 可以是訂單上的廠商（E烘焙乾貨、E中餐乾貨、F飲調…）或分科前的名稱（E乾貨＝兩科都進）。
 * 食材總表、訂單總表各讀一次；還沒叫貨的訂單（今天以後、待處理或已審核）跟著改。
 */
function adminSetItemVendors(token, changes) {
  auth_(token, true);
  const ok = orderVendors_().concat(Object.keys(VENDOR_SPLIT));
  const want = {};
  (changes || []).forEach(function (c) {
    const id = String(c && c.id || '').trim(), v = String(c && c.vendor || '').trim();
    if (!id) return;
    if (ok.indexOf(v) < 0) throw new Error('沒有「' + v + '」這家廠商。');
    want[id] = v;
  });
  const vendorGroups = readVendorGroups_();
  const lock = scriptLock_();
  lock.waitLock(30000);
  try {
    // 整欄讀、整欄寫（一格一格寫幾百格太慢）
    const column = function (table, header) {
      const n = table.sheet.getLastRow() - 1, c = table.cols[header];
      const range = table.sheet.getRange(2, c, Math.max(n, 1), 1);
      return { range: range, values: n > 0 ? range.getValues() : [], dirty: false };
    };
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']);
    const iv = column(t, '廠商');
    let items = 0;
    t.rows.forEach(function (r) {
      const v = want[String(r['食材ID']).trim()];
      if (!v || String(r['廠商'] || '').trim() === v) return;
      iv.values[r._row - 2][0] = v; iv.dirty = true;
      items++;
    });
    if (iv.dirty) { wrSet_(iv.range, iv.values); clearItemsCache_(); }
    const o = readTable_(SHEET.orders, ['訂單編號', '食材ID', '廠商']);
    const ov = column(o, '廠商'), og = o.cols['送貨組別'] !== undefined ? column(o, '送貨組別') : null;
    const today = today_();
    let lines = 0;
    o.rows.forEach(function (x) {
      const v = want[String(x['食材ID'] || '').trim()];
      if (!v) return;
      const d = toDate_(x['使用日期']), st = String(x['狀態'] || '').trim();
      if (!d || d < today || (st !== '待處理' && st !== '已審核')) return;
      const nv = orderVendor_(v, x['科別'], x['食材名稱']);
      if (String(x['廠商'] || '').trim() === nv) return;
      ov.values[x._row - 2][0] = nv; ov.dirty = true;
      if (og) { og.values[x._row - 2][0] = deliveryGroup_(groupVendor_(nv), d.getDay(), vendorGroups); og.dirty = true; }
      lines++;
    });
    if (ov.dirty) { wrSet_(ov.range, ov.values); dataBump_(); }
    if (og && og.dirty) wrSet_(og.range, og.values);
    return { items: items, lines: lines };
  } finally {
    lock.releaseLock();
  }
}

/** 食材總表的廠商改成 vendor（訂單上的廠商名稱，例如 E烘焙乾貨、A菜商），還沒叫貨的訂單（今天以後、待處理或已審核）也跟著改。回傳改了的訂單品項 [{ orderNo, vendor, group }] */
function setItemVendor_(id, vendor) {
  const vendorGroups = readVendorGroups_();
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']);
    const r = t.rows.find(function (x) { return String(x['食材ID']).trim() === id; });
    if (!r) return [];
    if (String(r['廠商'] || '').trim() !== vendor) { setCell_(t, r._row, '廠商', vendor); clearItemsCache_(); }
    const o = readTable_(SHEET.orders, ['訂單編號', '食材ID', '廠商']);
    const today = today_();
    const out = [];
    o.rows.forEach(function (x) {
      if (String(x['食材ID'] || '').trim() !== id) return;
      const d = toDate_(x['使用日期']), st = String(x['狀態'] || '').trim();
      if (!d || d < today || (st !== '待處理' && st !== '已審核')) return;
      const nv = orderVendor_(vendor, x['科別'], x['食材名稱']);
      if (String(x['廠商'] || '').trim() === nv) return;
      const g = deliveryGroup_(groupVendor_(nv), d.getDay(), vendorGroups);
      setCell_(o, x._row, '廠商', nv);
      if (o.cols['送貨組別'] !== undefined) setCell_(o, x._row, '送貨組別', g);
      out.push({ orderNo: String(x['訂單編號']).trim(), vendor: nv, group: g });
    });
    return out;
  } finally {
    lock.releaseLock();
  }
}

/** 科別替換：{ 科別: { 食材(比對用): 換成的食材名稱 } } */
function readDeptSubs_() {
  const out = {};
  try {
    if (!ss_().getSheetByName(SHEET.subs)) return out;
    readTable_(SHEET.subs, ['科別', '食材', '換成']).rows.forEach(function (r) {
      const d = String(r['科別'] || '').trim(), from = String(r['食材'] || '').trim(), to = String(r['換成'] || '').trim();
      if (d && from && to) (out[d] = out[d] || {})[learnKey_(from)] = to;
    });
  } catch (e) { console.error('readDeptSubs_ ' + e.message); }
  return out;
}

function listDeptSubs_() {
  if (!ss_().getSheetByName(SHEET.subs)) return [];
  return readTable_(SHEET.subs, ['科別', '食材', '換成']).rows.map(function (r) {
    return { row: r._row, dept: String(r['科別'] || '').trim(), from: String(r['食材'] || '').trim(), to: String(r['換成'] || '').trim(), note: String(r['備註'] || '') };
  }).filter(function (x) { return x.dept && x.from && x.to; });
}

/** 管理者：科別替換清單 */
function adminGetDeptSubs(token) { auth_(token, true); return listDeptSubs_(); }

/** 管理者：新增或修改一條科別替換（同科別同食材就覆蓋） */
function adminSetDeptSub(token, dept, from, to, note) {
  auth_(token, true);
  dept = clean_(dept, 20); from = clean_(from, 40); to = clean_(to, 40);
  if (!dept || !from || !to) throw new Error('請填科別、食材、換成。');
  if (learnKey_(from) === learnKey_(to)) throw new Error('「食材」和「換成」不能一樣。');
  const ok = cachedItems_().some(function (it) { return it.name === to; });
  if (!ok) throw new Error('食材總表沒有「' + to + '」（或已停用），請用正式名稱。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.subs, SUB_HEADERS);
    const t = readTable_(SHEET.subs, ['科別', '食材', '換成']);
    const r = t.rows.find(function (x) { return String(x['科別']).trim() === dept && learnKey_(x['食材']) === learnKey_(from); });
    if (r) { setCell_(t, r._row, '換成', to); if (t.cols['備註'] !== undefined) setCell_(t, r._row, '備註', clean_(note, 60)); }
    else appendRows_(SHEET.subs, [{ '科別': dept, '食材': from, '換成': to, '備註': clean_(note, 60) }]);
  } finally {
    lock.releaseLock();
  }
  return listDeptSubs_();
}

function adminDeleteDeptSub(token, row) {
  auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEET.subs);
    if (!sh || !(Number(row) >= 2)) throw new Error('找不到這條規則，請重新整理。');
    deleteRows_(sh, [Number(row)]);
  } finally {
    lock.releaseLock();
  }
  return listDeptSubs_();
}

/** 管理者：這段期間手動加的跨教室領料 */
function listPickups_(start, end) {
  if (!ss_().getSheetByName(SHEET.pickups)) return [];
  return readTable_(SHEET.pickups, ['使用日期', '食材名稱']).rows.map(function (r) {
    return { row: r._row, date: dateStr_(toDate_(r['使用日期'])), time: String(r['上課時間'] || ''), className: String(r['班級'] || ''),
      teacher: String(r['老師'] || ''), dept: String(r['科別'] || ''), room: String(r['教室'] || ''), place: String(r['領取地點'] || '').trim(),
      name: String(r['食材名稱'] || '').trim(), qty: r['數量'], unit: String(r['單位'] || ''), note: String(r['備註'] || '') };
  }).filter(function (x) {
    const d = parseDate_(x.date);
    return x.name && x.place && d && d >= start && d <= end;
  });
}

function adminGetPickups(token, from, to) {
  auth_(token, true);
  const start = parseDate_(from), end = parseDate_(to) || start;
  if (!start) throw new Error('請選擇日期。');
  return listPickups_(start, end);
}

function adminAddPickup(token, rec) {
  const me = auth_(token, true);
  rec = rec || {};
  const d = parseDate_(rec.date);
  if (!d) throw new Error('請選擇日期。');
  const time = clean_(rec.time, 10);
  if (time && !CLASS_TIME_PATTERN.test(time)) throw new Error('上課時間請選上午／下午／夜間。');
  const place = clean_(rec.place, 20), name = clean_(rec.name, 40);
  if (!place) throw new Error('請填領取地點。');
  if (PICKUP_PLACES.indexOf(place) < 0) throw new Error('領取地點只能選烘焙教室、中餐教室或飲調教室。');
  if (!name) throw new Error('請填食材。');
  const qty = Number(rec.qty);
  if (!(qty > 0)) throw new Error('數量要大於 0。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.pickups, PICKUP_HEADERS);
    appendRows_(SHEET.pickups, [{ '使用日期': d, '上課時間': time, '班級': clean_(rec.className, 20), '老師': clean_(rec.teacher, 20),
      '科別': clean_(rec.dept, 20), '教室': clean_(rec.room, 20), '領取地點': place, '食材名稱': name, '數量': qty,
      '單位': clean_(rec.unit, 10), '備註': clean_(rec.note, 60), '建立者': me, '建立時間': new Date() }]);
  } finally {
    lock.releaseLock();
  }
  return true;
}

function adminDeletePickup(token, row) {
  auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEET.pickups);
    if (!sh || !(Number(row) >= 2)) throw new Error('找不到這筆，請重新產生。');
    deleteRows_(sh, [Number(row)]);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/**
 * 管理者：食材改名／合併，食材總表、還沒叫貨的訂單（待處理、已審核）、老師範本、今天以後的叫貨紀錄一起改，
 * 舊名字自動加成別名（老師打舊名字也找得到）。直接在試算表改名的話，已經送出的訂單不會跟著改。
 * adminRenameItem(id, 新名稱)；adminMergeItem(被合併的 id, 留下來的 id)：被合併的那項停用。
 */
function adminRenameItem(token, id, newName) {
  auth_(token, true);
  id = String(id || '').trim(); newName = clean_(newName, 40);
  if (!newName) throw new Error('請填新名稱。');
  const lock = scriptLock_();
  lock.waitLock(30000);
  let res;
  try {
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱']);
    const r = t.rows.find(function (x) { return String(x['食材ID']).trim() === id; });
    if (!r) throw new Error('找不到食材 ' + id + '。');
    const oldName = String(r['食材名稱']).trim();
    if (oldName === newName) throw new Error('名稱沒有改。');
    if (t.rows.some(function (x) { return x !== r && String(x['食材名稱']).trim() === newName; })) {
      throw new Error('食材總表已經有「' + newName + '」，兩項是同一樣東西的話請用「合併」。');
    }
    setCell_(t, r._row, '食材名稱', newName);
    clearItemsCache_();
    res = relinkItem_(id, id, newName, null);
    res.alias = addAlias_(id, oldName);
    res.oldName = oldName;
  } finally {
    lock.releaseLock();
  }
  return res;
}

function adminMergeItem(token, fromId, toId) {
  auth_(token, true);
  fromId = String(fromId || '').trim(); toId = String(toId || '').trim();
  if (!fromId || !toId || fromId === toId) throw new Error('請選兩項不同的食材。');
  const lock = scriptLock_();
  lock.waitLock(30000);
  let res;
  try {
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱', '廠商']);
    const a = t.rows.find(function (x) { return String(x['食材ID']).trim() === fromId; });
    const b = t.rows.find(function (x) { return String(x['食材ID']).trim() === toId; });
    if (!a || !b) throw new Error('找不到食材，請重新整理。');
    const aName = String(a['食材名稱']).trim(), bName = String(b['食材名稱']).trim();
    if (t.cols['啟用'] !== undefined) setCell_(t, a._row, '啟用', false);
    clearItemsCache_();
    res = relinkItem_(fromId, toId, bName, String(b['廠商'] || '').trim());
    res.alias = [aName].concat(String(a['別名'] || '').split(/[,，、]+/)).map(function (x) { return String(x).trim(); })
      .filter(Boolean).filter(function (x) { return addAlias_(toId, x); });
    res.fromName = aName; res.toName = bName;
  } finally {
    lock.releaseLock();
  }
  return res;
}

/** 把 fromId 的訂單（待處理、已審核）、範本、今天以後的叫貨紀錄換成 toId／name（vendor 有給就連廠商、送貨組別一起換）。回傳各改了幾筆 */
function relinkItem_(fromId, toId, name, vendor) {
  const out = { orders: 0, templates: 0, purchase: 0 };
  const vendorGroups = readVendorGroups_();
  const o = readTable_(SHEET.orders, ['訂單編號', '食材ID', '食材名稱']);
  o.rows.forEach(function (x) {
    if (String(x['食材ID'] || '').trim() !== fromId) return;
    const st = String(x['狀態'] || '').trim();
    if (st !== '待處理' && st !== '已審核') return;
    if (toId !== fromId) setCell_(o, x._row, '食材ID', toId);
    if (String(x['食材名稱']).trim() !== name) setCell_(o, x._row, '食材名稱', name);
    if (vendor && o.cols['廠商'] !== undefined) {
      const nv = orderVendor_(vendor, x['科別'], x['食材名稱']), d = toDate_(x['使用日期']);
      if (String(x['廠商'] || '').trim() !== nv) {
        setCell_(o, x._row, '廠商', nv);
        if (d && o.cols['送貨組別'] !== undefined) setCell_(o, x._row, '送貨組別', deliveryGroup_(groupVendor_(nv), d.getDay(), vendorGroups));
      }
    }
    out.orders++;
  });
  const tsh = ss_().getSheetByName(SHEET.templates);
  if (tsh && tsh.getLastRow() >= 2) {
    const t = readTable_(SHEET.templates, ['食材ID', '名稱']);
    t.rows.forEach(function (x) {
      if (String(x['食材ID'] || '').trim() !== fromId) return;
      if (toId !== fromId) setCell_(t, x._row, '食材ID', toId);
      setCell_(t, x._row, '名稱', name);
      out.templates++;
    });
  }
  const psh = ss_().getSheetByName(SHEET.purchase);
  if (psh && psh.getLastRow() >= 2) {
    const today = dateStr_(today_());
    const p = readTable_(SHEET.purchase, ['送貨日期', '食材名稱', '食材ID']);
    p.rows.forEach(function (x) {
      if (String(x['食材ID'] || '').trim() !== fromId || purchaseDate_(x['送貨日期']) < today) return;
      if (toId !== fromId) setCell_(p, x._row, '食材ID', toId);
      setCell_(p, x._row, '食材名稱', name);
      out.purchase++;
    });
  }
  return out;
}

/** 比對用：去掉空白、括號，英文小寫（跟網頁的 normName 一樣） */
function learnKey_(t) { return foldName_(t).replace(/[\s()（）\[\]【】]/g, '').toLowerCase(); }
/** 食材名稱的異體字、全形半形當成一樣（蕃茄＝番茄、臺＝台、ＡＢＣ＝ABC）。只換寫法，不會把不同的食材（番茄、番茄醬）合在一起 */
const FOOD_VARIANTS_ = { '蕃': '番', '臺': '台', '麪': '麵', '麫': '麵', '鷄': '雞', '荳': '豆', '菓': '果', '葱': '蔥', '酱': '醬' };
function foldName_(t) {
  let s = String(t || '');
  try { s = s.normalize('NFKC'); } catch (e) {}
  return s.replace(/[蕃臺麪麫鷄荳菓葱酱]/g, function (c) { return FOOD_VARIANTS_[c]; });
}

/** 正式食材的名稱、別名索引：{ name: {key: [id]}, alias: {key: [id]} } */
function learnIndex_(catalog) {
  const idx = { name: {}, alias: {} };
  const put = function (m, k, id) { if (k && (m[k] = m[k] || []).indexOf(id) < 0) m[k].push(id); };
  Object.keys(catalog).forEach(function (id) {
    const r = catalog[id];
    if (id === PENDING_ID || id === TOOL_ID) return;
    put(idx.name, learnKey_(r['食材名稱']), id);
    String(r['別名'] || '').split(/[,，、]+/).forEach(function (a) { put(idx.alias, learnKey_(a), id); });
  });
  return idx;
}

/** 名稱完全一樣優先；別名只有對到「一種」食材才算（例如「糖」同時是細砂糖和二砂的別名，就不自動換，讓老師自己選） */
function learnMatch_(idx, name) {
  const k = learnKey_(name);
  if (!k) return '';
  const n = idx.name[k];
  if (n && n.length === 1) return n[0];
  if (n && n.length > 1) return '';
  const a = idx.alias[k];
  return a && a.length === 1 ? a[0] : '';
}

/** 食材總表現在寫「自備」的食材ID（例如水）：舊訂單當時記成別家廠商的，也一律不叫貨 */
let SELF_IDS_ = null;   // 同一次執行只讀一次
function selfItemIds_() {
  if (SELF_IDS_) return SELF_IDS_;
  const cache = CacheService.getScriptCache();
  try { const c = cache.get('selfIds'); if (c) return SELF_IDS_ = JSON.parse(c); } catch (e) {}
  const out = SELF_IDS_ = {};
  readTable_(SHEET.items, ['食材ID', '廠商']).rows.forEach(function (r) {
    if (String(r['廠商']).trim() === SELF_VENDOR) out[String(r['食材ID']).trim()] = true;
  });
  try { cache.put('selfIds', JSON.stringify(out), 600); } catch (e) {}   // 10 分鐘；食材總表改成自備後最晚 10 分鐘生效
  return out;
}

/** 管理者：系統學到的叫法（食材總表的「別名」）。[{ id, name, vendor, aliases: [], shared: {別名: [其他食材名稱]} }] */
function adminGetAliases(token) {
  auth_(token, true);
  const t = readTable_(SHEET.items, ['食材ID', '食材名稱']);
  if (t.cols['別名'] === undefined) return { ok: false, list: [] };
  const owners = {};
  const list = [];
  t.rows.forEach(function (r) {
    if (r['啟用'] !== undefined && !isTrue_(r['啟用'])) return;
    const aliases = String(r['別名'] || '').split(/[,，、]+/).map(function (a) { return a.trim(); }).filter(Boolean);
    if (!aliases.length) return;
    const x = { id: String(r['食材ID']).trim(), name: String(r['食材名稱']).trim(), vendor: String(r['廠商'] || '').trim(), aliases: aliases };
    aliases.forEach(function (a) { (owners[learnKey_(a)] = owners[learnKey_(a)] || []).push(x.name); });
    list.push(x);
  });
  list.forEach(function (x) {
    x.shared = {};
    x.aliases.forEach(function (a) {
      const o = owners[learnKey_(a)].filter(function (n) { return n !== x.name; });
      if (o.length) x.shared[a] = o;
    });
  });
  return { ok: true, list: list.sort(function (a, b) { return a.name.localeCompare(b.name, 'zh-Hant'); }) };
}

/**
 * 管理者：自己新增叫法（例如細砂糖 ← 砂糖、細糖、糖），老師打這些字會直接找到這項。
 * 叫法本身是另一個正式食材的名稱就不加（要用「食材改名／合併」）；已經是別的食材的叫法會加，但會提醒（兩項都有就不自動換）。
 */
function adminAddAliases(token, name, text) {
  auth_(token, true);
  name = clean_(name, 40);
  const lock = scriptLock_();
  lock.waitLock(20000);
  const out = { added: [], skipped: [], shared: [] };
  try {
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱']);
    if (t.cols['別名'] === undefined) throw new Error('食材總表沒有「別名」欄。');
    const live = t.rows.filter(function (x) { return x['啟用'] === undefined || isTrue_(x['啟用']); });
    const r = live.find(function (x) { return String(x['食材名稱']).trim() === name; });
    if (!r) throw new Error('食材總表沒有「' + name + '」（或已停用），請從清單選正式名稱。');
    const id = String(r['食材ID']).trim();
    const list = String(text || '').split(/[,，、;；\s]+/).map(function (x) { return clean_(x, 40); }).filter(Boolean)
      .filter(function (x, i, a) { return a.indexOf(x) === i; });
    if (!list.length) throw new Error('請填要新增的叫法。');
    list.forEach(function (a) {
      if (learnKey_(a) === learnKey_(name)) { out.skipped.push(a + '（就是正式名稱）'); return; }
      const other = live.find(function (x) { return x !== r && learnKey_(x['食材名稱']) === learnKey_(a); });
      if (other) { out.skipped.push(a + '（是另一項食材的名稱，請用「食材改名／合併」把「' + a + '」合併到「' + name + '」）'); return; }
      const also = live.filter(function (x) { return x !== r && String(x['別名'] || '').split(/[,，、]+/).some(function (y) { return learnKey_(y) === learnKey_(a); }); })
        .map(function (x) { return String(x['食材名稱']).trim(); });
      if (addAlias_(id, a)) { out.added.push(a); if (also.length) out.shared.push(a + '（「' + also.join('、') + '」也有這個叫法）'); }
      else out.skipped.push(a + '（已經有了）');
    });
  } finally {
    lock.releaseLock();
  }
  out.list = adminGetAliases(token);
  return out;
}

/** 管理者：刪掉一個學錯的叫法 */
function adminRemoveAlias(token, id, alias) {
  auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.items, ['食材ID', '食材名稱']);
    if (t.cols['別名'] === undefined) throw new Error('食材總表沒有「別名」欄。');
    const r = t.rows.find(function (x) { return String(x['食材ID']).trim() === String(id || '').trim(); });
    if (!r) throw new Error('找不到食材 ' + id + '，請重新整理。');
    const list = String(r['別名'] || '').split(/[,，、]+/).map(function (a) { return a.trim(); }).filter(Boolean);
    const left = list.filter(function (a) { return a !== String(alias || '').trim(); });
    if (left.length === list.length) throw new Error('「' + alias + '」已經不在「' + r['食材名稱'] + '」的別名裡。');
    wrSet_(t.sheet.getRange(r._row, t.cols['別名']), [[left.join(',')]], '@');
    clearItemsCache_();
    return adminGetAliases(token);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 把老師的叫法加到食材的「別名」（例如「全蛋」對應到「雞蛋」後，下次搜尋「全蛋」就找得到雞蛋）。
 * 名稱或別名已經有就不加；食材總表沒有「別名」欄就略過。回傳有沒有加。
 */
function addAlias_(id, alias) {
  alias = clean_(alias, 40);
  if (!alias) return false;
  const t = readTable_(SHEET.items, ['食材ID', '食材名稱']);
  if (t.cols['別名'] === undefined) return false;
  const r = t.rows.find(function (x) { return String(x['食材ID']).trim() === id; });
  if (!r || String(r['食材名稱']).trim() === alias) return false;
  // 這個叫法本身就是另一個正式食材的名稱（例如把「糖粉」對應成細砂糖）：不學，避免以後把糖粉都換掉
  if (t.rows.some(function (x) { return x !== r && (x['啟用'] === undefined || isTrue_(x['啟用'])) && learnKey_(x['食材名稱']) === learnKey_(alias); })) return false;
  const cur = String(r['別名'] || '').trim();
  const list = cur ? cur.split(/[,，、\s]+/).filter(Boolean) : [];
  if (list.indexOf(alias) >= 0) return false;
  list.push(alias);
  const v = list.join(',');
  if (v.length > 200) return false;
  wrSet_(t.sheet.getRange(r._row, t.cols['別名']), [[v]], '@');
  clearItemsCache_();
  return true;
}

/** 把「所有」訂單中同名的「待審核」食材換成正式的食材 ID、名稱、廠商（送貨組別跟著廠商重算）。回傳更新幾筆。 */
function fixPendingLines_(origName, to) {
  const t = readTable_(SHEET.orders, ['訂單編號', '食材ID', '食材名稱']);
  const vendorGroups = readVendorGroups_();
  let n = 0;
  t.rows.forEach(function (r) {
    if (String(r['食材ID']).trim() !== PENDING_ID || String(r['食材名稱']).trim() !== origName) return;
    n++;
    const v = { '食材ID': to.id, '食材名稱': to.name };
    if (to.vendor && t.cols['廠商'] !== undefined) {
      v['廠商'] = orderVendor_(to.vendor, r['科別'], to.name);
      const d = toDate_(r['使用日期']);
      if (d && t.cols['送貨組別'] !== undefined) v['送貨組別'] = deliveryGroup_(to.vendor, d.getDay(), vendorGroups);
    }
    setCells_(t, r._row, v);
  });
  return n;
}

// =====================================================================
// 範本（每位老師各自的）
// =====================================================================

function templateSheet_() {
  const sh = ss_().getSheetByName(SHEET.templates);
  if (!sh) throw new Error('試算表還沒有「範本」分頁，請管理者先新增。');
  return sh;
}

/** 我的範本：[{ name, dept, project, created, items: [{ type, id, name, vendor, perGroup, unit, note, section, noOrder }] }] */
function getTemplates(token) {
  const account = auth_(token);
  if (!ss_().getSheetByName(SHEET.templates)) return [];
  const map = {};
  const list = [];
  readTable_(SHEET.templates, ['老師', '範本名稱']).rows.forEach(function (r) {
    if (String(r['老師']).trim() !== account) return;
    const name = String(r['範本名稱']).trim();
    if (!name) return;
    if (!map[name]) {
      map[name] = { name: name, dept: String(r['科別'] || ''), project: String(r['實作項目'] || ''), created: fmtDateTime_(r['建立時間']), items: [] };
      list.push(map[name]);
    }
    map[name].items.push({
      type: String(r['類型'] || '食材'),
      id: String(r['食材ID'] || ''),
      name: String(r['名稱'] || ''),
      vendor: String(r['廠商'] || ''),
      perGroup: Number(r['一組數量']) || 0,
      unit: String(r['單位'] || ''),
      note: String(r['備註'] || ''),
      section: String(r['段落'] || ''),
      noOrder: isTrue_(r['不叫貨']),
    });
  });
  return list.sort(function (a, b) { return a.name < b.name ? -1 : 1; });
}

/**
 * 存成範本（同名的會覆蓋）。
 * t: { name, dept, project, items: [{ type: '食材'|'新食材'|'器具', id, name, vendor, perGroup, unit, note, section, noOrder }] }
 */
function saveTemplate(token, t) {
  const account = auth_(token);
  const name = clean_(t && t.name, 30);
  if (!name) throw new Error('請填寫範本名稱。');
  const items = Array.isArray(t.items) ? t.items : [];
  if (!items.length) throw new Error('範本至少要有一項食材或器具。');
  if (items.length > MAX_ITEMS_PER_ORDER) throw new Error('範本最多 ' + MAX_ITEMS_PER_ORDER + ' 項。');
  const now = new Date();
  const rows = items.map(function (it) {
    const type = ['食材', '新食材', '器具'].indexOf(it.type) >= 0 ? it.type : '食材';
    const nm = clean_(it.name, 40);
    const per = Number(it.perGroup);
    if (!nm) throw new Error('範本有品項沒有名稱。');
    if (!isFinite(per) || per <= 0) throw new Error('「' + nm + '」一組的數量需大於 0。');
    return {
      '老師': account, '範本名稱': name, '科別': clean_(t.dept, 20), '實作項目': clean_(t.project, 60),
      '類型': type, '食材ID': type === '食材' ? clean_(it.id, 20) : '', '名稱': nm, '廠商': clean_(it.vendor, 20),
      '一組數量': Math.round(per * 10000) / 10000, '單位': type === '器具' ? '' : normUnit_(clean_(it.unit, 10)),
      '備註': clean_(it.note, 100), '段落': clean_(it.section, 20), '不叫貨': it.noOrder ? true : '', '建立時間': now,
    };
  });
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    templateSheet_();
    deleteTemplateRows_(account, name);
    appendRows_(SHEET.templates, rows, { '建立時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
    return name;
  } finally {
    lock.releaseLock();
  }
}

function deleteTemplate(token, name) {
  const account = auth_(token);
  name = clean_(name, 30);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    templateSheet_();
    return deleteTemplateRows_(account, name);
  } finally {
    lock.releaseLock();
  }
}

function deleteTemplateRows_(account, name) {
  const t = readTable_(SHEET.templates, ['老師', '範本名稱']);
  const rows = t.rows.filter(function (r) {
    return String(r['老師']).trim() === account && String(r['範本名稱']).trim() === name;
  }).map(function (r) { return r._row; }).sort(function (a, b) { return b - a; });
  if (rows.length) deleteRows_(t.sheet, rows);
  return rows.length;
}

// ------------------------------------------------------------------
// 丙級題庫（全校共用：管理者匯入／修改，老師只能帶入）
// ------------------------------------------------------------------
const BINGJI_HEADERS = ['類別', '題號', '實作項目', '順序', '食材ID', '名稱', '廠商', '一組數量', '單位', '整班數量', '更新時間'];

/** 丙級題庫：[{ cat: '中餐'|'烘焙', code: '301-1', project: '青椒炒肉絲、…', items: [{ id, name, vendor, perGroup, unit, fixed }] }] */
function getBingji(token) {
  auth_(token);
  if (!ss_().getSheetByName(SHEET.bingji)) return [];
  return bingjiList_(readTable_(SHEET.bingji, ['類別', '題號']).rows);
}
function bingjiList_(rows) {
  const map = {}, list = [];
  rows.forEach(function (r) {
    const cat = String(r['類別'] || '').trim(), code = String(r['題號'] || '').trim();
    if (!code) return;
    const k = cat + '|' + code;
    if (!map[k]) { map[k] = { cat: cat, code: code, project: String(r['實作項目'] || ''), items: [] }; list.push(map[k]); }
    if (!String(r['名稱'] || '').trim()) return;
    map[k].items.push({ ord: Number(r['順序']) || 0, id: String(r['食材ID'] || '').trim(), name: String(r['名稱']).trim(), vendor: String(r['廠商'] || '').trim(),
      perGroup: Number(r['一組數量']) || 0, unit: String(r['單位'] || ''), fixed: Number(r['整班數量']) || 0 });
  });
  const num = function (c) { return String(c).split(/[^0-9]+/).filter(Boolean).map(function (x) { return ('0000' + x).slice(-4); }).join('-'); };
  list.forEach(function (b) { b.items.sort(function (x, y) { return x.ord - y.ord; }); b.items.forEach(function (it) { delete it.ord; }); });
  return list.sort(function (a, b) { return a.cat !== b.cat ? (a.cat < b.cat ? -1 : 1) : num(a.code) < num(b.code) ? -1 : num(a.code) > num(b.code) ? 1 : 0; });
}

/**
 * 管理者：存丙級題（同類別同題號的整題換掉）。
 * list: [{ cat, code, project, items: [{ id, name, vendor, perGroup, unit, fixed }] }]；remove: [{ cat, code }] 要刪的題
 */
function saveBingji(token, list, remove) {
  auth_(token, true);
  list = Array.isArray(list) ? list : []; remove = Array.isArray(remove) ? remove : [];
  if (!list.length && !remove.length) throw new Error('沒有要存的題目。');
  const now = new Date(), rows = [], keys = {};
  list.forEach(function (b) {
    const cat = clean_(b.cat, 10) || '中餐', code = clean_(b.code, 20);
    if (!code) throw new Error('有題目沒有題號。');
    const items = Array.isArray(b.items) ? b.items : [];
    if (!items.length) throw new Error(code + ' 沒有食材。');
    if (items.length > MAX_ITEMS_PER_ORDER) throw new Error(code + ' 最多 ' + MAX_ITEMS_PER_ORDER + ' 項。');
    keys[cat + '|' + code] = true;
    items.forEach(function (it, i) {
      const nm = clean_(it.name, 40), per = Number(it.perGroup) || 0, fixed = Number(it.fixed) || 0;
      if (!nm) throw new Error(code + ' 有食材沒有名稱。');
      if (!(per > 0) && !(fixed > 0)) throw new Error(code + '「' + nm + '」要填一組的量或整班的量。');
      rows.push({ '類別': cat, '題號': code, '實作項目': clean_(b.project, 80), '順序': i + 1, '食材ID': clean_(it.id, 20), '名稱': nm,
        '廠商': clean_(it.vendor, 20), '一組數量': per > 0 ? Math.round(per * 10000) / 10000 : '', '單位': normUnit_(clean_(it.unit, 10)),
        '整班數量': fixed > 0 ? Math.round(fixed * 10000) / 10000 : '', '更新時間': now });
    });
  });
  remove.forEach(function (b) { keys[clean_(b.cat, 10) + '|' + clean_(b.code, 20)] = true; });
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    let sh = ss_().getSheetByName(SHEET.bingji);
    if (!sh) { sh = ss_().insertSheet(SHEET.bingji); wrSet_(sh.getRange(1, 1, 1, BINGJI_HEADERS.length), [BINGJI_HEADERS]).setFontWeight('bold'); sh.setFrozenRows(1); delete SHEETS_[SHEET.bingji]; }
    const t = readTable_(SHEET.bingji, ['類別', '題號']);
    const del = t.rows.filter(function (r) { return keys[String(r['類別'] || '').trim() + '|' + String(r['題號'] || '').trim()]; }).map(function (r) { return r._row; });
    if (del.length) deleteRows_(t.sheet, del);
    if (rows.length) appendRows_(SHEET.bingji, rows, { '更新時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
    return { saved: list.length, removed: remove.length };
  } finally {
    lock.releaseLock();
  }
}

// =====================================================================
// 自動化：截止後自動產生廠商訂貨單、每日摘要（Email＋LINE 通知）
// =====================================================================
//
// 第一次使用：在 Apps Script 編輯器選函式「setupAutomation」按「執行」並授權，
// 之後就會在訂貨截止那天、每天早上自動執行。也可以在網站「系統設定」頁管理。

const AUTO_HANDLERS = ['autoVendorOrders', 'dailyDigest', 'weeklyMaintenance', 'remindTeachers', 'remindLastCall', 'autoReceive', 'mirrorHourly', 'ntfyTick'];
const AUTO_RCV_HOUR = 17;   // 🤖 下午 5 點後還沒驗收的進貨：驗收網自動驗收

/**
 * 授權跳不出來、或出現「你沒有呼叫 ○○ 的權限」時：在 Apps Script 編輯器選這個函式按「執行」。
 * 有任何一項權限沒勾到（例如「連線至外部服務」），會跳出授權視窗補勾；全部都有就直接執行完畢。
 */
function authorizeAll() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  return '全部權限都有了';
}

/** 在編輯器執行一次：授權並建立排程。 */
function setupAutomation() {
  setTriggers_(true);
  return automationStatus_();
}

function setTriggers_(enabled) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (AUTO_HANDLERS.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  if (!enabled) return;
  const days = [null, ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY, ScriptApp.WeekDay.WEDNESDAY, ScriptApp.WeekDay.THURSDAY, ScriptApp.WeekDay.FRIDAY];
  ScriptApp.newTrigger('autoVendorOrders').timeBased()
    .onWeekDay(days[lockRule_().wd]).atHour(vendorOrderHour_()).inTimezone(tz_()).create();
  ScriptApp.newTrigger('dailyDigest').timeBased()
    .everyDays(1).atHour(DIGEST_HOUR).inTimezone(tz_()).create();
  ScriptApp.newTrigger('weeklyMaintenance').timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(MAINT_HOUR).inTimezone(tz_()).create();
  ScriptApp.newTrigger('remindTeachers').timeBased()
    .onWeekDay(days[remindWeekday_()]).atHour(REMIND_HOUR).inTimezone(tz_()).create();
  ScriptApp.newTrigger('remindLastCall').timeBased()
    .onWeekDay(days[lockRule_().wd]).atHour(lastCallHour_()).inTimezone(tz_()).create();
  ScriptApp.newTrigger('autoReceive').timeBased()
    .everyDays(1).atHour(AUTO_RCV_HOUR).inTimezone(tz_()).create();
  if (PropertiesService.getScriptProperties().getProperty('MIRROR_AUTO')) ScriptApp.newTrigger('mirrorHourly').timeBased().everyHours(1).create();
  if (pushOn_()) ScriptApp.newTrigger('ntfyTick').timeBased().everyMinutes(10).create();
}
/** 最後提醒：截止那天、截止前約 3 小時（最早 7 點） */
function lastCallHour_() { return Math.max(7, lockRule_().h - 3); }

function automationStatus_() {
  const handlers = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  const props = PropertiesService.getScriptProperties();
  return {
    vendorTrigger: handlers.indexOf('autoVendorOrders') >= 0,
    digestTrigger: handlers.indexOf('dailyDigest') >= 0,
    maintTrigger: handlers.indexOf('weeklyMaintenance') >= 0,
    remindTrigger: handlers.indexOf('remindTeachers') >= 0,
    lastCallTrigger: handlers.indexOf('remindLastCall') >= 0,
    rcvTrigger: handlers.indexOf('autoReceive') >= 0, rcvHour: AUTO_RCV_HOUR, rcvTime: props.getProperty('LAST_AUTORCV_TIME') || '', rcvLast: props.getProperty('LAST_AUTORCV_MSG') || '',
    supa: props.getProperty('SUPA_OFF') ? 'off' : props.getProperty('SUPA_W') ? 'on' : 'wait',
    lastCallHour: lastCallHour_(),
    menuSeason: props.getProperty('MENU_SEASON'),
    lastCallTime: props.getProperty('LAST_LASTCALL_TIME') || '',
    line: lineStatus_(),
    remindHour: REMIND_HOUR,
    remindDay: WEEKDAY[remindWeekday_()],
    lockRule: lockRule_(),
    lockDefault: { wd: LOCK_WEEKDAY, h: LOCK_HOUR, m: LOCK_MINUTE },
    lockDay: WEEKDAY[lockRule_().wd],
    lineReserve: LINE_RESERVE,
    historyFolderUrl: props.getProperty('HIST_FOLDER_URL') || '',
    historyMonths: Object.keys(JSON.parse(props.getProperty('HIST_MONTHS') || '{}')).length,
    lastHistText: props.getProperty('LAST_HIST_TEXT') || '',
    errors7d: recentSystemErrors_(addDays_(new Date(), -7)).length,
    scheduleCount: scheduleCount_(),
    lastRemindTime: props.getProperty('LAST_REMIND_TIME') || '',
    lastMaintTime: props.getProperty('LAST_MAINT_TIME') || '',
    lastMaintText: props.getProperty('LAST_MAINT_TEXT') || '',
    maintHour: MAINT_HOUR,
    archiveDays: ARCHIVE_AFTER_DAYS,
    backupKeep: BACKUP_KEEP,
    emails: notifyEmails_(),
    emailsCustom: !!PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAILS'),
    lineTokenSet: !!props.getProperty('LINE_TOKEN'),
    lineBound: !!props.getProperty('LINE_TO'),
    webhookUrl: webAppUrl_(),
    receiveUrl: props.getProperty('RECEIVE_URL') || '',
    siteUrlSaved: !!props.getProperty('SITE_URL'),
    autoUrl: autoUrl_(),
    lastVendorUrl: props.getProperty('LAST_VENDOR_URL') || '',
    lastVendorTime: props.getProperty('LAST_VENDOR_TIME') || '',
    vendorHour: vendorOrderHour_(),
    digestHour: DIGEST_HOUR,
  };
}

/** 排程呼叫的函式只接受真正的排程觸發，避免被網頁直接呼叫。 */
function fromTrigger_(e) {
  if (!e || !e.triggerUid) return false;
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === String(e.triggerUid); });
}

// 排程：訂貨截止那天（預設週一中午）產生下週的廠商訂貨單
function autoVendorOrders(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  logged_('每週訂貨單', function () { runVendorOrders_(); });
}

// 排程：每天早上寄摘要（沒有新東西就不寄）
function dailyDigest(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  logged_('每日摘要', function () { runDigest_(false); });
}

// 排程：每週日晚上先備份試算表、再把舊訂單搬到「歷史訂單」
function weeklyMaintenance(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  logged_('每週備份封存', function () { runMaintenance_(); });
}

// 排程：截止前一個上課日（預設週五）下午用 LINE 私訊提醒下週還沒訂貨的老師
function remindTeachers(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  logged_('訂貨提醒', function () { runReminder_(true); });
}
// 排程：截止那天早上，再私訊一次還沒訂的老師（最後提醒）
function remindLastCall(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  logged_('最後提醒', function () { runReminder_(true, true); });
}
/**
 * 🤖 每天下午 5 點：請驗收網把「送貨日已經到了、還沒驗收」的進貨自動驗收（驗收網的程式在另一個專案，用網址叫它做）。
 * 菜商、肉商、海鮮：最後一個送貨日 17:00 後；蛋、乾貨、飲調（一週一張）：那週星期五 17:00 後。
 * 點到一半（暫存）的：保留已點的，其他當到齊。週末不做。
 */
function autoReceive(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  const wd = today_().getDay(); if (wd === 0 || wd === 6) return;
  logged_('自動驗收', function () {
    const props = PropertiesService.getScriptProperties(), url = props.getProperty('RECEIVE_URL');
    if (!url) throw new Error('驗收網還沒部署（系統設定 →「⟳ 更新進貨驗收」）。');
    const r = UrlFetchApp.fetch(url + (url.indexOf('?') >= 0 ? '&' : '?') + 'autorcv=1', { muteHttpExceptions: true, followRedirects: true });
    let out = null; try { out = JSON.parse(r.getContentText()); } catch (err) {}
    if (!out) throw new Error('驗收網沒有回應（HTTP ' + r.getResponseCode() + '）。請到系統設定按「⟳ 更新進貨驗收」，驗收網換成新版才有自動驗收。');
    if (out.error) throw new Error('驗收網：' + out.error);
    const done = out.done || [], failed = out.failed || [];
    props.setProperties({ LAST_AUTORCV_TIME: fmtDateTime_(new Date()), LAST_AUTORCV_MSG: (done.length ? '自動驗收 ' + done.length + ' 張：' + done.join('、') : '沒有要自動驗收的') + (failed.length ? '；' + failed.length + ' 張失敗' : '') });
    try { if (ntfyCfg_().rcv !== false) ntfySend_(failed.length ? '🤖 自動驗收有 ' + failed.length + ' 張失敗' : '🤖 自動驗收完成', done.length ? '自動驗收 ' + done.length + ' 張：' + done.join('、') : '今天沒有要自動驗收的', failed.length ? 4 : 2, ['robot']); } catch (err) {}
    if (failed.length) throw new Error('自動驗收有 ' + failed.length + ' 張沒存成功：' + failed.join('；'));
  });
}

// ---- 錯誤紀錄：老師在網站上遇到的錯誤、排程失敗，記到「錯誤紀錄」分頁，系統錯誤會放進每日摘要 ----

/** 排程執行失敗時記下來（再丟出去，Apps Script 的執行紀錄也看得到） */
function logged_(what, fn) {
  try {
    return fn();
  } catch (err) {
    logError_('（排程）', what, '系統錯誤', err && err.message ? err.message : String(err), '');
    throw err;
  }
}

/** 系統錯誤＝程式或 Google 服務出問題；操作提示＝給老師看的中文說明（例如「請選擇日期」） */
function errorType_(message) {
  const m = String(message || '');
  if (/TypeError|ReferenceError|RangeError|SyntaxError|is not defined|is not a function|Cannot read|Cannot set|undefined|Exception|Service|服務|逾時|timed? ?out|權限|permission|authori[sz]|Too many|quota|配額|伺服器|NetworkError|網路|網頁錯誤|failed|無法連線/i.test(m)) return '系統錯誤';
  return /[\u4e00-\u9fff]/.test(m) ? '操作提示' : '系統錯誤';
}

function logError_(account, fn, type, message, view) {
  try {
    const cache = CacheService.getScriptCache();
    const key = 'err:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, account + '|' + fn + '|' + message, Utilities.Charset.UTF_8));
    if (cache.get(key)) return;   // 同一個人、同一個錯誤 10 分鐘內只記一次
    cache.put(key, '1', 600);
    const sh = ensureSheet_(SHEET.errors, ERROR_HEADERS);
    appendRows_(SHEET.errors, [{ '時間': new Date(), '帳號': clean_(account, 30), '功能': clean_(fn, 40), '類型': type,
      '訊息': clean_(message, 300), '畫面': clean_(view, 100) }], { '時間': 'yyyy/mm/dd hh:mm:ss' });
    const extra = sh.getLastRow() - 1 - ERROR_KEEP;
    if (extra > 200) wrDeleteBlock_(sh, 2, extra);
  } catch (e) {
    console.error('錯誤紀錄寫入失敗：' + e.message);
  }
}

/** 網頁回報錯誤（google.script.run 失敗、網頁程式錯誤）。沒登入也可以回報。 */
function logClientError(token, fn, message, view) {
  const account = (token && CacheService.getScriptCache().get('session:' + token)) || '（未登入）';
  const msg = String(message || '');
  if (!msg || /SESSION_EXPIRED|MUST_CHANGE_PASSWORD|登入已逾時|請先修改密碼/.test(msg)) return false;
  const stu = token ? CacheService.getScriptCache().get('sessstu:' + token) : '';
  logError_(account, String(fn || ''), fn === '料單沒送出' ? '操作紀錄' : fn === '輸入被打斷' || fn === '看板' ? '偵錯紀錄' : errorType_(msg), (stu ? '［' + stu + '］' : '') + msg, String(view || ''));   // 沒送出的料單不算系統錯誤
  return true;
}

function errTime_(v) {
  if (v instanceof Date) return v;
  const d = parseDateTime_(String(v || '').replace(/-/g, '/'));
  return d || toDate_(v);
}

/** since 之後的系統錯誤（每日摘要、自動化畫面用） */
function recentSystemErrors_(since) {
  const sh = ss_().getSheetByName(SHEET.errors);
  if (!sh || sh.getLastRow() < 2) return [];
  return readTable_(SHEET.errors, ['時間', '類型']).rows.filter(function (r) {
    const t = errTime_(r['時間']);
    return String(r['類型']).trim() === '系統錯誤' && t && t > since;
  }).map(function (r) {
    return { time: fmtDateTime_(errTime_(r['時間'])), account: String(r['帳號'] || ''), fn: String(r['功能'] || ''), message: String(r['訊息'] || '') };
  });
}

// ---- 管理者在網站上操作 ----

function adminGetAutomation(token) {
  auth_(token, true);
  const r = automationStatus_();
  supaSnap_(token, 'A', '', r);
  return r;
}

function adminSetAutomation(token, enabled) {
  auth_(token, true);
  setTriggers_(!!enabled);
  return automationStatus_();
}

function adminRunVendorNow(token) {
  auth_(token, true);
  return runVendorOrders_();
}

function adminRunMaintenanceNow(token) {
  auth_(token, true);
  return runMaintenance_();
}

/** send = false 只預覽提醒內容，不傳送 */
function adminRunReminderNow(token, send) {
  auth_(token, true);
  return runReminder_(!!send);
}

function adminRunDigestNow(token) {
  auth_(token, true);
  return runDigest_(true);
}

/** 儲存 LINE 官方帳號的 Channel access token（先確認可以用） */
function adminSetLineToken(token, lineToken) {
  auth_(token, true);
  lineToken = String(lineToken || '').trim();
  const props = PropertiesService.getScriptProperties();
  if (!lineToken) {
    props.deleteProperty('LINE_TOKEN');
    props.deleteProperty('LINE_TO');
    return automationStatus_();
  }
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', {
    headers: { Authorization: 'Bearer ' + lineToken }, muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error('LINE 不接受這組 Channel access token，請確認複製完整（錯誤碼 ' + res.getResponseCode() + '）。');
  props.setProperty('LINE_TOKEN', lineToken);
  return automationStatus_();
}

/** 產生一次性綁定碼：用 LINE 傳「綁定 123456」給官方帳號 */
function adminLineBindCode(token) {
  auth_(token, true);
  if (!PropertiesService.getScriptProperties().getProperty('LINE_TOKEN')) throw new Error('請先儲存 Channel access token。');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('lineBind', code, LINE_BIND_MINUTES * 60);
  return { code: code, minutes: LINE_BIND_MINUTES, webhookUrl: webAppUrl_() };
}

function adminTestNotify(token) {
  auth_(token, true);
  return notify_('【測試】三信家商餐飲科訂貨系統通知',
    '<p>這是測試通知。收到這封信表示 Email 通知設定正常。</p>',
    '【測試】三信家商餐飲科訂貨系統：收到這則訊息表示 LINE 通知設定正常。');
}

// ---- LINE webhook：只處理綁定 ----
// LINE Developers 後台的 Webhook URL 填這個網站的網址（網頁應用程式網址）。
function doPost(e) {
  try {
    const body = JSON.parse(e && e.postData && e.postData.contents || '{}');
    // 🔗 別的系統自動送待辦進來（主任的自動排課…）：不是 LINE 的訊息
    if (body.ntfyAct) {   // 📲 手機通知上按的按鈕（✓ 處理好了／✓ 做完了）
      let r; try { r = ntfyAct_(body); } catch (err) { r = { ok: false, error: String(err && err.message || err) }; }
      return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
    }
    if (body.todoSync) {
      let r; try { r = todoSync_(body); } catch (err) { r = { ok: false, error: String(err && err.message || err) }; }
      return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
    }
    const props = PropertiesService.getScriptProperties();
    const lineToken = props.getProperty('LINE_TOKEN');
    (body.events || []).forEach(function (ev) {
      // 🔗 加好友但還沒綁定的人：記下來，管理者在系統設定可以直接幫他配對是哪位老師
      let pn = null; try { pn = linePendingNote_(ev, props, lineToken); } catch (e) {}
      if (pn && pn.reply && ev.replyToken) { lineReply_(ev.replyToken, pn.reply); return; }   // 自動綁好了／打招呼：回覆（免費）
      // 💬 LINE 新功能：按按鈕（postback）、管理者傳照片
      if (ev.type === 'postback' && lineToken && ev.source && ev.source.type === 'user') { try { lxPostback_(ev, ev.source.userId); } catch (e) { lineReply_(ev.replyToken, '出錯了：' + e.message); } return; }
      if (ev.type === 'message' && ev.message && ev.message.type === 'image' && lineToken && ev.source && ev.source.type === 'user') { try { lxPhotoEvent_(ev, ev.source.userId); } catch (e) { lineReply_(ev.replyToken, '出錯了：' + e.message); } return; }
      if (ev.type !== 'message' || !ev.message || ev.message.type !== 'text' || !lineToken) return;
      // 全形數字、空白換成半形；常見錯字（榜定、邦定、幫定）當成「綁定」，不然對不到、官方帳號完全不回
      ev.message.text = String(ev.message.text).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
        .replace(/\u3000/g, ' ').replace(/^\s*(榜定|邦定|幫定|绑定)/, '綁定');
      const userId = ev.source && ev.source.userId;
      if (/^驗證碼$/.test(String(ev.message.text).trim())) {
        const codeAns = updateCodeReply_(ev, props);
        if (codeAns) { lineReply_(ev.replyToken, codeAns); return; }
        // 不是綁定管理者通知的聊天室：告訴他要去哪裡傳（不回驗證碼）
        const to = String(props.getProperty('LINE_TO') || '');
        lineReply_(ev.replyToken, !to ? '還沒有綁定管理者通知的聊天室，收不到驗證碼。請到訂貨網「系統設定 → LINE 官方帳號通知」按「產生綁定碼」，在要收通知的聊天室傳「綁定 ○○○○○○」。'
          : '驗證碼只會回覆在「綁定管理者通知」的那個' + (/^[CR]/.test(to) ? '群組' : '個人聊天室') + '，這裡不會回。請到那裡傳「驗證碼」；或在網站按「收不到？改用推播傳送」。');
        return;
      }
      const cm = String(ev.message.text).trim().match(/^校隊\s*(\d{6})\s*(.{0,30})$/);
      if (cm) { lineReply_(ev.replyToken, lineCrewBind_(cm[1], ev.source)); return; }
      // 校隊登記名字、組別：「我是 中餐 王同學」
      if (/^我是\s*\S/.test(String(ev.message.text).trim()) && ev.source && ev.source.type === 'user' && lineIsCrew_(userId)) { lineReply_(ev.replyToken, lineCrewName_(String(ev.message.text).trim(), userId)); return; }
      const m = String(ev.message.text).trim().match(/^綁定\s*(群組)?\s*(\d{6})$/);
      if (!m) {
        // 選單按鈕（我的未訂貨課程、我的訂單、截止時間說明）：免費回覆；群組裡不回
        if (ev.source && ev.source.type === 'user') {
          let ex = null; try { ex = lineExtraReply_(ev.message.text, userId); } catch (e) { ex = [{ type: 'text', text: '出錯了：' + e.message }]; logError_(lineAccountOf_(userId) || '（LINE）', 'LINE 新功能', '系統錯誤', e.message, ''); }
          if (ex) { lineReplyMsgs_(ev.replyToken, ex); return; }   // 待辦／公告、查食材、再訂一次、誰有課、空教室、功能
          const adm = lineAdminReply_(ev.message.text, userId);   // 管理者：課表、料單、補訂貨（卡片，回覆不算則數）
          if (adm) { lineReplyMsgs_(ev.replyToken, adm); return; }
          const tl = lineTodayLessonsMsgs_(ev.message.text, userId);   // 老師：今天／明天的課＋每堂的料單
          if (tl) { lineReplyMsgs_(ev.replyToken, tl); return; }
          const nw = lineNextWeekMsgs_(ev.message.text, userId);   // 老師：下週的課、訂好了沒
          if (nw) { lineReplyMsgs_(ev.replyToken, nw); return; }
          const fp = lineForgotPw_(ev.message.text, userId);   // 忘記密碼：回一次性的重設連結
          if (fp) { lineReplyMsgs_(ev.replyToken, fp); return; }
          const om = lineMyOrdersMsgs_(ev.message.text, userId);   // 老師：我的訂單（卡片列出每張的材料）
          if (om) { lineReplyMsgs_(ev.replyToken, om); return; }
          const ans = lineAutoReply_(ev.message.text, userId);
          if (ans) lineReply_(ev.replyToken, ans);
          // 看起來是要綁定（有 6 位數字或「綁」字）但格式不對：告訴他怎麼打，不要完全沒反應
          else if (/\d{6}|綁/.test(ev.message.text)) lineReply_(ev.replyToken, '看不懂這句。要綁定請傳「綁定 123456」（綁定兩個字＋空格＋網站上的 6 位數字）；校隊傳「校隊 123456」。');
          else try {   // 💬 一般訊息：轉到管理者手機；告訴他收到了（回覆免費，10 分鐘內只回一次）
            if (actLineMsg_(ev.message.text, userId)) { const c0 = CacheService.getScriptCache(); if (!c0.get('lmack:' + userId)) { c0.put('lmack:' + userId, '1', 600); lineReply_(ev.replyToken, '收到了，已經通知管理者，會盡快回覆你 🙏'); } }
          } catch (e) { console.error('LINE 轉手機：' + e.message); }
        }
        return;
      }
      const cache = CacheService.getScriptCache();
      const code = cache.get('lineBind');
      const teacher = !m[1] && cache.get('tbind:' + m[2]);
      if (teacher && ev.source && ev.source.type === 'user' && userId) {
        // 老師個人綁定
        const old = props.getProperty('LU:' + teacher);
        if (old) props.deleteProperty('LA:' + old);
        const prevAcc = props.getProperty('LA:' + userId);
        if (prevAcc) props.deleteProperty('LU:' + prevAcc);
        props.setProperty('LU:' + teacher, userId);
        props.setProperty('LA:' + userId, teacher);
        props.deleteProperty('LP:' + userId);
        cache.remove('tbind:' + m[2]);
        if (isAdmin_(teacher)) { lineLinkAdminMenu_(userId); lineReply_(ev.replyToken, teacher + '，綁定完成！您是管理者，下方選單會換成管理者版：補訂貨、訂貨系統、驗收系統、查看課表、查看料單、查看叫貨單（選單沒換的話，關掉聊天室再打開）。'); return; }
        lineReply_(ev.replyToken, teacher + ' 老師，綁定完成！之後有課還沒訂貨時，會在截止前提醒您。\n點下方選單「我的未訂貨課程」隨時可以查詢。');
        return;
      }
      let reply;
      if (code && code === m[2] && m[1]) {
        // 「綁定群組 123456」：在老師的 LINE 群組裡傳，之後訂貨提醒會傳到這個群組
        reply = '訂貨提醒已改成私訊老師個人，不用綁定群組了。請老師登入網站 →「我的課」→「綁定我的 LINE」。';
      } else if (code && code === m[2]) {
        const to = ev.source && (ev.source.groupId || ev.source.roomId || ev.source.userId);
        props.setProperty('LINE_TO', to);
        cache.remove('lineBind');
        reply = '綁定完成！之後訂貨系統的通知會傳到這裡。';
      } else {
        reply = '綁定碼不正確或已過期，請到網站重新產生。';
      }
      UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + lineToken },
        payload: JSON.stringify({ replyToken: ev.replyToken, messages: [{ type: 'text', text: reply }] }),
      });
    });
  } catch (err) {
    console.error('LINE webhook：' + err.message);
    logError_('（LINE）', 'LINE 回覆', '系統錯誤', err.message, '');
  }
  return ContentService.createTextOutput('OK');
}

// ---- 通知 ----

function notifyEmails_() {
  const saved = String(PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAILS') || '').split(',').filter(Boolean);
  if (saved.length) return saved;   // 「系統設定 → Email 通知」設定的
  if (NOTIFY_EMAILS.length) return NOTIFY_EMAILS.slice();
  const me = Session.getEffectiveUser().getEmail();
  return me ? [me] : [];
}

/**
 * 傳到 LINE 的網站連結：加上 openExternalBrowser=1，LINE 會直接用手機的瀏覽器（Safari／Chrome）打開，
 * 不用 LINE 內建瀏覽器（內建瀏覽器開 Apps Script 網站常出現「目前無法開啟這個檔案」）。
 */
function lineUrl_(page) {
  const u = webAppUrl_();
  return u ? u + '?' + (page ? 'page=' + page + '&' : '') + 'openExternalBrowser=1' : '';
}

/** 網站網址：優先用管理者在「自動化」設定的網址（部署很多個時，Apps Script 自己回報的可能是舊的） */
function webAppUrl_() {
  const saved = PropertiesService.getScriptProperties().getProperty('SITE_URL');
  if (saved) return saved;
  return autoUrl_();
}

function autoUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

/** 管理者設定網站網址（LINE 通知、選單、摘要裡的連結都用這個）；空白 = 改回自動判斷 */
/** 管理者：設定收通知的 Email（最多 5 個，逗號分開）；空白＝改回寄給部署網站的帳號 */
function adminSetNotifyEmails(token, text) {
  auth_(token, true);
  const list = String(text || '').split(/[\s,，、;；]+/).map(function (x) { return x.trim().toLowerCase(); }).filter(Boolean)
    .filter(function (x, i, a) { return a.indexOf(x) === i; });
  if (list.length > 5) throw new Error('最多 5 個 Email。');
  list.forEach(function (x) { if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)) throw new Error('「' + x + '」不是正確的 Email。'); });
  const props = PropertiesService.getScriptProperties();
  if (list.length) props.setProperty('NOTIFY_EMAILS', list.join(',')); else props.deleteProperty('NOTIFY_EMAILS');
  return automationStatus_();
}

/** 管理者：只寄一封測試信（不傳 LINE，不花則數） */
function adminTestEmail(token) {
  auth_(token, true);
  return notify_('【測試】三信家商餐飲科訂貨系統 Email 通知',
    '<p>這是測試信。收到這封信表示 Email 通知設定正常，之後的每日摘要、叫貨確定等通知都會寄到這裡。</p>', null);
}

function adminSetSiteUrl(token, url) {
  auth_(token, true);
  url = String(url || '').trim().replace(/[?#].*$/, '');
  const props = PropertiesService.getScriptProperties();
  if (!url) {
    props.deleteProperty('SITE_URL');
  } else {
    if (!/^https:\/\/script\.google\.com\/(a\/macros\/[^\/]+|macros)\/s\/[\w-]+\/exec$/.test(url)) {
      throw new Error('網址格式不對，請貼上「管理部署」裡的網頁應用程式網址（https://script.google.com/macros/s/…/exec）。');
    }
    props.setProperty('SITE_URL', url);
  }
  return automationStatus_();
}

// =====================================================================
// 一鍵更新程式（管理者用手機也能更新）
// 保護：① 只有內建「管理者」帳號能用；② 每次更新／還原都要輸入傳到管理者 LINE 的驗證碼（錯 3 次鎖 1 小時）；
// ③ 只從固定的 GitHub 儲存庫讀程式，token 只有唯讀權限；④ 只更新到畫面上看到的那一版（版本代碼要一致）；
// ⑤ Apps Script 會擋語法錯誤，部署後自動測試網站，打不開就自動還原；⑥ 每次都記在「更新紀錄」分頁並用 LINE 通知。
// 需要：script.google.com/home/usersettings 打開「Google Apps Script API」，appsscript.json 有 script.projects、script.deployments 權限。
// =====================================================================
const UPDATE_REPO = 'win-sam0503/-';
const UPDATE_DIR = 'order-site';
const UPDATE_DEFAULT_BRANCH = 'claude/hi-ksvoju';
const UPDATE_FILES = { Code: ['Code.gs', 'SERVER_JS'], Index: ['Index.html', 'HTML'], RichMenu: ['RichMenu.html', 'HTML'] };
const UPDATE_LOG_HEADERS = ['時間', '動作', '版本', '說明', '結果', '操作人'];

/** 只有內建的管理者帳號（不含後來設定的管理者）可以更新程式 */
function updateOwner_(token) {
  const account = auth_(token, true);
  if (ADMIN_ACCOUNTS.indexOf(account) < 0) throw new Error('只有內建的「管理者」帳號可以更新程式。');
  return account;
}

function gh_(path, raw) {
  const tk = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!tk) throw new Error('還沒設定 GitHub token，請先在「更新程式」的設定貼上。');
  const res = UrlFetchApp.fetch('https://api.github.com/repos/' + UPDATE_REPO + '/' + path, {
    headers: { Authorization: 'Bearer ' + tk, Accept: raw ? 'application/vnd.github.raw' : 'application/vnd.github+json',
      'User-Agent': 'order-site-updater', 'X-GitHub-Api-Version': '2022-11-28' },
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  if (code === 401) throw new Error('GitHub token 不正確或已過期，請重新產生一組貼上。');
  if (code === 403) throw new Error('GitHub 拒絕存取（token 沒有這個儲存庫的「Contents 唯讀」權限，或暫時超過次數）。');
  if (code === 404) throw new Error('GitHub 上找不到（' + path.split('?')[0] + '）：請確認分支名稱和 token 的儲存庫權限。');
  if (code >= 300) throw new Error('GitHub 回應錯誤（' + code + '）。');
  return raw ? res.getContentText('UTF-8') : JSON.parse(res.getContentText('UTF-8'));
}

function gas_(method, path, body) { return gasAt_(ScriptApp.getScriptId(), method, path, body); }

/** Apps Script API：scriptId 空白＝建立新專案（POST /v1/projects） */
function gasAt_(scriptId, method, path, body) {
  const opt = { method: method, contentType: 'application/json', headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  if (body) opt.payload = JSON.stringify(body);
  const res = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects' + (scriptId ? '/' + scriptId : '') + path, opt);
  const code = res.getResponseCode(), text = res.getContentText('UTF-8');
  if (code >= 300) {
    let m = '';
    try { m = JSON.parse(text).error.message; } catch (e) { m = text.slice(0, 300); }
    if (/not enabled the Apps Script API/i.test(m)) {
      throw new Error('還沒打開「Google Apps Script API」：請用電腦到 script.google.com/home/usersettings 打開，等幾分鐘再試。');
    }
    if (/has not been used in project|is disabled/i.test(m)) {
      const link = (m.match(/https:\/\/console\.\S+?(?=[\s.]*$|\s)/) || [])[0] || '';
      const proj = (m.match(/project (\d+)/) || [])[1] || '';
      throw new Error('個人設定的 Apps Script API 已開啟，但這個程式所屬的 Google Cloud 專案' + (proj ? '（' + proj + '）' : '') +
        '還沒啟用 Apps Script API。請用電腦打開：' + (link || 'https://console.cloud.google.com/apis/library/script.googleapis.com' + (proj ? '?project=' + proj : '')) +
        ' 按「啟用」，等 5 分鐘再試。打不開或沒有權限時，要把 Apps Script 換到自己的 Google Cloud 專案（見說明）。');
    }
    if (code === 403) throw new Error('程式沒有「管理 Apps Script 專案」的權限：請用電腦貼上新的 appsscript.json，再執行一次授權。（' + m + '）');
    throw new Error(m || ('Apps Script API 錯誤（' + code + '）'));
  }
  return text ? JSON.parse(text) : {};
}

/** 現在網站用的部署 ID（從「自動化 → 網站網址」取） */
function updateDeploymentId_() {
  const m = String(webAppUrl_() || '').match(/\/s\/([\w-]+)\/exec/);
  if (!m) throw new Error('找不到網站的部署 ID，請先在「自動化 → 網站網址」貼上正在使用的網址。');
  return m[1];
}

function updateState_() {
  const p = PropertiesService.getScriptProperties();
  return { sha: p.getProperty('UPDATE_SHA') || '', at: p.getProperty('UPDATE_AT') || '', version: Number(p.getProperty('UPDATE_VERSION') || 0),
    prevVersion: Number(p.getProperty('UPDATE_PREV_VERSION') || 0), prevSha: p.getProperty('UPDATE_PREV_SHA') || '' };
}

function updateLog_(action, version, note, result, who) {
  try {
    ensureSheet_('更新紀錄', UPDATE_LOG_HEADERS);
    appendRows_('更新紀錄', [{ '時間': new Date(), '動作': action, '版本': version, '說明': String(note || '').slice(0, 200), '結果': result, '操作人': who }],
      { '時間': 'yyyy/mm/dd hh:mm' });
  } catch (e) { console.error('updateLog_ ' + e.message); }
  // 結果在網站上和「更新紀錄」看得到，不另外推播（省 LINE 則數）；只有驗證碼錯太多次被鎖定時通知
  if (/^拒絕/.test(String(result))) linePush_(PropertiesService.getScriptProperties().getProperty('LINE_TO'), '【訂貨系統更新】' + action + '：' + result + (version ? '（' + version + '）' : '') + (note ? '\n' + note : ''));
}

/** 管理者：更新程式的狀態（目前版本、GitHub 上的版本） */
function adminUpdateInfo(token, branch) {
  updateOwner_(token);
  const p = PropertiesService.getScriptProperties();
  branch = clean_(branch, 100) || p.getProperty('UPDATE_BRANCH') || UPDATE_DEFAULT_BRANCH;
  const out = { hasToken: !!p.getProperty('GITHUB_TOKEN'), lineReady: !!(p.getProperty('LINE_TOKEN') && p.getProperty('LINE_TO')),
    branch: branch, current: updateState_(), repo: UPDATE_REPO, lockedUntil: Number(p.getProperty('UPDATE_LOCK_UNTIL') || 0) };
  if (!out.hasToken) return out;
  out.receive = { url: p.getProperty('RECEIVE_URL') || '', sha: p.getProperty('RECEIVE_SHA') || '', at: p.getProperty('RECEIVE_AT') || '' };
  try {
    out.branches = gh_('branches?per_page=100').map(function (b) { return b.name; });
    const rc = gh_('commits?sha=' + encodeURIComponent(branch) + '&path=' + RECEIVE_DIR + '&per_page=1')[0];
    if (rc) out.receive.latest = { sha: rc.sha, message: String(rc.commit.message || '').split('\n')[0].slice(0, 120), date: rc.commit.committer ? rc.commit.committer.date : '' };
    out.commits = gh_('commits?sha=' + encodeURIComponent(branch) + '&path=' + UPDATE_DIR + '&per_page=10').map(function (c) {
      return { sha: c.sha, message: String(c.commit.message || '').split('\n')[0].slice(0, 120), date: c.commit.committer ? c.commit.committer.date : '' };
    });
  } catch (e) {
    out.error = e.message;
  }
  return out;
}

/** 管理者：存 GitHub token（空白＝不改；"-"＝刪除）和分支 */
function adminSaveUpdateSettings(token, ghToken, branch) {
  const who = updateOwner_(token);
  const p = PropertiesService.getScriptProperties();
  const t = String(ghToken || '').trim();
  if (t === '-') { p.deleteProperty('GITHUB_TOKEN'); updateLog_('刪除 GitHub token', '', '', '完成', who); }
  else if (t) {
    if (!/^(github_pat_|ghp_)\w+$/.test(t)) throw new Error('這看起來不像 GitHub token（應該是 github_pat_ 開頭）。');
    p.setProperty('GITHUB_TOKEN', t);
    updateLog_('設定 GitHub token', '', '', '完成', who);
  }
  const b = clean_(branch, 100);
  if (b) p.setProperty('UPDATE_BRANCH', b);
  return adminUpdateInfo(token, b);
}

/**
 * 管理者：要更新或還原前，先產生 6 位數驗證碼（5 分鐘有效）。
 * 預設不主動推播（推播會算 LINE 則數）：管理者在綁定通知的 LINE 聊天室傳「驗證碼」，webhook 免費回覆。
 * push = true：收不到回覆時改用推播（算 1 則）。
 */
function adminRequestUpdateCode(token, action, sha, push) {
  updateOwner_(token);
  const p = PropertiesService.getScriptProperties();
  if (Number(p.getProperty('UPDATE_LOCK_UNTIL') || 0) > Date.now()) throw new Error('驗證碼錯太多次，已鎖定 1 小時，請稍後再試。');
  if (action !== 'update' && action !== 'rollback' && action !== 'receive') throw new Error('動作不正確。');
  const to = p.getProperty('LINE_TO');
  if (!to || !p.getProperty('LINE_TOKEN')) throw new Error('要先設定 LINE 通知（自動化 → LINE 官方帳號通知），才收得到驗證碼。');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('updCode', JSON.stringify({ code: code, action: action, sha: String(sha || ''), tries: 0 }), 300);
  if (!push) return { sent: false };
  if (!linePush_(to, updateCodeText_(action, sha, code))) {
    throw new Error('驗證碼傳送失敗，請確認 LINE 設定或本月則數。');
  }
  return { sent: true };
}

function updateCodeText_(action, sha, code) {
  const what = action === 'update' ? '更新程式到版本 ' + String(sha || '').slice(0, 7)
    : action === 'receive' ? '建立／更新進貨驗收網站到版本 ' + String(sha || '').slice(0, 7) : '還原成上一版';
  return '【訂貨系統】' + what + ' 的驗證碼：' + code + '\n5 分鐘內有效。\n如果不是你按的，請不要告訴任何人，並馬上修改管理者密碼。';
}

/** LINE 傳「驗證碼」：只有綁定成管理者通知的那個聊天室（LINE_TO）會回覆，回覆不算則數 */
function updateCodeReply_(ev, props) {
  const src = ev.source && (ev.source.groupId || ev.source.roomId || ev.source.userId);
  // 綁定管理者通知的聊天室；或內建管理者帳號本人的個人聊天（管理者選單「🔑 驗證碼」）
  const owner = ev.source && ev.source.type === 'user' && ADMIN_ACCOUNTS.indexOf(lineAccountOf_(ev.source.userId)) >= 0;
  if (!src || (src !== props.getProperty('LINE_TO') && !owner)) return null;
  const s = JSON.parse(CacheService.getScriptCache().get('updCode') || 'null');
  if (!s) return '目前沒有要更新或還原的動作。請先到網站「更新程式」按「⟳ 更新到…」，再傳「驗證碼」。';
  return updateCodeText_(s.action, s.sha, s.code);
}

function verifyUpdateCode_(action, sha, code, who) {
  const cache = CacheService.getScriptCache(), p = PropertiesService.getScriptProperties();
  if (Number(p.getProperty('UPDATE_LOCK_UNTIL') || 0) > Date.now()) throw new Error('驗證碼錯太多次，已鎖定 1 小時，請稍後再試。');
  const s = JSON.parse(cache.get('updCode') || 'null');
  if (!s || s.action !== action || (action !== 'rollback' && s.sha !== sha)) throw new Error('驗證碼已過期或不是這個動作的，請重新按「傳驗證碼」。');
  if (String(code || '').trim() !== s.code) {
    s.tries++;
    if (s.tries >= 3) {
      cache.remove('updCode');
      p.setProperty('UPDATE_LOCK_UNTIL', String(Date.now() + 3600 * 1000));
      updateLog_(action === 'update' ? '更新程式' : '還原', '', '驗證碼錯 3 次，鎖定 1 小時', '拒絕', who);
      throw new Error('驗證碼錯 3 次，已鎖定 1 小時。');
    }
    cache.put('updCode', JSON.stringify(s), 300);
    throw new Error('驗證碼不對，還可以再試 ' + (3 - s.tries) + ' 次。');
  }
  cache.remove('updCode');
}

/** 部署後測試：打開網站的健康檢查（?health=1），新程式能讀取、畫面能產生才算成功 */
function updateHealthy_() {
  try {
    // 帶上自己的授權，網站設成「只限學校帳號」也打得開
    const res = UrlFetchApp.fetch('https://script.google.com/macros/s/' + updateDeploymentId_() + '/exec?health=1', {
      muteHttpExceptions: true, followRedirects: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    return res.getResponseCode() === 200 && /ORDER_SITE_OK/.test(res.getContentText());
  } catch (e) {
    return false;
  }
}

function deployVersion_(version, note) {
  gas_('put', '/deployments/' + updateDeploymentId_(), { deploymentConfig: { scriptId: ScriptApp.getScriptId(), versionNumber: version,
    manifestFileName: 'appsscript', description: String(note).slice(0, 100) } });
}

/** 管理者：輸入 LINE 驗證碼後，把網站更新成 GitHub 上 branch 的 sha 那一版 */
function adminRunUpdate(token, branch, sha, code) {
  const who = updateOwner_(token);
  branch = clean_(branch, 100) || UPDATE_DEFAULT_BRANCH;
  if (!/^[0-9a-f]{40}$/.test(String(sha || ''))) throw new Error('版本不正確，請重新整理。');
  verifyUpdateCode_('update', sha, code, who);
  const lock = scriptLock_();
  if (!lock.tryLock(5000)) throw new Error('有人正在更新，請稍等一下再試。');
  const short = sha.slice(0, 7);
  try {
    const head = gh_('commits?sha=' + encodeURIComponent(branch) + '&path=' + UPDATE_DIR + '&per_page=1')[0];
    if (!head || head.sha !== sha) throw new Error('GitHub 上的最新版本跟畫面上的不一樣，請按「重新整理」確認後再更新。');
    const msg = String(head.commit.message || '').split('\n')[0].slice(0, 80);
    const src = {};
    Object.keys(UPDATE_FILES).forEach(function (name) {
      try { src[name] = gh_('contents/' + UPDATE_DIR + '/' + UPDATE_FILES[name][0] + '?ref=' + sha, true); } catch (e) { if (name !== 'RichMenu') throw e; }
    });
    if (!/function doGet\s*\(/.test(src.Code || '') || src.Code.length < 50000) throw new Error('GitHub 上的 Code.gs 看起來不完整，沒有更新。');
    pwGuard_(src.Code);
    if (!/<\/html>\s*$/i.test(src.Index || '') || src.Index.length < 50000) throw new Error('GitHub 上的 Index.html 看起來不完整，沒有更新。');
    const manifest = gh_('contents/' + UPDATE_DIR + '/appsscript.json?ref=' + sha, true);
    const before = gas_('get', '/content');
    const files = JSON.parse(JSON.stringify(before.files || []));
    const cur = files.find(function (f) { return f.name === 'appsscript'; });
    const scopes = function (j) { try { return (JSON.parse(j).oauthScopes || []).slice().sort().join(' '); } catch (e) { return '?'; } };
    if (cur && scopes(cur.source) !== scopes(manifest)) throw new Error('這次更新需要新的權限（appsscript.json 改了），請用電腦更新並授權一次。');
    Object.keys(src).forEach(function (name) {
      const f = files.find(function (x) { return x.name === name; });
      if (f) f.source = src[name]; else files.push({ name: name, type: UPDATE_FILES[name][1], source: src[name] });
    });
    if (cur) cur.source = manifest;
    try {
      gas_('put', '/content', { files: files });
    } catch (e) {
      throw new Error('新程式存不進 Apps Script（' + e.message + '），網站維持原本的版本。');
    }
    let ver;
    try { ver = gas_('post', '/versions', { description: 'GitHub ' + short + '：' + msg }).versionNumber; }
    catch (e) { try { gas_('put', '/content', { files: before.files }); } catch (e2) {} throw versionLimitError_(e, '訂貨系統'); }   // 建不了版本：程式換回原本的，網站照舊
    const dep = gas_('get', '/deployments/' + updateDeploymentId_());
    const prev = dep.deploymentConfig && dep.deploymentConfig.versionNumber || 0;
    deployVersion_(ver, '一鍵更新 ' + short + ' ' + msg);
    if (!updateHealthy_()) {
      // 新版本打不開：網站和排程都換回原本的程式
      if (prev) deployVersion_(prev, '自動還原（' + short + ' 測試失敗）');
      gas_('put', '/content', { files: before.files });
      updateLog_('更新程式', short, msg, '失敗，已自動還原', who);
      throw new Error('新版本部署後網站打不開，已經自動還原成原本的版本。請把這個狀況告訴 Claude。');
    }
    const p = PropertiesService.getScriptProperties(), st = updateState_();
    p.setProperties({ UPDATE_PREV_VERSION: String(prev), UPDATE_PREV_SHA: st.sha, UPDATE_SHA: sha, UPDATE_VERSION: String(ver),
      UPDATE_AT: fmtDateTime_(new Date()), UPDATE_BRANCH: branch });
    updateLog_('更新程式', short, msg, '成功（Apps Script 版本 ' + ver + '）', who);
    return { ok: true, version: ver, message: msg, info: adminUpdateInfo(token, branch) };
  } catch (e) {
    if (!/已經自動還原/.test(e.message)) updateLog_('更新程式', short, e.message, '沒有更新', who);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

const RECEIVE_DIR = 'receive-site';

/**
 * 管理者：輸入 LINE 驗證碼後，建立（第一次）或更新「進貨驗收」網站：
 * 在你的 Google 帳號新增一個 Apps Script 專案、貼上 GitHub 上 receive-site 的程式、部署成網頁應用程式（誰都打得開網址，但要用管理者帳號密碼登入）。
 */
function adminReceiveSite(token, branch, sha, code) {
  const who = updateOwner_(token);
  branch = clean_(branch, 100) || UPDATE_DEFAULT_BRANCH;
  if (!/^[0-9a-f]{40}$/.test(String(sha || ''))) throw new Error('版本不正確，請重新整理。');
  verifyUpdateCode_('receive', sha, code, who);
  const lock = scriptLock_();
  if (!lock.tryLock(5000)) throw new Error('有人正在更新，請稍等一下再試。');
  const p = PropertiesService.getScriptProperties(), short = sha.slice(0, 7);
  try {
    const head = gh_('commits?sha=' + encodeURIComponent(branch) + '&path=' + RECEIVE_DIR + '&per_page=1')[0];
    if (!head || head.sha !== sha) throw new Error('GitHub 上的最新版本跟畫面上的不一樣，請按「重新整理」確認後再做。');
    const msg = String(head.commit.message || '').split('\n')[0].slice(0, 80);
    const get = function (f) { return gh_('contents/' + RECEIVE_DIR + '/' + f + '?ref=' + sha, true); };
    const files = [{ name: 'appsscript', type: 'JSON', source: get('appsscript.json') },
      { name: 'Code', type: 'SERVER_JS', source: get('Code.gs') }, { name: 'Index', type: 'HTML', source: get('Index.html') }];
    if (!/function doGet\s*\(/.test(files[1].source) || !/<\/html>\s*$/i.test(files[2].source)) throw new Error('GitHub 上的進貨驗收程式看起來不完整，沒有更新。');
    pwGuard_(files[1].source);
    const pwOk = /function pwDec_\s*\(/.test(files[1].source);
    if (pwOk) files.push({ name: 'PwKey', type: 'SERVER_JS', source: '// 老師密碼的鑰匙（訂貨網更新時自動放的），不要給別人看\nconst PW_KEY_SHARED_ = ' + JSON.stringify(pwKey_(true)) + ';\n' });
    let id = p.getProperty('RECEIVE_SCRIPT_ID'), created = false;
    if (!id) {
      id = gasAt_('', 'post', '', { title: '進貨驗收' }).scriptId;
      p.setProperty('RECEIVE_SCRIPT_ID', id);
      created = true;
    }
    let old = null;
    try { old = gasAt_(id, 'get', '/content'); } catch (e) {}
    gasAt_(id, 'put', '/content', { files: files });
    let ver;
    try { ver = gasAt_(id, 'post', '/versions', { description: 'GitHub ' + short + '：' + msg }).versionNumber; }
    catch (e) { if (old && old.files) { try { gasAt_(id, 'put', '/content', { files: old.files }); } catch (e2) {} } throw versionLimitError_(e, '進貨驗收'); }
    const cfg = { deploymentConfig: { scriptId: id, versionNumber: ver, manifestFileName: 'appsscript', description: '進貨驗收 ' + short } };
    let dep = null, depId = p.getProperty('RECEIVE_DEPLOY_ID');
    if (depId) { try { dep = gasAt_(id, 'put', '/deployments/' + depId, cfg); } catch (e) { dep = null; } }
    if (!dep) { dep = gasAt_(id, 'post', '/deployments', cfg.deploymentConfig); depId = dep.deploymentId; }
    const web = (dep.entryPoints || []).filter(function (x) { return x.entryPointType === 'WEB_APP'; })[0];
    const url = web && web.webApp && web.webApp.url || 'https://script.google.com/macros/s/' + depId + '/exec';
    p.setProperties({ RECEIVE_DEPLOY_ID: depId, RECEIVE_URL: url, RECEIVE_SHA: sha, RECEIVE_PW: pwOk ? '1' : '0', RECEIVE_AT: fmtDateTime_(new Date()) });
    updateLog_(created ? '建立進貨驗收網站' : '更新進貨驗收網站', short, msg, '成功（版本 ' + ver + '）', who);
    return { ok: true, created: created, url: url, info: adminUpdateInfo(token, branch) };
  } catch (e) {
    updateLog_('進貨驗收網站', short, e.message, '沒有完成', who);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/** 管理者：輸入 LINE 驗證碼後，還原成上一版（網站和排程用的程式都換回去） */
function adminRollbackUpdate(token, code) {
  const who = updateOwner_(token);
  const st = updateState_();
  if (!st.prevVersion) throw new Error('沒有可以還原的上一版。');
  verifyUpdateCode_('rollback', '', code, who);
  const lock = scriptLock_();
  if (!lock.tryLock(5000)) throw new Error('有人正在更新，請稍等一下再試。');
  try {
    const old = gas_('get', '/content?versionNumber=' + st.prevVersion);
    pwGuard_(((old.files || []).filter(function (f) { return f.name === 'Code'; })[0] || {}).source);
    gas_('put', '/content', { files: old.files });
    deployVersion_(st.prevVersion, '還原到版本 ' + st.prevVersion);
    PropertiesService.getScriptProperties().setProperties({ UPDATE_VERSION: String(st.prevVersion), UPDATE_SHA: st.prevSha,
      UPDATE_PREV_VERSION: '0', UPDATE_PREV_SHA: '', UPDATE_AT: fmtDateTime_(new Date()) });
    updateLog_('還原', st.prevSha ? st.prevSha.slice(0, 7) : '版本 ' + st.prevVersion, '', '成功', who);
    return { ok: true, version: st.prevVersion, info: adminUpdateInfo(token) };
  } finally {
    lock.releaseLock();
  }
}

/** 寄 Email，並在有綁定 LINE 時推播。回傳各管道的結果。 */
function notify_(subject, html, lineText) {
  const out = { email: '', line: '' };
  const to = notifyEmails_();
  try {
    if (to.length) {
      MailApp.sendEmail({ to: to.join(','), subject: subject, htmlBody: html + '<p style="color:#888;font-size:12px">' + SITE_TITLE + ' 自動通知</p>' });
      out.email = '已寄到 ' + to.join('、');
    } else {
      out.email = '沒有收件人';
    }
  } catch (e) {
    out.email = 'Email 寄送失敗：' + e.message;
  }
  const props = PropertiesService.getScriptProperties();
  const lineToken = props.getProperty('LINE_TOKEN'), lineTo = props.getProperty('LINE_TO');
  if (lineText === null) {
    out.line = '只寄 Email（不傳 LINE，省則數）';
  } else if (lineToken && lineTo) {
    try {
      const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + lineToken },
        payload: JSON.stringify({ to: lineTo, messages: [{ type: 'text', text: String(lineText).slice(0, 4900) }] }),
      });
      out.line = res.getResponseCode() === 200 ? '已傳到 LINE' : 'LINE 傳送失敗（錯誤碼 ' + res.getResponseCode() + '）';
    } catch (e) {
      out.line = 'LINE 傳送失敗：' + e.message;
    }
  } else {
    out.line = '尚未綁定 LINE';
  }
  return out;
}

// ---- 每週維護：備份＋封存 ----

function runMaintenance_() {
  const props = PropertiesService.getScriptProperties();
  const out = { backup: null, archived: 0, orders: 0, error: '' };
  try {
    out.backup = backupSpreadsheet_();
  } catch (e) {
    out.error = '備份失敗，這次先不封存舊訂單：' + e.message;
  }
  if (!out.error) {
    try {
      const a = archiveOldOrders_();
      out.archived = a.rows; out.orders = a.orders; out.before = a.before;
    } catch (e) {
      out.error = '封存舊訂單失敗：' + e.message;
    }
  }
  if (!out.error) {
    try {
      out.purArchived = archiveOldPurchases_();
    } catch (e) {
      out.purError = '叫貨紀錄封存失敗：' + e.message;   // 不影響其他維護
    }
  }
  if (!out.error) {
    try {
      out.pendArchived = archivePendingReviews_();
    } catch (e) {
      out.pendError = '待審核食材紀錄封存失敗：' + e.message;   // 不影響其他維護
    }
  }
  if (!out.error) {
    try {
      out.history = exportHistoryMonths_();
    } catch (e) {
      out.error = '歷史訂單存檔失敗：' + e.message;
    }
  }
  const lines = [];
  if (out.backup) lines.push('已備份試算表（保留最近 ' + BACKUP_KEEP + ' 份' + (out.backup.removed ? '，刪除 ' + out.backup.removed + ' 份舊備份' : '') + '）');
  if (!out.error) lines.push(out.orders ? '已把 ' + out.orders + ' 張舊訂單（上課日期 ' + out.before + ' 以前）搬到「' + SHEET.history + '」' : '沒有需要封存的舊訂單');
  if (out.purArchived && out.purArchived.rows) lines.push('已把 ' + out.purArchived.rows + ' 筆舊叫貨紀錄（送貨日期 ' + out.purArchived.before + ' 以前）搬到「' + SHEET.purchaseHist + '」');
  if (out.purError) lines.push('⚠ ' + out.purError);
  if (out.pendArchived) lines.push('已把 ' + out.pendArchived.rows + ' 筆審核完超過 ' + PENDING_KEEP_DAYS + ' 天的「待審核食材」紀錄搬到雲端硬碟「' + HISTORY_FOLDER_NAME + '」的「' + PENDING_ARCHIVE_NAME + '」');
  if (out.pendError) lines.push('⚠ ' + out.pendError);
  if (out.history) lines.push.apply(lines, historyLines_(out.history));
  if (out.error) lines.push('⚠ ' + out.error);
  const text = lines.join('；');
  props.setProperty('LAST_MAINT_TIME', fmtDateTime_(new Date()));
  props.setProperty('LAST_MAINT_TEXT', text);
  out.notify = notify_('【每週維護】' + (out.error ? '有問題，請查看' : '完成'),
    '<ul>' + lines.map(function (l) { return '<li>' + escHtml_(l) + '</li>'; }).join('') + '</ul>' +
      (out.backup ? '<p><a href="' + out.backup.url + '">打開這週的備份</a>（雲端硬碟資料夾「' + escHtml_(BACKUP_FOLDER_NAME) + '」）</p>' : '') +
      (out.history && out.history.files.length ? '<p><a href="' + out.history.folderUrl + '">打開歷史訂單資料夾</a></p>' : ''),
    '【每週維護】\n' + lines.join('\n'));
  out.text = text;
  return out;
}

// ---- 待審核食材：審核完（已核准、已對應、已退回）超過 PENDING_KEEP_DAYS 天的紀錄，搬到雲端硬碟的「待審核食材紀錄」檔案 ----
const PENDING_KEEP_DAYS = 30;
const PENDING_ARCHIVE_NAME = '待審核食材紀錄';
function archivePendingReviews_() {
  const sh = ss_().getSheetByName(SHEET.pending);
  if (!sh || sh.getLastRow() < 2) return null;
  const lock = scriptLock_();
  lock.waitLock(30000);
  try {
    const t = readTable_(SHEET.pending, ['食材名稱', '審核狀態']);
    const cut = addDays_(today_(), -PENDING_KEEP_DAYS);
    const old = t.rows.filter(function (r) {
      const st = String(r['審核狀態'] || '').trim(), d = r['新增時間'] instanceof Date ? r['新增時間'] : null;
      return st && st !== '待審核' && d && d < cut;
    });
    if (!old.length) return null;
    const lastCol = sh.getLastColumn();
    const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const raw = sh.getRange(1, 1, sh.getLastRow(), lastCol).getValues();
    const props = PropertiesService.getScriptProperties();
    let file = null;
    const id = props.getProperty('PEND_ARCHIVE_ID');
    if (id) { try { file = SpreadsheetApp.openById(id); } catch (e) { file = null; } }
    if (!file) {
      file = SpreadsheetApp.create(PENDING_ARCHIVE_NAME);
      DriveApp.getFileById(file.getId()).moveTo(folderNamed_(HISTORY_FOLDER_NAME));
      file.getSheets()[0].getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');   // 別的檔案（不是訂貨表）
      file.getSheets()[0].setFrozenRows(1);
      props.setProperty('PEND_ARCHIVE_ID', file.getId());
    }
    const dst = file.getSheets()[0];
    const vals = old.map(function (r) { return raw[r._row - 1]; });
    dst.getRange(dst.getLastRow() + 1, 1, vals.length, header.length).setValues(vals);   // 別的檔案（不是訂貨表）
    SpreadsheetApp.flush();
    deleteRows_(sh, old.map(function (r) { return r._row; }));   // 先寫進紀錄檔，成功了才刪
    return { rows: old.length, url: file.getUrl() };
  } finally {
    lock.releaseLock();
  }
}

// ---- 歷史訂單：每個月存成一個試算表，放在雲端硬碟「三信家商餐飲科歷史訂單」資料夾 ----

function folderNamed_(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

/**
 * 1. 「歷史訂單」分頁裡已經全部封存的月份（月底過了 ARCHIVE_AFTER_DAYS 天），每個月存成一個檔案「歷史訂單 2026年10月」。
 * 2. 上課日期早於 HISTORY_KEEP_DAYS 天、而且已經存檔的列，從「歷史訂單」分頁刪掉（刪之前先核對月份檔案，缺的補進去）。
 * 已存檔的月份記在 HIST_MONTHS（{ '2026-10': 檔案ID }），不會重複建檔。
 */
function exportHistoryMonths_() {
  const props = PropertiesService.getScriptProperties();
  const folder = folderNamed_(HISTORY_FOLDER_NAME);
  props.setProperty('HIST_FOLDER_URL', folder.getUrl());
  const out = { files: [], removed: 0, folderUrl: folder.getUrl() };
  const sh = ss_().getSheetByName(SHEET.history);
  if (!sh || sh.getLastRow() < 2) return out;

  const lock = scriptLock_();
  lock.waitLock(30000);
  try {
    const t = readTable_(SHEET.history, ['訂單編號', '使用日期']);
    const lastCol = sh.getLastColumn();
    const header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const raw = sh.getRange(1, 1, sh.getLastRow(), lastCol).getValues();
    const byMonth = {};
    t.rows.forEach(function (r) {
      const d = toDate_(r['使用日期']);
      if (!d) return;   // 沒有上課日期的列不動
      const key = Utilities.formatDate(d, tz_(), 'yyyy-MM');
      (byMonth[key] = byMonth[key] || []).push({ no: String(r['訂單編號']).trim(), d: d, row: r._row, values: raw[r._row - 1] });
    });
    const done = JSON.parse(props.getProperty('HIST_MONTHS') || '{}');
    const today = today_();

    Object.keys(byMonth).sort().forEach(function (key) {
      if (done[key]) return;
      const ym = key.split('-').map(Number);
      const monthEnd = new Date(ym[0], ym[1], 0);
      if (addDays_(monthEnd, ARCHIVE_AFTER_DAYS + 1) > today) return;   // 這個月還有訂單沒封存完
      const file = newHistoryFile_(ym[0], ym[1], header, byMonth[key].map(function (x) { return x.values; }), folder);
      done[key] = file.getId();
      props.setProperty('HIST_MONTHS', JSON.stringify(done));   // 每存完一個月就記下來，中途失敗也不會重複建檔
      out.files.push({ month: ym[0] + '年' + ym[1] + '月', orders: countOrders_(byMonth[key]), url: file.getUrl() });
    });

    const cutoff = addDays_(today, -HISTORY_KEEP_DAYS);
    const del = [];
    Object.keys(byMonth).forEach(function (key) {
      const old = byMonth[key].filter(function (x) { return x.d < cutoff; });
      if (!done[key] || !old.length) return;
      // 刪之前核對：月份檔案裡沒有的訂單先補進去（檔案被刪掉就重建）
      let ss2 = null;
      try { ss2 = SpreadsheetApp.openById(done[key]); } catch (e) { ss2 = null; }
      if (!ss2) {
        const ym = key.split('-').map(Number);
        const f = newHistoryFile_(ym[0], ym[1], header, byMonth[key].map(function (x) { return x.values; }), folder);
        done[key] = f.getId();
        props.setProperty('HIST_MONTHS', JSON.stringify(done));
      } else {
        const s2 = ss2.getSheets()[0];
        const head2 = s2.getRange(1, 1, 1, Math.max(s2.getLastColumn(), 1)).getValues()[0].map(function (h) { return String(h).trim(); });
        const noCol = head2.indexOf('訂單編號');
        const have = {};
        if (noCol >= 0 && s2.getLastRow() > 1) {
          s2.getRange(2, noCol + 1, s2.getLastRow() - 1, 1).getValues().forEach(function (v) { have[String(v[0]).trim()] = true; });
        }
        const missing = old.filter(function (x) { return !have[x.no]; });
        if (missing.length) {
          s2.getRange(s2.getLastRow() + 1, 1, missing.length, lastCol).setValues(missing.map(function (x) { return x.values; }));   // 別的檔案（不是訂貨表）
        }
      }
      old.forEach(function (x) { del.push(x.row); });
    });
    if (del.length) {
      SpreadsheetApp.flush();
      deleteRows_(sh, del);
      SpreadsheetApp.flush();
    }
    out.removed = del.length;
  } finally {
    lock.releaseLock();
  }
  props.setProperty('LAST_HIST_TEXT', historyLines_(out).join('；'));
  return out;
}

function newHistoryFile_(year, month, header, rows, folder) {
  const file = SpreadsheetApp.create('歷史訂單 ' + year + '年' + month + '月');
  const s = file.getSheets()[0];
  s.setName('訂單');
  const all = [header].concat(rows);
  s.getRange(1, 1, all.length, header.length).setValues(all);   // 別的檔案（不是訂貨表）
  s.getRange(1, 1, 1, header.length).setFontWeight('bold');
  s.setFrozenRows(1);
  header.forEach(function (h, i) {
    h = String(h).trim();
    if (rows.length && /日期$/.test(h)) s.getRange(2, i + 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    if (rows.length && /時間$/.test(h) && h !== '上課時間') s.getRange(2, i + 1, rows.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  });
  DriveApp.getFileById(file.getId()).moveTo(folder);
  return file;
}

function countOrders_(list) {
  const seen = {};
  list.forEach(function (x) { seen[x.no] = true; });
  return Object.keys(seen).length;
}

function historyLines_(h) {
  const lines = [];
  if (h.files.length) lines.push('已存檔 ' + h.files.map(function (f) { return f.month + '（' + f.orders + ' 張）'; }).join('、') + ' 到雲端硬碟「' + HISTORY_FOLDER_NAME + '」');
  if (h.removed) lines.push('「' + SHEET.history + '」分頁刪除 ' + h.removed + ' 列超過 ' + HISTORY_KEEP_DAYS + ' 天、已存檔的資料');
  if (!lines.length) lines.push('沒有需要存檔的月份（每個月結束約 2 週後才會存檔）');
  return lines;
}

/** 管理者：立即整理歷史訂單 */
function adminRunHistoryExport(token) {
  auth_(token, true);
  const h = exportHistoryMonths_();
  return { text: historyLines_(h).join('；'), folderUrl: h.folderUrl, files: h.files, removed: h.removed };
}

/** 複製整份試算表到備份資料夾，只留最近 BACKUP_KEEP 份。 */
function backupSpreadsheet_() {
  const src = DriveApp.getFileById(ss_().getId());
  const folders = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(BACKUP_FOLDER_NAME);
  const copy = src.makeCopy(BACKUP_PREFIX + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'), folder);
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(BACKUP_PREFIX) === 0) files.push(f);
  }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  let removed = 0;
  files.slice(BACKUP_KEEP).forEach(function (f) {
    if (f.getId() === copy.getId()) return;
    f.setTrashed(true);
    removed++;
  });
  return { url: copy.getUrl(), name: copy.getName(), removed: removed };
}

/** 上課日期早於 (今天 − ARCHIVE_AFTER_DAYS) 的訂單整張搬到「歷史訂單」分頁。 */
function archiveOldOrders_() {
  const before = addDays_(today_(), -ARCHIVE_AFTER_DAYS);
  const lock = scriptLock_();
  lock.waitLock(30000);
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '使用日期']);
    // 一張訂單的上課日期都一樣；以訂單為單位判斷，避免一張單被拆開
    const newest = {};
    t.rows.forEach(function (r) {
      const no = String(r['訂單編號']).trim();
      const d = toDate_(r['使用日期']);
      if (!no) return;
      if (newest[no] === null) return;
      newest[no] = !d ? null : (!newest[no] || d > newest[no] ? d : newest[no]);   // 沒有日期的不封存
    });
    const old = t.rows.filter(function (r) {
      const no = String(r['訂單編號']).trim();
      return no && newest[no] && newest[no] < before;
    });
    if (!old.length) return { rows: 0, orders: 0, before: dateStr_(before) };

    historySheet_(t.sheet);
    const already = {};
    readTable_(SHEET.history, ['訂單編號']).rows.forEach(function (r) { already[String(r['訂單編號']).trim()] = true; });
    // 上次搬到一半（已寫入歷史、還沒刪除）的訂單不重複寫入
    const toWrite = old.filter(function (r) { return !already[String(r['訂單編號']).trim()]; }).map(function (r) {
      const o = {};
      Object.keys(t.cols).forEach(function (k) { o[k] = r[k]; });
      return o;
    });
    appendRows_(SHEET.history, toWrite);
    SpreadsheetApp.flush();

    deleteRows_(t.sheet, old.map(function (r) { return r._row; }));
    SpreadsheetApp.flush();
    const orders = {};
    old.forEach(function (r) { orders[String(r['訂單編號']).trim()] = true; });
    return { rows: old.length, orders: Object.keys(orders).length, before: dateStr_(before) };
  } finally {
    lock.releaseLock();
  }
}

/** 取得「歷史訂單」分頁；沒有就建立，標題跟訂單總表一樣（缺的欄位補在後面）。 */
function historySheet_(ordersSheet) {
  const headers = ordersSheet.getRange(1, 1, 1, Math.max(ordersSheet.getLastColumn(), 1)).getValues()[0]
    .map(function (h) { return String(h).trim(); }).filter(Boolean);
  let sh = ss_().getSheetByName(SHEET.history);
  if (!sh) {
    sh = ss_().insertSheet(SHEET.history);
    wrSet_(sh.getRange(1, 1, 1, headers.length), [headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    return sh;
  }
  const have = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); }) : [];
  const missing = headers.filter(function (h) { return have.indexOf(h) < 0 && have.indexOf(HEADER_ALIASES[h]) < 0; });
  if (missing.length) {
    if (sh.getMaxColumns() < have.length + missing.length) sh.insertColumnsAfter(sh.getMaxColumns(), have.length + missing.length - sh.getMaxColumns());
    wrSet_(sh.getRange(1, have.length + 1, 1, missing.length), [missing]).setFontWeight('bold');
  }
  return sh;
}

// ---- ✍️ 寫入口：寫進「訂貨表」試算表的動作全部走這三個（appendRows_、setCells_、setCell_、deleteRows_ 也都是靠它們）----
// 每次寫都會記下「哪張分頁改了」：清暫存、排 Supabase 同步、讓「從 Supabase 讀」知道這張剛改過。搬家第三階段只要改這裡。
// 規則：不要在別的地方直接呼叫 setValue(s)／deleteRow(s)／appendRow（寫別的檔案除外，那一行後面要註明「別的檔案」）。
let WR_COUNT_ = 0;
function wrTouch_(sh) { WR_COUNT_++; try { bootDirty_(sh.getName()); } catch (e) {} memoClear_(); }
/** 寫一塊格子（values 是二維陣列）；fmt 例如 '@' 先設成純文字。回傳那塊範圍（可以接 setFontWeight） */
// 注意：要「寫完之後」才記，Supabase 同步才不會剛好在寫到一半時讀走舊的、卻以為是新的
function wrSet_(range, values, fmt) {
  if (fmt) range.setNumberFormat(fmt);
  try { range.setValues(values); } finally { wrTouch_(range.getSheet()); }
  dwOp_(range.getSheet(), function () { return { k: 'set', r: range.getRow(), c: range.getColumn(), v: values }; });
  return range;
}
/** 在最下面加一列（一次寫完，不會跟別人同時加的列撞在一起） */
function wrAppendRow_(sh, values) { try { sh.appendRow(values); } finally { wrTouch_(sh); } dwOp_(sh, function () { return { k: 'app', v: values }; }); }
/** 刪掉從 start 開始的 n 列 */
function wrDeleteBlock_(sh, start, n) { try { sh.deleteRows(start, n); } finally { wrTouch_(sh); } dwOp_(sh, function () { return { k: 'del', r: start, n: n }; }); }

// ---- 🔁 雙寫試跑（搬家第三階段的彩排）：每次寫試算表，同樣的動作也記下來，套用到 Supabase 另一份「雙寫副本」（dw_rows），每小時跟試算表比對 ----
// 只是彩排：網站照樣讀寫試算表，副本錯了也不影響任何人。寫入時只把動作放進 Google 暫存（很快），背景同步時才一次送到 Supabase。
// 驗收網會寫的分頁（MIRROR_EXT_）先不做（驗收網還沒接上）。關掉：指令碼屬性設 DW_OFF。
let DW_ID_ = '', DW_PART_ = 0, DW_CUR_ = [], DW_N_ = 0, DW_STATE_ = null;
function dwOn_() {
  if (DW_STATE_ === null) { try { const p = PropertiesService.getScriptProperties(); DW_STATE_ = !!p.getProperty('MIRROR_AUTO') && !p.getProperty('DW_OFF'); } catch (e) { DW_STATE_ = false; } }
  return DW_STATE_;
}
/** 存進 Google 暫存要佔幾個位元組（上限 100KB；中文一個字算 3，不能只看字數） */
function dwLen_(j) { return j.length + (j.match(/[^\x00-\x7f]/g) || []).length * 2; }
function dwEnc_(v) { return Array.isArray(v) ? v.map(dwEnc_) : mirrorVal_(v); }
function dwOp_(sh, mk) {
  try {
    if (!dwOn_()) return;
    const name = sh.getName();
    if (MIRROR_SKIP_.indexOf(name) >= 0 || MIRROR_EXT_.indexOf(name) >= 0) return;
    const c = CacheService.getScriptCache();
    if (!DW_ID_) {   // 這次執行第一次寫：登記到清單（背景同步看清單去拿）
      DW_ID_ = Date.now().toString(36) + Utilities.getUuid().slice(0, 6);
      for (let k = 0; k < 3; k++) {
        let idx = []; try { idx = JSON.parse(c.get('dwidx') || '[]'); } catch (e) {}
        if (idx.some(function (x) { return x.id === DW_ID_; })) break;
        idx.push({ id: DW_ID_, at: Date.now() }); c.put('dwidx', JSON.stringify(idx.slice(-300)), 21600);
        Utilities.sleep(30);
      }
    }
    const op = mk(); op.s = name; op.t = Date.now(); op.i = DW_N_++;
    if (op.v) op.v = dwEnc_(op.v);
    let parts = [op];
    if (op.k === 'set') {   // 太大的一塊切開（每份暫存最多 100KB）
      parts = []; const step = Math.max(1, Math.floor(op.v.length * 60000 / Math.max(dwLen_(JSON.stringify(op.v)), 1)));
      for (let i = 0; i < op.v.length; i += step) parts.push({ k: 'set', s: name, t: op.t, i: op.i + i / 1e6, r: op.r + i, c: op.c, v: op.v.slice(i, i + step) });
    }
    parts.forEach(function (x) {
      const j = JSON.stringify(x);
      if (dwLen_(j) > 90000) { DW_CUR_.push({ k: 'lost', s: name, t: op.t, i: op.i }); return; }   // 一列就超過：記「掉了」，比對時重新複製這張
      if (dwLen_(JSON.stringify(DW_CUR_)) + dwLen_(j) > 90000) { c.put('dwx:' + DW_ID_ + ':' + DW_PART_, JSON.stringify(DW_CUR_), 21600); DW_PART_++; DW_CUR_ = []; }   // 換下一份之前，這一份先存好
      DW_CUR_.push(x);
    });
    c.put('dwx:' + DW_ID_ + ':' + DW_PART_, JSON.stringify(DW_CUR_), 21600);
  } catch (e) { console.error('雙寫：' + e.message); }
}
/** 把暫存裡還沒送的動作，照時間順序一次送到 Supabase 的雙寫副本 */
function dwFlush_() {
  const w = supaW_(); if (!w) return { err: '沒有寫入密碼' };
  const c = CacheService.getScriptCache();
  let idx = []; try { idx = JSON.parse(c.get('dwidx') || '[]'); } catch (e) {}
  if (!idx.length) return { done: 0 };
  const apKeys = idx.map(function (x) { return 'dwap:' + x.id; }), ap = c.getAll(apKeys);
  const ops = [], newAp = {}, lost = {};
  idx.forEach(function (x) {
    const all = [];
    for (let p = 0; p < 200; p++) { const v = c.get('dwx:' + x.id + ':' + p); if (v == null) break; try { JSON.parse(v).forEach(function (o) { all.push(o); }); } catch (e) { break; } }
    const from = Number(ap['dwap:' + x.id] || 0);
    all.slice(from).forEach(function (o) { o.x = x.id; if (o.k === 'lost') lost[o.s] = 1; else ops.push(o); });
    if (all.length > from) newAp['dwap:' + x.id] = String(all.length);
  });
  if (!ops.length && !Object.keys(lost).length) return { done: 0 };
  ops.sort(function (a, b) { return a.t - b.t || (a.x < b.x ? -1 : a.x > b.x ? 1 : a.i - b.i); });
  let done = 0, skip = 0, sent = 0;
  while (sent < ops.length) {   // 一次最多送大約 1MB
    let size = 0, end = sent;
    while (end < ops.length && (end === sent || size < 1000000)) { size += JSON.stringify(ops[end]).length; end++; }
    const r = supaRpc_('dw_apply', { s: w, ops: ops.slice(sent, end).map(function (o) { return { s: o.s, k: o.k, t: o.t, r: o.r, c: o.c, n: o.n, v: o.v }; }) });
    if (!r || typeof r !== 'object') return { err: 'Supabase 沒收到', done: done };
    done += r.done || 0; skip += r.skip || 0; sent = end;
  }
  if (Object.keys(newAp).length) c.putAll(newAp, 21600);
  if (Object.keys(lost).length) { let L = []; try { L = JSON.parse(c.get('dwlost') || '[]'); } catch (e) {} Object.keys(lost).forEach(function (n) { if (L.indexOf(n) < 0) L.push(n); }); c.put('dwlost', JSON.stringify(L), 21600); }
  const old = Date.now() - 5 * 3600000;   // 清掉 5 小時前的登記
  if (idx.some(function (x) { return x.at < old; })) {
    let now = []; try { now = JSON.parse(c.get('dwidx') || '[]'); } catch (e) {}
    c.put('dwidx', JSON.stringify(now.filter(function (x) { return x.at >= old; })), 21600);
  }
  return { done: done, skip: skip };
}
/** 比對用：整理成一樣的樣子（每列補到一樣寬、最後面的空白列去掉），回傳字串陣列 */
function dwNorm_(rows, W) {
  const out = rows.map(function (r) { const a = (r || []).slice(0, W).map(function (v) { return JSON.stringify(mirrorVal_(v)); }); while (a.length < W) a.push('""'); return a; });
  while (out.length && out[out.length - 1].every(function (v) { return v === '""'; })) out.pop();
  return out;
}
function dwKind_(v) { return v === '""' ? '空白' : /^\{"\$d"/.test(v) ? '日期' : /^"/.test(v) ? '文字' : v === 'true' || v === 'false' ? '勾選' : '數字'; }
/** 每小時：先送完動作，再一張一張跟試算表比；對不上或還沒有副本的，用試算表重新複製一份（之後從這裡開始記） */
function dwCheck_() {
  const w = supaW_(); if (!w || !dwOn_()) return null;
  const fl = dwFlush_(), t0 = Date.now(), c = CacheService.getScriptCache();
  let lost = []; try { lost = JSON.parse(c.get('dwlost') || '[]'); } catch (e) {}
  const names = ss_().getSheets().map(function (sh) { return sh.getName(); }).filter(function (n) { return MIRROR_SKIP_.indexOf(n) < 0 && MIRROR_EXT_.indexOf(n) < 0 && n !== '食材訂單'; });
  const st = { at: Date.now(), flushed: fl.done || 0, err: fl.err || '', same: [], diff: [], seeded: [], recent: [], fail: [] };
  for (let g = 0; g < names.length; g += 6) {
    if (Date.now() - t0 > 150000) { st.fail.push('時間不夠，' + (names.length - g) + ' 張下次再比'); break; }
    const grp = names.slice(g, g + 6), got = supaRpc_('dw_read', { s: w, names: grp });
    if (!got || typeof got !== 'object') { st.fail.push('讀不到副本'); break; }
    grp.forEach(function (n) {
      try {
        const readAt = Date.now(), vals = retry_(function () { return ss_().getSheetByName(n).getDataRange().getValues(); });
        const mw = Number(c.get('mirw:' + n) || 0), m = got[n];
        if (m && lost.indexOf(n) < 0) {
          if (mw > t0 - 1000) { st.recent.push(n); return; }   // 比對中途又有人改：這次不算，下次再比
          const dw = [m.header || []]; (m.rows || []).forEach(function (x) { dw[x[0] - 1] = x[1]; });
          for (let i = 0; i < dw.length; i++) if (!dw[i]) dw[i] = [];
          let W = 0; vals.concat(dw).forEach(function (r) { W = Math.max(W, (r || []).length); });
          const A = dwNorm_(vals, W), B = dwNorm_(dw, W);
          let where = '';
          for (let i = 0; i < Math.max(A.length, B.length) && !where; i++) {
            const a = A[i], b = B[i];
            if (!a || !b) { where = '列數不一樣（試算表 ' + A.length + '、副本 ' + B.length + '）'; break; }
            for (let j = 0; j < W; j++) if (a[j] !== b[j]) { where = '第 ' + (i + 1) + ' 列第 ' + (j + 1) + ' 欄（試算表是' + dwKind_(a[j]) + '、副本是' + dwKind_(b[j]) + '）'; break; }
          }
          if (!where) { st.same.push(n + (m.applied ? '（' + m.applied + ' 次）' : '')); return; }
          st.diff.push(n + '：' + where + (m.applied ? '，套用過 ' + m.applied + ' 次' : ''));
        }
        // 重新複製一份（第一次、對不上、或有動作掉了）
        const header = (vals[0] || []).map(mirrorVal_), rows = vals.slice(1).map(function (r) { return r.map(mirrorVal_); });
        let i = 0;
        do {
          const k = supaRpc_('dw_seed', { s: w, sheet: n, header: header, start_rn: i + 2, rows: rows.slice(i, i + MIRROR_BATCH_), reset: i === 0, base_ms: readAt });
          if (typeof k !== 'number' || k < 0) throw new Error('複製失敗');
          i += MIRROR_BATCH_;
        } while (i < rows.length);
        if (!m || lost.indexOf(n) >= 0) st.seeded.push(n);
      } catch (e) { st.fail.push(n + '：' + e.message); }
    });
  }
  if (lost.length) c.remove('dwlost');
  const props = PropertiesService.getScriptProperties();
  let hist = []; try { hist = JSON.parse(props.getProperty('DW_STAT') || '[]'); } catch (e) {}
  const brief = { at: st.at, same: st.same.length, diff: st.diff.length, seeded: st.seeded.length, recent: st.recent.length, flushed: st.flushed, ops: 0 };
  hist.push(brief); props.setProperty('DW_STAT', JSON.stringify(hist.slice(-48)));
  props.setProperty('DW_LAST', JSON.stringify(st).slice(0, 8500));
  if (st.diff.length) logError_('（排程）', '雙寫試跑', '系統錯誤', '副本跟試算表對不上：' + st.diff.join('；').slice(0, 250), '');
  return st;
}

/** 刪除多列（連續的列一次刪），從下往上刪列號才不會跑掉。 */
function deleteRows_(sh, rows) {
  memoClear_();
  rows = rows.slice().sort(function (a, b) { return b - a; });
  // 試算表至少要留一列沒凍結的列
  if (sh.getMaxRows() - sh.getFrozenRows() <= rows.length) sh.insertRowsAfter(sh.getMaxRows(), 1);
  let i = 0;
  while (i < rows.length) {
    let j = i;
    while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++;
    wrDeleteBlock_(sh, rows[j], j - i + 1);
    i = j + 1;
  }
}

/**
 * 「歷史訂單」分頁裡上課日期在 since 之後的列。
 * 歷史訂單是依封存順序往下加的，日期大致由舊到新：先只讀「使用日期」一欄，找到第一筆 since 之後的列，
 * 再只讀那一列到最後，資料多的時候比整張讀快很多。
 */
function historyRowsSince_(sh, since) {
  if (!since) return readTable_(SHEET.history, ['訂單編號']).rows;
  const lastRow = sh.getLastRow(), lastCol = Math.max(sh.getLastColumn(), 1);
  const header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  let dateIdx = header.indexOf('使用日期');
  if (dateIdx < 0) dateIdx = header.indexOf(HEADER_ALIASES['使用日期']);
  if (dateIdx < 0 || header.indexOf('訂單編號') < 0) return readTable_(SHEET.history, ['訂單編號']).rows;
  const dates = retry_(function () { return sh.getRange(2, dateIdx + 1, lastRow - 1, 1).getValues(); });
  let first = -1;
  for (let i = 0; i < dates.length; i++) {
    const d = toDate_(dates[i][0]);
    if (!d || d >= since) { first = i; break; }
  }
  if (first < 0) return [];
  const values = retry_(function () { return sh.getRange(2 + first, 1, lastRow - 1 - first, lastCol).getValues(); });
  const cols = {};
  header.forEach(function (k, i) { if (k && cols[k] === undefined) cols[k] = i; });
  Object.keys(HEADER_ALIASES).forEach(function (k) {
    if (cols[k] === undefined && cols[HEADER_ALIASES[k]] !== undefined) cols[k] = cols[HEADER_ALIASES[k]];
  });
  const out = [];
  values.forEach(function (v, i) {
    if (v.every(function (x) { return x === '' || x === null; })) return;
    const o = { _row: 2 + first + i };
    Object.keys(cols).forEach(function (k) { o[k] = v[cols[k]]; });
    out.push(o);
  });
  return out;
}

/** 目前的訂單再加上「歷史訂單」裡上課日期在 since 之後的列（標記 _archived）。 */
function withHistory_(rows, since) {
  // 要查的日期都還在訂單總表裡（比總表最早的上課日期晚）：不用讀歷史訂單（省 1～3 秒）
  if (since) {
    let min = null;
    rows.forEach(function (r) { const d = toDate_(r['使用日期']); if (d && (!min || d < min)) min = d; });
    if (min && since > min) return rows;
  }
  const sh = ss_().getSheetByName(SHEET.history);
  if (!sh || sh.getLastRow() < 2) return rows;
  const current = {};
  rows.forEach(function (r) { current[String(r['訂單編號']).trim()] = true; });
  const hist = historyRowsSince_(sh, since).filter(function (r) {
    if (current[String(r['訂單編號']).trim()]) return false;
    const d = toDate_(r['使用日期']);
    return !since || !d || d >= since;
  });
  hist.forEach(function (r) { r._archived = true; });
  return rows.concat(hist);
}

// ---- 檔案匯入：Excel、Word、照片（OCR）→ 表格與文字 ----
//
// 有開「Drive API」服務就用它；沒開也可以（直接呼叫 Drive 網路 API）。
// 檔案先轉成 Google 試算表／文件讀內容，讀完立刻刪掉，不會留在雲端硬碟。

const IMPORT_TYPES_ = {
  sheet: /\.(xlsx|xls|xlsm|csv|ods)$/i,
  doc: /\.(docx|doc|odt|rtf|txt)$/i,
  ocr: /\.(jpe?g|png|gif|bmp|webp|heic|heif|pdf)$/i,
};

function importFile(token, file) {
  auth_(token);
  if (!file || !file.data) throw new Error('沒有收到檔案。');
  const name = clean_(file.name, 100) || '上傳檔案';
  const kind = IMPORT_TYPES_.sheet.test(name) ? 'sheet' : IMPORT_TYPES_.doc.test(name) ? 'doc'
    : (IMPORT_TYPES_.ocr.test(name) || /^image\//.test(file.mimeType || '')) ? 'ocr' : '';
  if (!kind) throw new Error('不支援這種檔案。請上傳 Excel（.xlsx）、Word（.docx）、照片或 PDF。');
  const bytes = Utilities.base64Decode(String(file.data));
  if (bytes.length > IMPORT_MAX_MB * 1024 * 1024) throw new Error('檔案太大（上限 ' + IMPORT_MAX_MB + ' MB）。');
  // 瀏覽器沒給檔案類型（或給 octet-stream）時照副檔名補；Drive 轉檔看類型，類型錯會回「Invalid Value」
  const EXT_MIME = { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', xls: 'application/vnd.ms-excel', xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12', csv: 'text/csv', ods: 'application/vnd.oasis.opendocument.spreadsheet',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', doc: 'application/msword', odt: 'application/vnd.oasis.opendocument.text', rtf: 'application/rtf', txt: 'text/plain',
    jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', pdf: 'application/pdf', heic: 'image/heic', heif: 'image/heif' };
  const ext = (name.match(/\.(\w+)$/) || [])[1] ? name.match(/\.(\w+)$/)[1].toLowerCase() : '';
  let mime = String(file.mimeType || '').trim();
  if (!mime || mime === 'application/octet-stream') mime = EXT_MIME[ext] || 'application/octet-stream';
  if (/heic|heif/i.test(mime)) throw new Error('這張照片是 iPhone 的 HEIC 格式，Google 沒辦法辨識文字。請改用截圖，或在 iPhone「設定 → 相機 → 格式」選「最相容」再拍一次。');
  const blob = Utilities.newBlob(bytes, mime, name);
  const target = kind === 'sheet' ? MimeType.GOOGLE_SHEETS : MimeType.GOOGLE_DOCS;
  const id = convertFile_(blob, name, target, kind === 'ocr');
  try {
    return kind === 'sheet' ? readConvertedSheet_(id) : readConvertedDoc_(id, kind === 'ocr');
  } finally {
    try { Drive.Files.remove(id); } catch (e) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) {} }
  }
}

/**
 * 用 Drive API 把檔案轉成 Google 格式（照片／PDF 會做文字辨識），回傳新檔案 ID。
 * 文字辨識的語言提示：先試 zh-TW，Google 回「Invalid Value」再試 zh，最後不給語言（Google 自己判斷）。
 */
function convertFile_(blob, name, targetMime, ocr) {
  const langs = ocr ? ['zh-TW', 'zh', ''] : [''];
  let last = null;
  for (let i = 0; i < langs.length; i++) {
    try {
      return retry_(function () {
        if (typeof Drive === 'undefined') return convertViaRest_(blob, name, targetMime, ocr, langs[i]);   // 沒開「Drive API」服務：直接呼叫 Drive 網路 API
        if (Drive.Files.create) {   // Drive API v3
          const f = Drive.Files.create({ name: '[匯入暫存] ' + name, mimeType: targetMime }, blob, langs[i] ? { ocrLanguage: langs[i] } : {});
          return f.id;
        }
        const f = Drive.Files.insert({ title: '[匯入暫存] ' + name, mimeType: targetMime }, blob,   // Drive API v2
          ocr ? (langs[i] ? { ocr: true, ocrLanguage: langs[i], convert: true } : { ocr: true, convert: true }) : { convert: true });
        return f.id;
      });
    } catch (e) {
      last = e;
      if (!/Invalid Value|invalid/i.test(e.message)) throw e;
    }
  }
  throw new Error('Google 沒辦法讀這個檔案（' + (blob.getContentType() || '未知類型') + '）。請改存成 .xlsx／.docx，或用截圖、JPG 照片再試。（' + (last ? last.message : '') + '）');
}

/** 不用進階服務，直接用 Drive API v3 上傳並轉檔（權限跟 DriveApp 一樣） */
function convertViaRest_(blob, name, targetMime, ocr, lang) {
  const boundary = 'import' + Date.now();
  const meta = JSON.stringify({ name: '[匯入暫存] ' + name, mimeType: targetMime });
  const head = Utilities.newBlob('--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta +
    '\r\n--' + boundary + '\r\nContent-Type: ' + (blob.getContentType() || 'application/octet-stream') + '\r\n\r\n').getBytes();
  const tail = Utilities.newBlob('\r\n--' + boundary + '--').getBytes();
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id' + (ocr && lang ? '&ocrLanguage=' + encodeURIComponent(lang) : ''), {
    method: 'post',
    contentType: 'multipart/related; boundary=' + boundary,
    payload: head.concat(blob.getBytes(), tail),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });
  const code = res.getResponseCode();
  if (code >= 300) {
    let m = '';
    try { m = JSON.parse(res.getContentText()).error.message; } catch (e) { m = res.getContentText().slice(0, 200); }
    throw new Error('檔案轉換失敗（' + code + '）：' + m);
  }
  return JSON.parse(res.getContentText()).id;
}

function readConvertedSheet_(id) {
  const ss = SpreadsheetApp.openById(id);
  const tables = ss.getSheets().map(function (sh) {
    const r = Math.min(sh.getLastRow(), 300), c = Math.min(sh.getLastColumn(), 40);
    return { name: sh.getName(), rows: r && c ? sh.getRange(1, 1, r, c).getDisplayValues() : [] };
  }).filter(function (t) { return t.rows.length; });
  return { kind: 'sheet', tables: tables, text: '' };
}

function readConvertedDoc_(id, ocr) {
  const body = DocumentApp.openById(id).getBody();
  const tables = [], lines = [];
  for (let i = 0; i < body.getNumChildren(); i++) {
    const el = body.getChild(i);
    const type = el.getType();
    if (type === DocumentApp.ElementType.TABLE) {
      const tb = el.asTable(), rows = [];
      for (let r = 0; r < tb.getNumRows() && r < 300; r++) {
        const row = tb.getRow(r), cells = [];
        for (let c = 0; c < row.getNumCells(); c++) cells.push(row.getCell(c).getText().replace(/\s*\n\s*/g, ' ').trim());
        rows.push(cells);
      }
      tables.push({ name: '表格' + (tables.length + 1), rows: rows });
    } else if (type === DocumentApp.ElementType.PARAGRAPH || type === DocumentApp.ElementType.LIST_ITEM) {
      el.getText().split('\n').forEach(function (l) { if (l.trim()) lines.push(l.trim()); });
    }
  }
  return { kind: ocr ? 'ocr' : 'doc', tables: tables, text: lines.slice(0, 600).join('\n') };
}

// ---- 訂貨提醒（依「課表」分頁） ----

/** 讀課表：[{ day: 0~4（週一~週五）, session: '上午'|'下午', room, course, periods, className, teacher, note }]，只取要訂貨、有老師的課 */
function readSchedule_() {
  return memo_('readSchedule_', readScheduleRaw_).map(function (o) { return Object.assign({}, o); });
}
function readScheduleRaw_() {
  const sh = ss_().getSheetByName(SHEET.schedule);
  if (!sh || sh.getLastRow() < 2) return [];
  return readTable_(SHEET.schedule, ['星期', '時段', '老師']).rows.map(function (r) {
    return {
      day: '一二三四五'.indexOf(String(r['星期']).replace(/星期|週/g, '').trim()),
      session: String(r['時段']).trim(),
      room: String(r['教室'] || '').trim(),
      course: String(r['課程'] || '').trim(),
      period: String(r['節次'] || '').trim(),
      className: String(r['班級'] || '').trim(),
      teacher: String(r['老師']).trim(),
      need: r['需要訂貨'] === undefined || r['需要訂貨'] === '' || isTrue_(r['需要訂貨']),
      kind: scheduleKind_(r['類別']),
      from: toDate_(r['開始日期']) ? dateStr_(toDate_(r['開始日期'])) : '',
      to: toDate_(r['結束日期']) ? dateStr_(toDate_(r['結束日期'])) : '',
      alt: toDate_(r['隔週']) ? dateStr_(toDate_(r['隔週'])) : '',
    };
  }).filter(function (x) {
    return x.need && x.teacher && x.day >= 0 && SESSIONS.indexOf(x.session) >= 0 && !/國技|預留/.test(x.course);
  });
}

function scheduleKind_(v) {
  const k = String(v || '').trim();
  return SCHEDULE_KINDS.indexOf(k) >= 0 ? k : SCHEDULE_KINDS[0];
}

/** 自動建立需要的分頁（第一次使用時） */
/** 分頁缺少的標題補在最右邊（舊版建立的分頁也能存新欄位） */
function ensureHeaders_(sh, headers) {
  memoClear_();
  try { tblCacheDrop_(sh.getName()); } catch (e) {}
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  const missing = headers.filter(function (h) { return have.indexOf(h) < 0; });
  if (!missing.length) return;
  const start = have.filter(Boolean).length ? lastCol + 1 : 1;
  wrSet_(sh.getRange(1, start, 1, missing.length), [missing]).setFontWeight('bold');
}





// ---- 校隊：放置登記 ----

/** 放置登記開放了沒（系統設定的開關，預設關閉；指令碼屬性 PLACE_ENABLED） */
function placeEnabled_() {
  return memo_('placeEnabled', function () { return PropertiesService.getScriptProperties().getProperty('PLACE_ENABLED') === '1'; });
}
function placeGate_() {
  if (!placeEnabled_()) throw new Error('放置登記目前還沒開放，請等管理者通知。');
}

/** 管理者：開放／關閉放置登記 */
function adminSetPlaceEnabled(token, on) {
  auth_(token, true);
  const props = PropertiesService.getScriptProperties();
  if (on) props.setProperty('PLACE_ENABLED', '1'); else props.deleteProperty('PLACE_ENABLED');
  memoClear_();
  return { placeEnabled: placeEnabled_() };
}


/** 每張訂單最後一次登記的放置位置：{ 訂單編號: { place, photo, by, time } } */
function placesFor_(orderNos) {
  const out = {};
  if (!placeEnabled_()) return out;   // 放置登記沒開放：老師不顯示位置
  const sh = ss_().getSheetByName(SHEET.places);
  if (!sh || sh.getLastRow() < 2 || !orderNos.length) return out;
  const want = {};
  orderNos.forEach(function (n) { want[n] = true; });
  readTable_(SHEET.places, ['訂單編號', '放置位置']).rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim();
    if (!want[no]) return;
    const t = r['登記時間'] instanceof Date ? r['登記時間'] : toDate_(r['登記時間']);
    const prev = out[no];
    if (prev && prev._t && t && t < prev._t) return;
    out[no] = { place: String(r['放置位置'] || ''), photo: String(r['照片'] || ''), by: String(r['登記人'] || ''), time: fmtDateTime_(t || r['登記時間']), _t: t };
  });
  Object.keys(out).forEach(function (k) { delete out[k]._t; });
  return out;
}

// 校隊練習、假日實習：老師照平常訂貨，在班級或實作項目寫「校隊」「假日」
function placeKind_(o) {
  const t = String(o.className || '') + ' ' + String(o.project || '');
  return /校隊/.test(t) ? 'team' : /假日/.test(t) ? 'holiday' : '';
}

/**
 * 校隊（或管理者）：要冰的食材（A～D）的訂單（不含金額），和目前登記的位置。
 * kind 空白 = date 這一天的一般課（不含校隊練習、假日實習）；'team' / 'holiday' = 今天起兩週內的校隊練習／假日實習
 */
function crewGetOrders(token, date, kind) {
  const account = auth_(token, false, false, true);
  if (!isAdmin_(account) && !isCrew_(account)) throw new Error('只有校隊和管理者可以使用放置登記。');
  placeGate_();
  kind = kind === 'team' || kind === 'holiday' ? kind : '';
  const from = kind ? today_() : parseDate_(date);
  if (!from) throw new Error('請選擇日期。');
  const to = kind ? addDays_(from, 14) : from;
  const rows = withHistory_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows, from).filter(function (r) {
    const x = toDate_(r['使用日期']);
    return x && x >= from && x <= to;
  });
  const list = groupOrders_(rows, null).filter(function (o) {
    return o.status !== '已取消' && !isReturn_(o.project) && placeKind_(o) === kind;
  }).map(function (o) {
    const items = o.items.filter(function (it) { return it.id !== TOOL_ID && !it.noOrder && it.status !== '已取消' && PLACE_VENDORS.test(String(it.vendor || '')); })
      .map(function (it) { return { name: it.name, qty: it.qty, unit: it.unit, vendor: String(it.vendor || '').charAt(0) }; });
    return { orderNo: o.orderNo, useDate: o.useDate, classTime: o.classTime, className: o.className, dept: o.dept, room: o.room,
      project: o.project, teacher: o.onBehalfOf || o.teacher, items: items };
  }).filter(function (o) { return o.items.length; });
  const places = placesFor_(list.map(function (o) { return o.orderNo; }));
  list.forEach(function (o) { o.place = places[o.orderNo] || null; });
  // 最近用過的位置（給校隊快速點選）
  let recent = [];
  const sh = ss_().getSheetByName(SHEET.places);
  if (sh && sh.getLastRow() >= 2) {
    const all = readTable_(SHEET.places, ['放置位置']).rows.map(function (r) { return String(r['放置位置'] || '').trim(); }).filter(Boolean).reverse();
    all.forEach(function (p) { if (recent.indexOf(p) < 0 && recent.length < 12) recent.push(p); });
  }
  return { orders: list.sort(function (a, b) {
    return String(a.useDate).localeCompare(String(b.useDate)) || String(a.classTime).localeCompare(String(b.classTime)) || String(a.className).localeCompare(String(b.className), 'zh-Hant', { numeric: true });
  }), recent: recent };
}

/** 校隊（或管理者）：登記這張訂單的東西放在哪裡，可以附一張照片 */
function crewSetPlace(token, orderNo, place, photo) {
  const account = auth_(token, false, false, true);
  if (!isAdmin_(account) && !isCrew_(account)) throw new Error('只有校隊和管理者可以使用放置登記。');
  placeGate_();
  orderNo = clean_(orderNo, 30); place = clean_(place, 40);
  if (!orderNo) throw new Error('缺少訂單編號。');
  if (!place) throw new Error('請填放在哪裡，例如：西餐 B 冰箱中層。');
  const r = readTable_(SHEET.orders, ['訂單編號']).rows.find(function (x) { return String(x['訂單編號']).trim() === orderNo; });
  if (!r) throw new Error('找不到這張訂單。');
  let url = '';
  if (photo) {
    const m = String(photo).match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/);
    if (m) {
      const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], orderNo + '-' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd-HHmmss') + '.jpg');
      if (blob.getBytes().length > 4 * 1024 * 1024) throw new Error('照片太大，請重拍。');
      url = folderNamed_(PLACE_FOLDER_NAME).createFile(blob).getUrl();
    }
  }
  const d = toDate_(r['使用日期']);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(ensureSheet_(SHEET.places, PLACE_HEADERS), PLACE_HEADERS);
    appendRows_(SHEET.places, [{ '訂單編號': orderNo, '上課日期': d ? dateStr_(d) : '', '班級': String(r['上課班級'] || ''),
      '老師': String(r['代訂對象老師'] || '').trim() || String(r['操作老師'] || ''), '放置位置': place, '照片': url, '登記人': account, '登記時間': new Date() }],
      { '登記時間': 'yyyy/mm/dd hh:mm' });
  } finally {
    lock.releaseLock();
  }
  return { place: place, photo: url, by: account, time: fmtDateTime_(new Date()) };
}

/** 管理者：老師帳號清單（不含校隊；不回傳密碼，只說還是不是預設密碼） */
function adminListTeachers(token) {
  auth_(token, true);
  const t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
  return t.rows.filter(function (r) { return String(r['帳號']).trim() && !isTrue_(r['校隊']); }).map(function (r) {
    const a = String(r['帳號']).trim();
    return { account: a, enabled: isTrue_(r['啟用']), admin: ADMIN_ACCOUNTS.indexOf(a) >= 0 || isTrue_(r['管理者']), builtin: ADMIN_ACCOUNTS.indexOf(a) >= 0, isDefault: pwIs_(r['密碼'], DEFAULT_PASSWORD) };
  }).sort(function (a, b) { return (b.enabled - a.enabled) || a.account.localeCompare(b.account, 'zh-Hant'); });
}

/**
 * 管理者：看全部帳號的密碼。要再打一次自己的密碼才給（避免別人用開著的電腦偷看），每次查看都記在錯誤紀錄（操作紀錄）。
 */
function adminRevealPasswords(token, myPassword) {
  const me = auth_(token, true);
  const t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
  const mine = t.rows.find(function (x) { return String(x['帳號']).trim() === me; });
  if (!mine || !pwIs_(mine['密碼'], myPassword)) {
    logError_(me, '查看老師密碼', '操作紀錄', '密碼打錯，沒有顯示', '系統設定');
    throw new Error('你的密碼不正確，沒有顯示。');
  }
  logError_(me, '查看老師密碼', '操作紀錄', '查看了全部帳號的密碼', '系統設定');
  const out = {};
  t.rows.forEach(function (r) { const a = String(r['帳號']).trim(); if (a) { const w = pwDec_(r['密碼']); out[a] = w === null ? '（讀不出來，請重設）' : w; } });
  return out;
}

/**
 * 管理者：新增老師帳號（可以一次好幾位，用「、」或空白隔開；預設密碼 0000，第一次登入要自己改）、停用／啟用、重設密碼（改回 0000）。
 * 帳號就是老師的名字（登入、代訂、課表都用這個名字）。
 */
function adminSetTeacher(token, account, action) {
  const me = auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  const out = { added: [], existed: [] };
  try {
    const t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
    const find = function (a) { return t.rows.find(function (x) { return String(x['帳號']).trim() === a; }); };
    if (action === 'add') {
      const names = String(account || '').split(/[、,，\s\n]+/).map(function (n) { return clean_(n, 30); }).filter(Boolean);
      if (!names.length) throw new Error('請輸入老師的名字。');
      const add = [];
      names.forEach(function (n) {
        if (/[0-9]{3,}|[<>"'=]/.test(n)) throw new Error('「' + n + '」不像名字，請檢查。');
        const r = find(n) || t.rows.find(function (x) { return accountKey_(x['帳號']) === accountKey_(n); });
        if (r) {
          if (isTrue_(r['校隊'])) throw new Error('「' + n + '」已經是校隊帳號，老師請換一個名字。');
          if (!isTrue_(r['啟用'])) setCell_(t, r._row, '啟用', true);
          out.existed.push(String(r['帳號']).trim());
        } else if (add.indexOf(n) < 0) add.push(n);
      });
      if (add.length) {
        appendRows_(SHEET.accounts, add.map(function (n) { return { '帳號': n, '密碼': pwEnc_(DEFAULT_PASSWORD), '啟用': true }; }));
        // 密碼欄設成純文字，0000 才不會變成數字 0
        const t2 = readTable_(SHEET.accounts, ['帳號', '密碼']);
        t2.rows.forEach(function (x) { if (add.indexOf(String(x['帳號']).trim()) >= 0) { wrSet_(t2.sheet.getRange(x._row, t2.cols['密碼']), [[pwEnc_(DEFAULT_PASSWORD)]], '@'); } });
      }
      out.added = add;
    } else {
      account = clean_(account, 30);
      const r = find(account);
      if (!r || isTrue_(r['校隊'])) throw new Error('找不到老師帳號「' + account + '」。');
      if (action === 'disable') {
        if (ADMIN_ACCOUNTS.indexOf(account) >= 0) throw new Error('「' + account + '」是內建的管理者，不能停用。');
        if (account === me) throw new Error('不能停用自己的帳號。');
        setCell_(t, r._row, '啟用', false);
      } else if (action === 'enable') setCell_(t, r._row, '啟用', true);
      else if (action === 'reset') {
        wrSet_(t.sheet.getRange(r._row, t.cols['密碼']), [[pwEnc_(DEFAULT_PASSWORD)]], '@');
      } else throw new Error('不明的動作。');
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  try { CacheService.getScriptCache().removeAll([BOOT_CACHE_KEY, 'extraAdmins']); } catch (e) {}
  out.list = adminListTeachers(token);
  return out;
}

// =================== 🙋 老師自己申請帳號 ===================
// 申請先放在指令碼屬性 ACC_REQ（密碼一定加密、不寫進試算表），管理者同意才新增到「帳號設定」。
const ACC_REQ_MAX_ = 15;        // 最多幾個在等
const ACC_REQ_HOURLY_ = 10;     // 一小時最多收幾個（擋亂送）
function accReqs_() { try { const a = JSON.parse(PropertiesService.getScriptProperties().getProperty('ACC_REQ') || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } }
function accReqSave_(list) { const p = PropertiesService.getScriptProperties(); if (list.length) p.setProperty('ACC_REQ', JSON.stringify(list)); else p.deleteProperty('ACC_REQ'); }
/** 登入頁：送出申請（還沒登入也能用） */
function applyAccount(o) {
  o = o || {};
  const name = clean_(o.name, 30).replace(/[\s\u3000]+/g, /[A-Za-z]/.test(String(o.name || '')) ? ' ' : ''), dept = clean_(o.dept, 10), note = clean_(o.note, 50), pw = String(o.password == null ? '' : o.password);
  if (!/^[\u3400-\u9fff\uf900-\ufaffA-Za-z·．.\- ]{2,20}$/.test(name)) throw new Error('請填你的名字（2 個字以上，不要有數字或符號）。');
  if (DEPARTMENTS.indexOf(dept) < 0) throw new Error('請選科別。');
  if (/\s/.test(pw)) throw new Error('密碼不能有空白。');
  if (pw.length < MIN_PASSWORD_LENGTH) throw new Error('密碼至少要 ' + MIN_PASSWORD_LENGTH + ' 碼。');
  if (pw.length > 30) throw new Error('密碼最多 30 碼。');
  if (pw === DEFAULT_PASSWORD) throw new Error('密碼不能是 ' + DEFAULT_PASSWORD + '。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const c = CacheService.getScriptCache(), hits = Number(c.get('accreq') || 0), list = accReqs_(), key = accountKey_(name);
    if (hits >= ACC_REQ_HOURLY_ || list.length >= ACC_REQ_MAX_) throw new Error('現在申請的人太多，請晚一點再試，或直接找管理者。');
    c.put('accreq', String(hits + 1), 3600);
    if (list.some(function (x) { return accountKey_(x.n) === key; })) throw new Error('這個名字已經送出申請了，正在等管理者同意。');
    if (readTable_(SHEET.accounts, ['帳號', '啟用']).rows.some(function (r) { return accountKey_(r['帳號']) === key && (isTrue_(r['啟用']) || isTrue_(r['校隊'])); })) throw new Error('這個名字已經有帳號了。忘記密碼請按登入頁的「忘記密碼」，或找管理者。');
    list.push({ id: Utilities.getUuid().slice(0, 8), t: Date.now(), n: name, d: dept, m: note, p: pwEnc_(pw, true) });
    accReqSave_(list);
  } finally { lock.releaseLock(); }
  try { if (pushOn_()) ntfySend_('🙋 有人申請帳號', '有 1 位老師在等你同意。\n打開訂貨網 → 系統設定 → 老師帳號，確認是學校的老師再按同意。', 3, ['bust_in_silhouette'], [], true); } catch (e) { console.error(e); }
  return { ok: true, name: name };
}
/** 管理者：在等同意的申請（不回傳密碼） */
function adminAccReqs(token) {
  auth_(token, true);
  const list = accReqs_(); if (!list.length) return [];
  const rows = readTable_(SHEET.accounts, ['帳號', '啟用']).rows;
  return list.map(function (x) {
    const old = rows.some(function (r) { return accountKey_(r['帳號']) === accountKey_(x.n); });
    return { id: x.id, name: x.n, dept: x.d, note: x.m, time: fmtDateTime_(new Date(x.t)), old: old };
  });
}
/** 管理者：同意（開通帳號、用老師自己設的密碼）或不同意（刪掉申請） */
function adminAccReqDo(token, id, ok) {
  const me = auth_(token, true), lock = scriptLock_();
  let name = '';
  lock.waitLock(20000);
  try {
    const list = accReqs_(), x = list.find(function (r) { return r.id === String(id); });
    if (!x) throw new Error('這個申請已經處理過了。');
    name = x.n;
    if (ok === true) {
      const pw = pwDec_(x.p);
      if (!pw) throw new Error('這個申請的密碼讀不出來，請按「不同意」，再請老師重新申請。');
      let t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
      const find = function () { return t.rows.find(function (r) { return accountKey_(r['帳號']) === accountKey_(name); }); };
      let r = find();
      if (r && (isTrue_(r['啟用']) || isTrue_(r['校隊']))) throw new Error('「' + name + '」已經有帳號了，請按「不同意」。');
      if (!r) { appendRows_(SHEET.accounts, [{ '帳號': name, '密碼': pwEnc_(pw), '啟用': false }]); t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']); r = find(); }
      name = String(r['帳號']).trim();
      wrSet_(t.sheet.getRange(r._row, t.cols['密碼']), [[pwEnc_(pw)]], '@');   // 純文字，0123 才不會變成 123
      setCell_(t, r._row, '啟用', true);   // 密碼寫好才啟用
      SpreadsheetApp.flush();
    }
    accReqSave_(list.filter(function (r) { return r !== x; }));
  } finally { lock.releaseLock(); }
  try { const c = CacheService.getScriptCache(); c.removeAll([BOOT_CACHE_KEY, 'extraAdmins', 'fail:' + name]); } catch (e) {}
  logError_(me, '帳號申請', '操作紀錄', (ok === true ? '同意開通：' : '不同意：') + name, '系統設定');
  return { name: name, ok: ok === true, reqs: adminAccReqs(token), list: adminListTeachers(token) };
}


// =================== 🏅 準時達人、徽章 ===================
// 準時＝在那堂課那週的訂貨截止前送出（例如下週一的課，這週一 12:00 前送出）。
// 一張訂單算給「代訂對象老師」（沒有就是操作老師）；取消的不算。資料：訂單總表＋歷史訂單（約 13 個月）。
const STREAK_GOALS_ = [3, 6, 10];             // 連續準時幾週拿徽章（3 週就有）
const MEDAL_RULES_ = [{ k: 'gold', ico: '🥇', name: '金牌', min: 1 }, { k: 'silver', ico: '🥈', name: '銀牌', min: 0.85 }, { k: 'bronze', ico: '🥉', name: '銅牌', min: 0.7 }];
const MEDAL_MIN_ORDERS_ = 3;                  // 這學期至少幾張才給獎牌
// ⚖️ 精準叫貨：算不出成本的單位（杯、少許、匙…或空白）
const VAGUE_UNIT_RE_ = /^(杯|少許|適量|匙|大匙|小匙|茶匙|湯匙|T|t|)$/;
// 🤝 全科團隊週：那週至少幾張訂單、而且全部準時
const TEAM_MIN_ORDERS_ = 5;
// 🎄 期間限定：上課日期在這段期間、而且準時送出（過了沒拿到就看不到，要等明年）
const LIMITED_ = [
  { k: 'lim2026xmas', ico: '🎄', name: '2026 聖誕週', from: '2026-12-21', to: '2026-12-25' },
  { k: 'lim2027ny', ico: '🎆', name: '2027 跨年週', from: '2026-12-28', to: '2027-01-01' },
  { k: 'lim2027final', ico: '📚', name: '2027 期末衝刺', from: '2027-01-11', to: '2027-01-15' },
];
// ⭐ 等級：經驗值門檻與稱號
const LEVELS_ = [
  [0, '見習生', '🥚'], [60, '洗菜小幫手', '🥬'], [150, '備料助手', '🔪'], [280, '切配好手', '🥕'], [450, '爐台新秀', '🔥'],
  [680, '二廚', '🍳'], [950, '副主廚', '🧑‍🍳'], [1300, '主廚', '👨‍🍳'], [1750, '行政主廚', '🎖️'], [2300, '廚神', '👑'],
];
// 🎮 闖關：每個遊戲 5 關；第一次過關拿「關卡×10」經驗，之後重玩過關一次 2 點、一天最多 10 點
const GAME_STAGES_ = 5, GAME_DAILY_CAP_ = 10;
// 小遊戲：catch 接食材、memo 翻牌配對、sort 食材分類快手、unit 單位換算挑戰、recipe 食譜步驟排序
const GAMES_ = ['catch', 'memo', 'sort', 'unit', 'recipe'];
// 季節限定小遊戲：ginger 薑餅屋備料（只有 12 月能玩）；不算進「闖關王」的總關數，5 關全破拿限定徽章「🍪 薑餅屋師傅」
const SEASON_GAMES_ = { ginger: 12, hongbao: 'ny', fwork: 'ny', horse: 'ny' };
// 新年限定（12/26～2 月底）：hongbao 接紅包、fwork 放煙火、horse 馬到成功；各自 5 關全破拿限定徽章
function seasonOpen_(game) {
  const v = SEASON_GAMES_[game], d = today_(), m = d.getMonth() + 1, md = m * 100 + d.getDate();
  return v === 'ny' ? (md >= 1226 || m === 1 || m === 2) : m === v;
}
// 後來加的小遊戲：serve 餐廳出餐。一樣拿經驗值，但不算進「闖關王」的總關數（不然老師已經拿到的闖關王會不見）
const EXTRA_GAMES_ = ['serve', 'shop'];   // shop：開店大冒險

/** 截止時間：上課日期那週的星期一往前一週的「截止星期幾 幾點」 */
function deadlineFor_(classDate) {
  const r = lockRule_(), d = toDate_(classDate);
  if (!d) return null;
  const monday = addDays_(d, -((d.getDay() + 6) % 7)), dd = addDays_(monday, -7 + r.wd - 1);
  return new Date(dd.getFullYear(), dd.getMonth(), dd.getDate(), r.h, r.m, 0);
}
/** 🎁 每週任務：截止前一個上課日（截止星期一 → 星期五）當天結束前，把那週的料單都送出 */
function taskDueFor_(classDate) {
  const dl = deadlineFor_(classDate); if (!dl) return null;
  const wd = lockRule_().wd, back = wd === 1 ? 3 : 1;
  return new Date(dl.getFullYear(), dl.getMonth(), dl.getDate() - back, 23, 59, 59);
}
/** 學期：8/1～1/31 上學期、2/1～7/31 下學期 → { key: '2026上', from, to } */
function semesterOf_(d) {
  const y = d.getFullYear(), m = d.getMonth() + 1;
  if (m >= 8) return { key: y + '上', from: y + '-08-01', to: (y + 1) + '-01-31' };
  if (m === 1) return { key: (y - 1) + '上', from: (y - 1) + '-08-01', to: y + '-01-31' };
  return { key: y + '下', from: y + '-02-01', to: y + '-07-31' };
}
function submittedAt_(r) {
  const v = r['送出時間'];
  if (v instanceof Date) return v;
  let m = String(v || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})\D+(\d{1,2}):(\d{2})/);
  if (m) return new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]);
  m = String(r['訂單編號'] || '').match(/^O(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})/);   // 訂單編號裡就是送出時間
  return m ? new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]) : null;
}
/** 每位老師的統計 { 老師: { total, sem: { n, on }, streak, best, weeks: [...] } } */
function orderStatsAll_(force) {
  const cache = CacheService.getScriptCache();
  if (!force) { const c = cache.get('ostats4'); if (c) try { return JSON.parse(c); } catch (e) {} }
  const orders = {};
  [SHEET.orders, SHEET.history].forEach(function (name) {
    if (!ss_().getSheetByName(name)) return;
    readTable_(name, ['訂單編號']).rows.forEach(function (r) {
      const no = String(r['訂單編號'] || '').trim();
      if (!no || orders[no] === null) return;
      if (/取消/.test(String(r['狀態'] || '')) || isReturn_(String(r['實作項目'] || ''))) { orders[no] = null; return; }   // 整張取消、還料單不算
      let o = orders[no];
      if (!o) {
        const who = String(r['代訂對象老師'] || '').trim() || String(r['操作老師'] || '').trim(), use = toDate_(r['使用日期']), at = submittedAt_(r);
        if (!who || !use || !at) return;
        o = orders[no] = { who: who, op: String(r['操作老師'] || '').trim(), use: use, at: at, cls: String(r['上課班級'] || '').trim(), dept: String(r['科別'] || '').trim(), cats: {}, items: {}, save: 0, vague: 0, lines: 0 };
      }
      const v = String(r['廠商'] || '').trim(), c = v.charAt(0).toUpperCase(), n = String(r['食材名稱'] || '').trim();
      if (/^[A-G]$/.test(c)) {
        o.cats[c] = 1; if (n) o.items[n] = 1;
        if (isTrue_(r['不叫貨'])) o.save = 1; else { o.lines++; if (VAGUE_UNIT_RE_.test(String(r['單位'] || '').trim())) o.vague = 1; }
      }
    });
  });
  // 送出後老師自己改過的訂單（管理者審核時改的不算）
  const edited = {};
  if (ss_().getSheetByName(SHEET.edits)) readTable_(SHEET.edits, ['訂單編號']).rows.forEach(function (r) {
    const no = String(r['訂單編號'] || '').trim(), o = orders[no], by = String(r['修改人'] || '').trim();
    if (o && (by === o.who || by === o.op)) edited[no] = 1;
  });
  // 🐓 早起鳥：每一週的課，第一張送出的
  const first = {};
  Object.keys(orders).forEach(function (no) {
    const o = orders[no]; if (!o) return;
    const wk = dateStr_(addDays_(o.use, -((o.use.getDay() + 6) % 7)));
    if (!first[wk] || o.at < first[wk].at) first[wk] = o;
  });
  const birds = {};
  Object.keys(first).forEach(function (wk) { birds[first[wk].who] = (birds[first[wk].who] || 0) + 1; });
  const now = new Date(), sem = semesterOf_(today_()), by = {}, allWk = {};
  Object.keys(orders).forEach(function (no) {
    const o = orders[no]; if (!o) return;
    const dl = deadlineFor_(o.use); if (!dl) return;
    const t = by[o.who] = by[o.who] || { total: 0, on: 0, sem: { n: 0, on: 0 }, wk: {}, cats: {}, items: {}, cls: {}, depts: {}, clean: 0, night: 0, dawn: 0, save: 0, precise: 0, lim: {} };
    const on = o.at <= dl, ds = dateStr_(o.use), wk = dateStr_(addDays_(o.use, -((o.use.getDay() + 6) % 7)));
    t.total++; if (on) t.on++;
    if (o.save) t.save++;
    if (o.lines && !o.vague) t.precise++;
    if (on) LIMITED_.forEach(function (L) { if (ds >= L.from && ds <= L.to) t.lim[L.k] = 1; });
    const aw = allWk[wk] = allWk[wk] || { n: 0, on: 0 }; aw.n++; if (on) aw.on++;
    Object.keys(o.cats).forEach(function (c) { t.cats[c] = 1; });
    Object.keys(o.items).forEach(function (n) { t.items[n] = 1; });
    if (o.cls) t.cls[o.cls] = 1;
    if (o.dept) t.depts[o.dept] = 1;
    if (!edited[no]) t.clean++;
    const hr = o.at.getHours();
    if (hr >= 22) t.night++;
    if (hr < 7) t.dawn++;
    if (ds >= sem.from && ds <= sem.to) { t.sem.n++; if (on) t.sem.on++; }
    const w = t.wk[wk] = t.wk[wk] || { n: 0, on: 0, task: 0 };
    w.n++; if (on) w.on++;
    const due = taskDueFor_(o.use); if (due && o.at <= due) w.task++;
  });
  const teamWk = {};
  Object.keys(allWk).forEach(function (k) { if (allWk[k].n >= TEAM_MIN_ORDERS_ && allWk[k].on === allWk[k].n && k <= dateStr_(now)) teamWk[k] = 1; });
  Object.keys(by).forEach(function (who) {
    const t = by[who], ks = Object.keys(t.wk).sort();   // 有訂貨的週（放假沒訂不算中斷）
    t.team = ks.filter(function (k) { return teamWk[k]; }).length;
    t.lim = Object.keys(t.lim);
    t.stamps = ks.filter(function (k) { return t.wk[k].task === t.wk[k].n; }).length;   // 🎁 每週任務：那週的料單都在任務期限前送出 → 蓋一個章
    t.stampLast = ks.length && t.wk[ks[ks.length - 1]].task === t.wk[ks[ks.length - 1]].n ? ks[ks.length - 1] : '';
    let cur = 0, best = 0, run = 0;
    ks.forEach(function (k) { const ok = t.wk[k].on === t.wk[k].n; run = ok ? run + 1 : 0; if (run > best) best = run; });
    for (let i = ks.length - 1; i >= 0; i--) { if (t.wk[ks[i]].on === t.wk[ks[i]].n) cur++; else break; }
    t.streak = cur; t.best = best; t.weeks = ks.length; delete t.wk;
    t.cats = Object.keys(t.cats).sort().join(''); t.items = Object.keys(t.items).length; t.cls = Object.keys(t.cls).length; t.depts = Object.keys(t.depts).length;
    t.birds = birds[who] || 0;
  });
  const out = { sem: sem.key, by: by, at: fmtDateTime_(now), teamWeeks: Object.keys(teamWk).length };
  try { cache.put('ostats4', JSON.stringify(out), 600); } catch (e) {}
  return out;
}
function medalOf_(t) {
  if (!t || t.sem.n < MEDAL_MIN_ORDERS_) return null;
  const rate = t.sem.on / t.sem.n;
  return MEDAL_RULES_.filter(function (m) { return rate >= m.min; })[0] || null;
}
/** 徽章收藏冊：全部徽章，拿到的 got=true。同一系列（fam）的徽章是升級關係：銅 → 銀 → 金…（cur＝目前數字、goal＝門檻） */
function badgesOf_(t) {
  t = t || { total: 0, sem: { n: 0, on: 0 }, streak: 0, best: 0 };
  const out = [], md = medalOf_(t);
  const fam = function (f, label, unit, list, cur, how) {
    list.forEach(function (g, i) { out.push({ k: g[0], ico: g[1], name: g[2], how: how(g[3]) + '（已 ' + cur + ' ' + unit + '）', got: cur >= g[3], fam: f, famName: label, tier: i + 1, tiers: list.length, cur: cur, goal: g[3], unit: unit }); });
  };
  fam('n', '料單累計', '張', [['n1', '📝', '第一張料單', 1], ['n10', '🎯', '第 10 張料單', 10], ['n50', '🏅', '第 50 張料單', 50], ['n100', '🏆', '第 100 張料單', 100], ['n200', '💎', '第 200 張料單', 200]], t.total || 0, function (g) { return '累計送出 ' + g + ' 張訂單'; });
  fam('s', '連續準時', '週', STREAK_GOALS_.map(function (n) { return ['s' + n, n === 3 ? '🔥' : n === 6 ? '⚡' : '🌟', '連續 ' + n + ' 週準時', n]; }), t.best || 0, function (g) { return '連續 ' + g + ' 週都在截止前送出（放假沒訂不算中斷，算最長紀錄）'; });
  const rate = t.sem.n >= MEDAL_MIN_ORDERS_ ? Math.round(t.sem.on / t.sem.n * 100) : 0;
  MEDAL_RULES_.slice().reverse().forEach(function (m, i) {
    out.push({ k: 'm' + m.k, ico: m.ico, name: '本學期' + m.name, how: '這學期準時率 ' + (m.min === 1 ? '100%' : Math.round(m.min * 100) + '% 以上') + '（至少 ' + MEDAL_MIN_ORDERS_ + ' 張；目前 ' + (t.sem.n ? Math.round(t.sem.on / t.sem.n * 100) + '%・' + t.sem.n + ' 張' : '還沒有') + '）', got: !!md && md.min >= m.min, fam: 'm', famName: '本學期準時率', tier: i + 1, tiers: 3, cur: rate, goal: Math.round(m.min * 100), unit: '%' });
  });
  // 探索類
  const cats = String(t.cats || ''), CAT_NAME = { A: '菜', B: '肉', C: '蛋', D: '海鮮', E: '乾貨', F: '飲調', G: '奶油' };
  out.push({ k: 'rainbow', ico: '🌈', name: '七彩大廚', how: 'A～G 七大類都訂過（已訂 ' + cats.length + '／7' + (cats.length && cats.length < 7 ? '，還差' + 'ABCDEFG'.split('').filter(function (c) { return cats.indexOf(c) < 0; }).map(function (c) { return CAT_NAME[c]; }).join('、') : '') + '）', got: cats.length >= 7, cur: cats.length, goal: 7, unit: '類' });
  fam('items', '食材探險家', '種', [['items30', '🧭', '食材探險家 30', 30], ['items80', '🗺️', '食材探險家 80', 80], ['items150', '🌍', '食材探險家 150', 150]], t.items || 0, function (g) { return '訂過 ' + g + ' 種不同的食材'; });
  fam('cls', '多班導師', '班', [['cls5', '🏫', '多班導師 5', 5], ['cls10', '🎓', '多班導師 10', 10]], t.cls || 0, function (g) { return '幫 ' + g + ' 個不同的班級叫過料'; });
  out.push({ k: 'depts3', ico: '🍳', name: '跨科通', how: '訂過 3 個不同科別的課（已 ' + (t.depts || 0) + ' 科）', got: (t.depts || 0) >= 3, cur: t.depts || 0, goal: 3, unit: '科' });
  // 好習慣類
  fam('bird', '早起鳥', '次', [['bird1', '🐓', '早起鳥', 1], ['bird5', '🌅', '早起鳥 ×5', 5], ['bird10', '🏵️', '早起鳥 ×10', 10]], t.birds || 0, function (g) { return '當週第一位送出下週料單的老師，累計 ' + g + ' 次'; });
  fam('clean', '一次就對', '張', [['clean10', '🧾', '一次就對 10', 10], ['clean30', '✅', '一次就對 30', 30], ['clean60', '💯', '一次就對 60', 60]], t.clean || 0, function (g) { return '送出後沒再改過的訂單累計 ' + g + ' 張'; });
  fam('task', '每週任務', '個章', [['task5', '🎁', '任務達人', 5], ['task15', '🎖️', '任務大師', 15], ['task30', '🏯', '任務傳說', 30]], t.stamps || 0, function (g) { return '每週任務（截止前一個上課日就叫完下週）集滿 ' + g + ' 個章'; });
  fam('save', '惜料達人', '張', [['save3', '🧊', '惜料達人', 3], ['save10', '♻️', '惜料高手', 10], ['save25', '🌱', '惜料大師', 25]], t.save || 0, function (g) { return '料單裡有勾「有貨不叫」（先用庫存）的訂單累計 ' + g + ' 張'; });
  fam('prec', '精準叫貨', '張', [['prec10', '⚖️', '精準叫貨', 10], ['prec30', '📏', '精準叫貨高手', 30], ['prec60', '🔬', '精準叫貨大師', 60]], t.precise || 0, function (g) { return '整張料單都用 g、斤、顆這類算得出價錢的單位（沒有杯、少許、匙或空白），累計 ' + g + ' 張'; });
  fam('team', '全科團隊週', '週', [['team1', '🤝', '團隊準時週', 1], ['team3', '🫶', '團隊好夥伴', 3], ['team6', '🏟️', '團隊傳奇', 6]], t.team || 0, function (g) { return '全科老師那週都準時送出（至少 ' + TEAM_MIN_ORDERS_ + ' 張），而且你那週也有叫料，累計 ' + g + ' 週'; });
  // 🎮 闖關
  const gm = t.game || {}, stages = GAMES_.reduce(function (a, k) { return a + (gm[k] || 0); }, 0);
  fam('game', '小遊戲闖關', '關', [['game3', '🎮', '闖關新手', 3], ['game6', '🕹️', '闖關高手', 10], ['game10', '🏆', '闖關王', GAME_STAGES_ * GAMES_.length]], stages, function (g) { return '接食材、翻牌配對、食材分類、單位換算、食譜排序這 5 個小遊戲加起來過了 ' + g + ' 關（開店大冒險、餐廳出餐、季節限定遊戲不算）'; });
  // 🥚 彩蛋獵人：在網站各頁找到偶爾冒出來的小彩蛋
  fam('hunt', '小彩蛋尋寶', '個', [['hunt5', '🥚', '彩蛋獵人', 5], ['huntall', '🐣', '彩蛋大師', HUNT_EGGS_.length]], t.eggs || 0, function (g) { return '在網站各頁面找到 ' + g + ' 個偶爾冒出來的小彩蛋'; });
  // 🍪 12 月限定小遊戲「薑餅屋備料」5 關全破；12 月才顯示，拿到的永遠留著
  const gingerGot = (gm.ginger || 0) >= GAME_STAGES_;
  if (gingerGot || today_().getMonth() + 1 === 12) out.push({ k: 'ginger', ico: '🍪', name: '薑餅屋師傅', how: '12 月限定小遊戲「薑餅屋備料」5 關全破（已過 ' + (gm.ginger || 0) + '／' + GAME_STAGES_ + ' 關）', got: gingerGot, limited: true, cur: gm.ginger || 0, goal: GAME_STAGES_, unit: '關' });
  // 🧧 新年限定小遊戲：各自 5 關全破拿一個；新年期間才顯示，拿到的永遠留著
  [['hongbao', '🧧', '紅包接不完', '接紅包'], ['fwork', '🎆', '煙火大師', '放煙火'], ['horse', '🐎', '馬到成功', '馬到成功']].forEach(function (G) {
    const got = (gm[G[0]] || 0) >= GAME_STAGES_;
    if (got || seasonOpen_(G[0])) out.push({ k: G[0], ico: G[1], name: G[2], how: '新年限定小遊戲「' + G[3] + '」5 關全破（已過 ' + (gm[G[0]] || 0) + '／' + GAME_STAGES_ + ' 關）', got: got, limited: true, cur: gm[G[0]] || 0, goal: GAME_STAGES_ });
  });
  // 🎄 期間限定：還沒開始或進行中的都顯示；過了沒拿到就不顯示
  const td = dateStr_(today_()), lim = t.lim || [];
  LIMITED_.forEach(function (L) {
    const got = lim.indexOf(L.k) >= 0;
    if (!got && td > L.to) return;
    out.push({ k: L.k, ico: L.ico, name: L.name, how: '期間限定：' + L.from.slice(5).replace('-', '/') + '～' + L.to.slice(5).replace('-', '/') + ' 的課準時送出' + (td < L.from ? '（還沒開始）' : td <= L.to ? '（進行中！）' : ''), got: got, limited: true });
  });
  // 隱藏徽章：拿到前不告訴怎麼拿
  out.push({ k: 'night', ico: '🌙', name: '夜貓子', how: (t.night ? '晚上 10 點後送出過訂單' : '？？？隱藏徽章'), got: (t.night || 0) > 0, hidden: !t.night });
  out.push({ k: 'dawn', ico: '☀️', name: '晨型人', how: (t.dawn ? '早上 7 點前送出過訂單' : '？？？隱藏徽章'), got: (t.dawn || 0) > 0, hidden: !t.dawn });
  return out;
}
// 🥚 藏在各頁的小彩蛋：找到幾個（存在指令碼屬性，換電腦也算）
const HUNT_EGGS_ = ['order', 'mine', 'lessons', 'badges', 'wish', 'password', 'done', 'logo'];
// 排行榜一次算很多老師：先把指令碼屬性一次讀進來（PROP_CACHE_），不用每位老師各讀好幾次
let PROP_CACHE_ = null;
function prop_(key) { return PROP_CACHE_ ? (PROP_CACHE_[key] || null) : PropertiesService.getScriptProperties().getProperty(key); }
function huntFound_(account) {
  try { const v = JSON.parse(prop_('EGG_FOUND_' + account) || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; }
}
/** 老師點到小彩蛋 */
function foundEgg(token, id) {
  const account = auth_(token, false, false, true);
  id = String(id || '');
  if (HUNT_EGGS_.indexOf(id) < 0) throw new Error('沒有這個彩蛋。');
  const f = huntFound_(account), fresh = !f[id];
  if (fresh) { f[id] = fmtDateTime_(new Date()); PropertiesService.getScriptProperties().setProperty('EGG_FOUND_' + account, JSON.stringify(f)); }
  return { fresh: fresh, found: Object.keys(f), total: HUNT_EGGS_.length };
}
function statsView_(t, semKey, eggs, who) {
  t = Object.assign({ total: 0, on: 0, sem: { n: 0, on: 0 }, streak: 0, best: 0 }, t || {});
  t.eggs = eggs ? Object.keys(eggs).length : 0;
  t.game = who ? gameState_(who) : {};
  const md = medalOf_(t), badges = badgesOf_(t), nGot = badges.filter(function (b) { return b.got; }).length;
  // ⭐ 經驗值：準時一張 10、遲交一張 3、每個徽章 20、每個小彩蛋 5、小遊戲闖關
  const xp = (t.on || 0) * 10 + Math.max(0, (t.total || 0) - (t.on || 0)) * 3 + nGot * 20 + t.eggs * 5 + (t.game.xp || 0);
  let li = 0; LEVELS_.forEach(function (L, i) { if (xp >= L[0]) li = i; });
  const nx = LEVELS_[li + 1];
  const level = { lv: li + 1, name: LEVELS_[li][1], ico: LEVELS_[li][2], xp: xp, from: LEVELS_[li][0], to: nx ? nx[0] : null, nextName: nx ? nx[1] : '', max: LEVELS_.length };
  // 🏷️ 可以選的稱號：目前等級以下的等級稱號＋拿到的徽章
  const titles = LEVELS_.slice(0, li + 1).map(function (L) { return L[2] + ' ' + L[1]; }).concat(badges.filter(function (b) { return b.got; }).map(function (b) { return b.ico + ' ' + b.name; }));
  const title = who ? titleOf_(who, titles) : '';
  return { total: t.total, semKey: semKey, semN: t.sem.n, semOn: t.sem.on, rate: t.sem.n ? Math.round(t.sem.on / t.sem.n * 100) : null, stamps: t.stamps || 0, stampLast: t.stampLast || '', taskWd: lockRule_().wd === 1 ? 5 : lockRule_().wd - 1,
    streak: t.streak || 0, best: t.best || 0, medal: md ? { ico: md.ico, name: md.name } : null, badges: badges, eggsFound: Object.keys(eggs || {}), eggsTotal: HUNT_EGGS_.length,
    level: level, titles: titles, title: title, game: GAMES_.concat(EXTRA_GAMES_, Object.keys(SEASON_GAMES_)).reduce(function (o, k) { o[k] = t.game[k] || 0; return o; }, { xp: t.game.xp || 0, stages: GAME_STAGES_ }) };
}
// 🎮 闖關紀錄（指令碼屬性 GAME_<帳號>）
function gameState_(account) {
  try { const v = JSON.parse(prop_('GAME_' + account) || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; }
}
/** 老師過關：game＝catch（接食材）或 memo（翻牌配對），stage＝第幾關 */
function gameClear(token, game, stage) {
  const account = auth_(token, false, false, true);
  if (GAMES_.indexOf(game) < 0 && EXTRA_GAMES_.indexOf(game) < 0 && !SEASON_GAMES_[game]) throw new Error('沒有這個遊戲。');
  if (SEASON_GAMES_[game] && !seasonOpen_(game)) throw new Error((SEASON_GAMES_[game] === 'ny' ? '這是新年限定（12/26～2 月）' : '這是 ' + SEASON_GAMES_[game] + ' 月限定') + '的遊戲，現在不能玩喔。');
  stage = Number(stage);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const g = gameState_(account), max = g[game] || 0, td = dateStr_(today_());
    if (!Number.isInteger(stage) || stage < 1 || stage > GAME_STAGES_ || stage > max + 1) throw new Error('這一關還沒解鎖。');
    if (g.day !== td) { g.day = td; g.dayXp = 0; }
    let gained = 0, first = false;
    if (stage > max) { g[game] = stage; gained = stage * 10; first = true; }
    else if ((g.dayXp || 0) < GAME_DAILY_CAP_) { gained = Math.min(2, GAME_DAILY_CAP_ - (g.dayXp || 0)); g.dayXp = (g.dayXp || 0) + gained; }
    g.xp = (g.xp || 0) + gained;
    g.n = g.n || {}; g.n[game] = (g.n[game] || 0) + 1;   // 過關次數（管理者看遊戲人氣用）
    g.at = g.at || {}; g.at[game] = td;               // 最近一次過關
    PropertiesService.getScriptProperties().setProperty('GAME_' + account, JSON.stringify(g));
    return { game: game, stage: stage, max: g[game], first: first, gained: gained, capped: !first && gained === 0, xp: g.xp };
  } finally { lock.releaseLock(); }
}
function titleOf_(account, allowed) {
  const t = prop_('TITLE_' + account) || '';
  return allowed.indexOf(t) >= 0 ? t : '';
}
/** 老師選稱號（空字串＝不掛） */
function setMyTitle(token, title) {
  const account = auth_(token, false, false, true);
  title = String(title || '').trim();
  const all = orderStatsAll_(false), v = statsView_(all.by[account], all.sem, huntFound_(account), account);
  if (title && v.titles.indexOf(title) < 0) throw new Error('這個稱號還沒拿到喔。');
  const p = PropertiesService.getScriptProperties();
  if (title) p.setProperty('TITLE_' + account, title); else p.deleteProperty('TITLE_' + account);
  return { title: title };
}
/** 管理者：最近拿到稀有徽章的老師（登入時提醒用） */
function adminBadgeFeed(token) {
  auth_(token, true);
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('BADGE_FEED') || '[]').slice(0, 20); } catch (e) { return []; }
}
// 💌 稀有徽章通知管理者：金級以上（每個系列最高兩級）、七彩大廚、期間限定、升到 4 級以上
function isRareBadge_(b) { return !!b.got && (b.limited || b.k === 'rainbow' || b.k === 'mgold' || (b.fam && b.tiers >= 2 && b.tier >= b.tiers - (b.tiers >= 4 ? 1 : 0) && b.tier >= 2)); }
function noteRareBadges_(who, v) {
  try {
    const p = PropertiesService.getScriptProperties(), key = 'BADGE_GOT_' + who;
    const now = v.badges.filter(isRareBadge_).map(function (b) { return b.k; }).concat(v.level.lv >= 4 ? ['lv' + v.level.lv] : []);
    const raw = p.getProperty(key);
    const had = raw ? JSON.parse(raw) : null, fresh = had ? now.filter(function (k) { return had.indexOf(k) < 0; }) : [];
    if (!had || fresh.length) p.setProperty(key, JSON.stringify(had ? had.concat(fresh) : now));
    if (!fresh.length) return;
    const feed = JSON.parse(p.getProperty('BADGE_FEED') || '[]'), at = fmtDateTime_(new Date());
    fresh.forEach(function (k) {
      const b = v.badges.filter(function (x) { return x.k === k; })[0];
      feed.unshift(b ? { who: who, k: k, ico: b.ico, name: b.name, at: at } : { who: who, k: k, ico: v.level.ico, name: '升到 Lv.' + v.level.lv + ' ' + v.level.name, at: at });
    });
    p.setProperty('BADGE_FEED', JSON.stringify(feed.slice(0, 40)));   // 一格指令碼屬性最多 9KB，40 筆約 4～5KB
  } catch (e) {}
}
/** 老師：我的準時紀錄、徽章（fresh＝剛送出，重算） */
function getMyStats(token, fresh) {
  const account = auth_(token, false, false, true);
  const all = orderStatsAll_(!!fresh);
  const v = statsView_(all.by[account], all.sem, huntFound_(account), account);
  noteRareBadges_(account, v);
  return v;
}
/** 管理者：看某一位老師的徽章收藏冊、準時紀錄 */
function adminGetTeacherBadges(token, who) {
  auth_(token, true);
  who = clean_(who, 30);
  const all = orderStatsAll_(false), v = statsView_(all.by[who], all.sem, huntFound_(who), who);
  v.who = who;
  return v;
}
/** 管理者：每位老師的準時率、連續週數、徽章（只有管理者看得到） */
function adminGetTeacherStats(token) {
  auth_(token, true);
  const all = orderStatsAll_(true), names = bootStatic_().teachers || [];
  Object.keys(all.by).forEach(function (w) { if (names.indexOf(w) < 0) names.push(w); });
  const MEDAL_PTS = { '金牌': 30, '銀牌': 20, '銅牌': 10 };
  PROP_CACHE_ = PropertiesService.getScriptProperties().getProperties();
  try {
  let feed = []; try { feed = JSON.parse(prop_('BADGE_FEED') || '[]'); } catch (e) {}
  return { sem: all.sem, at: all.at, minN: MEDAL_MIN_ORDERS_, teamWeeks: all.teamWeeks || 0, feed: feed, list: names.map(function (w) {
    const v = statsView_(all.by[w], all.sem, huntFound_(w), w); v.who = w; v.nBadges = v.badges.filter(function (b) { return b.got; }).length; delete v.badges; delete v.titles;
    // 綜合積分：本學期準時一張 10 分＋目前連續準時一週 5 分＋徽章一個 3 分＋獎牌（金 30／銀 20／銅 10）
    v.score = v.semOn * 10 + v.streak * 5 + v.nBadges * 3 + (v.medal ? MEDAL_PTS[v.medal.name] || 0 : 0);
    return v;
  }) };
  } finally { PROP_CACHE_ = null; }
}


// =================== 📌 今天要做的事（管理者）：今天要叫貨的廠商、今天會送到的貨 ===================
// 每家廠商的叫貨日（指令碼屬性 ORDER_DAYS）：{ 廠商: [{ wd: 叫貨星期(1～5), w: 0 本週／1 下週, from: 星期, to: 星期 }] }
// 例：{ 'A菜商': [{ wd: 4, w: 1, from: 1, to: 2 }, { wd: 1, w: 0, from: 3, to: 5 }] } ＝週四叫下週一～二、週一叫本週三～五
function orderDays_() {
  try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty('ORDER_DAYS') || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; }
}
function adminGetOrderDays(token) { auth_(token, true); return orderDays_(); }
function adminSetOrderDays(token, map) {
  auth_(token, true);
  const out = {};
  Object.keys(map || {}).slice(0, 40).forEach(function (v) {
    const name = clean_(v, 30); if (!name) return;
    const rules = (Array.isArray(map[v]) ? map[v] : []).slice(0, 6).map(function (r) {
      const n = function (x, lo, hi) { x = Math.round(Number(x)); return x >= lo && x <= hi ? x : null; };
      const x = { wd: n(r.wd, 1, 5), w: n(r.w, 0, 2), from: n(r.from, 1, 5), to: n(r.to, 1, 5) };
      return x.wd && x.w !== null && x.from && x.to && x.from <= x.to ? x : null;
    }).filter(Boolean);
    if (rules.length) out[name] = rules;
  });
  PropertiesService.getScriptProperties().setProperty('ORDER_DAYS', JSON.stringify(out));
  return out;
}
/** 管理者：今天要叫貨的廠商（照叫貨日設定）、今天會送到的貨（照確定的叫貨紀錄），各自做完了沒 */
function adminTodayTasks(token) { auth_(token, true); return todayTasks_(); }
function todayTasks_() {
  const td = today_(), wd = td.getDay(), mon = addDays_(td, -((wd + 6) % 7)), tds = dateStr_(td);
  const days = orderDays_();
  // 叫貨紀錄：日期範圍內每家廠商的狀態
  const pur = ss_().getSheetByName(SHEET.purchase) ? readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.map(function (x) {
    return { d: purchaseDate_(x['送貨日期']), v: String(x['廠商'] || '').trim(), g: String(x['送貨組別'] || '').trim(), draft: String(x['狀態'] || '').trim() === '草稿' };
  }) : [];
  const toOrder = [];
  if (wd >= 1 && wd <= 5) Object.keys(days).forEach(function (v) {
    days[v].forEach(function (r) {
      if (r.wd !== wd) return;
      const base = addDays_(mon, 7 * r.w), f = dateStr_(addDays_(base, r.from - 1)), t = dateStr_(addDays_(base, r.to - 1));
      const rows = pur.filter(function (p) { return p.v === v && p.d >= f && p.d <= t; });
      const status = !rows.length ? 'none' : rows.every(function (p) { return !p.draft; }) ? 'done' : rows.some(function (p) { return !p.draft; }) ? 'part' : 'draft';
      toOrder.push({ vendor: v, from: f, to: t, status: status });
    });
  });
  // 有訂單、但這家廠商在這段期間的需求：讓管理者知道有沒有東西要叫（沒有就不用叫）
  if (toOrder.length) {
    const lo = toOrder.reduce(function (a, x) { return x.from < a ? x.from : a; }, '9999'), hi = toOrder.reduce(function (a, x) { return x.to > a ? x.to : a; }, '');
    const need = {};
    ordersBetween_(parseDate_(lo), (function () { const d = parseDate_(hi); d.setHours(23, 59, 59); return d; })()).forEach(function (o) {
      if (o.status === '已取消') return;
      o.items.forEach(function (it) {
        if (it.status === '已取消' || it.noOrder || it.id === TOOL_ID) return;
        toOrder.forEach(function (x) { if (it.vendor === x.vendor && o.useDate >= x.from && o.useDate <= x.to) need[x.vendor + x.from] = (need[x.vendor + x.from] || 0) + 1; });
      });
    });
    toOrder.forEach(function (x) { x.lines = need[x.vendor + x.from] || 0; });
  }
  // 今天會送到的貨：確定的叫貨紀錄，送貨日期＝今天（一家廠商一個送貨組別一筆）；驗收了沒看驗收紀錄
  const checked = {};
  if (ss_().getSheetByName('驗收紀錄')) readTable_('驗收紀錄', ['驗收編號']).rows.forEach(function (r) { checked[String(r['驗收編號'] || '').trim()] = true; });
  // 有送貨組別的（菜商、肉商、海鮮）：照送貨日期，今天送到的才列；
  // 沒有送貨組別的（蛋、乾貨、飲調、統清…）：驗收網站是「這週一張」，不是每天送，另外列「這週的貨」，只列還沒驗收的
  // 驗收編號跟驗收網站一樣：C烘焙蛋／C中餐蛋 合成 C蛋商；沒有送貨組別就不加「-」
  const arrive = {}, weekly = {}, fri = dateStr_(addDays_(mon, 4)), monS = dateStr_(mon);
  pur.forEach(function (p) {
    if (p.draft || !p.d) return;
    const vg = rcvVendor_(p.v, p.g), v = vg[0], g = vg[1], k = v + '|' + g;
    if (g && g !== '生涯') {
      if (p.d !== tds) return;
      const a = arrive[k] = arrive[k] || { vendor: v, group: g, lines: 0 };
      a.lines++;
    } else {
      if (p.d < monS || p.d > fri) return;
      const w = weekly[k] = weekly[k] || { vendor: v, group: g, lines: 0, last: '' };
      w.lines++; if (p.d > w.last) w.last = p.d;
    }
  });
  const pre = 'R' + dateStr_(mon).replace(/-/g, '');
  const idOf = function (a) { return pre + '-' + a.vendor + (a.group ? '-' + a.group : ''); };
  const byV = function (a, b) { return a.vendor.localeCompare(b.vendor) || a.group.localeCompare(b.group); };
  const deliveries = Object.keys(arrive).map(function (k) { const a = arrive[k]; a.checked = !!checked[idOf(a)]; return a; }).sort(byV);
  const weekBatches = Object.keys(weekly).map(function (k) { const a = weekly[k]; a.checked = !!checked[idOf(a)]; return a; }).sort(byV);
  return { today: tds, wd: wd, configured: Object.keys(days).length > 0, toOrder: toOrder.sort(function (a, b) { return a.vendor.localeCompare(b.vendor); }), deliveries: deliveries, weekBatches: weekBatches,
    receiveUrl: PropertiesService.getScriptProperties().getProperty('RECEIVE_URL') || '' };
}

// =================== 🚦 警示燈：系統、老師臨時狀況、訂貨、進貨有沒有要注意的 ===================
// 🔴 紅燈＝要馬上處理；🟡 黃燈＝提醒一下；🟢 綠燈＝都沒事。電視看板、系統設定最上面都看得到（電視上不顯示老師名字、錯誤內容）
// 老師按「🆘 臨時狀況」→ 存在專案屬性 ALERT_SOS（管理者按「處理好了」才會消失），也用 LINE 通知管理者
const ALERT_SOS_KEY = 'ALERT_SOS';
var ALERT_ALL_ = null;   // 這次算出來的全部警示（平板警示燈用）
function alertSos_() {
  let o = [];
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty(ALERT_SOS_KEY) || '[]') || []; } catch (e) {}
  return Array.isArray(o) ? o : [];
}
const SOS_TYPES_ = ['有人受傷、身體不舒服', '火災、瓦斯味、冒煙', '停電、停水、漏水', '設備壞了', '缺料、少東西', '上課時間臨時改', '其他'];
/** 老師：送出臨時狀況（kind＝SOS_TYPES_ 其中一個，text＝說明） */
function sendSos(token, kind, text) {
  const account = auth_(token, false, false, true);
  const kd = SOS_TYPES_.indexOf(String(kind)) >= 0;
  kind = kd ? String(kind) : '其他';
  text = String(text || '').trim().slice(0, 200);
  if (!text) { if (!kd) throw new Error('請選是什麼狀況，或寫一下發生什麼事。'); text = '（沒有寫說明，請直接問老師）'; }
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  const sid = 's' + Date.now();
  try {
    const o = alertSos_().filter(function (x) { return !x.done; }).slice(-19);
    const now = new Date();
    o.push({ id: sid, at: fmtDateTime_(now), who: account, kind: kind, text: text });
    PropertiesService.getScriptProperties().setProperty(ALERT_SOS_KEY, JSON.stringify(o));
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {}
  const props = PropertiesService.getScriptProperties(), to = props.getProperty('LINE_TO');
  let pushed = false;
  if (to) { const q = lineQuota_(); if (!q || !q.limit || q.limit - q.used > 0) pushed = !!linePush_(to, '🆘【臨時狀況】' + account + '：' + kind + '\n' + text); }
  try { if (ntfySend_('🆘 臨時狀況：' + kind, '有老師按了臨時狀況，請打開平板警示燈或訂貨網「系統設定」看內容。處理好了按下面的按鈕，紅燈就會熄。', 5, ['sos'], [ntfyBtn_('✓ 處理好了', 'sos', sid)])) pushed = true; } catch (e) {}
  return { ok: true, pushed: pushed };
}
// 📲 手機提醒（ntfy 免費推播，不用 LINE 則數）：紅燈馬上通知、平日早上一則摘要
// 頻道名稱（NTFY_TOPIC）是亂數，等於密碼：知道的人就收得到，不要外流；內容只寫電視上那種短句（不寫老師名字、錯誤內容）
function ntfyTopic_() { return PropertiesService.getScriptProperties().getProperty('NTFY_TOPIC') || ''; }
/** 🔔 Bark（iPhone 免費通知）：存的是 Bark 給的網址（https://api.day.app/手機的號碼），額度照手機算 */
function barkOf_() {
  const u = PropertiesService.getScriptProperties().getProperty('BARK_URL') || '', m = u.match(/^(https:\/\/[^\/\s]+)\/([A-Za-z0-9]{10,})/);
  return m ? { srv: m[1], key: m[2] } : null;
}
function pushOn_() { return !!(barkOf_() || ntfyTopic_()); }
function ntfyCfg_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('NTFY_CFG') || '{}') || {}; } catch (e) { return {}; } }
function ntfyKey_() {
  const p = PropertiesService.getScriptProperties(); let k = p.getProperty('NTFY_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); p.setProperty('NTFY_KEY', k); }
  return k;
}
/** 通知上的按鈕：手機按了就送回網站（不用登入；用 NTFY_KEY 驗證） */
function ntfyBtn_(label, op, id) {
  const u = webAppUrl_(); if (!u) return null;
  return { action: 'http', label: label, url: u.split('?')[0], method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ ntfyAct: 1, k: ntfyKey_(), op: op, id: id }), clear: true };
}
function ntfyAct_(b) {
  if (!b.k || b.k !== PropertiesService.getScriptProperties().getProperty('NTFY_KEY')) throw new Error('按鈕過期了');
  const me = (todoOwners_()[0] || '管理者') + '（手機）', clr = function () { try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {} };
  // 這幾個自己會上鎖，先處理
  if (b.op === 'ok') { const r = approveOrderNos_([b.id], me); clr(); if (!(r.done || []).length) { if (!barkOf_()) ntfySend_('ℹ️ 這張料單已經不是「待處理」', '可能已經有人審核過或取消了。', 2, ['information_source']); return { ok: true, msg: '這張已經不是「待處理」，可能有人審過或取消了' }; } return { ok: true }; }
  if (b.op === 'nok') {   // 取消要再確認一次，避免按錯
    ntfySend_('❓ 確定要取消這張料單嗎？', '取消後會用 LINE 通知老師。不小心按到的話，按「不要取消」就好。', 4, ['warning'], [ntfyBtn_('✗ 確定取消', 'nokY', b.id), ntfyBtn_('不要取消', 'none', b.id)], true);
    return { ok: true };
  }
  if (b.op === 'nokY') {
    const no = String(b.id || '').trim();
    updateOrderStatus_(no, '已取消', function (rows) { if (rows.some(function (r) { const x = String(r['狀態']).trim(); return x !== '待處理' && x !== '已審核' && x !== '已取消'; })) throw new Error('已經叫貨了，不能從手機取消'); }, null);
    try { logOrderEdit_(no, me, ['取消整張訂單']); } catch (e) {}
    try { notifyTeacherOfEdit_(no, me, ['取消整張訂單']); } catch (e) {}
    clr(); return { ok: true };
  }
  if (b.op === 'rsok') { const m = reschApply_(String(b.id || ''), me); clr(); return { ok: true, msg: m }; }
  if (b.op === 'rsno') { const m = reschReject_(String(b.id || ''), me); return { ok: true, msg: m }; }
  if (b.op === 'none') return { ok: true };
  if (b.op === 'ded') {   // 扣貨單印好了（記在那週）
    const td = today_(), mon = dateStr_(addDays_(td, 8 - td.getDay() - (td.getDay() === 0 ? 7 : 0))), o = deductPrints_();
    o[mon] = { at: fmtDateTime_(new Date()), who: me, to: '' };
    const keep = {}; Object.keys(o).sort().slice(-12).forEach(function (k) { keep[k] = o[k]; });
    PropertiesService.getScriptProperties().setProperty('DEDUCT_PRINTS', JSON.stringify(keep));
    clr(); return { ok: true };
  }
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (b.op === 'sos') {
      const o = alertSos_().filter(function (x) { return x.id !== b.id; });
      PropertiesService.getScriptProperties().setProperty(ALERT_SOS_KEY, JSON.stringify(o));
    } else if (b.op === 'todo') {
      const L = boardTodo_(), it = L.filter(function (x) { return x.id === b.id; })[0];
      if (it && !it.done) { it.done = true; it.doneBy = todoOwners_()[0] || '管理者'; it.doneAt = todoNow_(); todoSave_(L); }
    } else if (b.op === 'later') {   // 待辦：明天再提醒（到期日改明天）
      const L = boardTodo_(), it = L.filter(function (x) { return x.id === b.id; })[0];
      if (it && !it.done) { it.due = dateStr_(addDays_(today_(), 1)); it.urgent = false; todoSave_(L); }
    } else throw new Error('不支援的動作');
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {}
  return { ok: true };
}
function ntfySend_(title, msg, pri, tags, actions, site) {
  const bk = barkOf_(); if (bk) return barkSend_(bk, title, msg, pri, actions, site, tags);
  const t = ntfyTopic_(); if (!t) return false;
  const body = { topic: t, title: String(title).slice(0, 100), message: String(msg || '').slice(0, 3000), priority: pri || 3, tags: tags || [] };
  const u = webAppUrl_(); if (u) body.click = u.split('?')[0] + (site ? '' : '?lights=1&k=' + lightsKey_(false));
  actions = (actions || []).filter(Boolean).slice(0, 3); if (actions.length) body.actions = actions;
  let r = null, err = '';
  for (let i = 0; i < 2; i++) {   // 失敗再試一次
    const tk = PropertiesService.getScriptProperties().getProperty('NTFY_TOKEN') || '';   // ntfy 帳號金鑰：用帳號算額度，不跟別人共用 Google 的網路位址
    try { r = UrlFetchApp.fetch('https://ntfy.sh/', { method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true, headers: tk ? { Authorization: 'Bearer ' + tk } : {} }); } catch (e) { r = null; err = String(e && e.message || e); }
    if (r && r.getResponseCode() < 300) { NTFY_ERR_ = ''; return true; }
    if (r) err = r.getResponseCode() + ' ' + String(r.getContentText() || '').slice(0, 200);
    if (i === 0) Utilities.sleep(1500);
  }
  NTFY_ERR_ = err; console.error('ntfy 傳不出去：' + err);
  return false;
}
let NTFY_ERR_ = '';
/** Bark 沒有按鈕：有按鈕的通知，點下去打開一頁「按鈕頁」在網頁上按 */
// Bark 的分類（歷史消息裡分組）和鈴聲：照通知的種類
const BARK_KIND_ = {
  sos: ['🆘 臨時狀況', 'alarm'], rotating_light: ['🔴 紅燈', 'electronic'],
  clipboard: ['📋 料單', 'glass'], warning: ['📋 料單', 'glass'], information_source: ['📋 料單', 'glass'], inbox_tray: ['📦 新消息', 'newmail'],
  memo: ['📝 待辦', 'chime'], sunny: ['☀️ 摘要', 'minuet'], city_sunset: ['☀️ 摘要', 'minuet'], bar_chart: ['☀️ 摘要', 'minuet'],
  truck: ['🚚 進貨', 'telegraph'], robot: ['🚚 進貨', 'telegraph'], receipt: ['⏰ 提醒', 'calypso'], printer: ['⏰ 提醒', 'calypso'], alarm_clock: ['⏰ 提醒', 'calypso'],
  white_check_mark: ['⚙️ 系統', 'healthnotification']
};
function barkSend_(bk, title, msg, pri, actions, site, tags) {
  const u = (webAppUrl_() || '').split('?')[0];
  const acts = (actions || []).filter(Boolean), http = [], views = [];
  acts.forEach(function (a) {
    if (a.action === 'http') { try { const b = JSON.parse(a.body); http.push({ l: a.label, op: b.op, id: b.id }); } catch (e) {} }
    else if (a.action === 'view') views.push({ l: a.label, u: a.url });
  });
  let click = u ? u + (site ? '' : '?lights=1&k=' + lightsKey_(false)) : '';
  if (http.length && u) click = u + '?nact=1&k=' + encodeURIComponent(ntfyKey_()) + '&t=' + encodeURIComponent(String(title).slice(0, 60)) + '&a=' + encodeURIComponent(Utilities.base64EncodeWebSafe(Utilities.newBlob(JSON.stringify(http.concat(views))).getBytes()));
  else if (views.length) click = views[0].u;
  const kd = BARK_KIND_[(tags || [])[0]] || ['🔔 其他', ''];
  const now = new Date(), hm = Number(Utilities.formatDate(now, tz_(), 'H')) * 60 + Number(Utilities.formatDate(now, tz_(), 'm'));
  const night = (hm >= 1320 || hm < 390) && !(pri >= 5);   // 🌙 晚上 10 點～早上 6 點半：除了臨時狀況，都安靜送到（不響鈴）
  const body = { device_key: bk.key, title: String(title).slice(0, 100), body: String(msg || '').slice(0, 3000), group: kd[0],
    level: night || pri <= 1 ? 'passive' : pri >= 4 ? 'timeSensitive' : 'active' };
  if (click) body.url = click;
  if (!night && kd[1]) body.sound = kd[1];
  if (pri >= 5) body.sound = 'alarm';
  let err = '';
  for (let i = 0; i < 2; i++) {
    try {
      const r = UrlFetchApp.fetch(bk.srv + '/push', { method: 'post', contentType: 'application/json; charset=utf-8', payload: JSON.stringify(body), muteHttpExceptions: true });
      if (r.getResponseCode() < 300) { NTFY_ERR_ = ''; return true; }
      err = r.getResponseCode() + ' ' + String(r.getContentText() || '').slice(0, 200);
    } catch (e) { err = String(e && e.message || e); }
    if (i === 0) Utilities.sleep(1500);
  }
  NTFY_ERR_ = err; console.error('Bark 傳不出去：' + err);
  return false;
}
/** 按鈕頁（?nact=1）：打開不會自己做事，要按按鈕才做 */
function ntfyActPage_(p) {
  let acts = [];
  try { acts = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(String(p.a || ''))).getDataAsString()) || []; } catch (e) {}
  const esc = function (x) { return String(x == null ? '' : x).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  const site = (webAppUrl_() || '').split('?')[0];
  const html = '<!doctype html><meta charset="utf-8"><style>body{font-family:-apple-system,"PingFang TC","Noto Sans TC",sans-serif;background:#f6f1e8;margin:0;padding:24px;color:#222}h1{font-size:22px;margin:0 0 18px}' +
    'button,a.b{display:block;width:100%;box-sizing:border-box;font-size:20px;padding:16px;margin:0 0 12px;border-radius:14px;border:0;background:#1f2937;color:#fff;text-align:center;text-decoration:none}' +
    'button.n{background:#b91c1c}a.b{background:#fff;color:#1f2937;border:1.5px solid #cbd5e1}#m{font-size:18px;margin:14px 0;min-height:24px}</style>' +
    '<h1>' + esc(p.t || '通知') + '</h1><div id="m"></div>' +
    acts.map(function (a, i) { return a.u ? '<a class="b" href="' + esc(a.u) + '" target="_blank" rel="noopener">' + esc(a.l) + '</a>' : '<button type="button" data-i="' + i + '"' + (a.op === 'nok' ? ' class="n"' : '') + '>' + esc(a.l) + '</button>'; }).join('') +
    (site ? '<a class="b" href="' + esc(site) + '" target="_blank" rel="noopener">🛒 打開訂貨網</a>' : '') +
    '<script>var A=' + JSON.stringify(acts).replace(/</g, '\\u003c') + ',K=' + JSON.stringify(String(p.k || '')) + ';' +
    'document.addEventListener("click",function(e){var b=e.target.closest("button[data-i]");if(!b)return;var a=A[b.dataset.i],op=a.op;' +
    'if(op==="nok"){if(!confirm("確定要取消這張料單嗎？取消後會用 LINE 通知老師。"))return;op="nokY";}' +
    'var m=document.getElementById("m");m.textContent="處理中…";[].forEach.call(document.querySelectorAll("button"),function(x){x.disabled=true});' +
    'google.script.run.withSuccessHandler(function(r){m.textContent="✅ "+(r||"好了");}).withFailureHandler(function(er){m.textContent="❌ "+(er&&er.message||er);[].forEach.call(document.querySelectorAll("button"),function(x){x.disabled=false});}).ntfyActWeb(K,op,a.id);});<\/script>';
  return HtmlService.createHtmlOutput(html).setTitle('🔔 通知').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
/** 按鈕頁按下去（用 NTFY_KEY 驗證，不用登入） */
function ntfyActWeb(k, op, id) {
  const r = ntfyAct_({ k: k, op: op, id: id });
  return r.msg || ({ ok: '審核通過了', nokY: '料單取消了，已通知老師', todo: '待辦打勾了', later: '明天再提醒', ded: '記下來了，扣貨單印好了', sos: '紅燈熄了' }[op] || '好了');
}
function ntfyTrigger_(on) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'ntfyTick') ScriptApp.deleteTrigger(t); });
  if (on) ScriptApp.newTrigger('ntfyTick').timeBased().everyMinutes(10).create();
}
/** 管理者：手機提醒設定。op＝get／new（產生新頻道）／off（關掉）／cfg（v＝{red, am}）／test */
function adminNtfy(token, op, v) {
  auth_(token, true);
  const props = PropertiesService.getScriptProperties();
  if (op === 'new') { props.setProperty('NTFY_TOPIC', 'skf-' + Utilities.getUuid().replace(/-/g, '').slice(0, 20)); props.deleteProperty('NTFY_SENT'); ntfyTrigger_(true); }
  else if (op === 'off') { props.deleteProperty('NTFY_TOPIC'); props.deleteProperty('BARK_URL'); ntfyTrigger_(false); }
  else if (op === 'cfg') { v = v || {}; const o = {}; NTFY_OPTS_.forEach(function (k) { o[k] = v[k] !== false; }); o.arrT = /^\d{1,2}:\d{2}$/.test(String(v.arrT || '')) ? String(v.arrT) : (ntfyCfg_().arrT || '09:00'); props.setProperty('NTFY_CFG', JSON.stringify(o)); }
  else if (op === 'bark') {
    const raw = String(v || '').trim(), m = raw.match(/https:\/\/[^\/\s'"]+\/[A-Za-z0-9]{10,}/);   // Bark 的「複製」會連 curl 指令一起複製：挑出網址就好
    if (!raw) props.deleteProperty('BARK_URL');
    else if (!m) throw new Error('網址不對：要有 Bark 裡「https://api.day.app/」開頭的那串。');
    else { props.setProperty('BARK_URL', m[0]); ntfyTrigger_(true); }
  }
  else if (op === 'tok') {
    const k = String(v || '').trim();
    if (!k) props.deleteProperty('NTFY_TOKEN');
    else if (!/^tk_[A-Za-z0-9]{20,}$/.test(k)) throw new Error('金鑰不對：要是「tk_」開頭的一串英文數字。');
    else props.setProperty('NTFY_TOKEN', k);
  }
  else if (op === 'test') {
    if (!pushOn_()) throw new Error('傳不出去：請先設定 Bark 或 ntfy。');
    if (!ntfySend_('✅ 測試成功', '收到這則就設定好了！之後系統亮紅燈、平日早上的摘要都會傳到這裡。', 3, ['white_check_mark'])) throw new Error('ntfy 那邊沒有收下（' + (NTFY_ERR_ || '沒有回應') + '）。請截圖給我。');
  }
  const c = ntfyCfg_(), t = ntfyTopic_();
  if (pushOn_() && !ScriptApp.getProjectTriggers().some(function (x) { return x.getHandlerFunction() === 'ntfyTick'; })) ntfyTrigger_(true);
  const out = { topic: t, arrT: c.arrT || '09:00', hasTok: !!props.getProperty('NTFY_TOKEN'), bark: !!barkOf_() }; NTFY_OPTS_.forEach(function (k) { out[k] = c[k] !== false; });
  return out;
}
const NTFY_OPTS_ = ['red', 'am', 'todo', 'news', 'rcv', 'fri', 'pm', 'arr', 'ded', 'dl1', 'wk', 'sub', 'chg', 'lmsg', 'rprob', 'act', 'wkp', 'nos', 'price', 'err', 'slip'];
/** 每 10 分鐘：新的紅燈傳一次（同一件事一天一次；平日 6:30～22:00）；平日 7:30 後傳一則早上摘要 */
function ntfyTick() {
  if (!pushOn_()) return;
  const cfg = ntfyCfg_(), now = new Date(), td = today_(now), tds = dateStr_(td), wd = td.getDay();
  const hm = Number(Utilities.formatDate(now, tz_(), 'H')) * 60 + Number(Utilities.formatDate(now, tz_(), 'm'));
  try { actWatch_(cfg); } catch (e) { console.error('今日動態：' + e.message); }   // 驗收、價格、程式出錯：週末也看
  if (wd === 0 || wd === 6) return;
  const props = PropertiesService.getScriptProperties();
  let sent = {}; try { sent = JSON.parse(props.getProperty('NTFY_SENT') || '{}') || {}; } catch (e) {}
  if (sent.d !== tds) sent = { d: tds, k: [], am: false };
  const st = alertStatus_(true), it = (st.items || []).filter(function (x) { return !x.soft; });
  const one = function (x) { return x.tv ? x.tv : (x.icon || '') + ' ' + (x.pad || x.text); };
  const key = function (x) { return x.k + '|' + one(x).slice(0, 50); };
  const R = it.filter(function (x) { return x.lv === 'r'; }), Y = it.filter(function (x) { return x.lv === 'y'; });
  let changed = false;
  const day = hm >= 390 && hm < 1320;   // 6:30～22:00 才傳（臨時狀況不在這裡，隨時傳）
  const once = function (k) { if (sent.k.indexOf(k) >= 0) return false; sent.k.push(k); changed = true; return true; };
  if (cfg.am !== false && !sent.am && hm >= 450 && hm < 720) {
    const msg = R.length || Y.length ? (R.length ? '🔴 要馬上處理：\n' + R.map(one).join('\n') : '') + (R.length && Y.length ? '\n\n' : '') + (Y.length ? '🟡 提醒一下：\n' + Y.map(one).join('\n') : '') : '目前沒有要處理的事 ✅';
    if (ntfySend_('☀️ 早安：🔴 ' + R.length + ' 件、🟡 ' + Y.length + ' 件', msg, R.length ? 4 : 2, ['sunny'])) { sent.am = true; R.forEach(function (x) { sent.k.push(key(x)); }); changed = true; }
  }
  // 🔴 新的紅燈（待辦另外一件一則，附「做完了」按鈕）
  if (cfg.red !== false && day) {
    const nw = R.filter(function (x) { return x.k !== 'sos' && x.k !== 'todo' && sent.k.indexOf(key(x)) < 0; });
    if (nw.length && ntfySend_('🔴 有 ' + nw.length + ' 件要處理', nw.map(one).join('\n'), 4, ['rotating_light'])) { nw.forEach(function (x) { sent.k.push(key(x)); }); changed = true; }
  }
  // 📝 自己的待辦：急件、過期、今天到期；下午 4 點後提醒明天到期的（一件一則，可以直接按「做完了」）
  if (cfg.todo !== false && day) {
    const ow0 = todoOwners_()[0] || '', tmr = dateStr_(addDays_(td, 1)), md = function (d) { return d.slice(5).replace('-', '/'); };
    let n = 0;
    boardTodo_().filter(function (x) { return !x.done && (!ow0 || !x.who || x.who === ow0); }).forEach(function (x) {
      const w = x.urgent ? ['🔴 待辦急件', 4] : x.due && x.due < tds ? ['⏰ 待辦過期了（' + md(x.due) + '）', 4] : x.due === tds ? ['📅 待辦今天到期', 3] : x.due === tmr && hm >= 960 ? ['⏰ 待辦明天到期', 3] : null;
      if (!w || n >= 5 || !once('td|' + x.id + '|' + w[0])) return;
      n++; ntfySend_(w[0], x.text, w[1], ['memo'], [ntfyBtn_('✓ 做完了', 'todo', x.id), ntfyBtn_('⏰ 明天再提醒', 'later', x.id)]);
    });
  }
  // 📦 新的申請、💌 新的留言：數字變多就通知
  if (cfg.news !== false && day) {
    let cnt = {}; try { cnt = JSON.parse(props.getProperty('NTFY_CNT') || '{}') || {}; } catch (e) {}
    const now2 = {}; ['approve', 'newitem', 'wish'].forEach(function (k) { now2[k] = 0; });
    it.forEach(function (x) { if (x.k in now2) { const m = one(x).match(/(\d+)/); now2[x.k] = Math.max(now2[x.k], m ? Number(m[1]) : 1); } });
    const up = it.filter(function (x) { return (x.k in now2) && cnt[x.k] !== undefined && now2[x.k] > cnt[x.k]; });
    if (up.length) ntfySend_('📦 有新的事', up.map(one).join('\n'), 3, ['inbox_tray']);
    if (JSON.stringify(cnt) !== JSON.stringify(now2)) props.setProperty('NTFY_CNT', JSON.stringify(now2));
  }
  // 💰 銷貨單：下午 3 點提醒明天到期的；星期五下午 3 點傳這週整理好了沒（可以直接交給核銷）
  if (cfg.slip !== false && day && hm >= 900 && hm < 1260) {
    try {
      const L = slipLate_(now), lab = function (a) { return a.map(function (x) { return x.label; }).filter(function (v, i, A) { return A.indexOf(v) === i; }).join('、'); };
      if (L.soon.length && once('slipsoon')) ntfySend_('💰 明天要整理好的銷貨單 ' + L.soon.length + ' 張', lab(L.soon) + '\n（驗收後 3 天內，不含六日）', 3, ['receipt']);
      if (wd === 5 && once('slipwk')) {
        const mon = dateStr_(addDays_(td, -4)), wk = L.all.filter(function (x) { return dateStr_(x.at) >= mon; });
        ntfySend_(wk.length ? '💰 這週還差 ' + wk.length + ' 張銷貨單' : '💰 這週的銷貨單都整理好了 ✅', wk.length ? lab(wk) + (L.late.length ? '\n⚠️ 已經超過 3 天的：' + lab(L.late) : '') : '可以交給做核銷的同事了。' + (L.all.length ? '\n（之前還有 ' + L.all.length + ' 張沒整理：' + lab(L.all) + '）' : ''), 2, ['receipt']);
      }
    } catch (e) { console.error('銷貨單提醒：' + e.message); }
  }
  if (cfg.fri !== false) {
    // 🖨️ 星期五早上 9 點：料單還沒印完的倒數
    if (wd === 5 && hm >= 540 && hm < 720 && once('fri|print')) { const P = it.filter(function (x) { return x.k === 'print'; }); if (P.length) ntfySend_('🖨️ 料單中午 12 點前要印完', P.map(one).join('\n'), 4, ['printer']); }
    // ⏰ 截止當天中午：還有幾堂沒訂
    if (hm >= 720 && hm < 1080) { const D = it.filter(function (x) { return x.k === 'dl' && /今天/.test(one(x)); }); if (D.length && once('dl|noon')) ntfySend_('⏰ 今天截止', D.map(one).join('\n'), 3, ['alarm_clock']); }
  }
  // 🌇 下午 4 點收工摘要：今天還沒做完的、明天到期的待辦
  if (cfg.pm !== false && hm >= 960 && hm < 1140 && once('pm')) {
    const tmr = dateStr_(addDays_(td, 1)), ow0 = todoOwners_()[0] || '';
    const T = boardTodo_().filter(function (x) { return !x.done && x.due === tmr && (!ow0 || !x.who || x.who === ow0); });
    const parts = [];
    if (R.length) parts.push('🔴 還沒處理：\n' + R.map(one).join('\n'));
    if (Y.length) parts.push('🟡 還沒做完：\n' + Y.map(one).join('\n'));
    if (T.length) parts.push('📅 明天到期的待辦：\n' + T.map(function (x) { return '・' + x.text; }).join('\n'));
    if (cfg.act !== false) try { parts.push(actTodayText_(td)); } catch (e) {}
    ntfySend_('🌇 收工前看一下：🔴 ' + R.length + ' 件、🟡 ' + Y.length + ' 件', parts.join('\n\n') || '今天的事都做完了，辛苦了 👏', R.length ? 4 : 2, ['city_sunset']);
  }
  // 🚚 到貨提醒：貨通常幾點到（系統設定填），過了 1 小時還有沒驗收的就提醒一次
  if (cfg.arr !== false) {
    const a = String(cfg.arrT || '09:00').split(':'), at = Number(a[0]) * 60 + Number(a[1] || 0) + 60;
    if (hm >= at && hm < at + 240 && sent.k.indexOf('arr') < 0) {
      const miss = todayTasks_().deliveries.filter(function (x) { return !x.checked; }).map(function (x) { return '・' + x.vendor + (x.group ? '（' + x.group + '）' : ''); });
      const ru = props.getProperty('RECEIVE_URL') || '';
      if (once('arr') && miss.length) ntfySend_('🚚 今天的貨還有 ' + miss.length + ' 家沒驗收', miss.join('\n') + '\n\n到了的話記得到驗收網點貨。', 3, ['truck'], ru ? [{ action: 'view', label: '📦 打開驗收網', url: ru, clear: true }] : []);
    }
  }
  // 🧾 扣貨單：截止後要印下週的扣貨單給學生，一出現就提醒一次（一週一次）
  if (cfg.ded !== false && day) {
    const D = it.filter(function (x) { return x.k === 'deduct'; }), mon = dateStr_(addDays_(td, -((wd + 6) % 7)));
    if (D.length && once('ded|' + mon)) ntfySend_('🧾 記得印扣貨單給學生', D.map(one).join('\n') + '\n\n廠商訂貨單 → ① 扣貨單 → 列印\n印好了按「✓ 印好了」，燈就會熄。', 4, ['receipt'], [ntfyBtn_('✓ 印好了', 'ded', '')]);
  }
  // ⏰ 截止前一天中午：還有幾堂沒訂
  if (cfg.dl1 !== false && hm >= 720 && hm < 1080) {
    const D = it.filter(function (x) { return x.k === 'dl' && /明天/.test(one(x)); });
    if (D.length && once('dl|tmr')) { let ns = ''; if (cfg.nos !== false) try { ns = actNotSentText_(now); } catch (e) {} ntfySend_('⏰ 明天截止', D.map(one).join('\n') + (ns ? '\n\n' + ns : '') + '\n\n可以先在 LINE 群組提醒老師。', 3, ['alarm_clock']); }
  }
  // 📅 星期一早上 7:30：這週的預告
  if (cfg.wkp !== false && wd === 1 && hm >= 450 && hm < 720 && once('wkp')) {
    try { const w = actWeekPreview_(td); ntfySend_('📅 這週的預告（' + w.range + '）', w.text, 2, ['bar_chart']); } catch (e) {}
  }
  // 📊 星期五下午 4 點半：這週的週報
  if (cfg.wk !== false && wd === 5 && hm >= 990 && hm < 1260 && once('wk')) {
    try { const w = ntfyWeek_(td); ntfySend_('📊 這週的週報（' + w.range + '）', w.text, 2, ['bar_chart']); } catch (e) {}
  }
  if (changed) { sent.k = sent.k.slice(-80); props.setProperty('NTFY_SENT', JSON.stringify(sent)); }
}
/** 📋 老師剛送出料單：手機馬上響，通知上可以直接按「✓ 審核通過」。Bark 是傳到管理者自己的手機，會寫老師名字（管理者 12/29 要的）；ntfy 是公開頻道，不寫 */
function ntfyNewOrder_(o, res, account) {
  if (!pushOn_() || ntfyCfg_().sub === false) return;
  const d = o.useDate, md = (d.getMonth() + 1) + '/' + d.getDate() + '（' + '日一二三四五六'.charAt(d.getDay()) + '）';
  const who = barkOf_() && String(account || '').trim();
  const msg = (who ? '👤 ' + who + '\n' : '') + md + ' ' + (o.className ? o.className + ' 班　' : '') + (o.project || '') + '\n食材 ' + res.count + ' 樣' + (res.tools ? '、器具 ' + res.tools + ' 樣' : '') +
    (res.pending ? '\n⚠️ 有 ' + res.pending + ' 樣新食材，要先到網站審核新食材' : '');
  const late = d < earliestClassDate_(new Date());   // 臨時開放的：貨可能已經叫了
  ntfySend_(late ? '🔓 臨時開放的料單送來了' : '📋 新料單送來了', msg + (late ? '\n⏰ 已過截止：那週如果已經叫貨，記得跟廠商追加' : ''), 3, ['clipboard'], res.pending ? [] : [ntfyBtn_('✓ 審核通過', 'ok', res.orderNo), ntfyBtn_('✗ 取消', 'nok', res.orderNo)], true);
}
// =====================================================================
// 🔎 問題總整理（管理者）：要處理的事全部列在一頁，不用自己一頁一頁找
//   調課申請、材料有問題的料單、叫貨後又改過的、下週和下下週還沒訂的課
//   每一行有自己的編號（內容變了編號就變，會再跳出來）；處理好了、問過老師記在指令碼屬性 PROB_MARK：{ 編號: 'd1226'（好了）｜'a1226'（問了） }
// =====================================================================
const PROB_KEY_ = 'PROB_MARK';
function probMarks_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PROB_KEY_) || '{}') || {}; } catch (e) { return {}; } }
function probId_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s), Utilities.Charset.UTF_8).slice(0, 4).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
/** kind：d 處理好了、a 問過老師了、空白＝放回來 */
function probMark_(ids, kind) {
  ids = (Array.isArray(ids) ? ids : []).map(String).filter(function (x) { return /^[0-9a-f]{8}$/.test(x); }).slice(0, 100);
  if (!ids.length) return;
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const m = probMarks_(), md = Utilities.formatDate(new Date(), tz_(), 'MMdd');
    ids.forEach(function (x) { delete m[x]; if (kind) m[x] = kind + md; });   // 刪掉再放＝排到最後面（最新）
    const k = Object.keys(m), out = {};
    // 指令碼屬性一格最多 9KB：只留最新的 380 筆（純數字的編號物件會排前面，照日期排最保險）
    const age = function (v) { const n = Number(md.slice(0, 2)) * 31 + Number(md.slice(2)) - Number(v.slice(1, 3)) * 31 - Number(v.slice(3)); return n < 0 ? n + 12 * 31 : n; };
    k.sort(function (a, b) { return age(m[a]) - age(m[b]); }).slice(0, 380).forEach(function (x) { if (age(m[x]) < 45) out[x] = m[x]; });
    PropertiesService.getScriptProperties().setProperty(PROB_KEY_, JSON.stringify(out));
  } finally { lock.releaseLock(); }
}
function adminGetProblems(token) { auth_(token, true); return problems_(); }
function problems_() {
  const now = new Date(), td = today_(now), tds = dateStr_(td), marks = probMarks_(), groups = [], bad = [];
  const orders = ordersBetween_(td, addDays_(td, 75)), live = orders.filter(function (o) { return o.status !== '已取消' && !o.archived; });
  const whoOf = function (o) { return o.onBehalfOf || o.teacher; };
  const lab = function (o) { return shortDateTw_(parseDate_(o.useDate)) + ' ' + sessionOf_(o.classTime) + ' ' + (o.className || '') + '「' + (o.project || '沒有實作項目') + '」'; };
  const grp = function (k, icon, title, hint, what, fn) {
    const g = { k: k, icon: icon, title: title, hint: hint, items: [] };
    try { g.items = fn(); } catch (e) { bad.push(what + '：' + (e && e.message || e)); }
    g.items.forEach(function (x) { x.lines.forEach(function (l) { l.st = marks[l.id] || ''; }); });
    groups.push(g);
  };
  // 1. 🔁 調課申請
  grp('resch', '🔁', '老師申請調課', '同意後系統自己改好料單，並用 LINE 告訴老師結果', '調課申請', function () {
    return reschList_().filter(function (x) { return !x.done; }).map(function (x) {
      const o = orders.filter(function (y) { return y.orderNo === x.no; })[0] || orderOf_(x.no), d = parseDate_(x.d);
      return { who: x.by, title: o ? lab(o) : x.no, no: x.no, date: o ? o.useDate : '', req: x.id,
        lines: [{ id: probId_('rs|' + x.id), t: '改到 ' + shortDateTw_(d) + ' ' + x.s + (o ? reschWeekWarn_(o, d).replace(/\n/g, ' ') : '') }] };
    });
  });
  // 2. 🥬 材料有問題：待處理的照自動審核的規則檢查；其他狀態只列標了異常、還沒解決的
  grp('mat', '🥬', '料單的材料要確認', '數量、單位怪怪的，新食材，重複訂，或標了異常還沒解決', '材料檢查', function () {
    const flags = flagsFor_(live.map(function (o) { return o.orderNo; })), seen = {};
    live.forEach(function (o) { const k = dupKey_(o); seen[k] = (seen[k] || 0) + 1; });
    const stats = qtyStats_(), out = [];
    live.forEach(function (o) {
      const L = [], add = function (t) { L.push({ id: probId_(o.orderNo + '|' + t), t: t }); };
      const fo = flags.orders[o.orderNo], fi = flags.items[o.orderNo] || {};
      if (fo) add('🚩 標了異常：' + fo.note);
      Object.keys(fi).forEach(function (n) { add('🚩 ' + n + ' 標了異常：' + fi[n].note); });
      if (o.status === '待處理') {
        const act = o.items.filter(function (i) { return i.status !== '已取消'; });
        orderWhy_(o, flags, seen, stats).forEach(function (w) {
          if (w.k === 'flag') return;
          if (w.k === 'qty') qtyWarnings_(act, o.groups, stats).forEach(function (q) { add(q.text); });
          else if (w.k === 'new') add('新食材還沒審核：' + act.filter(function (i) { return i.id === PENDING_ID; }).map(function (i) { return i.name; }).join('、'));
          else add(w.t);
        });
      }
      if (L.length) out.push({ who: whoOf(o), title: lab(o), no: o.orderNo, date: o.useDate, status: o.status, lines: L });
    });
    return out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  });
  // 3. 📦 確定叫貨後又改過的：照廠商、那一週整理，附一段可以貼給廠商的文字
  grp('chg', '📦', '叫貨後又增加或減少', '要通知廠商。到「② 訂貨單」改好再按一次「確定叫貨」，就會自己消失', '叫貨後變動', function () { return purchaseChanges_(live, tds); });
  // 4. 📅 下週、下下週課表有課、還沒訂的
  grp('noorder', '📅', '下週、下下週還沒訂貨', '一位老師一格', '還沒訂的課', function () {
    const mon = addDays_(td, 7 - ((td.getDay() + 6) % 7)), first = dateStr_(earliestClassDate_(now)), by = {};
    [0, 7].forEach(function (n) {
      lessonsWithStatus_(addDays_(mon, n), addDays_(mon, n + 4), null).forEach(function (x) {
        if (x.status !== 'todo') return;
        const a = by[x.teacher] = by[x.teacher] || { who: x.teacher, title: '', lines: [], date: x.date };
        a.lines.push({ id: probId_('no|' + x.teacher + '|' + x.date + '|' + x.session + '|' + x.course), late: x.date < first ? 1 : 0,
          t: shortDateTw_(parseDate_(x.date)) + ' ' + x.session + ' ' + x.course + (x.className ? ' ' + x.className : '') });
      });
    });
    return Object.keys(by).map(function (k) { return by[k]; }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.who.localeCompare(b.who, 'zh-Hant'); });
  });
  return { at: Utilities.formatDate(now, tz_(), 'M/d HH:mm'), groups: groups, bad: bad, deadline: nextDeadline_(now).label };
}
/** 確定叫貨後，料單又新增、改數量、取消的食材。只比同一家廠商、同一週、同一個送貨組別已經按過「確定叫貨」的 */
function purchaseChanges_(live, tds) {
  if (!ss_().getSheetByName(SHEET.purchase)) return [];
  const monOf = function (ds) { const d = parseDate_(ds); return dateStr_(addDays_(d, -((d.getDay() + 6) % 7))); };
  const r2 = function (n) { return Math.round(n * 100) / 100; };
  const batch = {}, have = {}, reschd = {}, out = {};
  readTable_(SHEET.purchase, ['送貨日期', '廠商', '食材名稱', '叫貨量']).rows.forEach(function (x) {
    const d = purchaseDate_(x['送貨日期']);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || d < tds || String(x['狀態'] || '').trim() === '草稿') return;
    const v = String(x['廠商'] || '').trim(), g = String(x['送貨組別'] || '').trim();
    batch[monOf(d) + '|' + v + '|' + g] = 1;
    const no = String(x['訂單編號'] || '').trim(), kind = String(x['類型'] || '訂單').trim() || '訂單';
    if (kind !== '訂單' || !no || x['需求量'] === '') return;
    have[[no, String(x['食材名稱']).trim(), String(x['需求單位'] || '').trim(), g].join('|')] = { d: d, v: v, g: g, no: no, n: String(x['食材名稱']).trim(), need: Number(x['需求量']) || 0, u: String(x['需求單位'] || '').trim(),
      q: Number(x['叫貨量']) || 0, qu: String(x['叫貨單位'] || '').trim(), c: String(x['上課班級'] || '').trim() };
  });
  const need = {};
  live.forEach(function (o) {
    o.items.forEach(function (it) {
      if (String(it.note || '').indexOf('調課：貨') >= 0) reschd[o.orderNo] = 1;   // 已經叫貨才調課的：貨照原本日期送，不算取消
      if (it.id === TOOL_ID || it.status === '已取消' || it.noOrder) return;
      const k = [o.orderNo, String(it.name).trim(), String(it.unit).trim(), String(it.group || '').trim()].join('|');
      const a = need[k] = need[k] || { d: o.useDate, v: String(it.vendor).trim(), g: String(it.group || '').trim(), no: o.orderNo, n: String(it.name).trim(), need: 0, u: String(it.unit).trim(), c: o.className };
      a.need = r2(a.need + it.qty);
    });
  });
  const put = function (x, w, t, say) {
    const wk = monOf(x.d), k = wk + '|' + x.v, a = out[k] = out[k] || { vendor: x.v, title: x.v, wk: wk, date: wk, lines: [] };
    const cls = x.c ? '（' + x.c + '）' : '';
    a.lines.push({ id: probId_('ch|' + x.no + '|' + x.n + '|' + x.d + '|' + t), t: w + ' ' + shortDateTw_(parseDate_(x.d)) + ' ' + x.n + '：' + t + cls, say: shortDateTw_(parseDate_(x.d)) + ' ' + say + cls, no: x.no });
  };
  Object.keys(need).forEach(function (k) {
    const a = need[k], h = have[k];
    if (h) {
      if (r2(h.need) !== a.need) put(a, a.need > h.need ? '🔺' : '🔻', r2(h.need) + a.u + ' → ' + a.need + a.u, a.n + ' ' + r2(h.need) + a.u + ' 改成 ' + a.need + a.u);
      delete have[k];
    } else if (batch[monOf(a.d) + '|' + a.v + '|' + a.g]) put(a, '➕', '增加 ' + a.need + a.u, '增加 ' + a.n + ' ' + a.need + a.u);
  });
  Object.keys(have).forEach(function (k) { const h = have[k]; if (h.q > 0 && !reschd[h.no]) put(h, '➖', '不用了（叫了 ' + h.q + h.qu + '）', '取消 ' + h.n + ' ' + h.q + h.qu); });
  return Object.keys(out).sort().map(function (k) { const a = out[k]; a.to = dateStr_(addDays_(parseDate_(a.wk), 4)); return a; });
}
/** 記下來：kind＝d 處理好了、a 問過老師了、空白＝放回來。問老師是管理者自己傳（複製或用自己的 LINE），不用官方帳號，不算則數 */
function adminProbMark(token, ids, kind) { auth_(token, true); probMark_(ids, kind === 'd' || kind === 'a' ? kind : ''); return true; }
/** 調課申請：同意／不同意（跟手機通知上的按鈕一樣） */
function adminProbResch(token, id, ok) {
  const me = auth_(token, true);
  return { msg: ok ? reschApply_(String(id || ''), me) : reschReject_(String(id || ''), me) };
}

// =====================================================================
// 🔁 調課申請：老師在 LINE 打「調課」→ 選料單 → 選新日期、節次 → 管理者 Bark 按「✓ 同意」系統自己改好
//   已經叫貨的料單：貨照原本日期送、放冰箱，料單的食材改成「有貨」（新的那週不會再叫一次）
// =====================================================================
const RESCH_KEY_ = 'RESCH_REQ';
function reschList_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(RESCH_KEY_) || '[]') || []; } catch (e) { return []; } }
function reschSave_(L) { PropertiesService.getScriptProperties().setProperty(RESCH_KEY_, JSON.stringify(L.slice(-30))); }
function reschMine_(o, account) { return !!o && (o.teacher === account || o.onBehalfOf === account); }
/** 最近 14 天申請的結果（老師打「調課」時一起回，回覆不算則數） */
function reschResults_(acc) {
  const since = fmtDateTime_(addDays_(today_(), -14));
  const L = reschList_().filter(function (x) { return x.by === acc && x.at >= since; });
  return L.length ? '📨 你之前的申請：\n' + L.slice(-5).map(function (x) {
    const o = orderOf_(x.no);
    return (!x.done ? '⏳ 還在等管理者同意' : /^同意/.test(x.done) ? '✅ 已同意' : /^不同意/.test(x.done) ? '❌ 沒有同意，請找管理者討論' : '➖ ' + x.done) + '：' + ((o && o.project) || x.no) + ' → ' + shortDateTw_(parseDate_(x.d)) + ' ' + x.s;
  }).join('\n') : '';
}
/** LINE「調課」：列出自己今天以後的料單 */
function lxResch_(t, userId) {
  if (!/^(?:🔁\s*)?(調課|調課申請|改上課日期|換上課日期|改日期|換日期)$/.test(t)) return null;
  const acc = lineAccountOf_(userId);
  if (!acc) return [lxText_('還沒綁定 LINE，請先到訂貨網「我的課」按「綁定 LINE」。')];
  const td = dateStr_(today_());
  const rows = readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.filter(function (r) {
    const d = toDate_(r['使用日期']);
    return d && dateStr_(d) >= td && (String(r['操作老師']).trim() === acc || String(r['代訂對象老師'] || '').trim() === acc);
  });
  const orders = groupOrders_(rows, acc).filter(function (o) { return o.status !== '已取消'; })
    .sort(function (a, b) { return String(a.useDate).localeCompare(String(b.useDate)); });
  let past = ''; try { past = reschResults_(acc); } catch (e) {}
  if (past) past += '\n\n';
  if (!orders.length) return [lxText_(past + '今天以後沒有你的料單。要調的課還沒訂料的話，直接到訂貨網訂新的日期就好。')];
  const bubbles = orders.slice(0, 10).map(function (o) {
    const food = o.items.filter(function (i) { return i.status !== '已取消' && i.id !== TOOL_ID; });
    return fxB_((o.project || '（沒有實作項目）'), shortDateTw_(parseDate_(o.useDate)) + ' ' + sessionOf_(o.classTime) + ' ' + (o.className || '') + '・' + food.length + ' 樣',
      [fxT_(o.status === '已叫貨' || o.status === '已到貨' ? '已經叫貨了：調課後貨照原本日期送，先放冰箱' : '還沒叫貨', { size: 'xs', color: FX_MUTED, wrap: true })],
      [{ type: 'button', style: 'primary', color: FX_BRAND, height: 'sm', action: { type: 'postback', label: '🔁 調這堂', data: 'rs=pick&no=' + encodeURIComponent(o.orderNo), displayText: '調課：' + shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.project || '') } }]);
  });
  return [lxText_(past + '要調哪一堂？按「🔁 調這堂」，再選新的日期和節次，送給管理者同意。'), fxFlexMsg_('調課', bubbles)];
}
/** LINE 調課的按鈕（rs=pick／date／ses／x） */
function lxReschPostback_(ev, userId, p) {
  const acc = lineAccountOf_(userId);
  if (!acc) { lineReply_(ev.replyToken, '還沒綁定 LINE，請先到訂貨網綁定。'); return; }
  if (p.rs === 'x') { lineReply_(ev.replyToken, '好，不調了。'); return; }
  const o = orderOf_(p.no);
  if (!reschMine_(o, acc)) { lineReply_(ev.replyToken, '找不到這張料單，或不是你的料單。'); return; }
  if (o.status === '已取消') { lineReply_(ev.replyToken, '這張料單已經取消了。'); return; }
  const td = dateStr_(today_());
  if (p.rs === 'pick') {
    lineReplyMsgs_(ev.replyToken, [{ type: 'text', text: '「' + (o.project || o.orderNo) + '」要改到哪一天？按下面「📅 選新的日期」。', quickReply: { items: [
      { type: 'action', action: { type: 'datetimepicker', label: '📅 選新的日期', data: 'rs=date&no=' + encodeURIComponent(o.orderNo), mode: 'date', initial: o.useDate >= td ? o.useDate : td, min: td } },
      { type: 'action', action: { type: 'postback', label: '❌ 不調了', data: 'rs=x', displayText: '不調了' } }] } }]);
    return;
  }
  if (p.rs === 'date') {
    const d = parseDate_(ev.postback && ev.postback.params && ev.postback.params.date || p.d);
    if (!d || dateStr_(d) < td) { lineReply_(ev.replyToken, '日期不對，請再打一次「調課」。'); return; }
    if (d.getDay() === 0 || d.getDay() === 6) { lineReply_(ev.replyToken, shortDateTw_(d) + ' 是假日，請再打一次「調課」選上課日。'); return; }
    const ds = dateStr_(d);
    lineReplyMsgs_(ev.replyToken, [lxText_(shortDateTw_(d) + ' 的哪一節？', SESSIONS.map(function (x) {
      return { label: x, data: 'rs=ses&no=' + encodeURIComponent(o.orderNo) + '&d=' + ds + '&s=' + encodeURIComponent(x), show: shortDateTw_(d) + ' ' + x };
    }).concat([{ label: '❌ 不調了', data: 'rs=x', show: '不調了' }]))]);
    return;
  }
  if (p.rs === 'ses') {
    const d = parseDate_(p.d);
    if (!d || dateStr_(d) < td || SESSIONS.indexOf(p.s) < 0) { lineReply_(ev.replyToken, '資料不對，請再打一次「調課」。'); return; }
    if (dateStr_(d) === o.useDate && p.s === sessionOf_(o.classTime)) { lineReply_(ev.replyToken, '跟原本一樣，不用調。'); return; }
    const L = reschList_().filter(function (x) { return !(x.no === o.orderNo && !x.done); });
    const req = { id: Utilities.getUuid().slice(0, 8), no: o.orderNo, d: dateStr_(d), s: p.s, by: acc, uid: userId, at: fmtDateTime_(new Date()) };
    L.push(req); reschSave_(L);
    const bought = o.status === '已叫貨' || o.status === '已到貨';
    const txt = shortDateTw_(parseDate_(o.useDate)) + ' ' + sessionOf_(o.classTime) + ' ' + (o.className ? o.className + ' 班　' : '') + (o.project || '') +
      '\n→ 改到 ' + shortDateTw_(d) + ' ' + p.s + (bought ? '\n📦 已經叫貨了：同意後貨照原本日期送，先放冰箱（新的那週不會再叫）' : '') + reschWeekWarn_(o, d);
    try { ntfySend_('🔁 老師申請調課', txt, 4, ['clipboard'], [ntfyBtn_('✓ 同意調課', 'rsok', req.id), ntfyBtn_('✗ 不同意', 'rsno', req.id)], true); } catch (e) { console.error(e.message); }
    actLog_('🔁', '老師申請調課：' + (o.project || '') + ' → ' + shortDateTw_(d) + ' ' + p.s, true);
    lineReply_(ev.replyToken, '📨 已經送給管理者：\n' + txt.replace(/\n⚠️.*$/s, '') + '\n\n管理者同意後，系統會自己改好，並用 LINE 告訴您。也可以再打一次「調課」看結果。');
  }
}
/** 新日期那週，這張料單的廠商已經叫過貨了 → 提醒要補叫（還沒叫貨的料單才需要） */
function reschWeekWarn_(o, d) {
  if (o.status === '已叫貨' || o.status === '已到貨') return '';
  try {
    const mon = addDays_(d, -((d.getDay() + 6) % 7)), ms = dateStr_(mon), fs = dateStr_(addDays_(mon, 6)), vs = {};
    o.items.forEach(function (i) { if (i.status !== '已取消' && i.id !== TOOL_ID && !i.noOrder && i.vendor) vs[String(i.vendor).trim()] = 1; });
    const done = {};
    readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) {
      const pd = purchaseDate_(x['送貨日期']), v = String(x['廠商'] || '').trim();
      if (pd >= ms && pd <= fs && vs[v] && String(x['狀態'] || '').trim() !== '草稿') done[v] = 1;
    });
    const k = Object.keys(done);
    return k.length ? '\n⚠️ 新的那週已經跟 ' + k.join('、') + ' 叫過貨了，同意後要記得補叫' : '';
  } catch (e) { return ''; }
}
/** 管理者按「✓ 同意調課」：改日期、節次、送貨組別；已叫貨的食材改成「有貨」 */
function reschApply_(id, admin) {
  const L = reschList_(), req = L.filter(function (x) { return x.id === id; })[0];
  if (!req) return '找不到這個申請（可能太舊了）。';
  if (req.done) return '這個申請已經處理過了（' + req.done + '）。';
  const d = parseDate_(req.d), no = req.no;
  let before, changes = [], bought = false;
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '狀態']);
    const rows = t.rows.filter(function (r) { return String(r['訂單編號']).trim() === no; });
    const active = rows.filter(function (r) { return String(r['狀態']).trim() !== '已取消'; });
    if (!active.length) { req.done = '料單已取消'; reschSave_(L); return '這張料單已經取消了，沒有改。'; }
    before = groupOrders_(rows, null)[0];
    bought = active.some(function (r) { const x = String(r['狀態']).trim(); return x === '已叫貨' || x === '已到貨'; });
    const r0 = rows[0], who = String(r0['代訂對象老師'] || '').trim() || String(r0['操作老師'] || '').trim();
    const Ls = lessonsBetween_(d, d, who).filter(function (x) { return x.session === req.s; });
    const set = { '使用日期': d, '星期': '星期' + WEEKDAY[d.getDay()], '上課時間': req.s };
    if (Ls.length === 1) { if (Ls[0].className) set['上課班級'] = clean_(Ls[0].className, 30); if (Ls[0].room) set['上課教室'] = clean_(Ls[0].room, 20); }
    const vg = readVendorGroups_(), oldMd = shortDateTw_(toDate_(r0['使用日期']));
    rows.forEach(function (r) {
      Object.keys(set).forEach(function (k) { if (t.cols[k] !== undefined) setCell_(t, r._row, k, set[k]); });
      if (t.cols['使用日期'] !== undefined) t.sheet.getRange(r._row, t.cols['使用日期']).setNumberFormat('yyyy-mm-dd');
      const food = String(r['食材ID']).trim() !== TOOL_ID;
      if (!food) return;
      if (bought) {   // 貨已經叫了：照原本日期送、放冰箱 → 改成「有貨」，新的那週不會再叫
        if (String(r['狀態']).trim() !== '已取消' && !isTrue_(r['不叫貨'])) {
          if (t.cols['不叫貨'] !== undefined) setCell_(t, r._row, '不叫貨', true);
          if (t.cols['備註'] !== undefined) setCell_(t, r._row, '備註', clean_((String(r['備註'] || '').trim() ? String(r['備註']).trim() + '；' : '') + '調課：貨 ' + oldMd + ' 送，放冰箱', 100));
        }
      } else if (t.cols['送貨組別'] !== undefined) setCell_(t, r._row, '送貨組別', deliveryGroup_(groupVendor_(String(r['廠商'] || '').trim()), d.getDay(), vg));
    });
    SpreadsheetApp.flush();
    try { dataBump_(); } catch (e) {}
    memoClear_();
    req.done = '同意 ' + fmtDateTime_(new Date()); reschSave_(L);
  } finally { lock.releaseLock(); }
  try { changes = diffOrders_(before, orderOf_(no)); if (bought) changes.push('貨照原本日期送，先放冰箱（食材改成「有貨」）'); logOrderEdit_(no, admin, changes, '老師用 LINE 申請調課'); } catch (e) { console.error(e.message); }
  try { actLog_('🔁', '調課好了：' + ((before && before.project) || no) + ' → ' + shortDateTw_(d) + ' ' + req.s, false); } catch (e) {}
  let told = ''; try { told = notifyTeacherOfEdit_(no, admin, changes.length ? changes : ['上課日期改到 ' + shortDateTw_(d) + ' ' + req.s], '調課申請同意了'); } catch (e) {}
  return '調課好了' + (bought ? '（貨照原本日期送，放冰箱）' : '') + (/^已用 LINE/.test(told) ? '，已用 LINE 通知老師' : '。LINE 沒有傳到，記得跟老師說一聲');
}
/** 管理者按「✗ 不同意」 */
function reschReject_(id, admin) {
  const L = reschList_(), req = L.filter(function (x) { return x.id === id; })[0];
  if (!req) return '找不到這個申請。';
  if (req.done) return '這個申請已經處理過了（' + req.done + '）。';
  req.done = '不同意 ' + fmtDateTime_(new Date()); reschSave_(L);
  const uid = lineUserOf_(req.by) || req.uid, q = lineQuota_();
  if (uid && !(q && q.limit && q.limit - q.used - 1 < LINE_RESERVE)) {
    const o = orderOf_(req.no);
    if (linePush_(uid, '【調課申請】' + req.by + ' 老師您好，「' + ((o && o.project) || req.no) + '」改到 ' + shortDateTw_(parseDate_(req.d)) + ' ' + req.s + ' 的申請，管理者沒有同意。請直接找管理者討論。')) return '已用 LINE 告訴老師沒有同意';
  }
  return '記下來了：不同意。LINE 沒有傳到，記得跟老師說一聲';
}
/** 驗收後過了幾個上班日（不含六日；驗收那天不算） */
function workDaysSince_(t, now) {
  let n = 0; const end = dateStr_(today_(now));
  for (let d = addDays_(today_(t), 1); dateStr_(d) <= end; d = addDays_(d, 1)) if (d.getDay() !== 0 && d.getDay() !== 6) n++;
  return n;
}
/** 💰 銷貨單還沒整理的（最近 30 天驗收的）：late＝超過 3 個上班日、today＝今天是第 3 天、soon＝明天到期、all＝全部還沒整理的 */
function slipLate_(now) {
  const out = { late: [], today: [], soon: [], all: [] };
  if (!ss_().getSheetByName('驗收紀錄')) return out;
  const has = {}, a = new Date(now.getTime() - 30 * 86400000);
  if (ss_().getSheetByName('銷貨單紀錄')) readTable_('銷貨單紀錄', ['驗收編號']).rows.forEach(function (r) {
    const amt = String(r['銷貨單金額'] == null ? '' : r['銷貨單金額']).trim() || String(r['銷貨單合計'] == null ? '' : r['銷貨單合計']).trim();
    const ns = String(r['沒有銷貨單'] == null ? '' : r['沒有銷貨單']).trim();   // 驗收網存的是「原因」文字（例如：颱風假、已送核銷），不是打勾
    if (amt || (ns && !/^(false|否|0)$/i.test(ns)) || String(r['銷貨單照片'] || '').trim()) has[String(r['驗收編號'] || '').trim()] = 1;
  });
  const seen = {};
  readTable_('驗收紀錄', ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號'] || '').trim(), t = errTime_(r['驗收時間']);
    if (!id || has[id] || seen[id] || !t || t < a) return;
    seen[id] = 1;
    const p = id.split('-'), label = p.length > 1 ? p[1] + (p[2] ? '（' + p.slice(2).join('-') + '）' : '') : (String(r['廠商'] || '').trim() || id);
    const n = workDaysSince_(t, now), x = { id: id, label: label, n: n, at: t };
    out.all.push(x);
    if (n > 3) out.late.push(x); else if (n === 3) out.today.push(x); else if (n === 2) out.soon.push(x);
  });
  return out;
}
/** 這週（星期一～五）的數字：料單幾張、叫貨幾次、驗收有問題的廠商 */
function ntfyWeek_(td) {
  const mon = addDays_(td, -((td.getDay() + 6) % 7)), fri = addDays_(mon, 4), ms = dateStr_(mon), fs = dateStr_(fri);
  const ord = {}, pur = {}, ven = {}, bad = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    const d = toDate_(r['使用日期']), no = String(r['訂單編號'] || '').trim();
    if (no && d && d >= mon && d <= fri && String(r['狀態'] || '').trim() !== '已取消') ord[no] = 1;
  });
  readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) {
    const d = purchaseDate_(x['送貨日期']), v = String(x['廠商'] || '').trim();
    if (!v || d < ms || d > fs || String(x['狀態'] || '').trim() === '草稿') return;
    pur[v + '|' + d + '|' + String(x['送貨組別'] || '').trim()] = 1; ven[v] = (ven[v] || 0) + 1;
  });
  if (ss_().getSheetByName('驗收紀錄')) {
    const end = addDays_(fri, 1);
    readTable_('驗收紀錄', ['驗收編號']).rows.forEach(function (r) {
      const n = Number(r['問題數']) || 0, t = errTime_(r['驗收時間']), v = String(r['廠商'] || '').trim();
      if (n > 0 && t && t >= mon && t < end && v) bad[v] = (bad[v] || 0) + n;
    });
  }
  const bv = Object.keys(bad).sort(function (a, b) { return bad[b] - bad[a]; });
  const lines = ['📋 料單：' + Object.keys(ord).length + ' 張', '🛒 叫貨：' + Object.keys(pur).length + ' 次（' + Object.keys(ven).length + ' 家廠商）',
    bv.length ? '📦 驗收有問題：\n' + bv.map(function (v) { return '・' + v + ' ' + bad[v] + ' 項'; }).join('\n') : '📦 驗收：這週都沒問題 👍'];
  return { range: shortDateTw_(mon) + '～' + shortDateTw_(fri), text: lines.join('\n') };
}
// ===== 📣 今日動態：老師做了什麼、驗收、價格、程式出錯 → 手機（Bark）＋平板警示燈「今日動態」那一列 =====
// 平板不寫老師名字、錯誤內容；手機通知也不寫老師名字
function actFeed_() {
  let f = {}; try { f = JSON.parse(PropertiesService.getScriptProperties().getProperty('ACT_FEED') || '{}') || {}; } catch (e) {}
  return f.d === dateStr_(today_()) ? f : { d: dateStr_(today_()), a: [] };
}
/** 記一筆今日動態（ic 圖示、x 平板上的短句、imp＝要留意的：1 小時內亮黃燈） */
function actLog_(ic, x, imp) {
  try {
    const lock = LockService.getScriptLock(); lock.waitLock(5000);
    try {
      const f = actFeed_();
      f.a.push({ t: Utilities.formatDate(new Date(), tz_(), 'HH:mm'), ms: Date.now(), ic: ic, x: String(x).slice(0, 60), imp: imp ? 1 : 0 });
      f.a = f.a.slice(-40);
      PropertiesService.getScriptProperties().setProperty('ACT_FEED', JSON.stringify(f));
    } finally { lock.releaseLock(); }
  } catch (e) { console.error('今日動態：' + e.message); }
}
function actMd_(v) { const d = v instanceof Date ? v : parseDate_(v); return d ? (d.getMonth() + 1) + '/' + d.getDate() + '（' + '日一二三四五六'.charAt(d.getDay()) + '）' : String(v || ''); }
/** ✏️ 老師自己改了料單、🗑️ 取消了料單（管理者自己改的不通知） */
function actOrderEdit_(o, kind, changes) {
  if (!o) return;
  const head = actMd_(o.useDate) + ' ' + (o.className ? o.className + ' 班 ' : '') + (o.project || '');
  actLog_(kind === 'cancel' ? '🗑️' : '✏️', head + (kind === 'cancel' ? ' 取消了' : ' 改了'), kind === 'cancel');
  if (!pushOn_() || ntfyCfg_().chg === false) return;
  if (kind === 'cancel') ntfySend_('🗑️ 老師取消了料單', head + '\n' + (changes || []).join('\n'), 3, ['clipboard'], [], true);
  else ntfySend_('✏️ 老師改了料單', head + '\n' + (changes || []).slice(0, 8).join('\n') + ((changes || []).length > 8 ? '\n…' : ''), 2, ['clipboard'], [], true);
}
/** 💬 老師用 LINE 傳一般訊息（不是指令）給官方帳號：轉到手機 */
function actLineMsg_(text, userId) {
  const acc = lineAccountOf_(userId);
  if (acc && isAdmin_(acc)) return false;
  const t = String(text || '').trim();
  if (!t) return false;
  actLog_('💬', '有人傳 LINE 訊息', true);
  if (pushOn_() && ntfyCfg_().lmsg !== false) ntfySend_('💬 ' + (acc ? '老師' : '有人') + '傳 LINE 訊息給官方帳號', t.slice(0, 300) + '\n\n（到 LINE 官方帳號的聊天室看是誰、回覆他）', 3, ['inbox_tray']);
  return true;
}
/** 每 10 分鐘（ntfyTick）：新的驗收、驗收問題、價格變貴、程式出錯 */
function actWatch_(cfg) {
  const props = PropertiesService.getScriptProperties();
  let w = {}; try { w = JSON.parse(props.getProperty('ACT_WATCH') || '{}') || {}; } catch (e) {}
  const first = !w.t, last = w.t || 0, now = Date.now();
  let chg = false;
  // 📦 驗收：剛驗收完的（有問題的馬上通知）
  try {
    if (ss_().getSheetByName('驗收紀錄')) {
      const probs = {};
      const nw = readTable_('驗收紀錄', ['驗收編號']).rows.filter(function (r) { const t = errTime_(r['驗收時間']); return t && t.getTime() > last && t.getTime() <= now; });
      if (nw.length && !first) {
        if (ss_().getSheetByName('驗收明細')) readTable_('驗收明細', ['驗收編號']).rows.forEach(function (r) {
          const id = String(r['驗收編號'] || '').trim(), st = String(r['狀態'] || '').trim();
          if (st && st !== '到齊' && st !== '停送') (probs[id] = probs[id] || []).push('・' + String(r['食材名稱'] || '') + (r['班級'] ? '（' + r['班級'] + '）' : '') + '：' + st + (r['應到'] !== '' && r['實到'] !== '' ? '（應到 ' + r['應到'] + '、實到 ' + gotText_(r['實到'], r['應到']) + '）' : ''));
        });
        nw.forEach(function (r) {
          const id = String(r['驗收編號'] || '').trim(), v = String(r['廠商'] || '').trim() + (r['送貨組別'] ? '（' + r['送貨組別'] + '）' : ''), n = Number(r['問題數']) || 0;
          actLog_(n ? '⚠️' : '📦', v + (n ? ' 驗收有 ' + n + ' 項問題' : ' 驗收完成'), n > 0);
          if (n && pushOn_() && cfg.rprob !== false) ntfySend_('⚠️ ' + v + ' 驗收有 ' + n + ' 項問題', (probs[id] || []).slice(0, 10).join('\n') || '到驗收網看是哪幾項。', 4, ['truck'], props.getProperty('RECEIVE_URL') ? [{ action: 'view', label: '📦 打開驗收網', url: props.getProperty('RECEIVE_URL'), clear: true }] : []);
        });
      }
    }
  } catch (e) { console.error('驗收動態：' + e.message); }
  // 💲 價格突然變貴：銷貨單新打的單價，比同一家、同一樣、同單位的上一次貴三成以上
  try {
    const sh = ss_().getSheetByName('銷貨單明細'), n = sh ? sh.getLastRow() : 0;
    if (sh && n > (w.slip || 0)) {
      if (!first && w.slip) {
        // 只跟同牌子、同規格的上一次比：22 公斤一袋跟 1 公斤一包、補差價送的小包、換牌子都不算漲跌
        const w0 = w.slip, rows = readTable_('銷貨單明細', ['廠商', '食材名稱']).rows, by = {}, up = [];
        rows.forEach(function (r) {
          const v = String(r['廠商']).trim(), it = String(r['食材名稱']).trim(), u = String(r['單位'] || '').trim(), p = Number(r['單價']) || 0; if (!(p > 0)) return;
          const w = UNIT_G_[u] || String(r['件數'] || '') !== '' ? 0 : (Number(r['每單位重量']) || 0) * (UNIT_G_[String(r['重量單位'] || '').trim()] || 0);
          const k = v + '|' + it + '|' + u, list = by[k] = by[k] || [];
          const kinds = list.filter(function (x) { return x.w > 0; }).map(function (x) { return x.w; }), b = brandOf_(r['銷貨單品名'], it);
          const many = kinds.length > 1 && Math.max.apply(null, kinds) > Math.min.apply(null, kinds) * 1.05;
          // 上一次：重量一樣的；其中一邊沒填重量時，買過不只一種規格就不比
          let q = null; for (let i = list.length - 1; i >= 0 && !q; i--) { const x = list[i]; if (x.b !== b) continue; if (w > 0 && x.w > 0 ? Math.abs(x.w - w) <= w * 0.05 : !many) q = x; }
          if (q && r._row > w0 && p >= q.p * 1.3) up.push({ v: v, it: it, u: u, a: q.p, b: p });
          list.push({ w: w, p: p, b: b });
        });
        const seen = {}, U = up.filter(function (x) { const k = x.v + x.it; if (seen[k]) return false; seen[k] = 1; return true; });
        U.forEach(function (x) { actLog_('💲', x.it + ' 變貴了 ' + Math.round((x.b / x.a - 1) * 100) + '%', true); });
        if (U.length && pushOn_() && cfg.price !== false) ntfySend_('💲 有 ' + U.length + ' 樣東西突然變貴', U.slice(0, 10).map(function (x) {
          return '・' + x.v + ' ' + x.it + '：' + x.a + ' → ' + x.b + ' 元' + (x.u ? '／' + x.u : '') + '（貴了 ' + Math.round((x.b / x.a - 1) * 100) + '%）';
        }).join('\n') + '\n\n可能是打錯，或廠商漲價，到驗收網的銷貨單看看。', 3, ['receipt']);
      }
      w.slip = n; chg = true;
    }
  } catch (e) { console.error('價格動態：' + e.message); }
  // 💥 程式出錯（系統錯誤，不是老師沒填完整那種）
  try {
    if (!first) {
      const E = recentSystemErrors_(new Date(last));
      if (E.length) {
        const fn = {}; E.forEach(function (x) { fn[x.fn || '（不明）'] = (fn[x.fn || '（不明）'] || 0) + 1; });
        actLog_('💥', '程式出錯 ' + E.length + ' 筆', true);
        if (pushOn_() && cfg.err !== false) ntfySend_('💥 程式出錯了 ' + E.length + ' 筆', Object.keys(fn).map(function (k) { return '・' + k + (fn[k] > 1 ? ' ×' + fn[k] : ''); }).join('\n') + '\n\n到訂貨網「系統設定」→ 錯誤紀錄看內容。', 3, ['white_check_mark']);
      }
    }
  } catch (e) { console.error('錯誤動態：' + e.message); }
  w.t = now; props.setProperty('ACT_WATCH', JSON.stringify(w));
}
/** 🌇 收工摘要裡的「今天老師做了什麼」：送單、改單、取消（寫班級、題目，不寫名字） */
function actTodayText_(td) {
  const end = addDays_(td, 1), sub = {}, can = {};
  readTable_(SHEET.orders, ['訂單編號', '送出時間']).rows.forEach(function (r) {
    const t = r['送出時間'] instanceof Date ? r['送出時間'] : errTime_(r['送出時間']), no = String(r['訂單編號'] || '').trim();
    if (!no || !t || t < td || t >= end || isAdmin_(String(r['操作老師'] || '').trim())) return;
    sub[no] = actMd_(toDate_(r['使用日期'])) + ' ' + (r['上課班級'] ? r['上課班級'] + ' 班 ' : '') + String(r['實作項目'] || '');
  });
  const f = actFeed_(), ed = f.a.filter(function (x) { return x.ic === '✏️'; }), cn = f.a.filter(function (x) { return x.ic === '🗑️'; });
  const L = [];
  const nos = Object.keys(sub);
  L.push('📋 送單 ' + nos.length + ' 張' + (nos.length ? '：\n' + nos.slice(0, 10).map(function (k) { return '・' + sub[k]; }).join('\n') + (nos.length > 10 ? '\n…' : '') : ''));
  if (ed.length) L.push('✏️ 改單 ' + ed.length + ' 次：\n' + ed.slice(-8).map(function (x) { return '・' + x.x.replace(/ 改了$/, ''); }).join('\n'));
  if (cn.length) L.push('🗑️ 取消 ' + cn.length + ' 張：\n' + cn.slice(-8).map(function (x) { return '・' + x.x.replace(/ 取消了$/, ''); }).join('\n'));
  return '👩‍🏫 今天老師做了什麼：\n' + L.join('\n');
}
/** 📅 星期一早上：這週的預告（哪幾天有課要叫料、哪幾家送貨、截止日） */
function actWeekPreview_(td) {
  const mon = addDays_(td, -((td.getDay() + 6) % 7)), fri = addDays_(mon, 4), ms = dateStr_(mon), fs = dateStr_(fri), days = {}, ven = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    const d = toDate_(r['使用日期']), no = String(r['訂單編號'] || '').trim();
    if (!no || !d || d < mon || d > fri || String(r['狀態'] || '').trim() === '已取消') return;
    const k = dateStr_(d); (days[k] = days[k] || {})[no] = 1;
  });
  readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) {
    const d = purchaseDate_(x['送貨日期']), v = String(x['廠商'] || '').trim();
    if (!v || d < ms || d > fs || String(x['狀態'] || '').trim() === '草稿') return;
    (ven[d] = ven[d] || {})[v] = 1;
  });
  const L = [];
  for (let i = 0; i < 5; i++) {
    const d = addDays_(mon, i), k = dateStr_(d), n = Object.keys(days[k] || {}).length, v = Object.keys(ven[k] || {});
    L.push('・' + actMd_(d) + '：料單 ' + n + ' 張' + (v.length ? '；送貨 ' + v.join('、') : ''));
  }
  let dl = ''; try { const now = new Date(), c = currentDeadline_(now); dl = '⏰ 這週的訂貨截止：' + shortDateTw_(c > now ? c : addDays_(c, 7)) + ' ' + lockTime_(); } catch (e) {}
  return { range: shortDateTw_(mon) + '～' + shortDateTw_(fri), text: L.join('\n') + (dl ? '\n\n' + dl : '') };
}
/** ⏰ 截止前一天：還沒送單的班（日期、時段、課、班級；不寫老師名字） */
function actNotSentText_(now) {
  const from = earliestClassDate_(now), L = lessonsWithStatus_(from, addDays_(from, 4), null).filter(function (x) { return x.status === 'todo'; });
  if (!L.length) return '';
  return '還沒送料單的課（' + L.length + ' 堂）：\n' + L.slice(0, 12).map(function (x) {
    return '・' + actMd_(x.date) + (x.session || '') + ' ' + (x.course || '') + (x.className ? ' ' + x.className : '');
  }).join('\n') + (L.length > 12 ? '\n…' : '');
}
/** 管理者：臨時狀況處理好了（id 空白＝全部） */
function adminSosDone(token, id) {
  auth_(token, true);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const o = alertSos_().filter(function (x) { return id && x.id !== id; });
    PropertiesService.getScriptProperties().setProperty(ALERT_SOS_KEY, JSON.stringify(o));
  } finally { lock.releaseLock(); }
  try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {}
  return adminAlertStatus(token);
}
// 📱 平板警示燈（?lights=1&k=鑰匙，不用登入但要有鑰匙）：一件事一格、各自亮燈。跟電視一樣不帶老師名字、錯誤內容
const LIGHT_CATS_ = [
  ['sos', '🆘', '異常通報', '沒有'],
  ['print', '🖨️', '料單列印', '都印好了'],
  ['deduct', '🧾', '扣貨列印', '印好了'],
  ['approve', '✅', '料單審核', '都審好了'],
  ['order', '🛒', '當日採購', '都叫了'],
  ['draft', '💾', '尚未訂貨', '沒有'],
  ['rcv', '📦', '驗收異常', '沒問題'],
  ['arrive', '🚚', '到貨驗收', '都驗好了'],
  ['dl', '⏰', '訂貨截止', '沒問題'],
  ['slip', '💰', '發票銷貨', '都填了'],
  ['newitem', '🥕', '品項審核', '沒有'],
  ['todo', '📝', '我的待辦', '沒有急的'],
  ['wish', '📮', '建議信箱', '都回了'],
  ['err', '💥', '程式狀態', '正常'],
  ['line', '💬', '訊息額度', '夠用'],
  ['ship', '🚚', '今天送貨', '今天沒有送貨'],
  ['auto', '🤖', '自動排程', '都有在跑']
];
const LIGHT_DET_OK_ = { rcv: 1, arrive: 1, print: 1, deduct: 1, approve: 1, order: 1, draft: 1, newitem: 1, slip: 1, wish: 1, line: 1, auto: 1 };
function getLightsData(k) {
  if (!lightsOk_(k)) return { ver: 'lock', at: '', now: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'), receiveUrl: '', siteUrl: webAppUrl_() || '', cats: [], subs: [] };   // 沒有鑰匙：什麼都不給（舊的平板畫面看到版本變了，會自己換成「請重新打開」）
  alertStatus_(false);
  const all = ALERT_ALL_ || { items: [], info: {} };
  const info = all.info || {};
  return { ver: lightsVer_(), at: all.at || '', now: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'), receiveUrl: PropertiesService.getScriptProperties().getProperty('RECEIVE_URL') || '', siteUrl: webAppUrl_() || '',
    cats: LIGHT_CATS_.map(function (c) {
      const L = all.items.filter(function (x) { return x.k === c[0]; });
      const red = L.filter(function (x) { return x.lv === 'r'; }).length;
      return { k: c[0], icon: c[1], name: c[2], lv: red ? 'r' : L.length ? 'y' : 'g', red: red, soft: L.length > 0 && L.every(function (x) { return x.soft; }),
        items: L.map(function (x) { return x.sh || x.tv || x.pad || ''; }).filter(String),   // 平板：短短一句
        // 平板下方跑馬燈：完整的說明（是哪一家、哪幾樣）。會有老師名字、錯誤內容、待辦內容的，只用不帶名字的那句
        det: c[0] === 'ship' ? (info.shipList || []) : c[0] === 'slip' ? [].concat.apply([], L.map(function (x) {   // 發票銷貨：一家一行
          const t = String(x.text || '').replace(/（[^（）]*→[^（）]*）/g, ''), i = t.indexOf('：');
          return i < 0 ? [t] : [t.slice(0, i)].concat(t.slice(i + 1).split('；').map(function (q) { return '　' + q; }));
        })) : L.map(function (x) { return LIGHT_DET_OK_[c[0]] ? String(x.text || '').replace(/（[^（）]*→[^（）]*）/g, '') : x.tv || x.pad || x.sh || ''; }).filter(String),
        ok: c[0] === 'line' && info.lineLeft != null ? '還剩 ' + info.lineLeft + ' 則' : c[0] === 'ship' && info.ship ? info.ship : c[3] };
    }).concat([actLightCat_()]), subs: subList_() };
}
/** 📝 平板大字報＋語音：最近送出的新料單（留 2 小時、最多 15 張，放 Google 暫存）。平板畫面顯示老師名字和內容（管理者同意），語音不唸名字 */
function subLog_(o, res, account, byAdmin) {
  const d = o.useDate, lock = LockService.getScriptLock(); lock.waitLock(5000);
  try {
    const c = CacheService.getScriptCache();
    let L = []; try { L = JSON.parse(c.get('newsubs') || '[]') || []; } catch (e) {}
    L = L.filter(function (x) { return Date.now() - x.ms < 7200000; });
    const lines = o.lines || [], food = lines.filter(function (l) { return l.id !== TOOL_ID; }), tools = lines.filter(function (l) { return l.id === TOOL_ID; });
    const q = function (l) { return String(Math.round(Number(l.qty) * 1000) / 1000) + (l.unit || ''); };
    L.push({ id: String(res.orderNo || Date.now()), ms: Date.now(), m: d.getMonth() + 1, d: d.getDate(), md: (d.getMonth() + 1) + '/' + d.getDate() + '（' + '日一二三四五六'.charAt(d.getDay()) + '）',
      cls: String(o.className || '').slice(0, 20), proj: String(o.project || '').slice(0, 30), who: String(o.onBehalfOf || account || '').slice(0, 20) + (byAdmin ? '（管理者代訂）' : ''),
      time: String(o.classTime || '').slice(0, 20), room: String(o.room || '').slice(0, 20), groups: Number(o.groups) || '', pend: Number(res.pending) || 0,
      items: food.slice(0, 40).map(function (l) { return [String(l.name).slice(0, 20), q(l), l.noOrder ? 1 : 0]; }), more: Math.max(food.length - 40, 0),
      tools: tools.slice(0, 15).map(function (l) { return String(l.name).slice(0, 20) + ' ' + q(l); }) });
    let j = JSON.stringify(L.slice(-15));
    while (j.length > 90000 && L.length > 1) { L.shift(); j = JSON.stringify(L.slice(-15)); }
    c.put('newsubs', j, 7200);
  } finally { lock.releaseLock(); }
}
function subList_() { let L = []; try { L = JSON.parse(CacheService.getScriptCache().get('newsubs') || '[]') || []; } catch (e) {} return L.filter(function (x) { return Date.now() - x.ms < 7200000; }); }
/** 平板「📣 今日動態」：最新的在最上面；1 小時內有要留意的（驗收問題、變貴、LINE 訊息、出錯、取消）亮黃燈 */
function actLightCat_() {
  const seen = Number(PropertiesService.getScriptProperties().getProperty('ACT_SEEN') || 0);   // 平板按過「✓ 我處理好了」的時間：之前的不再亮
  const f = actFeed_(), A = f.a.slice().reverse(), hot = A.some(function (x) { return x.imp && (x.ms || 0) > seen && Date.now() - (x.ms || 0) < 3600000; });
  const hotMs = A.reduce(function (m, x) { return x.imp && Date.now() - (x.ms || 0) < 3600000 ? Math.max(m, x.ms || 0) : m; }, 0);   // 最新一筆要留意的時間（平板自己也記「處理好了」的時間來比）
  return { k: 'act', icon: '📣', name: '今日動態', lv: hot ? 'y' : 'g', red: 0, soft: false, hotMs: hotMs, seen: seen,
    items: A.slice(0, 12).map(function (x) { return x.t + ' ' + x.ic + ' ' + x.x; }), ok: '今天還沒有動態' };
}
/** 平板「📣 今日動態」按「✓ 我處理好了」：現在這些要留意的都算處理完（變綠燈），之後有新的才再亮 */
function actAck(k) { if (!lightsOk_(k)) throw new Error('請重新打開警示燈。'); const t = Date.now(); PropertiesService.getScriptProperties().setProperty('ACT_SEEN', String(t)); return t; }
/** 平板警示燈畫面的版本：程式更新、畫面改了就會變，平板看到變了就自己換新畫面 */
function lightsVer_() { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, LIGHTS_HTML_, Utilities.Charset.UTF_8)).slice(0, 10); }
/** 🔑 警示燈網址的鑰匙：畫面上有老師名字，只有管理者從「🏫 教室看板」打開（或手機通知點進去）的網址才看得到 */
function lightsKey_(renew) {
  const P = PropertiesService.getScriptProperties();
  let k = P.getProperty('LIGHTS_KEY');
  if (!k || renew) { k = Utilities.getUuid().replace(/-/g, ''); P.setProperty('LIGHTS_KEY', k); }
  return k;
}
function lightsOk_(k) { return !!k && (String(k) === lightsKey_(false) || screenCan_(k, 'lights')); }
function adminLightsKey(token, renew) { auth_(token, true); return lightsKey_(!!renew); }
function lightsHtml_(k) { return lightsOk_(k) ? LIGHTS_HTML_.replace('__LK__', String(k)) : LIGHTS_LOCK_HTML_; }
const LIGHTS_LOCK_HTML_ = '<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#0b0d10;color:#e6edf3;font-family:-apple-system,"PingFang TC","Noto Sans TC",sans-serif;text-align:center;padding:24px;box-sizing:border-box}h1{font-size:34px;margin:0 0 16px}p{font-size:22px;line-height:1.7;margin:0}</style></head><body><div><h1>🔒 警示燈換了新網址</h1><p>請用管理者帳號登入訂貨網，<br>按上面的「🏫 教室看板」，<br>再按「🚦 平板警示燈」下面的「打開」。</p></div></body></html>';
function getLightsPage(k) { return lightsHtml_(k); }
function lightsPage_(k) {
  return HtmlService.createHtmlOutput(lightsHtml_(k)).setTitle('🚦 警示燈').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag('mobile-web-app-capable', 'yes').addMetaTag('apple-mobile-web-app-capable', 'yes').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
/** 扣貨單印過的紀錄：{ 'yyyy-MM-dd'（那週星期一）: { at, who } }，只留最近 12 週 */
function deductPrints_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('DEDUCT_PRINTS') || '{}') || {}; } catch (e) { return {}; }
}
function adminMarkDeduct(token, from, to) {
  const who = auth_(token, true), d = parseDate_(from);
  if (!d) return false;
  const mon = dateStr_(addDays_(d, -((d.getDay() + 6) % 7))), o = deductPrints_();
  o[mon] = { at: fmtDateTime_(new Date()), who: who, to: String(to || '') };
  const keep = {}; Object.keys(o).sort().slice(-12).forEach(function (k) { keep[k] = o[k]; });
  PropertiesService.getScriptProperties().setProperty('DEDUCT_PRINTS', JSON.stringify(keep));
  try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {}
  return true;
}
function adminAlertStatus(token) { auth_(token, true); return alertStatus_(true); }
/**
 * 算現在有哪些警示。admin＝true 帶詳細（老師名字、錯誤內容）；false（電視）只帶看得懂、不洩漏個資的短句。
 * 回傳 { lv: 'r'|'y'|'g', red: 紅燈幾件, items: [{ lv, icon, text, tv（電視上的說法，空白＝電視不顯示）, sos（臨時狀況的 id） }], at }
 * 算一次 2 分鐘內共用（電視很多台一起問也不會慢）
 */
function alertStatus_(admin) {
  const c = CacheService.getScriptCache();
  let all = null;
  try { const h = c.get('alertStatus'); if (h) all = JSON.parse(h); } catch (e) {}
  if (!all) {
    all = { items: [] };
    let cur = '';   // 現在在檢查哪一類（平板警示燈一類一格）
    const add = function (lv, icon, text, tv, extra) { const x = { lv: lv, icon: icon, text: text, tv: tv || '', k: cur }; if (extra) Object.keys(extra).forEach(function (k) { x[k] = extra[k]; }); all.items.push(x); };
    const safe = function (k, what, fn) { cur = k; try { fn(); } catch (e) { add('y', '⚙️', what + '檢查不了：' + (e && e.message || e), '', { pad: '⚙️ 暫時檢查不了', sh: '暫時檢查不了' }); } };
    all.info = {};
    const now = new Date(), td = today_(now), tds = dateStr_(td), wd = td.getDay(), hr = Number(Utilities.formatDate(now, tz_(), 'H'));
    const props = PropertiesService.getScriptProperties();
    // 1. 🆘 老師的臨時狀況
    safe('sos', '臨時狀況', function () {
      alertSos_().filter(function (x) { return !x.done; }).forEach(function (x) { add('r', '🆘', x.who + '（' + x.at.slice(5, 16) + '）' + x.kind + '：' + x.text, '🆘 老師回報臨時狀況：' + x.kind, { sos: x.id, sh: x.kind }); });
    });
    // 2. 📝 待辦急件
    safe('todo', '待辦', function () {
      // 只算自己的（分人的時候＝系統設定填的第一位）和沒分的：急件、過期、今天到期
      const ow0 = todoOwners_()[0] || '', L = boardTodo_().filter(function (x) { return !x.done && (!ow0 || !x.who || x.who === ow0); });
      const ug = L.filter(function (x) { return x.urgent; }), late = L.filter(function (x) { return !x.urgent && x.due && x.due < tds; }), today = L.filter(function (x) { return !x.urgent && x.due === tds; });
      const one = function (x) { return x.text + (x.due ? '（' + x.due.slice(5).replace('-', '/') + '）' : ''); };
      if (ug.length) add('r', '📝', '待辦有 ' + ug.length + ' 件急件：' + ug.slice(0, 3).map(one).join('、'), '📝 待辦急件 ' + ug.length + ' 件', { sh: '急件 ' + ug.length + ' 件' });
      if (late.length) add('r', '📝', '待辦過期還沒做 ' + late.length + ' 件：' + late.slice(0, 3).map(one).join('、'), '📝 待辦過期 ' + late.length + ' 件', { sh: '過期 ' + late.length + ' 件' });
      if (today.length) add('y', '📝', '待辦今天到期 ' + today.length + ' 件：' + today.slice(0, 3).map(one).join('、'), '📝 待辦今天到期 ' + today.length + ' 件', { sh: '今天到期 ' + today.length + ' 件' });
    });
    // 3. 💥 網站一直出錯（最近 1 小時的系統錯誤）
    safe('err', '錯誤紀錄', function () {
      const er = recentSystemErrors_(new Date(now.getTime() - 3600000));
      if (er.length >= 5) add('r', '💥', '最近 1 小時網站出錯 ' + er.length + ' 次（最新：' + er[er.length - 1].fn + ' ' + String(er[er.length - 1].message).slice(0, 40) + '）', '💥 網站最近一直出錯，管理者處理中', { sh: '一直出錯（1 小時 ' + er.length + ' 次）' });
      else if (er.length) add('y', '💥', '最近 1 小時網站出錯 ' + er.length + ' 次（最新：' + er[er.length - 1].fn + ' ' + String(er[er.length - 1].message).slice(0, 40) + '）', '', { pad: '💥 最近 1 小時網站出錯 ' + er.length + ' 次', sh: '1 小時出錯 ' + er.length + ' 次' });
    });
    // 4. 📦 進貨：最近 2 天驗收有問題（少送、沒送、品質不好…）；下午 2 點後今天的貨還沒驗收
    safe('rcv', '驗收', function () {
      if (!ss_().getSheetByName('驗收紀錄')) return;
      // 看「驗收明細」每一項的處理狀態：在驗收網「問題追蹤」記了處理結果的（不是「待處理」）就不算。最近 2 天的紅燈，2～30 天還沒處理的黃燈
      const since = new Date(now.getTime() - 2 * 86400000), old = new Date(now.getTime() - 30 * 86400000), chk = {}, bad = {}, late = {};
      readTable_('驗收紀錄', ['驗收編號']).rows.forEach(function (r) {
        chk[String(r['驗收編號'] || '').trim()] = { t: errTime_(r['驗收時間']), v: String(r['廠商'] || '').trim() + (String(r['送貨組別'] || '').trim() ? '（' + String(r['送貨組別']).trim() + '）' : '') };
      });
      if (ss_().getSheetByName('驗收明細')) readTable_('驗收明細', ['驗收編號', '狀態']).rows.forEach(function (r) {
        const st = String(r['狀態'] || '').trim(), ps = String(r['處理狀態'] || '').trim();
        if (!st || st === '到齊' || st === '停送' || (ps && ps !== '待處理')) return;
        const c = chk[String(r['驗收編號'] || '').trim()]; if (!c || !c.t || c.t < old) return;
        const m = c.t > since ? bad : late; m[c.v] = (m[c.v] || 0) + 1;
      });
      const fmt = function (m) { return Object.keys(m).map(function (v) { return v + ' ' + m[v] + ' 項'; }).join('、'); };
      const nb = Object.keys(bad).length, nl = Object.keys(late).length;
      if (nb) add('r', '📦', '最近 2 天驗收有問題還沒處理：' + fmt(bad) + '（驗收網 → 問題追蹤）', '📦 進貨有問題 ' + nb + ' 家還沒處理，請到驗收網看', { sh: nb + ' 家沒處理' });
      if (nl) add('y', '📦', '驗收問題超過 2 天還沒處理：' + fmt(late) + '（驗收網 → 問題追蹤）', '📦 ' + nl + ' 家驗收問題還沒處理', { sh: nl + ' 家還沒處理' });
      if (wd >= 1 && wd <= 5 && hr >= 14) {
        const t = todayTasks_(), miss = t.deliveries.filter(function (x) { return !x.checked; }).map(function (x) { return x.vendor + (x.group ? '（' + x.group + '）' : ''); });
        // 星期五：一週只進一次的（蛋、乾貨、飲調、統清）下週用的今天送到
        if (wd === 5) {
          const nm = addDays_(td, 3), nf = dateStr_(addDays_(nm, 4)), nms = dateStr_(nm), pre = 'R' + nms.replace(/-/g, ''), checked = {}, seen = {};
          readTable_('驗收紀錄', ['驗收編號']).rows.forEach(function (r) { checked[String(r['驗收編號'] || '').trim()] = true; });
          readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) {
            const d = purchaseDate_(x['送貨日期']), g0 = String(x['送貨組別'] || '').trim();
            if (g0 || String(x['狀態'] || '').trim() === '草稿' || d < nms || d > nf) return;
            const v = rcvVendor_(String(x['廠商'] || '').trim(), '')[0];
            if (seen[v] || checked[pre + '-' + v]) return;
            seen[v] = 1; miss.push(v + '（下週用）');
          });
        }
        cur = 'arrive';
        if (miss.length) add('y', '🚚', '今天的貨還沒驗收：' + miss.join('、'), '🚚 今天的貨還沒驗收 ' + miss.length + ' 家：' + miss.join('、'), { sh: miss.length + ' 家還沒驗收' });
      }
    });
    // 🖨️ 料單列印：下週的料單（已審核、已叫貨、已到貨）要在星期五中午 12 點前印完；沒印、或印了之後又改過的都算
    //   星期一～五都會提醒（黃燈）；星期五早上 10 點起變紅燈
    safe('print', '料單列印', function () {
      if (wd < 1 || wd > 5) return;
      const start = addDays_(td, 8 - wd), end = addDays_(start, 4);
      const rows = withHistory_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows, start).filter(function (r) { const d = toDate_(r['使用日期']); return d && d >= start && d <= end; });
      const list = groupOrders_(rows, null).filter(function (o) { return ['已審核', '已叫貨', '已到貨'].indexOf(o.status) >= 0; });
      if (!list.length) return;
      const nos = list.map(function (o) { return o.orderNo; }), pr = printedFor_(nos), ed = orderEditsFor_(nos);
      let no = 0, old = 0;
      list.forEach(function (o) {
        const p = pr[o.orderNo], e = ed[o.orderNo] || [], last = e.length ? e[e.length - 1].time : '';
        if (!p) no++; else if (last && last > p.time) old++;
      });
      if (!no && !old) return;
      const lv = wd === 5 && hr >= 10 ? 'r' : 'y', when = wd === 5 ? (hr >= 12 ? '已經過了今天中午 12 點' : '今天中午 12 點前要印完') : '星期五中午 12 點前要印完';
      const t = '🖨️ 下週（' + shortDateTw_(start) + '～' + shortDateTw_(end) + '）還有 ' + (no + old) + ' 張料單沒印' + (old ? '（其中 ' + old + ' 張是印了又改過）' : '') + '，' + when;
      add(lv, '🖨️', t + '（訂單彙整 → 只看「尚未列印」）', t, { sh: (no + old) + ' 張沒印' + (wd === 5 ? (hr >= 12 ? '・過中午了' : '・中午前') : '') });
    });
    // 🧾 扣貨單：截止那天（通常星期一）中午截止後，要印下週的 ① 扣貨單給學生扣庫存。印了（按列印或存 PDF）就記在 DEDUCT_PRINTS
    //   截止後～下午 3 點：黃燈；下午 3 點以後、隔天起：紅燈。那週沒有料單就不提醒
    safe('deduct', '扣貨單', function () {
      if (wd < 1 || wd > 5) return;
      const rule = lockRule_(); if (wd < rule.wd) return;
      if (wd === rule.wd && hr * 60 + Number(Utilities.formatDate(now, tz_(), 'm')) < rule.h * 60 + rule.m) return;
      const start = addDays_(td, 8 - wd), end = addDays_(start, 4), f = dateStr_(start);
      if (deductPrints_()[f]) return;
      const any = readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.some(function (r) { const d = toDate_(r['使用日期']); return d && d >= start && d <= end && String(r['狀態'] || '').trim() !== '已取消'; });
      if (!any) return;
      const lv = wd > rule.wd || hr >= 15 ? 'r' : 'y';
      const t = '🧾 下週（' + shortDateTw_(start) + '～' + shortDateTw_(end) + '）的 ① 扣貨單還沒印給學生';
      add(lv, '🧾', t + '（廠商訂貨單 → ① 扣貨單 → 列印）', t, { sh: '下週的還沒印' });
    });
    // ✅ 料單還沒審核（待處理）：跟訂貨截止一樣的規則（預設每週一 12:00 截止下週的料單），截止前要審完
    //   已經過截止、還沒審的＝紅燈；下一次截止要審完的那一週（例如週一 12:00 前要審完下週一～五）＝黃燈；更後面的週先不亮
    safe('approve', '料單審核', function () {
      const seen = {}, nd = nextDeadline_(now), first = earliestClassDate_(now); let late = 0, due = 0, later = 0;
      readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
        const no = String(r['訂單編號'] || '').trim(), d = toDate_(r['使用日期']);
        if (!no || seen[no] || String(r['狀態'] || '').trim() !== '待處理' || !d || d < td) return;
        seen[no] = 1; const ds = dateStr_(d);
        if (d < first) late++; else if (ds >= nd.from && ds <= nd.to) due++; else later++;
      });
      const md = function (x) { const q = x.split('-'); return Number(q[1]) + '/' + Number(q[2]); }, wk = md(nd.from) + '～' + md(nd.to), more = later ? '，之後的週還有 ' + later + ' 張' : '';
      if (late) add('r', '✅', late + ' 張料單已經過訂貨截止還沒審核' + (due ? '；' + due + ' 張（' + wk + '）要在 ' + nd.label + ' 前審完' : '') + more + '（訂單彙整 → 待處理）', '✅ ' + late + ' 張料單已過截止還沒審核', { sh: late + ' 張過截止' + (due ? '、' + due + ' 張快截止' : '') });
      else if (due) add('y', '✅', due + ' 張料單（' + wk + ' 上課）要在 ' + nd.label + ' 前審完' + more + '（訂單彙整 → 待處理）', '✅ ' + due + ' 張料單要在 ' + nd.label + ' 前審完', { sh: due + ' 張 ' + nd.label + ' 前' });
    });
    // 🛒 今天要叫貨還沒叫（每家廠商哪天叫貨的設定）：下午 3 點起紅燈
    safe('order', '今天叫貨', function () {
      if (wd < 1 || wd > 5) return;
      const L = todayTasks_().toOrder.filter(function (x) { return x.status !== 'done' && x.lines; });
      if (L.length) add(hr >= 15 ? 'r' : 'y', '🛒', '今天要叫貨還沒叫：' + L.map(function (x) { return x.vendor + (x.status === 'draft' || x.status === 'part' ? '（草稿）' : ''); }).join('、') + '（廠商訂貨單 → ② 訂貨單）', '🛒 今天要叫貨還沒叫 ' + L.length + ' 家：' + L.map(function (x) { return x.vendor; }).join('、'), { sh: L.length + ' 家還沒叫' });
    });
    // 💾 叫貨單還是草稿（還沒按「確定叫貨」，驗收網看不到）
    safe('draft', '叫貨草稿', function () {
      const v = {};
      readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) {
        if (String(x['狀態'] || '').trim() !== '草稿') return;
        const d = purchaseDate_(x['送貨日期']); if (!/^\d{4}-/.test(d) || d < tds) return;
        v[String(x['廠商'] || '').trim()] = 1;
      });
      const L = Object.keys(v).sort();
      if (L.length) add('y', '💾', '叫貨單還是草稿（還沒按「確定叫貨」）：' + L.join('、'), '💾 叫貨單還是草稿 ' + L.length + ' 家：' + L.join('、'), { sh: L.length + ' 家還沒確定' });
    });
    // 🥕 老師新增的食材等審核
    safe('newitem', '新食材', function () {
      if (!ss_().getSheetByName(SHEET.pending)) return;
      const nm = {};
      readTable_(SHEET.pending, ['食材名稱', '審核狀態']).rows.forEach(function (r) { const st = String(r['審核狀態'] || '').trim(), n = String(r['食材名稱'] || '').trim(); if (n && (!st || st === '待審核')) nm[n] = 1; });
      const L = Object.keys(nm);
      if (L.length) add('y', '🥕', L.length + ' 樣新食材等審核：' + L.slice(0, 6).join('、') + (L.length > 6 ? '…' : '') + '（食材 → 審核食材）', '🥕 ' + L.length + ' 樣新食材等審核', { sh: L.length + ' 樣等審核' });
    });
    // 💰 銷貨單要在驗收後 3 個上班日內整理好（不含六日）：第 3 天黃燈「今天要整理好」、超過變紅燈（最近 30 天）
    safe('slip', '銷貨單', function () {
      const L = slipLate_(now), lab = function (a) { return a.map(function (x) { return x.label; }).filter(function (v, i, A) { return A.indexOf(v) === i; }).join('、'); };
      // 詳細：哪一家、哪天驗收的、最晚哪天要整理好（平板點進去看得到）
      const due = function (t) { let d = new Date(t.getFullYear(), t.getMonth(), t.getDate()), k = 0; while (k < 3) { d = addDays_(d, 1); if (d.getDay() > 0 && d.getDay() < 6) k++; } return d; };
      const md = function (d) { return (d.getMonth() + 1) + '/' + d.getDate() + '（' + WEEKDAY[d.getDay()] + '）'; };
      const det = function (a) { return a.slice().sort(function (x, y) { return x.at - y.at; }).map(function (x) { return x.label + '：' + md(x.at) + ' 驗收，應在 ' + md(due(x.at)) + ' 前整理好'; }).join('；'); };
      if (L.late.length) add('r', '💰', L.late.length + ' 張銷貨單超過 3 天（不含六日）還沒整理：' + det(L.late) + '（驗收網 → 💰 銷貨單）', '💰 ' + L.late.length + ' 張銷貨單超過 3 天：' + lab(L.late), { sh: L.late.length + ' 張過期' });
      if (L.today.length) add('y', '💰', L.today.length + ' 張銷貨單今天要整理好：' + det(L.today) + '（驗收網 → 💰 銷貨單）', '💰 ' + L.today.length + ' 張銷貨單今天要整理好：' + lab(L.today), { sh: L.today.length + ' 張今天到期' });
    });
    // 📮 建議信箱還沒回覆
    safe('wish', '建議信箱', function () {
      if (!ss_().getSheetByName(WISH_SHEET_)) return;
      const n = readTable_(WISH_SHEET_, ['ID', '內容']).rows.filter(function (r) { return String(r['類型']) !== CHAT_Q_ && String(r['內容'] || '').trim() && !String(r['回覆'] || '').trim() && !/已完成|已關閉|不處理/.test(String(r['狀態'] || '')); }).length;
      if (n) add('y', '📮', '建議信箱有 ' + n + ' 則還沒回覆（更多 → 建議信箱）', '📮 建議信箱有 ' + n + ' 則還沒回覆', { sh: n + ' 則沒回覆' });
      const q = chatAll_().filter(function (x) { return x.wait && Date.now() - x.ms > 600000; }).length;   // 💬 聊聊超過 10 分鐘沒回
      if (q) add('y', '💬', '聊聊有 ' + q + ' 則老師的問題還沒回（左下角「📡 即時狀態」）', '💬 聊聊有 ' + q + ' 則還沒回', { sh: '聊聊 ' + q + ' 則沒回' });
    });
    // 🚚 今天送貨（平板一早就列出今天哪幾家要送、送到了沒）：只是讓你知道，一直是綠燈；下午 2 點還沒驗收的由「到貨驗收」那列提醒
    safe('ship', '今天送貨', function () {
      if (wd < 1 || wd > 5) return;
      const L = (todayTasks_().deliveries || []);
      if (!L.length) return;
      const done = L.filter(function (x) { return x.checked; }).length;
      all.info.ship = L.length + ' 家' + (done === L.length ? '，都驗收了' : done ? '，' + done + ' 家驗收了' : '，還沒驗收');   // 格子裡短短一句；點進去看每一家
      all.info.shipList = L.map(function (x) { return (x.checked ? '✓ ' : '⏳ ') + x.vendor + (x.group ? '（' + x.group + '）' : '') + (x.checked ? ' 驗收了' : ' 還沒驗收'); });
    });
    // 📱 老師沒綁 LINE（收不到訂貨提醒）：不算進總燈號，只在系統設定看得到（平板那列換成「今天送貨」）
    safe('bind', '綁定 LINE', function () {
      const L = readTable_(SHEET.accounts, ['帳號', '啟用']).rows.filter(function (r) { return isTrue_(r['啟用']); }).map(function (r) { return String(r['帳號']).trim(); })
        .filter(function (a) { return a && ADMIN_ACCOUNTS.indexOf(a) < 0 && crewAccounts_().indexOf(a) < 0 && !lineUserOf_(a); });
      if (L.length) add('y', '📱', L.length + ' 位老師還沒綁 LINE，收不到訂貨提醒：' + L.slice(0, 10).join('、') + (L.length > 10 ? '…' : ''), '', { pad: '📱 ' + L.length + ' 位老師還沒綁 LINE', soft: true, sh: L.length + ' 位老師沒綁' });
    });
    // 5. ⏰ 快截止了還有老師沒訂貨（截止那天、前一天）
    safe('dl', '訂貨截止', function () {
      const from = earliestClassDate_(now), rule = lockRule_(), dl = addDays_(from, -7 + (rule.wd - 1));
      const days = Math.round((dl - td) / 86400000);
      if (days < 0 || days > 1) return;
      const L = lessonsWithStatus_(from, addDays_(from, 4), null).filter(function (x) { return x.status === 'todo'; });
      if (!L.length) return;
      const ts = {}; L.forEach(function (x) { ts[x.teacher] = 1; });
      const n = Object.keys(ts).length, when = (days ? '明天 ' : '今天 ') + lockTime_();
      add('y', '⏰', when + ' 截止，還有 ' + n + ' 位老師、' + L.length + ' 堂課沒訂：' + Object.keys(ts).slice(0, 8).join('、') + (n > 8 ? '…' : ''), '⏰ ' + when + ' 截止，還有 ' + L.length + ' 堂課沒訂貨', { sh: (days ? '明天' : '今天') + '截止・' + L.length + ' 堂沒訂' });
    });
    // 6. 💬 LINE 訊息快用完
    safe('line', 'LINE 則數', function () {
      const q = lineQuota_();
      if (!q || !q.limit) return;
      const left = q.limit - q.used; all.info.lineLeft = left;
      if (left <= 0) add('r', '💬', 'LINE 這個月的免費訊息用完了（' + q.used + '／' + q.limit + '），提醒、通知都發不出去', '', { pad: '💬 這個月的免費訊息用完了', sh: '這個月用完了' });
      else if (left <= Math.max(LINE_RESERVE, 30)) add('y', '💬', 'LINE 這個月只剩 ' + left + ' 則（' + q.used + '／' + q.limit + '）', '', { pad: '💬 這個月只剩 ' + left + ' 則', sh: '只剩 ' + left + ' 則' });
    });
    // 7. 🤖 自動排程沒開／沒跑
    safe('auto', '排程', function () {
      const h = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
      const need = [['autoVendorOrders', '自動產生廠商訂貨單'], ['remindTeachers', '訂貨提醒'], ['remindLastCall', '最後提醒'], ['dailyDigest', '每日摘要'], ['autoReceive', '下午 5 點自動驗收'], ['weeklyMaintenance', '每週整理']];
      const off = need.filter(function (x) { return h.indexOf(x[0]) < 0; }).map(function (x) { return x[1]; });
      if (off.length) add('y', '🤖', '自動排程沒開：' + off.join('、') + '（系統設定 → 自動化）', '', { pad: '🤖 沒開：' + off.join('、'), sh: off.length + ' 個沒開' });
      const rt = props.getProperty('LAST_AUTORCV_TIME');
      if (h.indexOf('autoReceive') >= 0 && rt && wd >= 2 && wd <= 5 && hr >= 18) { const d = errTime_(rt); if (d && (td - today_(d)) / 86400000 >= 2) add('y', '🤖', '自動驗收好像沒在跑（上次：' + rt + '）', '', { pad: '🤖 自動驗收好像沒在跑', sh: '自動驗收沒在跑' }); }
    });
    all.at = Utilities.formatDate(now, tz_(), 'HH:mm');
    try { c.put('alertStatus', JSON.stringify(all), 120); } catch (e) {}
  }
  ALERT_ALL_ = all;
  let items = all.items;
  if (!admin) items = items.filter(function (x) { return x.tv; }).map(function (x) { return { lv: x.lv, icon: x.icon, text: x.tv }; });
  items = items.slice().sort(function (a, b) { return (a.lv === 'r' ? 0 : a.soft ? 2 : 1) - (b.lv === 'r' ? 0 : b.soft ? 2 : 1); });
  const red = items.filter(function (x) { return x.lv === 'r'; }).length, hard = items.filter(function (x) { return !x.soft; }).length;
  return { lv: red ? 'r' : hard ? 'y' : 'g', red: red, items: items, at: all.at };
}

// =================== 📑 週報表（管理者）：每週一疊，列印、存 PDF 當紙本歷史資料 ===================
// 金額（料單成本）在網頁上用跟「💰 成本」一樣的算法算；這裡給網頁算不到的：課表叫料狀態、叫貨、驗收、銷貨單、問題品項、經費
const WEEK_REPORT_FOLDER = '三信家商餐飲科週報表';
/** 驗收網站把 C烘焙蛋、C中餐蛋 合成一張「C蛋商」（生涯實作另外一張）：週報表照同樣的方式對驗收編號 */
function rcvVendor_(vendor, group) {
  const v = String(vendor || '').trim(), g = String(group || '').trim();
  if (v === 'C烘焙蛋' || v === 'C中餐蛋') return ['C蛋商', /生涯$/.test(g) ? '生涯' : ''];
  return [v, g];
}
function adminWeekReport(token, from, to) {
  auth_(token, true);
  const f = parseDate_(from), t = parseDate_(to || from);
  if (!f || !t) throw new Error('請選擇週次。');
  t.setHours(23, 59, 59);
  const mon = addDays_(f, -((f.getDay() + 6) % 7)), pre = 'R' + dateStr_(mon).replace(/-/g, '');
  const inWeek = function (id) { return String(id || '').indexOf(pre) === 0; };
  const has = function (n) { return !!ss_().getSheetByName(n); };
  // 1. 課表上每一堂課的叫料狀態
  const lessons = lessonsWithStatus_(f, t, null).map(function (x) {
    return { date: x.date, session: x.session, teacher: x.teacher, course: x.course || '', className: x.className || '', room: x.room || '', status: x.status,
      note: x.skipNote || x.holiday || '', projects: (x.orders || []).map(function (o) { return o.project; }).filter(Boolean).join('、') };
  }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session) || String(a.room).localeCompare(String(b.room)); });
  // 2. 確定叫貨（一家廠商一個送貨組別一張）
  const pur = {};
  if (has(SHEET.purchase)) purWithHist_(readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows, dateStr_(f)).forEach(function (x) {
    const d = purchaseDate_(x['送貨日期']); if (!d || d < dateStr_(f) || d > dateStr_(t)) return;
    if (String(x['狀態'] || '').trim() === '草稿') return;
    const vg = rcvVendor_(x['廠商'], x['送貨組別']), v = vg[0], g = vg[1], k = v + '|' + g;
    const p = pur[k] = pur[k] || { vendor: v, group: g, lines: 0, dates: {} };
    p.lines++; p.dates[d] = 1;
  });
  // 3. 驗收紀錄、銷貨單紀錄（驗收編號＝R＋那週星期一＋廠商＋送貨組別）
  const checks = {};
  if (has('驗收紀錄')) readTable_('驗收紀錄', ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號'] || '').trim(); if (!inWeek(id)) return;
    checks[id] = { id: id, vendor: String(r['廠商'] || ''), group: String(r['送貨組別'] || ''), time: fmtDateTime_(r['驗收時間']), items: Number(r['品項數']) || 0,
      problems: Number(r['問題數']) || 0, by: String(r['驗收人'] || ''), amount: r['銷貨單金額'] === '' ? '' : Number(r['銷貨單金額']) };
  });
  const slips = {}, fundIdx = {};
  if (has('經費編號')) readTable_('經費編號', ['編號']).rows.forEach(function (r) { const c = String(r['編號'] || '').trim().toUpperCase(); if (c) fundIdx[c] = String(r['實習課程名稱'] || ''); });
  const codeIn = function (note) { const m = String(note || '').toUpperCase().match(/[A-Z]\d{5}/g); return m ? m.filter(function (c) { return fundIdx[c] !== undefined; })[0] || '' : ''; };
  if (has('銷貨單紀錄')) readTable_('銷貨單紀錄', ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號'] || '').trim(); if (!inWeek(id)) return;
    const amt = r['銷貨單金額'] !== '' && r['銷貨單金額'] !== undefined ? Number(r['銷貨單金額']) : r['銷貨單合計'] !== '' && r['銷貨單合計'] !== undefined ? Number(r['銷貨單合計']) : '';
    slips[id] = { id: id, vendor: String(r['廠商'] || ''), group: String(r['送貨組別'] || ''), amount: amt, none: !!String(r['沒有銷貨單'] == null ? '' : r['沒有銷貨單']).trim() && !/^(false|否|0)$/i.test(String(r['沒有銷貨單']).trim()),
      code: String(r['經費編號'] || '').trim().toUpperCase() || codeIn(r['備註']), invoice: String(r['發票號碼'] || '').replace(/\n/g, '、') };
  });
  // 4. 問題品項（少送、沒送、送錯、多送、品質不好、缺貨、其他；停送不算）
  const issues = [];
  if (has('驗收明細')) readTable_('驗收明細', ['驗收編號']).rows.forEach(function (r) {
    const id = String(r['驗收編號'] || '').trim(), st = String(r['狀態'] || '').trim();
    if (!inWeek(id) || !st || st === '到齊' || st === '停送') return;
    issues.push({ id: id, vendor: String(r['廠商'] || ''), className: String(r['班級'] || ''), name: String(r['食材名稱'] || ''), expect: String(r['應到'] || ''), got: String(r['實到'] || ''),
      status: st, note: String(r['備註'] || ''), handle: String(r['處理狀態'] || ''), handleNote: String(r['處理備註'] || '') });
  });
  // 叫貨 × 驗收 × 銷貨單：一家廠商一個送貨組別一列
  const keys = {};
  Object.keys(pur).forEach(function (k) { keys[k] = 1; });
  Object.keys(checks).concat(Object.keys(slips)).forEach(function (id) { const x = checks[id] || slips[id]; keys[x.vendor + '|' + x.group] = 1; });
  const today = dateStr_(today_());
  const deliveries = Object.keys(keys).map(function (k) {
    const v = k.split('|')[0], g = k.split('|')[1], id = pre + '-' + v + (g ? '-' + g : ''), p = pur[k], c = checks[id], s = slips[id];   // 跟驗收網站的驗收編號一樣：沒有送貨組別就不加「-」
    const dates = p ? Object.keys(p.dates).sort() : [];
    const amount = s && s.amount !== '' ? s.amount : c && c.amount !== '' ? c.amount : '';
    return { vendor: v, group: g, id: id, ordered: !!p, lines: p ? p.lines : 0, dates: dates, due: dates.length ? dates[dates.length - 1] <= today : false,
      checked: !!c, checkTime: c ? c.time : '', checker: c ? c.by : '', problems: c ? c.problems : 0, amount: amount, noSlip: !!(s && s.none), code: s ? s.code : '', invoice: s ? s.invoice : '' };
  }).sort(function (a, b) { return a.vendor.localeCompare(b.vendor) || a.group.localeCompare(b.group); });
  // 經費：這週銷貨單金額照經費編號加總
  const funds = {};
  deliveries.forEach(function (d) {
    if (d.amount === '' || !(d.amount > 0)) return;
    const c = d.code || '（沒填經費編號）';
    const x = funds[c] = funds[c] || { code: c, name: fundIdx[d.code] || '', amount: 0, vendors: [] };
    x.amount += d.amount; if (x.vendors.indexOf(d.vendor) < 0) x.vendors.push(d.vendor);
  });
  return { from: dateStr_(f), to: dateStr_(t), monday: dateStr_(mon), generated: fmtDateTime_(new Date()), by: auth_(token, true), sem: weekSem_(mon),
    lessons: lessons, deliveries: deliveries, issues: issues, funds: Object.keys(funds).map(function (k) { return funds[k]; }).sort(function (a, b) { return b.amount - a.amount; }) };
}
/**
 * 週報表封面的學年度、學期、第幾週。8～1 月＝上學期（第 1 學期）、2～7 月＝下學期（第 2 學期）；
 * 學年度＝民國年（8 月起算新學年）。第幾週照管理者設定的開學日（指令碼屬性 SEM_START_115-1）算，開學那週＝第 1 週。
 */
function weekSem_(mon) {
  const y = mon.getFullYear(), m = mon.getMonth() + 1;
  const roc = m >= 8 ? y - 1911 : y - 1912, term = m >= 8 || m === 1 ? 1 : 2, key = roc + '-' + term;
  const start = PropertiesService.getScriptProperties().getProperty('SEM_START_' + key) || '';
  let week = null;
  const sd = parseDate_(start);
  if (sd) { const sm = addDays_(sd, -((sd.getDay() + 6) % 7)); week = Math.floor(Math.round((mon - sm) / 864e5) / 7) + 1; }
  return { roc: roc, term: term, key: key, start: start, week: week, code: key + (week ? '-W' + ('0' + week).slice(-2) : '-' + dateStr_(mon).slice(5).replace('-', '')) };
}
/**
 * 週報表「七、實習費用累計」用：這週屬於哪個學期、系統從哪一天開始有料單、學期最後一天，
 * 還有這週之後到學期末還要叫料的課（放假、停課、不用叫料的不算）。[[日期, 班級, 課程, 老師, 時段], …]
 */
function adminTermPlan(token, to) {
  auth_(token, true);
  const t = parseDate_(to); if (!t) throw new Error('請選擇週次。');
  const mon = addDays_(t, -((t.getDay() + 6) % 7)), sem = weekSem_(mon), y1 = sem.roc + 1911;
  const start = parseDate_(sem.start) || (sem.term === 1 ? new Date(y1, 7, 1) : new Date(y1 + 1, 1, 1));
  let end = sem.term === 1 ? new Date(y1 + 1, 0, 20) : new Date(y1 + 1, 5, 30);
  readBudget_().forEach(function (b) {   // 材料費預算的「上課期間」有寫更晚的日期就照它
    if (b[7] !== sem.key) return;
    const m = b[6].match(/[–\-~～]\s*(\d{1,2})\/(\d{1,2})/); if (!m) return;
    const d = new Date(Number(m[1]) >= 8 ? y1 : y1 + 1, Number(m[1]) - 1, Number(m[2]));
    if (weekSem_(d).key === sem.key && d > end) end = d;
  });
  const a = dateStr_(start), b = dateStr_(t);
  let first = '';
  withHistory_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows, start).forEach(function (r) {
    const d = toDate_(r['使用日期']); if (!d) return;
    const ds = dateStr_(d); if (ds >= a && ds <= b && (!first || ds < first)) first = ds;
  });
  const rest = [], next = addDays_(t, 1);
  if (next <= end) lessonsWithStatus_(next, end, null).forEach(function (x) {
    if (x.stopped || (x.status !== 'todo' && x.status !== 'ordered')) return;
    rest.push([x.date, x.className || '', x.course || '', x.teacher || '', x.session]);
  });
  return { sem: sem, first: first, to: b, end: dateStr_(end), rest: rest };
}
/** 管理者：設定某學期的開學日（週報表算第幾週用）。key＝'115-1'，date＝'yyyy-mm-dd'（空白＝清掉） */
function adminSetSemStart(token, key, date) {
  auth_(token, true);
  key = String(key || '').trim();
  if (!/^\d{2,3}-[12]$/.test(key)) throw new Error('學期代碼不正確。');
  const p = PropertiesService.getScriptProperties();
  if (!date) { p.deleteProperty('SEM_START_' + key); return ''; }
  const d = parseDate_(date); if (!d) throw new Error('日期不正確。');
  p.setProperty('SEM_START_' + key, dateStr_(d));
  return dateStr_(d);
}
/** 週報表存成 PDF 放雲端硬碟（同名的換新版）。回傳 { url, name } */
function adminSaveWeekReport(token, html, name) {
  auth_(token, true);
  name = clean_(name, 80) || '週報表';
  html = String(html || '');
  if (html.length < 200 || html.length > 3000000) throw new Error('週報表內容不正確。');
  const it = DriveApp.getFoldersByName(WEEK_REPORT_FOLDER), folder = it.hasNext() ? it.next() : DriveApp.createFolder(WEEK_REPORT_FOLDER);
  const old = folder.getFilesByName(name + '.pdf');
  while (old.hasNext()) old.next().setTrashed(true);
  const pdf = Utilities.newBlob(html, 'text/html', name + '.html').getAs('application/pdf').setName(name + '.pdf');
  const file = folder.createFile(pdf);
  return { url: file.getUrl(), name: file.getName(), folder: folder.getUrl() };
}
/** 這週的週報表 PDF 存過了沒（網頁打開已結束的週，沒存過就自動存一份） */
function adminWeekReportSaved(token, name) {
  auth_(token, true);
  const it = DriveApp.getFoldersByName(WEEK_REPORT_FOLDER);
  if (!it.hasNext()) return null;
  const fs = it.next().getFilesByName(clean_(name, 80) + '.pdf');
  if (!fs.hasNext()) return null;
  const x = fs.next();
  return { url: x.getUrl(), time: fmtDateTime_(x.getLastUpdated()) };
}

// =================== 🏆 老師成就（管理者）：等級、經驗值來源、遊戲闖關、徽章，加上升等和徽章的規則 ===================
const GAME_NAMES_ = { hongbao: '🧧 接紅包', fwork: '🎆 放煙火', horse: '🐎 馬到成功', shop: '🎲 開店大冒險', serve: '🍳 餐廳出餐', memo: '🃏 翻牌配對', catch: '🧺 接食材', sort: '🗂️ 食材分類快手', unit: '⚖️ 單位換算挑戰', recipe: '🍰 食譜步驟排序', ginger: '🍪 薑餅屋備料（12 月限定）' };
function adminAchievements(token) {
  auth_(token, true);
  const all = orderStatsAll_(false), names = (bootStatic_().teachers || []).slice();
  Object.keys(all.by).forEach(function (w) { if (names.indexOf(w) < 0) names.push(w); });
  const games = ['shop', 'serve', 'memo', 'catch', 'sort', 'unit', 'recipe'].concat(Object.keys(SEASON_GAMES_));
  PROP_CACHE_ = PropertiesService.getScriptProperties().getProperties();
  try {
    const list = names.map(function (w) {
      const t = all.by[w] || { total: 0, on: 0 }, v = statsView_(t, all.sem, huntFound_(w), w);
      const got = v.badges.filter(function (b) { return b.got; });
      const xp = { onTime: (t.on || 0) * 10, late: Math.max(0, (t.total || 0) - (t.on || 0)) * 3, badges: got.length * 20, eggs: (v.eggsFound || []).length * 5, games: v.game.xp || 0 };
      return { who: w, level: v.level, title: v.title, xp: xp, total: v.total || 0, rate: v.rate, streak: v.streak, eggs: (v.eggsFound || []).length,
        game: games.reduce(function (o, k) { o[k] = v.game[k] || 0; return o; }, {}),
        badges: got.map(function (b) { return { ico: b.ico, name: b.name, limited: !!b.limited }; }), nBadges: got.length,
        // 快拿到的徽章：還沒拿、有進度、差不多一半以上
        near: v.badges.filter(function (b) { return !b.got && !b.hidden && b.goal && b.cur && b.cur / b.goal >= 0.5; })
          .sort(function (a, b) { return b.cur / b.goal - a.cur / a.goal; }).slice(0, 3).map(function (b) { return { ico: b.ico, name: b.name, cur: b.cur, goal: b.goal, unit: b.unit || '' }; }) };
    });
    // 🎮 遊戲人氣：每個遊戲幾位老師過過關、幾位全破、總共過關幾次（12/25 以後才開始記次數）、最近一次是哪天
    const pop = games.map(function (k) {
      const o = { k: k, name: GAME_NAMES_[k] || k, players: 0, all: 0, clears: 0, last: '' };
      names.forEach(function (w) {
        const g = gameState_(w), m = g[k] || 0;
        if (m) o.players++; if (m >= GAME_STAGES_) o.all++;
        o.clears += (g.n && g.n[k]) || 0;
        const a = g.at && g.at[k]; if (a && a > o.last) o.last = a;
      });
      return o;
    });
    // 規則：全部徽章怎麼拿（隱藏徽章管理者看得到條件）
    const rules = badgesOf_({ total: 0, on: 0, sem: { n: 0, on: 0 }, streak: 0, best: 0, game: {} }).map(function (b) {
      const how = b.k === 'night' ? '晚上 10 點後送出過訂單' : b.k === 'dawn' ? '早上 7 點前送出過訂單' : String(b.how || '').replace(/；?\s*目前[^）]*/g, '').replace(/（已[^）]*）/g, '').replace(/（\s*）/g, '');
      return { ico: b.ico, name: b.name, how: how, fam: b.famName || '', hidden: !!b.hidden, limited: !!b.limited };
    });
    return { sem: all.sem, at: all.at, pop: pop, games: games.map(function (k) { return { k: k, name: GAME_NAMES_[k] || k }; }), stages: GAME_STAGES_, dailyCap: GAME_DAILY_CAP_,
      levels: LEVELS_.map(function (L, i) { return { lv: i + 1, xp: L[0], name: L[1], ico: L[2] }; }), rules: rules, list: list };
  } finally { PROP_CACHE_ = null; }
}


// =================== ☁️ 颱風／停課應變 ===================
/** 預覽：這幾天受影響的料單（照老師）、要通知廠商不用送的叫貨（照廠商，附電話） */
function adminStormPreview(token, from, to) {
  auth_(token, true);
  const a = parseDate_(from), b = parseDate_(to) || a;
  if (!a) throw new Error('請選日期。');
  if (b < a) throw new Error('結束日期不能早於開始日期。');
  const fa = dateStr_(a), fb = dateStr_(b), ords = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    const d = toDate_(r['使用日期']); if (!d) return;
    const ds = dateStr_(d); if (ds < fa || ds > fb || String(r['狀態'] || '').trim() === '已取消') return;
    const no = String(r['訂單編號'] || '').trim(); if (!no) return;
    const o = ords[no] = ords[no] || { no: no, date: ds, teacher: String(r['代訂對象老師'] || '').trim() || String(r['操作老師'] || '').trim(), time: String(r['上課時間'] || '').trim(), cls: String(r['上課班級'] || '').trim(), proj: String(r['實作項目'] || '').trim(), n: 0 };
    o.n++;
  });
  const vend = {};
  if (ss_().getSheetByName(SHEET.purchase)) purWithHist_(readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows, fa).forEach(function (r) {
    const d = toDate_(r['送貨日期']); if (!d) return;
    const ds = dateStr_(d); if (ds < fa || ds > fb) return;
    const v = String(r['廠商'] || '').trim(); if (!v) return;
    const x = vend[v] = vend[v] || { vendor: v, confirmed: false, items: {} };
    if (String(r['狀態'] || '').trim() !== '草稿') x.confirmed = true;
    const k = String(r['食材名稱'] || '').trim() + '|' + String(r['叫貨單位'] || '').trim();
    x.items[k] = (x.items[k] || 0) + (Number(r['叫貨量']) || 0);
  });
  const contacts = readVendorContacts_();
  return {
    from: fa, to: fb,
    orders: Object.keys(ords).map(function (k) { return ords[k]; }).sort(function (x, y) { return x.date.localeCompare(y.date) || x.time.localeCompare(y.time); }),
    vendors: Object.keys(vend).sort().map(function (v) {
      const x = vend[v], c = contacts[v] || {};
      return { vendor: v, confirmed: x.confirmed, phone: c.phone || '', fax: c.fax || '', person: c.person || '',
        items: Object.keys(x.items).map(function (k) { const p = k.split('|'); return { name: p[0], qty: Math.round(x.items[k] * 100) / 100, unit: p[1] }; }) };
    }),
  };
}

// =================== 🙋 許願箱＋💐 謝謝卡 ===================
const WISH_SHEET_ = '許願箱', WISH_HEADERS_ = ['ID', '時間', '老師', '類型', '內容', '狀態', '回覆', '回覆時間', '回覆人'];
const WISH_TYPES_ = ['想新增的食材', '想新增的器具', '系統功能建議', '其他', '謝謝卡'];
function wishRows_() {
  if (!ss_().getSheetByName(WISH_SHEET_)) return [];
  return readTable_(WISH_SHEET_, ['ID', '老師']).rows.map(function (r) {
    return { id: String(r['ID'] || ''), time: fmtDateTime_(r['時間']), teacher: String(r['老師'] || ''), type: String(r['類型'] || ''), text: String(r['內容'] || ''),
      status: String(r['狀態'] || ''), reply: String(r['回覆'] || ''), replyTime: fmtDateTime_(r['回覆時間']), replyBy: String(r['回覆人'] || ''), _row: r._row };
  }).filter(function (x) { return x.id && x.type !== CHAT_Q_ && x.type !== CHAT_A_; });   // 聊聊的對話不算建議
}
/** 老師：送出建議或謝謝卡（anon：匿名） */
const WISH_ANON_ = '（匿名）';
function submitWish(token, type, text, anon, anonIds) {
  const account = auth_(token, false, false, true);
  anon = !!anon && String(type) !== '謝謝卡';
  type = WISH_TYPES_.indexOf(String(type)) >= 0 ? String(type) : '其他';
  text = String(text || '').replace(/\r/g, '').trim().slice(0, 300);
  if (!text) throw new Error(type === '謝謝卡' ? '寫一句想說的話吧！' : '請寫下你的建議。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(WISH_SHEET_, WISH_HEADERS_);
    var id = 'W' + Date.now() + Math.random().toString(36).slice(2, 5);
    // 匿名：試算表只寫「（匿名）」，不記是誰（老師自己的裝置記得編號，才看得到回覆）
    appendRows_(WISH_SHEET_, [{ 'ID': id, '時間': new Date(), '老師': anon ? WISH_ANON_ : account, '類型': type, '內容': text, '狀態': type === '謝謝卡' ? '已收到' : '待處理' }], { '時間': 'yyyy/mm/dd hh:mm' });
  } finally {
    lock.releaseLock();
  }
  return getMyWishes(token, (Array.isArray(anonIds) ? anonIds : []).concat(anon ? [id] : []));
}
/** 老師：我送過的（最新的在前）；anonIds：這台裝置記得的匿名建議編號 */
function getMyWishes(token, anonIds) {
  const account = auth_(token, false, false, true);
  const mine = {};
  (Array.isArray(anonIds) ? anonIds : []).slice(-60).forEach(function (id) { mine[String(id)] = true; });
  return wishRows_().filter(function (x) { return x.teacher === account || (x.teacher === WISH_ANON_ && mine[x.id]); }).reverse().slice(0, 30)
    .map(function (x) { delete x._row; if (x.teacher === WISH_ANON_) x.anon = true; return x; });
}
/** 管理者：全部（最新的在前） */
function adminListWishes(token) {
  auth_(token, true);
  return wishRows_().reverse().slice(0, 200).map(function (x) { delete x._row; return x; });
}
/** 管理者：回覆、改狀態 */
function adminReplyWish(token, id, status, reply) {
  const who = auth_(token, true);
  const ST = ['待處理', '處理中', '已完成', '不採用', '已收到'];
  status = ST.indexOf(String(status)) >= 0 ? String(status) : '處理中';
  reply = String(reply || '').replace(/\r/g, '').trim().slice(0, 300);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(WISH_SHEET_, ['ID']);
    const r = t.rows.find(function (x) { return String(x['ID']) === String(id); });
    if (!r) throw new Error('找不到這則，可能已經被刪掉了。');
    setCell_(t, r._row, '狀態', status);
    if (reply !== String(r['回覆'] || '')) { setCell_(t, r._row, '回覆', reply); setCell_(t, r._row, '回覆時間', new Date()); setCell_(t, r._row, '回覆人', who); }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return adminListWishes(token);
}

// ---- 💌 給老師的留言：管理者在系統設定寫，老師登入時跳出來（存在指令碼屬性，不用另開分頁） ----
const NOTES_KEY_ = 'LOGIN_NOTES';
function notesAll_() {
  try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty(NOTES_KEY_) || '[]'); return Array.isArray(v) ? v : []; } catch (e) { return []; }
}
/** 這個帳號今天看得到的留言（在期間內、對象是全部或有他） */
function notesFor_(account) {
  const t = dateStr_(today_()), seen = notesSeen_(account);
  return notesAll_().filter(function (n) {
    return (!n.start || n.start <= t) && (!n.end || n.end >= t) && (!n.to || !n.to.length || n.to.indexOf(account) >= 0);
  }).map(function (n) { return { id: n.id, text: n.text, from: n.from, start: n.start, end: n.end, style: n.style || '', seen: !!seen[n.id] }; });
}
// 看過哪幾則記在伺服器（換電腦、換手機也不會再跳）
// 存成 { 留言id: '看的時間' }（舊的是 [id]，讀的時候換過來）
function notesSeenParse_(raw) {
  try {
    const v = JSON.parse(raw || '{}');
    if (Array.isArray(v)) { const o = {}; v.forEach(function (id) { o[id] = ''; }); return o; }
    return v && typeof v === 'object' ? v : {};
  } catch (e) { return {}; }
}
function notesSeen_(account) { return notesSeenParse_(PropertiesService.getScriptProperties().getProperty('NOTE_SEEN_' + account)); }
/** 老師按「收到」：記下看過了（只留還存在的留言） */
function markNotesSeen(token, ids) {
  const account = auth_(token, false, false, true);
  const live = notesAll_().map(function (n) { return n.id; }), old = notesSeen_(account), seen = {}, now = fmtDateTime_(new Date());
  Object.keys(old).forEach(function (id) { if (live.indexOf(id) >= 0) seen[id] = old[id]; });
  (ids || []).map(String).forEach(function (id) { if (live.indexOf(id) >= 0 && !seen[id]) seen[id] = now; });
  PropertiesService.getScriptProperties().setProperty('NOTE_SEEN_' + account, JSON.stringify(seen));
  return Object.keys(seen).length;
}
/** 管理者：全部留言，每則附上哪些老師看過（seenBy: [{ who, at }]） */
function adminListNotes(token) {
  auth_(token, true);
  return withSeenBy_(notesAll_());
}
function withSeenBy_(list) {
  const props = PropertiesService.getScriptProperties().getProperties(), by = {};
  Object.keys(props).forEach(function (k) {
    if (k.indexOf('NOTE_SEEN_') !== 0) return;
    const who = k.slice(10), m = notesSeenParse_(props[k]);
    Object.keys(m).forEach(function (id) { (by[id] = by[id] || []).push({ who: who, at: m[id] || '' }); });
  });
  return list.map(function (n) { return Object.assign({}, n, { seenBy: (by[n.id] || []).sort(function (a, b) { return String(a.at).localeCompare(String(b.at)); }) }); });
}
/** 管理者：新增／修改留言 n = { id?, text, from, start, end, to: [帳號]（空＝全部老師）, style } */
function adminSaveNote(token, n) {
  const account = auth_(token, true);
  n = n || {};
  const text = String(n.text || '').replace(/\r/g, '').trim().slice(0, 300);
  if (!text) throw new Error('請輸入留言內容。');
  const day = function (v) { v = String(v || '').trim(); if (!v) return ''; if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new Error('日期格式不對。'); return v; };
  const start = day(n.start), end = day(n.end);
  if (start && end && end < start) throw new Error('結束日期不能早於開始日期。');
  const to = (Array.isArray(n.to) ? n.to : []).map(function (x) { return clean_(x, 30); }).filter(Boolean).slice(0, 100);
  const style = ['', 'xmas', 'cny', 'moon', 'teacher', 'thanks', 'cheer', 'new'].indexOf(String(n.style || '')) >= 0 ? String(n.style || '') : '';
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    let list = notesAll_();
    const id = String(n.id || '') || 'N' + Date.now() + Math.random().toString(36).slice(2, 6);
    const o = { id: id, text: text, from: clean_(n.from, 30), start: start, end: end, to: to, style: style, by: account, at: fmtDateTime_(new Date()) };
    const i = list.findIndex(function (x) { return x.id === id; });
    if (i >= 0) list[i] = o; else list.unshift(o);
    // 太多就把已經過期最久的刪掉（屬性一格最多 9KB）
    const t = dateStr_(today_());
    while (list.length > 30 || JSON.stringify(list).length > 8500) {
      let k = -1;
      list.forEach(function (x, j) { if (x.end && x.end < t && (k < 0 || x.end < list[k].end)) k = j; });
      if (k < 0) k = list.length - 1;
      if (list[k].id === id) throw new Error('留言太多了，請先刪掉幾則舊的。');
      list.splice(k, 1);
    }
    PropertiesService.getScriptProperties().setProperty(NOTES_KEY_, JSON.stringify(list));
    return withSeenBy_(list);
  } finally {
    lock.releaseLock();
  }
}
function adminDeleteNote(token, id) {
  auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const list = notesAll_().filter(function (x) { return x.id !== String(id || ''); });
    PropertiesService.getScriptProperties().setProperty(NOTES_KEY_, JSON.stringify(list));
    return withSeenBy_(list);
  } finally {
    lock.releaseLock();
  }
}

/** 管理者：校隊帳號清單 */
function adminListCrew(token) {
  auth_(token, true);
  const t = readTable_(SHEET.accounts, ['帳號', '啟用']);
  if (t.cols['校隊'] === undefined) return [];
  return t.rows.filter(function (r) { return isTrue_(r['校隊']); }).map(function (r) {
    return { account: String(r['帳號']).trim(), enabled: isTrue_(r['啟用']), canOrder: isTrue_(r['可訂貨']) };
  });
}

/** 管理者：新增校隊帳號（預設密碼 0000，第一次登入要改密碼）、停用／啟用、重設密碼、刪除（要先停用） */
function adminSetCrew(token, account, action) {
  auth_(token, true);
  account = clean_(account, 30);
  if (!account) throw new Error('請輸入校隊的名字。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(sheet_(SHEET.accounts), ['校隊']);
    const t = readTable_(SHEET.accounts, ['帳號', '密碼', '啟用']);
    const r = t.rows.find(function (x) { return String(x['帳號']).trim() === account; });
    if (action === 'add') {
      if (r && !isTrue_(r['校隊'])) throw new Error('「' + account + '」已經是老師的帳號，請換一個名字（例如加上「校隊」）。');
      if (r) setCells_(t, r._row, { '啟用': true });
      else appendRows_(SHEET.accounts, [{ '帳號': account, '密碼': pwEnc_(DEFAULT_PASSWORD), '啟用': true, '校隊': true }]);
      if (r) setCell_(t, r._row, '校隊', true);
    } else {
      if (!r || !isTrue_(r['校隊'])) throw new Error('找不到校隊帳號「' + account + '」。');
      if (action === 'order-on' || action === 'order-off') {
        ensureHeaders_(sheet_(SHEET.accounts), ['可訂貨']);
        const t2 = readTable_(SHEET.accounts, ['帳號']);
        setCell_(t2, r._row, '可訂貨', action === 'order-on');
      } else if (action === 'disable') setCell_(t, r._row, '啟用', false);
      else if (action === 'enable') setCell_(t, r._row, '啟用', true);
      else if (action === 'delete') {
        if (isTrue_(r['啟用'])) throw new Error('請先按「停用」再刪除「' + account + '」。');
        deleteRows_(t.sheet, [r._row]);
      } else if (action === 'reset') {
        wrSet_(t.sheet.getRange(r._row, t.cols['密碼']), [[pwEnc_(DEFAULT_PASSWORD)]], '@');
      } else throw new Error('不明的動作。');
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  CacheService.getScriptCache().removeAll(['crewAccounts', 'crewAccounts2']);
  try { CacheService.getScriptCache().remove(BOOT_CACHE_KEY); } catch (e) {}
  return adminListCrew(token);
}

function ensureSheet_(name, headers) {
  let sh = ss_().getSheetByName(name);
  if (!sh) {
    sh = ss_().insertSheet(name);
    wrSet_(sh.getRange(1, 1, 1, headers.length), [headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    try { CacheService.getScriptCache().remove(BOOT_CACHE_KEY); } catch (e) {}   // 「缺少分頁」提醒要重算
  }
  return sh;
}

function readMyLessonRows_() {
  return memo_('readMyLessonRows_', readMyLessonRowsRaw_).map(function (o) { return Object.assign({}, o); });
}
function readMyLessonRowsRaw_() {
  const sh = ss_().getSheetByName(SHEET.myLessons);
  if (!sh || sh.getLastRow() < 2) return [];
  return readTable_(SHEET.myLessons, ['老師', '類型', '時段', '課程']).rows.map(function (r) {
    const d = toDate_(r['日期']);
    return {
      row: r._row, teacher: String(r['老師']).trim(), type: String(r['類型']).trim() === '單次' ? '單次' : '每週',
      day: '一二三四五'.indexOf(String(r['星期'] || '').replace(/星期|週/g, '').trim()), date: d ? dateStr_(d) : '',
      session: String(r['時段']).trim(), course: String(r['課程'] || '').trim(),
      className: String(r['班級'] || '').trim(), room: String(r['教室'] || '').trim(),
    };
  }).filter(function (x) { return x.teacher && SESSIONS.indexOf(x.session) >= 0; });
}

/** 放假日：[{ row, from, to, name, kinds }]（日期是 yyyy-MM-dd，一次執行只讀一次）；kinds＝只有這些班別放假（空的＝全校） */
let holidayCache_ = null;
function readHolidays_() {
  if (holidayCache_) return holidayCache_;
  const sh = ss_().getSheetByName(SHEET.holidays);
  holidayCache_ = !sh || sh.getLastRow() < 2 ? [] : readTable_(SHEET.holidays, ['開始日期']).rows.map(function (r) {
    const a = toDate_(r['開始日期']), b = toDate_(r['結束日期']) || a;
    return a ? { row: r._row, from: dateStr_(a), to: dateStr_(b < a ? a : b), name: String(r['名稱'] || '').trim() || '放假', kinds: holKinds_(r['班別']) } : null;
  }).filter(Boolean).sort(function (x, y) { return x.from < y.from ? -1 : 1; });
  return holidayCache_;
}
/** 「正規班、特教班」或陣列 → ['正規班', '特教班']（看不懂的不要） */
function holKinds_(v) {
  const a = Array.isArray(v) ? v : String(v || '').split(/[、,，\/\s]+/);
  return CLASS_TYPES.filter(function (k) { return a.indexOf(k) >= 0; });
}
/** 這天全校放假的話回傳名稱，不然回傳空字串（只有某些班別放假的不算，那個用 holidayFor_） */
function holidayOf_(ds) {
  const h = readHolidays_().find(function (x) { return !x.kinds.length && ds >= x.from && ds <= x.to; });
  return h ? h.name : '';
}
/** 這堂課那天放不放假：全校放假，或這個班的班別放假（例如寒假只有正規班放，輪調班照常）→ 名稱或空字串 */
function holidayFor_(ds, className, course) {
  const all = holidayOf_(ds); if (all) return all;
  const h = readHolidays_().find(function (x) { return x.kinds.length && ds >= x.from && ds <= x.to && classInKinds_(className, course, x.kinds); });
  return h ? h.name : '';
}
/** 一堂課的班別（好幾班合上的都看）是不是全部都在 kinds 裡；有一班照常上就不算放假 */
function classInKinds_(className, course, kinds) {
  const T = memo_('holTypes', function () { return { hints: classTypeHints_(), ov: classTypeOverrides_() }; }), ks = classKeys_(className);
  return (ks.length ? ks : ['']).every(function (k) { return kinds.indexOf(classTypeOf_(k, course, T.hints, T.ov)) >= 0; });
}
/** from～to 之間的放假日（給畫面顯示） */
function holidaysBetween_(from, to) {
  const a = dateStr_(from), b = dateStr_(to);
  return readHolidays_().filter(function (x) { return x.to >= a && x.from <= b; });
}

/** 管理者：from～to 課表上有哪些班別、各是哪幾班（設定「只有某些班別放假」時看得到是哪些班）→ [{ kind, classes }] */
function adminHolidayKinds(token, from, to) {
  auth_(token, true);
  fastReads_();
  const a = parseDate_(from), b0 = parseDate_(to) || a;
  if (!a || b0 < a) return [];
  const b = (b0 - a) / 864e5 > 62 ? addDays_(a, 62) : b0, hints = classTypeHints_(), ov = classTypeOverrides_(), by = {};
  lessonsBetween_(a, b, null).forEach(function (x) {
    classKeys_(x.className).forEach(function (c) { const k = classTypeOf_(c, x.course, hints, ov); (by[k] = by[k] || {})[classNo_(c) || c] = 1; });
  });
  return CLASS_TYPES.filter(function (k) { return by[k]; }).map(function (k) { return { kind: k, classes: Object.keys(by[k]).sort() }; });
}

/** 管理者：from～to 還沒取消的訂單（颱風假、臨時停課要一起取消的），給畫面預覽。kinds＝只看這些班別 */
function adminHolidayOrders(token, from, to, kinds) {
  auth_(token, true);
  const ks = holKinds_(kinds);
  const a = parseDate_(from), b = parseDate_(to) || a;
  if (!a) return [];
  const map = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期', '狀態']).rows.forEach(function (r) {
    const d = toDate_(r['使用日期']);
    if (!d || d < a || d > b || String(r['狀態']).trim() === '已取消') return;
    if (ks.length && !classInKinds_(r['上課班級'], r['實作項目'], ks)) return;
    const no = String(r['訂單編號']).trim();
    map[no] = map[no] || { orderNo: no, date: dateStr_(d), className: String(r['上課班級'] || ''), teacher: String(r['代訂對象老師'] || r['操作老師'] || ''),
      project: String(r['實作項目'] || ''), status: String(r['狀態'] || '') };
  });
  return Object.keys(map).map(function (k) { return map[k]; }).sort(function (x, y) { return x.date < y.date ? -1 : x.date > y.date ? 1 : 0; });
}

/** 管理者：新增放假日（from～to，名稱），回傳全部放假日。cancel = true：這幾天的訂單一起取消（颱風假、臨時停課）。kinds＝只有這些班別放假（空的＝全校） */
function adminAddHoliday(token, from, to, name, cancel, kinds) {
  const who = auth_(token, true), ks = holKinds_(kinds);
  if (Array.isArray(kinds) && kinds.length && !ks.length) throw new Error('班別不正確，請重新整理再試一次。');
  const a = parseDate_(from), b = parseDate_(to) || a;
  if (!a) throw new Error('請選擇放假日期。');
  if (b < a) throw new Error('結束日期不能早於開始日期。');
  const n = clean_(name, 30);
  if (!n) throw new Error('請填寫放假名稱，例如：國慶日、校慶補假。');
  let canceled = 0;
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.holidays, HOLIDAY_HEADERS);
    if (ks.length) ensureHeaders_(sheet_(SHEET.holidays), ['班別']);
    appendRows_(SHEET.holidays, [{ '開始日期': a, '結束日期': b, '名稱': n, '班別': ks.join('、') }], { '開始日期': 'yyyy-mm-dd', '結束日期': 'yyyy-mm-dd' });
    if (cancel) {
      const t = readTable_(SHEET.orders, ['訂單編號', '使用日期', '狀態']), nos = {};
      t.rows.forEach(function (r) {
        const d = toDate_(r['使用日期']);
        if (!d || d < a || d > b || String(r['狀態']).trim() === '已取消') return;
        if (ks.length && !classInKinds_(r['上課班級'], r['實作項目'], ks)) return;
        setCell_(t, r._row, '狀態', '已取消');
        nos[String(r['訂單編號']).trim()] = true;
      });
      Object.keys(nos).forEach(function (no) { logOrderEdit_(no, who, ['整張取消（' + n + '停課）'], n); });
      SpreadsheetApp.flush();
      canceled = Object.keys(nos).length;
    }
  } finally {
    lock.releaseLock();
  }
  holidayCache_ = null;
  const list = readHolidays_();
  list.canceled = canceled;
  return cancel ? { list: list, canceled: canceled } : list;
}

/** 管理者：刪除放假日（expect 是畫面上看到的開始日期，避免刪錯列） */
function adminDeleteHoliday(token, row, expectFrom) {
  auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEET.holidays);
    const t = readTable_(SHEET.holidays, ['開始日期']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    if (!r || !toDate_(r['開始日期']) || dateStr_(toDate_(r['開始日期'])) !== expectFrom) throw new Error('放假日已經被改過，請重新整理再試一次。');
    deleteRows_(sh, [r._row]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  holidayCache_ = null;
  return readHolidays_();
}

/** from～to 之間每一天的課（學校課表＋老師自訂），teacher = null 是全部老師 */
function lessonsBetween_(from, to, teacher) {
  const sched = readSchedule_(), mine = readMyLessonRows_();
  const out = [];
  // 國技班：每週輪流的老師，照「國技排班」分頁的日期
  readGuoji_().forEach(function (g) {
    if (!g.need || !g.teacher || (teacher && g.teacher !== teacher)) return;
    const d = parseDate_(g.date);
    if (!d || d < from || d > to || d.getDay() === 0 || d.getDay() === 6) return;
    out.push({ teacher: g.teacher, date: g.date, session: g.session, course: g.practice || g.topic || '國技實作', className: g.className, room: g.room, source: '國技', row: g.row });
  });
  for (let d = new Date(from); d <= to; d = addDays_(d, 1)) {
    const idx = d.getDay() - 1;   // 週一 = 0
    if (idx < 0 || idx > 4) continue;
    const ds = dateStr_(d);
    sched.forEach(function (x) {
      if ((x.from && ds < x.from) || (x.to && ds > x.to)) return;   // 彈性課程：只有開始～結束日期那幾週
      if (altWeekOff_(x.alt, ds)) return;   // 隔週上課：這週不上
      if (x.day === idx && (!teacher || x.teacher === teacher)) {
        out.push({ teacher: x.teacher, date: ds, session: x.session, course: x.course, className: x.className, room: x.room, period: x.period || '', source: '課表' });
      }
    });
    mine.forEach(function (x) {
      if (teacher && x.teacher !== teacher) return;
      if ((x.type === '每週' && x.day === idx) || (x.type === '單次' && x.date === ds)) {
        out.push({ teacher: x.teacher, date: ds, session: x.session, course: x.course, className: x.className, room: x.room, source: '自訂', row: x.row });
      }
    });
  }
  if (classMoves_().length) out.forEach(function (x) {   // 🔀 只有那天停課／換教室的課
    const m = classMoveOf_(x.date, x.session, x.teacher, x.className, x.room); if (!m) return;
    x.moveWhy = m.w; x.roomFrom = x.room;
    if (m.to) { x.moved = true; x.room = m.to; } else x.stopped = true;
  });
  return out;
}

function sessionOf_(classTime) {
  const t = String(classTime || '');
  return t.indexOf('晚上') === 0 ? '晚上' : t.indexOf('下午') === 0 ? '下午' : '上午';
}

/** 每堂課加上 status：ordered（同老師、同一天、同時段有訂單）／skipped（按了不用訂貨）／todo */
/** 班級字串拆成一班一班：「109/309/308」「309、310」→ ['109','309','308'] */
function classTokens_(s) {
  return String(s || '').replace(/[／、，,；;\s]+/g, '/').split('/').map(function (x) { return x.trim(); }).filter(function (x) { return /^\d{3}$/.test(x); });
}
/** 這堂課有沒有被同週、同老師、寫了好幾班的訂單一起叫了料 */
function mergedOrderOf_(x, list) {
  const mine = classTokens_(x.className);
  if (!mine.length) return null;
  const d = parseDate_(x.date); if (!d) return null;
  const mon = dateStr_(addDays_(d, -((d.getDay() + 6) % 7))), fri = dateStr_(addDays_(parseDate_(mon), 4));
  return list.filter(function (o) {
    if (o.teacher !== x.teacher || o.date < mon || o.date > fri || (o.date === x.date && o.session === x.session)) return false;
    const toks = classTokens_(o.className);
    return toks.length >= 2 && mine.some(function (c) { return toks.indexOf(c) >= 0; });
  })[0] || null;
}
/** 合併在別天那張的課：{ status:'ordered', merged, orders }；沒有就 null（總課表、我的課、未叫料名單都用這個） */
function mergedStatus_(x, list) {
  const m = mergedOrderOf_(x, list);
  return m ? { status: 'ordered', merged: { orderNo: m.orderNo, date: m.date, project: m.project }, orders: [{ project: m.project + '（合併在 ' + shortDateTw_(parseDate_(m.date)) + ' 那張）', status: m.status, orderNo: m.orderNo }] } : null;
}
function lessonsWithStatus_(from, to, teacher, st0) {
  const lessons = lessonsBetween_(from, to, teacher);
  const st = st0 || lessonStatusMaps_(from, to), have = st.have, skip = st.skip, manual = st.manual;
  let cls = [];
  try { cls = boardClosed_(typeof from === 'string' ? from : dateStr_(from), typeof to === 'string' ? to : dateStr_(to)); } catch (e) {}   // 看板公告停課的教室
  // 同一位老師同一天同時段有兩堂課時，只要一張訂單（也只算一次）
  const seen = {};
  return lessons.filter(function (x) {
    const k = x.teacher + '|' + x.date + '|' + x.session + '|' + x.course;
    if (seen[k]) return false;
    seen[k] = true;
    return true;
  }).map(function (x) {
    const k = x.teacher + '|' + x.date + '|' + x.session;
    const hol = holidayFor_(x.date, x.className, x.course);
    const nw = have[k] || manual[k] || skip[k] || hol ? '' : noOrderWordOf_(x.course, x.room);   // 餐服、烘焙概論…不用叫料
    x.status = have[k] || manual[k] ? 'ordered' : skip[k] ? 'skipped' : hol ? 'holiday' : nw ? 'skipped' : 'todo';
    // 一張訂單寫了好幾班（例如 12/14 那張寫「109/309/308」，一次叫整週的料）：同一週、同一位老師、班級有對到的其他堂課也算已叫料
    if (x.status === 'todo' && st.list) {
      const m = mergedStatus_(x, st.list);
      if (m) Object.assign(x, m);
    }
    if (x.status === 'skipped' && typeof skip[k] === 'string') x.skipNote = skip[k];
    if (nw) { x.skipNote = '不用叫料的課（' + nw + '）'; x.autoSkip = true; }
    if (x.stopped && x.status === 'todo') { x.status = 'skipped'; x.autoSkip = x.moveWhy + '停課'; x.skipNote = x.moveWhy + '停課，不用叫料'; }   // 🔀 停課
    if (x.moved && x.room === PLAIN_ROOM && x.status === 'todo') { x.status = 'skipped'; x.autoSkip = '改在普通教室'; x.skipNote = '改在普通教室上課，不用叫料'; }
    if (x.status === 'todo') {   // 🔧 看板公告停課（評鑑、維修…）的課：不用叫料
      const cl = boardClosedLesson_(x, cls);
      if (cl) { const w = /停課/.test(cl.word) ? cl.word : cl.word + '停課'; x.status = 'skipped'; x.skipNote = w + '，不用叫料' + (cl.text ? '（' + cl.text.slice(0, 40) + '）' : ''); x.autoSkip = w; x.closed = w; }
    }
    if (have[k]) x.orders = have[k].map(function (o) { return { project: o.project, status: o.status, orderNo: o.orderNo, career: !!o.career }; });   // 我的課顯示訂了什麼（例如巧克力餅乾）
    if (hol) x.holiday = hol;
    return x;
  });
}

// ---- 老師：我的課（未訂貨課程、不用訂貨、自訂上課時間） ----

/** 我接下來可以訂貨的課（最早可訂日期～30 天內）、學校課表、我自訂的課 */
/** 「我的課」看誰的課：老師只能看自己；管理者可以傳 as 看任何一位老師（課表上的名字也可以） */
function lessonAccount_(token, as) {
  const account = auth_(token);
  as = clean_(as, 30);
  if (!as || as === account) return account;
  if (!isAdmin_(account)) throw new Error('只有管理者可以查看別的老師的課。');
  return as;
}

function getMyLessons(token, as) { return prof_('getMyLessons', function () { const r = getMyLessons0_(token, as); supaSnap_(token, 'L', String(as || ''), r); return r; }); }
function getMyLessons0_(token, as) {
  fastReads_();
  mirrorPrefetch_([SHEET.schedule, SHEET.myLessons, SHEET.orders, '放假日']);
  const account = lessonAccount_(token, as);
  const now = new Date();
  const from = earliestClassDate_(now);
  const to = addDays_(today_(), MAX_DAYS_AHEAD);
  const firstWeekEnd = addDays_(from, 4);
  const deadline = addDays_(from, -7 + (lockRule_().wd - 1));
  const wk0 = addDays_(today_(), -((today_().getDay() + 6) % 7));   // 這週一：未對應的訂單從這週開始找（鎖單的這週也算）
  const st = lessonStatusMaps_(wk0 < from ? wk0 : from, to);
  let early = [];   // 🔓 臨時開放的日子：已經過截止，也列出來讓老師按「去訂貨」
  myOpens_(account).forEach(function (o) {
    const b = parseDate_(o.to), e = b < from ? b : addDays_(from, -1), a = parseDate_(o.from);
    if (a <= e) lessonsWithStatus_(a, e, account, st).forEach(function (x) { if (!early.some(function (y) { return y.date === x.date && y.session === x.session && y.className === x.className && y.room === x.room; })) early.push(x); });
  });
  const lessons = early.concat(lessonsWithStatus_(from, to, account, st)).sort(function (a, b) {
    return a.date === b.date ? SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session) : (a.date < b.date ? -1 : 1);
  });
  const todoNext = lessons.filter(function (x) { return x.status === 'todo' && parseDate_(x.date) >= from && parseDate_(x.date) <= firstWeekEnd; }).length;
  return {
    lessons: lessons,
    nextWeek: { from: dateStr_(from), to: dateStr_(firstWeekEnd), deadline: shortDateTw_(deadline) + ' ' + lockTime_(), todo: todoNext },
    school: readSchedule_().filter(function (x) { return x.teacher === account; }),
    mine: readMyLessonRows_().filter(function (x) { return x.teacher === account; }),
    holidays: holidaysBetween_(from, to),
    teacher: account,
    schoolRows: isAdmin_(auth_(token)) ? scheduleRowsOf_(account) : null,
    guojiRows: isAdmin_(auth_(token)) ? guojiRowsOf_(account) : null,
    line: { enabled: !!PropertiesService.getScriptProperties().getProperty('LINE_TOKEN'), bound: !!lineUserOf_(account) },
    unmatched: unmatchedOrders_(account, wk0 < from ? wk0 : from, to, st),
  };
}

/** 班級裡的三位數班號：「僑生輪調班315」→ 315、「１０７．１１０」→ 107、110；「國技19」沒有三位數 → 空的（不比班級） */
function classNums_(s) {
  return String(s == null ? '' : s).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).match(/\d{3}/g) || [];
}
/** 班級對不對得上：「213/214」和「213」算對得上（拆開來有一樣的） */
function sameClass_(a, b) {
  const sp = function (v) { return String(v || '').split(/[\/、,，\s]+/).map(function (x) { return x.trim(); }).filter(Boolean); };
  const x = sp(a), y = sp(b);
  if (!x.length || !y.length) return true;   // 沒填班級的不算錯
  return x.some(function (v) { return y.indexOf(v) >= 0; });
}

/**
 * 老師的訂單對不到課表（我的課「未對應」）：reason 'time'＝那天那個時段沒有這位老師的課；'class'＝時間對得到但班級不一樣。
 * cands：同一週這位老師的課，給老師選「其實是哪一堂」。
 */
function unmatchedOrders_(teacher, from, to, st) {
  const les = lessonsBetween_(from, to, teacher);
  const weekOf = function (ds) { const d = parseDate_(ds); return dateStr_(addDays_(d, -((d.getDay() + 6) % 7))); };
  const out = [];
  st.list.forEach(function (o) {
    if (o.teacher !== teacher || o.status === '已取消') return;
    const same = les.filter(function (x) { return x.date === o.date && x.session === o.session; });
    const reason = !same.length ? 'time' : same.some(function (x) { return sameClass_(x.className, o.className); }) ? '' : 'class';
    if (!reason) return;
    const wk = weekOf(o.date);
    // 時間對不到、但管理者已經在總課表把那週的課手動標成「已叫料」：管理者處理過了，不再列
    if (reason === 'time' && les.some(function (x) { return weekOf(x.date) === wk && st.manual[teacher + '|' + x.date + '|' + x.session]; })) return;
    const seen = {};
    out.push({ orderNo: o.orderNo, date: o.date, session: o.session, classTime: o.classTime, className: o.className, room: o.room, project: o.project, status: o.status,
      reason: reason, week: wk, locked: isLocked_(parseDate_(o.date)),
      cands: les.filter(function (x) {
        const k = x.date + '|' + x.session + '|' + x.className;
        if (weekOf(x.date) !== wk || seen[k]) return false;
        return (seen[k] = true);
      }).map(function (x) { return { date: x.date, session: x.session, course: x.course, className: x.className, room: x.room }; })
        .sort(function (a, b) { return a.date === b.date ? SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session) : (a.date < b.date ? -1 : 1); }) });
  });
  return out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
}

/**
 * 老師把訂單對到正確的課：只改上課資訊（日期、星期、時段、班級、教室），食材數量不動；鎖單後也可以（管理者看得到修改紀錄）。
 * 改日期只能在同一週，而且訂單還沒叫貨（已叫貨的改日期會對不上叫貨單，請管理者處理）。
 */
function fixOrderLesson(token, orderNo, lesson, as) {
  const account = lessonAccount_(token, as);
  orderNo = clean_(orderNo, 30);
  lesson = lesson || {};
  const d = parseDate_(lesson.date), session = String(lesson.session || '').trim();
  if (!orderNo || !d || SESSIONS.indexOf(session) < 0) throw new Error('資料不正確，請重新整理。');
  // 只能選自己課表上的課
  const mon = addDays_(d, -((d.getDay() + 6) % 7));
  const L = lessonsBetween_(d, d, account).filter(function (x) { return x.session === session && String(x.className || '') === String(lesson.className || '') && String(x.room || '') === String(lesson.room || ''); })[0];
  if (!L) throw new Error('課表上找不到這堂課，請重新整理。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  let before, changes = [];
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '狀態']);
    const rows = t.rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo; });
    if (!rows.length) throw new Error('找不到訂單 ' + orderNo + '。');
    const r0 = rows[0];
    if (String(r0['操作老師'] || '').trim() !== account && String(r0['代訂對象老師'] || '').trim() !== account && !isAdmin_(auth_(token))) throw new Error('只能修改自己的訂單。');
    const active = rows.filter(function (r) { return String(r['狀態']).trim() !== '已取消'; });
    if (!active.length) throw new Error('這張訂單已取消。');
    before = groupOrders_(rows, null)[0];
    const od = toDate_(r0['使用日期']);
    const set = {};
    if (!od || dateStr_(od) !== dateStr_(d)) {
      if (!od || dateStr_(addDays_(od, -((od.getDay() + 6) % 7))) !== dateStr_(mon)) throw new Error('只能對到同一週的課；要換到別週，請在 LINE 打「調課」送給管理者同意。');
      if (active.some(function (r) { return String(r['狀態']).trim() !== '待處理' && String(r['狀態']).trim() !== '已審核'; })) throw new Error('這張訂單已經叫貨了，請在 LINE 打「調課」送給管理者同意（貨照原本日期送，先放冰箱）。');
      set['使用日期'] = d; set['星期'] = '星期' + WEEKDAY[d.getDay()];
    }
    if (sessionOf_(r0['上課時間']) !== session) set['上課時間'] = session;
    if (String(r0['上課班級'] || '').trim() !== String(L.className || '').trim() && L.className) set['上課班級'] = clean_(L.className, 30);
    if (String(r0['上課教室'] || '').trim() !== String(L.room || '').trim() && L.room) set['上課教室'] = clean_(L.room, 20);
    if (!Object.keys(set).length) return { ok: true, changed: false };
    const vg = set['使用日期'] ? readVendorGroups_() : null;
    rows.forEach(function (r) {
      Object.keys(set).forEach(function (k) { if (t.cols[k] !== undefined) setCell_(t, r._row, k, set[k]); });
      if (set['使用日期'] && t.cols['送貨組別'] !== undefined && String(r['食材ID']).trim() !== TOOL_ID) {
        setCell_(t, r._row, '送貨組別', deliveryGroup_(groupVendor_(String(r['廠商'] || '').trim()), d.getDay(), vg));
      }
      if (set['使用日期'] && t.cols['使用日期'] !== undefined) t.sheet.getRange(r._row, t.cols['使用日期']).setNumberFormat('yyyy-mm-dd');
    });
    SpreadsheetApp.flush();
    try { changes = diffOrders_(before, orderOf_(orderNo)); const by = auth_(token); logOrderEdit_(orderNo, by, changes, by === account ? '老師在我的課對應課表' : '管理者對應課表'); } catch (e) { console.error(e.message); }
  } finally {
    lock.releaseLock();
  }
  return { ok: true, changed: true, changes: changes };
}

/** 標記／取消「不用訂貨」：date = yyyy-mm-dd，session = 上午／下午／晚上 */
function setNoOrder(token, date, session, course, skip, as, reason) {
  const account = lessonAccount_(token, as), who = auth_(token);
  reason = clean_(reason, 80);
  const d = parseDate_(date);
  if (!d || SESSIONS.indexOf(session) < 0) throw new Error('資料不正確，請重新整理。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SHEET.skips, SKIP_HEADERS);
    const t = readTable_(SHEET.skips, ['老師', '日期', '時段']);
    const same = t.rows.filter(function (r) {
      const rd = toDate_(r['日期']);
      return String(r['老師']).trim() === account && rd && dateStr_(rd) === dateStr_(d) && String(r['時段']).trim() === session;
    });
    if (skip && !same.length) {
      ensureHeaders_(sh, SKIP_HEADERS);
      appendRows_(SHEET.skips, [{ '老師': account, '日期': d, '時段': session, '課程': clean_(course, 40), '標記時間': new Date(), '備註': reason ? '不用訂貨原因：' + reason : '', '標記人': who }],
        { '日期': 'yyyy-mm-dd', '標記時間': 'yyyy/mm/dd hh:mm' });
    }
    if (!skip && same.length) deleteRows_(sh, same.map(function (r) { return r._row; }));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getMyLessons(token, as);
}

/** 老師自己新增上課時間（例如夜間部）。l: { type: '每週'|'單次', weekday: '一'~'五', date, session, course, className, room } */
function addMyLesson(token, l, as) {
  const account = lessonAccount_(token, as);
  l = l || {};
  const type = l.type === '單次' ? '單次' : '每週';
  const session = String(l.session || '').trim();
  const course = clean_(l.course, 30);
  if (SESSIONS.indexOf(session) < 0) throw new Error('請選擇上課時段（上午／下午／晚上）。');
  if (!course) throw new Error('請填寫課程或實習項目。');
  let weekday = '', date = '';
  if (type === '每週') {
    weekday = String(l.weekday || '').trim();
    if ('一二三四五'.indexOf(weekday) < 0 || weekday.length !== 1) throw new Error('請選擇星期幾（週一～週五）。');
  } else {
    date = parseDate_(l.date);
    if (!date) throw new Error('請選擇日期。');
    if (date.getDay() === 0 || date.getDay() === 6) throw new Error('日期是週末，廠商不送貨，請改選平日。');
  }
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureSheet_(SHEET.myLessons, MY_LESSON_HEADERS);
    appendRows_(SHEET.myLessons, [{
      '老師': account, '類型': type, '星期': weekday, '日期': date || '', '時段': session,
      '課程': course, '班級': clean_(l.className, 30), '教室': clean_(l.room, 20), '建立時間': new Date(),
    }], { '日期': 'yyyy-mm-dd', '建立時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getMyLessons(token, as);
}

function deleteMyLesson(token, row, as) {
  const account = lessonAccount_(token, as);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.myLessons, ['老師']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    if (!r || String(r['老師']).trim() !== account) throw new Error('找不到這堂課，請重新整理。');
    deleteRows_(t.sheet, [r._row]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getMyLessons(token, as);
}

// ---- 管理者：修改學校課表（「課表」分頁） ----

// ---- 國技排班（國技班每週輪流上課的老師、實作名稱） ----

function readGuoji_() {
  return memo_('readGuoji_', readGuojiRaw_).map(function (o) { return Object.assign({}, o); });
}
function readGuojiRaw_() {
  const sh = ss_().getSheetByName(SHEET.guoji);
  if (!sh || sh.getLastRow() < 2) return [];
  return readTable_(SHEET.guoji, ['日期', '時段', '班級', '老師']).rows.map(function (r) {
    const d = toDate_(r['日期']);
    return {
      row: r._row, date: d ? dateStr_(d) : '', session: String(r['時段']).trim(), className: String(r['班級']).trim(),
      topic: String(r['核心主題'] || '').trim(), practice: String(r['實作名稱'] || '').trim(), teacher: String(r['老師']).trim(),
      room: String(r['教室'] || '').trim(), note: String(r['備註'] || '').trim(),
      need: r['需要訂貨'] === undefined || r['需要訂貨'] === '' || isTrue_(r['需要訂貨']),
    };
  }).filter(function (g) { return g.date && SESSIONS.indexOf(g.session) >= 0; });
}

/** 管理者：某位老師接下來的國技排班（含已取消的） */
function guojiRowsOf_(teacher) {
  const from = addDays_(today_(), -7);
  return readGuoji_().filter(function (g) { return g.teacher === teacher && parseDate_(g.date) >= from; })
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
}

/**
 * 管理者匯入國技排班表。rows: [{ date, session, className, topic, practice, teacher, room, note }]
 * 檔案裡有的班級，原本的排班整個換成新的（其他班級不動）。
 */
function adminImportGuoji(token, rows) {
  auth_(token, true);
  if (!Array.isArray(rows) || !rows.length) throw new Error('沒有可以匯入的排班。');
  if (rows.length > 3000) throw new Error('一次最多匯入 3000 週。');
  const clean = rows.map(function (x, i) {
    const d = parseDate_(x.date);
    if (!d) throw new Error('第 ' + (i + 1) + ' 筆的日期不正確。');
    const session = String(x.session || '').trim();
    if (SESSIONS.indexOf(session) < 0) throw new Error('第 ' + (i + 1) + ' 筆的時段不正確。');
    const className = clean_(x.className, 30), teacher = clean_(x.teacher, 30);
    if (!className || !teacher) throw new Error('第 ' + (i + 1) + ' 筆缺少班級或老師。');
    return { '日期': d, '時段': session, '班級': className, '核心主題': clean_(x.topic, 30), '實作名稱': clean_(x.practice, 60),
      '老師': teacher, '教室': clean_(x.room, 20), '備註': clean_(x.note, 100), '需要訂貨': true, '匯入時間': new Date() };
  });
  const classes = {};
  clean.forEach(function (r) { classes[r['班級']] = true; });
  const lock = scriptLock_();
  lock.waitLock(30000);
  let removed = 0;
  try {
    const sh = ensureSheet_(SHEET.guoji, GUOJI_HEADERS);
    if (sh.getLastRow() >= 2) {
      const old = readTable_(SHEET.guoji, ['班級']).rows.filter(function (r) { return classes[String(r['班級']).trim()]; });
      removed = old.length;
      if (old.length) deleteRows_(sh, old.map(function (r) { return r._row; }));
    }
    appendRows_(SHEET.guoji, clean, { '日期': 'yyyy-mm-dd', '匯入時間': 'yyyy/mm/dd hh:mm' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const accounts = {};
  readTable_(SHEET.accounts, ['帳號']).rows.forEach(function (r) { accounts[String(r['帳號']).trim()] = true; });
  const noAccount = {};
  clean.forEach(function (r) { if (!accounts[r['老師']]) noAccount[r['老師']] = true; });
  return { added: clean.length, removed: removed, classes: Object.keys(classes).length, noAccount: Object.keys(noAccount) };
}

/** 管理者：某一週的國技課換老師、取消或恢復。action: 'teacher' | 'cancel' | 'restore' */
function adminUpdateGuoji(token, row, expect, action, teacherName, as) {
  const admin = auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.guoji, ['日期', '班級', '老師']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    const d = r ? toDate_(r['日期']) : null;
    if (!r || !expect || !d || dateStr_(d) !== expect.date || String(r['班級']).trim() !== expect.className) {
      throw new Error('排班已經被改過，請重新整理再試一次。');
    }
    const stamp = Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd');
    const note = String(r['備註'] || '').trim();
    if (action === 'teacher') {
      const nt = clean_(teacherName, 30);
      if (!nt) throw new Error('請選擇老師。');
      setCell_(t, r._row, '老師', nt);
      setCell_(t, r._row, '備註', (admin + ' ' + stamp + ' 由' + String(r['老師']).trim() + '換成' + nt + (note ? '；' + note : '')).slice(0, 100));
    } else if (action === 'cancel') {
      setCell_(t, r._row, '需要訂貨', false);
      setCell_(t, r._row, '備註', (admin + ' ' + stamp + ' 取消' + (note ? '；' + note : '')).slice(0, 100));
    } else if (action === 'restore') {
      setCell_(t, r._row, '需要訂貨', true);
      setCell_(t, r._row, '備註', note.replace(/^\S+ \d{4}\/\d{2}\/\d{2} 取消；?/, ''));
    } else {
      throw new Error('不支援的操作。');
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getMyLessons(token, as);
}

/** 某位老師在「課表」分頁的所有列（包含已取消的），給管理者修改用 */
function scheduleRowsOf_(teacher) {
  const sh = ss_().getSheetByName(SHEET.schedule);
  if (!sh || sh.getLastRow() < 2) return [];
  return readTable_(SHEET.schedule, ['星期', '時段', '老師']).rows.filter(function (r) {
    return String(r['老師']).trim() === teacher;
  }).map(scheduleRowOut_).sort(function (a, b) {
    return a.weekday === b.weekday ? SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session) : '一二三四五'.indexOf(a.weekday) - '一二三四五'.indexOf(b.weekday);
  });
}

function scheduleRowOut_(r) {
  const course = String(r['課程'] || '').trim();
  const need = r['需要訂貨'] === undefined || r['需要訂貨'] === '' || isTrue_(r['需要訂貨']);
  return {
    row: r._row, weekday: String(r['星期']).replace(/星期|週/g, '').trim(), session: String(r['時段']).trim(),
    room: String(r['教室'] || '').trim(), course: course, period: String(r['節次'] || '').trim(),
    className: String(r['班級'] || '').trim(), teacher: String(r['老師']).trim(),
    need: need, skipped: /國技|預留/.test(course), note: String(r['備註'] || '').trim(),
    kind: scheduleKind_(r['類別']),
    from: toDate_(r['開始日期']) ? dateStr_(toDate_(r['開始日期'])) : '',
    to: toDate_(r['結束日期']) ? dateStr_(toDate_(r['結束日期'])) : '',
    alt: toDate_(r['隔週']) ? dateStr_(toDate_(r['隔週'])) : '',
  };
}

/** 課表上有、但帳號設定沒有的老師名字（管理者的「查看老師」選單用，方便找出打錯的名字） */
function scheduleOnlyTeachers_() {
  const sh = ss_().getSheetByName(SHEET.schedule);
  if (!sh || sh.getLastRow() < 2) return [];
  const accounts = {};
  readTable_(SHEET.accounts, ['帳號']).rows.forEach(function (r) { accounts[String(r['帳號']).trim()] = true; });
  const names = {};
  readTable_(SHEET.schedule, ['老師']).rows.forEach(function (r) {
    const n = String(r['老師']).trim();
    if (n && !accounts[n]) names[n] = true;
  });
  readGuoji_().forEach(function (g) { if (g.teacher && !accounts[g.teacher]) names[g.teacher] = true; });
  return Object.keys(names).sort();
}

function adminScheduleTeachers(token) {
  auth_(token, true);
  return scheduleOnlyTeachers_();
}

function scheduleFields_(f) {
  f = f || {};
  const weekday = String(f.weekday || '').replace(/星期|週/g, '').trim();
  if (weekday.length !== 1 || '一二三四五'.indexOf(weekday) < 0) throw new Error('請選擇星期幾（一～五）。');
  const session = String(f.session || '').trim();
  if (SESSIONS.indexOf(session) < 0) throw new Error('請選擇時段（上午／下午／晚上）。');
  const course = clean_(f.course, 30);
  if (!course) throw new Error('請填寫課程。');
  const teacher = clean_(f.teacher, 30);
  if (!teacher) throw new Error('請填寫老師。');
  const out = { '星期': weekday, '時段': session, '教室': clean_(f.room, 20), '課程': course, '節次': clean_(f.period, 10),
    '班級': clean_(f.className, 30), '老師': teacher };
  if (f.kind !== undefined) {
    const kind = String(f.kind || '').trim() || SCHEDULE_KINDS[0];
    if (SCHEDULE_KINDS.indexOf(kind) < 0) throw new Error('課表類別不正確。');
    out['類別'] = kind;
  }
  if (f.from !== undefined || f.to !== undefined) {
    const a = f.from ? parseDate_(f.from) : null, b = f.to ? parseDate_(f.to) : null;
    if ((f.from && !a) || (f.to && !b)) throw new Error('開始或結束日期不正確。');
    if (a && b && b < a) throw new Error('結束日期不能早於開始日期。');
    out['開始日期'] = a || '';
    out['結束日期'] = b || '';
  }
  if (f.alt !== undefined) {   // 週期：每週／隔週（altDate：有上課的那一週，任一天都可以）
    if (f.alt === '隔週') {
      const d = parseDate_(f.altDate);
      if (!d) throw new Error('隔週上課：請選「有上課的那一週」（那週任一天都可以）。');
      out['隔週'] = addDays_(d, -((d.getDay() + 6) % 7));
    } else out['隔週'] = '';
  }
  return out;
}

/**
 * 管理者修改「課表」分頁的一列。
 * action：'edit'（fields 改內容）、'cancel'（永久取消：不再列入我的課和提醒，資料保留）、'restore'（恢復）。
 * expect：畫面上看到的星期、時段、老師，跟試算表不一樣（別人改過）就不改。
 */
function adminUpdateSchedule(token, row, expect, action, fields, as) {
  const admin = auth_(token, true);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(sheet_(SHEET.schedule), SCHEDULE_HEADERS);
    const t = readTable_(SHEET.schedule, ['星期', '時段', '老師']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    const cur = r ? scheduleRowOut_(r) : null;
    if (!cur || !expect || cur.weekday !== expect.weekday || cur.session !== expect.session || cur.teacher !== expect.teacher) {
      throw new Error('課表已經被改過，請重新整理再試一次。');
    }
    const stamp = Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd');
    let set;
    if (action === 'cancel') {
      set = { '需要訂貨': false, '備註': (admin + ' ' + stamp + ' 取消' + (cur.note ? '；' + cur.note : '')).slice(0, 100) };
    } else if (action === 'restore') {
      set = { '需要訂貨': true, '備註': cur.note.replace(/^\S+ \d{4}\/\d{2}\/\d{2} 取消；?/, '') };
    } else {
      set = scheduleFields_(fields);
      if (fields && fields.note !== undefined) set['備註'] = clean_(fields.note, 100);
    }
    Object.keys(set).forEach(function (k) {
      if (t.cols[k] === undefined) throw new Error('「課表」分頁缺少「' + k + '」欄位。');
      setCell_(t, r._row, k, set[k]);
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getMyLessons(token, as);
}

// ---- 不用叫料的課程（餐服、烘焙概論…）：課程名稱或教室含這些字，自動算「不用訂貨」，不算未叫料、不提醒 ----
const NO_ORDER_DEFAULT = ['餐服', '餐飲服務', '烘焙概論'];
let NO_ORDER_WORDS_ = null;   // 同一次執行只讀一次
function noOrderWords_() {
  if (NO_ORDER_WORDS_) return NO_ORDER_WORDS_;
  let w = null;
  try { w = JSON.parse(PropertiesService.getScriptProperties().getProperty('NO_ORDER_COURSES') || 'null'); } catch (e) { w = null; }
  return NO_ORDER_WORDS_ = Array.isArray(w) ? w : NO_ORDER_DEFAULT.slice();
}
/** 這堂課是不是不用叫料：回傳對到的關鍵字（沒對到回傳 ''） */
function noOrderWordOf_(course, room) {
  const c = String(course || ''), r = String(room || '');
  return noOrderWords_().find(function (w) { return w && (c.indexOf(w) >= 0 || r.indexOf(w) >= 0); }) || '';
}
/** 管理者：存「不用叫料的課程」關鍵字（整份清單取代） */
function adminSetNoOrderCourses(token, words) {
  auth_(token, true);
  const out = [];
  (Array.isArray(words) ? words : []).forEach(function (w) {
    w = clean_(w, 20);
    if (w && out.indexOf(w) < 0 && out.length < 30) out.push(w);
  });
  PropertiesService.getScriptProperties().setProperty('NO_ORDER_COURSES', JSON.stringify(out));
  NO_ORDER_WORDS_ = out;
  return out;
}

/** 管理者：總課表（「課表」分頁全部的課，含已取消的），依教室 × 星期 × 時段排成格子 */
function adminGetSchedule(token, weekOf) { const r = adminGetSchedule0_(token, weekOf); supaSnap_(token, 'S', JSON.stringify(weekOf == null ? '' : weekOf), r); return r; }
function adminGetSchedule0_(token, weekOf) {
  fastReads_();
  auth_(token, true);
  const sh = ss_().getSheetByName(SHEET.schedule);
  const rows = !sh || sh.getLastRow() < 2 ? [] : readTable_(SHEET.schedule, ['星期', '時段', '老師']).rows.map(scheduleRowOut_);
  const accounts = {};
  readTable_(SHEET.accounts, ['帳號']).rows.forEach(function (r) { accounts[String(r['帳號']).trim()] = true; });
  rows.forEach(function (x) { x.noAccount = !!x.teacher && !accounts[x.teacher]; });
  const out = { rows: rows };
  out.noOrder = noOrderWords_();
  const base = parseDate_(weekOf);
  if (!base) return out;
  // 這一週（週一～週五）每堂課的叫料狀態，再加上國技排班、老師自己新增的課
  const mon = addDays_(base, -((base.getDay() + 6) % 7)), fri = addDays_(mon, 4);
  const dates = [0, 1, 2, 3, 4].map(function (i) { return dateStr_(addDays_(mon, i)); });
  const st = lessonStatusMaps_(mon, fri);
  const status = function (teacher, date, session, course, room, className) {
    const k = teacher + '|' + date + '|' + session;
    const hol = holidayFor_(date, className, course);
    const nw = noOrderWordOf_(course, room);   // 餐服、烘焙概論…不用叫料
    const r = st.have[k] ? { status: 'ordered', orders: st.have[k] } : st.manual[k] ? { status: 'ordered', manual: st.manual[k] } : st.skip[k] ? { status: 'skipped' } : hol ? { status: 'holiday', holiday: hol } :
      nw ? { status: 'skipped', autoSkip: nw } : mergedStatus_({ teacher: teacher, date: date, session: session, className: className }, st.list) || { status: 'todo' };   // 一張訂單寫好幾班（109/309/308）：同週別天的課也算已叫料
    if (st.manual[k] || st.skip[k]) r.marked = true;   // 有手動標記（可以改回自動）
    return r;
  };
  rows.forEach(function (x) {
    if (!x.need || x.skipped) return;
    const i = '一二三四五'.indexOf(x.weekday);
    if (i < 0) return;
    if ((x.from && dates[i] < x.from) || (x.to && dates[i] > x.to) || altWeekOff_(x.alt, dates[i])) { x.outOfWeek = true; return; }
    const r = status(x.teacher, dates[i], x.session, x.course, x.room, x.className);
    x.status = r.status;
    x.autoSkip = r.autoSkip || '';
    x.orders = r.orders || [];
    x.merged = r.merged || null;
    x.manual = r.manual || null;
    x.marked = !!r.marked;
    x.holiday = r.holiday || '';
    x.date = dates[i];
    const mv = classMoveOf_(dates[i], x.session, x.teacher, x.className, x.room);   // 🔀 這週停課／換教室（課表本身不動）
    if (mv) { x.mvTo = mv.to; x.mvWhy = mv.w; if ((!mv.to || mv.to === PLAIN_ROOM) && x.status === 'todo') { x.status = 'skipped'; x.autoSkip = mv.to ? '改在普通教室' : mv.w + '停課'; } }
  });
  out.extras = lessonsBetween_(mon, fri, null).filter(function (x) { return x.source !== '課表'; }).map(function (x) {
    const r = status(x.teacher, x.date, x.session, x.course, x.room, x.className);
    if (x.stopped && r.status === 'todo') { r.status = 'skipped'; r.autoSkip = x.moveWhy + '停課'; }
    if (x.moved && x.room === PLAIN_ROOM && r.status === 'todo') { r.status = 'skipped'; r.autoSkip = '改在普通教室'; }
    return { source: x.source, autoSkip: r.autoSkip || '', teacher: x.teacher, weekday: '一二三四五'.charAt(dates.indexOf(x.date)), session: x.session, course: x.course,
      className: x.className, room: x.room, status: r.status, orders: r.orders || [], merged: r.merged || null, noAccount: !!x.teacher && !accounts[x.teacher],
      manual: r.manual || null, marked: !!r.marked, date: x.date, holiday: r.holiday || '', mvTo: x.moved ? x.room : '', mvWhy: x.moveWhy || '', mvFrom: x.roomFrom || '',
      kind: x.source === '自訂' && x.session === '晚上' ? '夜間部' : '日間部' };
  });
  out.week = { from: dates[0], to: dates[4], dates: dates, holidays: dates.map(function (ds) { return holidayOf_(ds); }), part: holidaysBetween_(mon, fri).filter(function (x) { return x.kinds.length; }) };
  out.holidays = readHolidays_();
  out.weekOrders = st.list;
  return out;
}

/**
 * 某段期間的訂單和標記：have[老師|日期|時段] = [{ orderNo, project, status }]、
 * skip[...] = true（不用訂貨）、manual[...] = { note, by }（管理者手動標「已叫料」）
 */
// 還料單（還別的老師借的材料，不是上課用）：實作項目開頭是【還料】，不對課表、不算這堂課已叫料
const RETURN_TAG = '【還料】';
function isReturn_(project) { return String(project || '').indexOf(RETURN_TAG) === 0; }

function lessonStatusMaps_(from, to) {
  const have = {}, skip = {}, manual = {};
  // 從那週的星期一開始讀：週中開始的範圍，也找得到同週前幾天「寫好幾班、一次叫整週」的訂單
  const from0 = addDays_(from, -((from.getDay() + 6) % 7)); from0.setHours(0, 0, 0, 0);
  const rows = withHistory_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows, from0).filter(function (r) {
    const d = toDate_(r['使用日期']);
    return d && d >= from0 && d <= to;
  });
  const list = [];
  groupOrders_(rows, null).forEach(function (o) {
    if (o.status === '已取消' || isReturn_(o.project)) return;
    list.push({ teacher: o.onBehalfOf || o.teacher, date: o.useDate, session: sessionOf_(o.classTime), project: o.project, className: o.className, orderNo: o.orderNo,
      classTime: o.classTime, room: o.room, status: o.status });
    const k = (o.onBehalfOf || o.teacher) + '|' + o.useDate + '|' + sessionOf_(o.classTime);
    (have[k] = have[k] || []).push({ orderNo: o.orderNo, project: o.project, status: o.status, className: o.className, career: !!o.career });
  });
  const sh = ss_().getSheetByName(SHEET.skips);
  if (sh && sh.getLastRow() >= 2) {
    readTable_(SHEET.skips, ['老師', '日期', '時段']).rows.forEach(function (r) {
      const d = toDate_(r['日期']);
      if (!d) return;
      const k = String(r['老師']).trim() + '|' + dateStr_(d) + '|' + String(r['時段']).trim();
      if (String(r['標記'] || '').trim() === '已叫料') manual[k] = { note: String(r['備註'] || '').trim(), by: String(r['標記人'] || '').trim() };
      else skip[k] = String(r['備註'] || '').replace(/^不用訂貨原因：/, '').trim() || true;   // 有寫原因就帶原因
    });
  }
  return { have: have, skip: skip, manual: manual, list: list };
}

/**
 * 管理者在總課表手動改某一週某堂課的叫料狀態（例如老師訂單日期填錯，系統對不起來）。
 * mark：'auto'（依訂單自動判斷）／'ordered'（已叫料）／'skipped'（不用訂貨）
 */
function adminSetLessonMark(token, teacher, date, session, course, mark, note, weekOf) {
  const admin = auth_(token, true);
  const t0 = clean_(teacher, 30), d = parseDate_(date);
  if (!t0 || !d || SESSIONS.indexOf(session) < 0) throw new Error('資料不正確，請重新整理。');
  if (['auto', 'ordered', 'skipped'].indexOf(mark) < 0) throw new Error('狀態不正確。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SHEET.skips, SKIP_HEADERS);
    ensureHeaders_(sh, SKIP_HEADERS);
    const t = readTable_(SHEET.skips, ['老師', '日期', '時段']);
    const same = t.rows.filter(function (r) {
      const rd = toDate_(r['日期']);
      return String(r['老師']).trim() === t0 && rd && dateStr_(rd) === dateStr_(d) && String(r['時段']).trim() === session;
    });
    if (same.length) deleteRows_(sh, same.map(function (r) { return r._row; }));
    if (mark !== 'auto') {
      appendRows_(SHEET.skips, [{ '老師': t0, '日期': d, '時段': session, '課程': clean_(course, 40), '標記時間': new Date(),
        '標記': mark === 'ordered' ? '已叫料' : '不用訂貨', '備註': clean_(note, 100), '標記人': admin }],
        { '日期': 'yyyy-mm-dd', '標記時間': 'yyyy/mm/dd hh:mm' });
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return adminGetSchedule(token, weekOf);
}

/**
 * 管理者在總課表上改一堂課：fields 是新的內容，fields.need = false 是永久取消、true 是上課中。
 * expect 跟 adminUpdateSchedule 一樣，別人改過就不改。
 */
function adminGridSchedule(token, row, expect, fields, weekOf) {
  const admin = auth_(token, true);
  const set = scheduleFields_(fields);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    ensureHeaders_(sheet_(SHEET.schedule), SCHEDULE_HEADERS);
    const t = readTable_(SHEET.schedule, ['星期', '時段', '老師']);
    const r = t.rows.find(function (x) { return x._row === Number(row); });
    const cur = r ? scheduleRowOut_(r) : null;
    if (!cur || !expect || cur.weekday !== expect.weekday || cur.session !== expect.session || cur.teacher !== expect.teacher) {
      throw new Error('課表已經被改過，請重新整理再試一次。');
    }
    let note = fields.note === undefined ? cur.note : clean_(fields.note, 100);
    const need = fields.need === undefined ? cur.need : !!fields.need;
    if (cur.need && !need) {
      note = (admin + ' ' + Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd') + ' 取消' + (note ? '；' + note : '')).slice(0, 100);
    } else if (!cur.need && need) {
      note = note.replace(/^\S+ \d{4}\/\d{2}\/\d{2} 取消；?/, '');
    }
    set['需要訂貨'] = need;
    set['備註'] = note;
    Object.keys(set).forEach(function (k) {
      if (t.cols[k] === undefined) throw new Error('「課表」分頁缺少「' + k + '」欄位。');
      setCell_(t, r._row, k, set[k]);
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return adminGetSchedule(token, weekOf);
}

/** 管理者在總課表的空格新增一堂課，回傳新的總課表 */
function adminGridAddSchedule(token, fields, weekOf) {
  auth_(token, true);
  addScheduleRow_(fields);
  return adminGetSchedule(token, weekOf);
}

/** 管理者在「課表」分頁新增一堂課 */
function adminAddSchedule(token, fields, as) {
  auth_(token, true);
  addScheduleRow_(fields);
  return getMyLessons(token, as);
}

function addScheduleRow_(fields) {
  const set = scheduleFields_(fields);
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SHEET.schedule, SCHEDULE_HEADERS);
    ensureHeaders_(sh, SCHEDULE_HEADERS);
    set['需要訂貨'] = true;
    set['備註'] = clean_(fields && fields.note, 100);
    appendRows_(SHEET.schedule, [set], { '開始日期': 'yyyy-mm-dd', '結束日期': 'yyyy-mm-dd', '隔週': 'yyyy-mm-dd' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function scheduleCount_() {
  try { return readSchedule_().length; } catch (e) { return 0; }
}

/**
 * 找出下週（週一～週五）課表上有課、但還沒有訂單的老師。
 * 有訂單 = 同一位老師（代訂的算被代訂的老師）、同一天、同一個上午／下午，而且沒有取消。
 */
function runReminder_(send, last) {
  if (!readSchedule_().length && !readMyLessonRows_().length) throw new Error('「課表」分頁沒有資料。');
  // 提醒的是「下一個截止」管的那一週：例如週五 10/16 提醒的是 10/26～10/30（10/19 週一中午截止）
  const now = new Date();
  const from = earliestClassDate_(now);
  const r = { from: from, to: addDays_(from, 4) };
  const deadline = addDays_(from, -7 + (lockRule_().wd - 1));
  const lessons = lessonsWithStatus_(r.from, r.to, null);
  const missing = {};
  let total = 0;
  lessons.forEach(function (x) {
    if (x.status !== 'todo') return;
    (missing[x.teacher] = missing[x.teacher] || []).push('週' + WEEKDAY[parseDate_(x.date).getDay()] + x.session + ' ' + x.course + (x.className ? ' ' + x.className : ''));
    total++;
  });
  const range = shortDateTw_(r.from) + '～' + shortDateTw_(r.to);
  const teachers = Object.keys(missing);
  const dl = shortDateTw_(deadline) + ' ' + lockTime_();
  const link = lineUrl_('lessons');
  const personal = function (t) {
    return (last ? '⏰【最後提醒】' + t + ' 老師您好，今天 ' + lockTime_() + ' 截止！' : '【訂貨提醒】' + t + ' 老師您好，') + range + ' 還有 ' + missing[t].length + ' 堂課沒訂貨：\n' +
      missing[t].map(function (x) { return '・' + x; }).join('\n') +
      '\n\n請在 ' + dl + ' 前上網訂貨；不用訂貨的課請在「我的課」按「不用訂貨」。' + (link ? '\n' + link : '');
  };
  const bound = teachers.filter(function (t) { return !!lineUserOf_(t); });
  const unbound = teachers.filter(function (t) { return !lineUserOf_(t); });
  const summaryOf = function (verb, list) {
    return teachers.length
      ? (last ? '⏰【最後提醒】' : '【訂貨提醒】') + range + ' 還沒訂貨：' + teachers.length + ' 位老師、' + total + ' 堂課（' + dl + ' 截止）。\n' +
        verb + '：' + (list.join('、') || '（無）') + '\n未綁定 LINE：' + (unbound.join('、') || '（無）')
      : (last ? '⏰【最後提醒】' : '【訂貨提醒】') + range + ' 課表上的課都已經訂貨或標記不用訂貨了。';
  };
  const out = { text: summaryOf('會私訊', bound), teachers: teachers.length, lessons: total, sent: false, to: '', preview: bound.length ? personal(bound[0]) : (teachers.length ? personal(teachers[0]) : ''), bound: bound, unbound: unbound };
  if (!send) return out;

  const props = PropertiesService.getScriptProperties();
  const lineToken = props.getProperty('LINE_TOKEN');
  if (!lineToken) throw new Error('還沒設定 LINE，請先在「自動化」儲存 Channel access token。');
  // 自動煞車：本月剩下的則數不夠就不私訊老師
  const q = lineQuota_();
  let sentTo = [], skipped = [];
  bound.forEach(function (t) {
    if (q && q.limit && q.limit - q.used - sentTo.length - 1 < LINE_RESERVE) { skipped.push(t); return; }
    if (linePush_(lineUserOf_(t), personal(t))) sentTo.push(t); else skipped.push(t);
  });
  let adminText = summaryOf('已私訊', sentTo);
  if (skipped.length) adminText += '\n⚠ 本月 LINE 則數快用完（或傳送失敗），沒有私訊：' + skipped.join('、') + '，請請他們看網站「我的課」。';
  if (q && q.limit) adminText += '\n本月 LINE 已用約 ' + (q.used + sentTo.length + 1) + '／' + q.limit + ' 則。';
  if (props.getProperty('LINE_TO')) linePush_(props.getProperty('LINE_TO'), adminText);
  props.setProperty(last ? 'LAST_LASTCALL_TIME' : 'LAST_REMIND_TIME', fmtDateTime_(new Date()));
  out.text = adminText;
  out.sent = true;
  out.to = sentTo.length + ' 位老師';
  out.sentTo = sentTo; out.skipped = skipped;
  return out;
}

// ---- LINE：老師個人綁定、則數、免費回覆、圖文選單 ----

function lineUserOf_(account) { return PropertiesService.getScriptProperties().getProperty('LU:' + account) || ''; }
function lineAccountOf_(userId) { return PropertiesService.getScriptProperties().getProperty('LA:' + userId) || ''; }

/** 主動推播一則（會算則數）。成功回傳 true。 */
function linePush_(to, text) {
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!lineToken || !to) return false;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + lineToken },
    payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: String(text).slice(0, 4900) }] }),
  });
  return res.getResponseCode() === 200;
}

/** 回覆（免費，不算則數） */
function lineReply_(replyToken, text) {
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!lineToken || !replyToken) return;
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + lineToken },
    payload: JSON.stringify({ replyToken: replyToken, messages: [{ type: 'text', text: String(text).slice(0, 4900) }] }),
  });
}

/** 回覆好幾則（文字或卡片），回覆不算則數 */
function lineReplyMsgs_(replyToken, msgs) {
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!lineToken || !replyToken) return;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + lineToken },
    payload: JSON.stringify({ replyToken: replyToken, messages: msgs.slice(0, 5) }),
  });
  if (res.getResponseCode() !== 200) console.error('lineReplyMsgs_ ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
}

/** 本月則數：{ limit, used }（查不到回傳 null） */
function lineQuota_() {
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!lineToken) return null;
  try {
    const h = { headers: { Authorization: 'Bearer ' + lineToken }, muteHttpExceptions: true };
    const a = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/quota', h);
    const b = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/quota/consumption', h);
    if (a.getResponseCode() !== 200 || b.getResponseCode() !== 200) return null;
    const qa = JSON.parse(a.getContentText()), qb = JSON.parse(b.getContentText());
    return { limit: qa.type === 'limited' ? Number(qa.value) : 0, used: Number(qb.totalUsage) || 0 };
  } catch (e) {
    return null;
  }
}

/** 官方帳號的加好友連結（第一次查完記起來） */
function lineFriendUrl_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('LINE_BASIC_ID');
  const lineToken = props.getProperty('LINE_TOKEN');
  if (!id && lineToken) {
    try {
      const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', { headers: { Authorization: 'Bearer ' + lineToken }, muteHttpExceptions: true });
      if (res.getResponseCode() === 200) {
        id = JSON.parse(res.getContentText()).basicId || '';
        if (id) props.setProperty('LINE_BASIC_ID', id);
      }
    } catch (e) {}
  }
  return id ? 'https://line.me/R/ti/p/' + encodeURIComponent(id) : '';
}

/** 老師：產生自己的 LINE 綁定碼 */
function myLineBindCode(token) {
  const account = auth_(token);
  if (!PropertiesService.getScriptProperties().getProperty('LINE_TOKEN')) throw new Error('管理者還沒設定 LINE 官方帳號。');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('tbind:' + code, account, LINE_BIND_MINUTES * 60);
  const fu = lineFriendUrl_();
  return { code: code, minutes: LINE_BIND_MINUTES, friendUrl: fu, oa: PropertiesService.getScriptProperties().getProperty('LINE_BASIC_ID') || '' };
}

function myLineUnbind(token) {
  const account = auth_(token);
  const props = PropertiesService.getScriptProperties();
  const uid = props.getProperty('LU:' + account);
  if (uid) { props.deleteProperty('LA:' + uid); props.deleteProperty('LU:' + account); }
  return true;
}

// ---- 🔗 管理者幫老師綁定 LINE：加好友（或傳訊息）但還沒綁定的人先記下來（LP:userId），管理者看暱稱選是哪位老師 ----
const LINE_PENDING_MAX = 150;
function linePendingNote_(ev, props, lineToken) {
  const src = ev && ev.source, uid = src && src.type === 'user' && src.userId;
  if (!uid) return;
  if (ev.type === 'unfollow') { props.deleteProperty('LP:' + uid); return; }
  if (ev.type !== 'follow' && ev.type !== 'message') return;
  if (props.getProperty('LA:' + uid) || props.getProperty('CL:' + uid)) return;   // 已經是老師或校隊
  const old = props.getProperty('LP:' + uid);
  if (old && /"x":1/.test(old)) return;   // 管理者說「不是老師」的：不再列出、不自動綁
  if (!old || ev.type === 'follow') {   // 第一次（或重新加好友）才查暱稱；之後每則訊息不用再查
    let name = '', pic = '';
    if (lineToken) {
      try {
        const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/profile/' + uid, { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } });
        if (r.getResponseCode() === 200) { const j = JSON.parse(r.getContentText()); name = String(j.displayName || '').slice(0, 40); pic = String(j.pictureUrl || '').slice(0, 300); }
      } catch (e) {}
    }
    const keys = Object.keys(props.getProperties()).filter(function (k) { return k.indexOf('LP:') === 0; });
    if (old || keys.length < LINE_PENDING_MAX) {   // 太多了先不記（避免塞爆設定）
      let msg = '';
      if (ev.type === 'message' && ev.message && ev.message.type === 'text') msg = String(ev.message.text || '').replace(/\s+/g, ' ').slice(0, 30);
      props.setProperty('LP:' + uid, JSON.stringify({ n: name, p: pic, t: Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd HH:mm'), m: msg }));
    }
  }
  // ⚡ 暱稱對得上老師名字（只對到一位、也沒有別的 LINE 像同一位）：直接綁好，回覆確認（回覆免費）
  const text = ev.type === 'message' && ev.message && ev.message.type === 'text' ? String(ev.message.text || '').trim() : '';
  if (ev.type === 'follow' || /^(你好|妳好|您好|哈囉|嗨|hi|hello|安安)/i.test(text)) {
    try {
      const r = linePendingCore_();
      const me = r.list.find(function (x) { return x.uid === uid; });
      const g = me && me.guess;
      if (g && r.list.filter(function (x) { return x.guess === g; }).length === 1 && lineBindUid_(uid, g)) {
        logError_('（LINE）', '自動綁定 LINE', '操作紀錄', '暱稱對得上，自動綁定為「' + g + '」', '');
        return { reply: g + ' 老師您好，已自動幫您綁定訂貨系統的 LINE 通知 ✅\n之後有課還沒訂貨時，會在截止前提醒您。\n如果您不是「' + g + '」，請告訴管理者。' };
      }
    } catch (e) {}
    if (text) {
      const url = lineUrl_('bindline');
      return { reply: '您好！收到了 🙌 管理者會幫您綁定。\n想馬上自己綁也可以：點下面連結、登入訂貨網，再按「📲 打開 LINE 送出綁定碼」就好。' + (url ? '\n' + url : '') + '\n（校隊同學請傳「校隊 ＋ 管理者給的 6 位數」）' };
    }
  }
  return null;
}
/** 綁定 LINE（共用）：成功回 true */
function lineBindUid_(uid, teacher) {
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (props.getProperty('LA:' + uid)) return false;
    const old = props.getProperty('LU:' + teacher);
    if (old) props.deleteProperty('LA:' + old);
    props.setProperty('LU:' + teacher, uid);
    props.setProperty('LA:' + uid, teacher);
    props.deleteProperty('LP:' + uid);
  } finally { lock.releaseLock(); }
  if (isAdmin_(teacher)) lineLinkAdminMenu_(uid);
  return true;
}
/** 管理者：列出加了好友、還沒綁定的人＋還沒綁 LINE 的老師 */
function adminLinePending(token) { auth_(token, true); return linePendingCore_(); }
function linePendingCore_() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const list = Object.keys(props).filter(function (k) { return k.indexOf('LP:') === 0; }).map(function (k) {
    let o = {}; try { o = JSON.parse(props[k]) || {}; } catch (e) {}
    return { uid: k.slice(3), name: o.n || '（看不到暱稱）', pic: o.p || '', at: o.t || '', msg: o.m || '', hide: !!o.x };
  }).filter(function (x) { return !x.hide && !props['LA:' + x.uid] && !props['CL:' + x.uid]; })
    .sort(function (a, b) { return a.at < b.at ? 1 : a.at > b.at ? -1 : 0; });
  const skip = lineSkip_();
  const t = readTable_(SHEET.accounts, ['帳號', '啟用']);
  const all = t.rows.filter(function (r) { const a = String(r['帳號']).trim(); return a && isTrue_(r['啟用']) && !isTrue_(r['校隊']) && !props['LU:' + a]; })
    .map(function (r) { return String(r['帳號']).trim(); }).sort(function (a, b) { return a.localeCompare(b, 'zh-Hant'); });
  const teachers = all.filter(function (a) { return skip.indexOf(a) < 0 && !isAdmin_(a); });
  const skipped = all.filter(function (a) { return teachers.indexOf(a) < 0; });
  list.forEach(function (x) { x.guess = lineGuess_(x.name, teachers); });
  return { list: list, teachers: teachers, skipped: skipped };
}
/** 不用綁 LINE 的老師（主任、管理者以外，管理者自己勾的） */
function lineSkip_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('LINE_SKIP') || '[]') || []; } catch (e) { return []; } }
function adminLineSkip(token, account, skip) {
  auth_(token, true);
  account = String(account || '').trim(); if (!account) throw new Error('沒有選老師。');
  let list = lineSkip_().filter(function (a) { return a !== account; });
  if (skip) list.push(account);
  PropertiesService.getScriptProperties().setProperty('LINE_SKIP', JSON.stringify(list.slice(-200)));
  return adminLinePending(token);
}
/** 用 LINE 暱稱猜是哪位老師：暱稱裡有老師的名字（去掉「老師」兩個字、至少 2 個字），而且只對得到一位 */
function lineGuess_(nick, teachers) {
  const n = String(nick || '').replace(/[\s\u3000·・.。_\-()（）\[\]【】]/g, '');
  if (!n) return '';
  const hit = teachers.filter(function (a) {
    const k = String(a).replace(/老師$/, '').replace(/\s/g, '');
    return k.length >= 2 && (n.indexOf(k) >= 0 || (n.length >= 2 && k.indexOf(n) >= 0 && n.length >= k.length - 1));
  });
  return hit.length === 1 ? hit[0] : '';
}
/** 管理者：⚡ 自動配對：名字對得上（只對到一位）的直接綁定 */
function adminLineAutoBind(token) {
  auth_(token, true);
  const r = adminLinePending(token), done = [];
  const used = {};
  r.list.forEach(function (x) { if (x.guess) used[x.guess] = (used[x.guess] || 0) + 1; });
  r.list.forEach(function (x) {
    if (!x.guess || used[x.guess] > 1) return;   // 兩個 LINE 都像同一位老師：不猜，留給管理者選
    try { adminLineBindPending(token, x.uid, x.guess); done.push(x.guess); } catch (e) {}
  });
  const out = adminLinePending(token); out.auto = done; return out;
}
/** 管理者：把「已經加好友」的人全部抓進清單（LINE 只有認證／付費帳號才給好友名單，抓不到就回 false） */
function adminLineScanFollowers(token) {
  auth_(token, true);
  const P = PropertiesService.getScriptProperties(), lineToken = P.getProperty('LINE_TOKEN');
  if (!lineToken) throw new Error('還沒設定 LINE 官方帳號。');
  let start = '', ids = [], guard = 0, code = 200;
  do {
    const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/followers/ids?limit=1000' + (start ? '&start=' + encodeURIComponent(start) : ''), { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } });
    code = res.getResponseCode();
    if (code !== 200) break;
    const j = JSON.parse(res.getContentText()); ids = ids.concat(j.userIds || []); start = j.next || '';
  } while (start && ++guard < 5);
  if (code !== 200 && !ids.length) { const r = adminLinePending(token); r.scan = { ok: false, code: code }; return r; }
  const props = P.getProperties(); let added = 0;
  const t0 = Date.now();
  ids.forEach(function (uid) {
    if (Date.now() - t0 > 200000) return;   // 怕超過 Apps Script 時間：剩下的下次再按
    if (props['LA:' + uid] || props['CL:' + uid] || props['LP:' + uid]) return;
    linePendingNote_({ type: 'follow', source: { type: 'user', userId: uid } }, P, lineToken); added++;
  });
  const r = adminLinePending(token); r.scan = { ok: true, total: ids.length, added: added }; return r;
}
/** 管理者：把某個 LINE 好友綁成某位老師（teacher 空白＝不是老師，從清單拿掉） */
function adminLineBindPending(token, uid, teacher) {
  const me = auth_(token, true);
  uid = String(uid || '').trim(); teacher = String(teacher || '').trim();
  if (!/^U[0-9a-f]{32}$/.test(uid)) throw new Error('這個 LINE 好友的資料不對，請按「重新整理」再試一次。');
  const props = PropertiesService.getScriptProperties();
  if (!teacher) { props.setProperty('LP:' + uid, JSON.stringify({ x: 1 })); return adminLinePending(token); }   // 不是老師：記住，掃好友名單時不再列出
  const t = readTable_(SHEET.accounts, ['帳號', '啟用']);
  if (!t.rows.some(function (r) { return String(r['帳號']).trim() === teacher && isTrue_(r['啟用']) && !isTrue_(r['校隊']); })) throw new Error('找不到「' + teacher + '」這位老師（或帳號已停用）。');
  if (!lineBindUid_(uid, teacher)) throw new Error('這個 LINE 已經綁定「' + props.getProperty('LA:' + uid) + '」了。');
  // 傳一則確認給老師：配錯人的話老師馬上會知道（算 1 則）
  const sent = linePush_(uid, teacher + ' 老師您好，管理者已幫您綁定訂貨系統的 LINE 通知。之後有課還沒訂貨時，會在截止前提醒您。\n如果您不是「' + teacher + '」，請告訴管理者。');
  logError_(me, '幫老師綁定 LINE', '操作紀錄', '把一位 LINE 好友綁定為「' + teacher + '」' + (sent ? '' : '（確認訊息沒傳出去）'), '系統設定');
  const r = adminLinePending(token); r.done = teacher; r.sent = sent; return r;
}

/** 管理者：哪些老師綁了 LINE、本月則數 */
function lineStatus_() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const bound = Object.keys(props).filter(function (k) { return k.indexOf('LU:') === 0; }).map(function (k) { return k.slice(3); }).sort();
  let cc = null; try { cc = JSON.parse(props.CREW_CODE || 'null'); } catch (e) {}
  return { teachersBound: bound, quota: lineQuota_(), richMenu: props.RICH_MENU_ID || '',
    crewBound: Object.keys(props).filter(function (k) { return k.indexOf('CL:') === 0; }).length, crewCode: cc && cc.until > Date.now() ? { code: cc.code, until: Utilities.formatDate(new Date(cc.until), tz_(), 'MM/dd HH:mm') } : null };
}

// =====================================================================
// 💬 LINE 新功能（都是「老師先傳、系統回覆」＝免費，不算則數）
//   1. 待辦／公告：傳「待辦 明天 10點開會」「急件 …」「公告 下週一停課」→ 電視看板；「待辦」列出、「完成 2」打勾
//   2. 查食材：「查 雞蛋」→ 單位、廠商、別名
//   3. 再訂一次：「再訂一次」→ 最近的料單，按一下直接登入、帶到訂貨畫面
//   4. 拍照上傳（管理者）：傳照片 → 選哪一筆核銷發票 → 選發票／銷貨單／送貨照片
//   5. 誰有課、空教室：「今天誰有課」「這週誰有課」「空教室」「明天空教室」
// =====================================================================
function lxQuick_(items) {
  return { items: items.slice(0, 13).map(function (x) {
    if (x.pick) return { type: 'action', action: { type: 'datetimepicker', label: String(x.label).slice(0, 20), data: x.data, mode: 'date', initial: x.pick, max: x.max } };
    return { type: 'action', action: x.data ? { type: 'postback', label: String(x.label).slice(0, 20), data: x.data, displayText: String(x.show || x.label).slice(0, 300) }
      : { type: 'message', label: String(x.label).slice(0, 20), text: String(x.text || x.label).slice(0, 300) } };
  }) };
}
function lxText_(text, quick) { const m = { type: 'text', text: String(text).slice(0, 4900) }; if (quick) m.quickReply = lxQuick_(quick); return m; }
/** 可以用 LINE 加待辦／公告的人：只有管理者（老師用待辦網址） */
function lxCanTodo_(account) { return !!account && isAdmin_(account); }
/** 「明天」「後天」「1/5」「週三」開頭 → 到期日；回傳 { due, rest } */
function lxDue_(s) {
  s = String(s || '').trim();
  const td = today_();
  let m = s.match(/^(今天|明天|後天)\s*/);
  if (m) return { due: dateStr_(addDays_(td, ['今天', '明天', '後天'].indexOf(m[1]))), rest: s.slice(m[0].length) };
  m = s.match(/^(\d{1,2})[\/\-.月](\d{1,2})日?\s*/);
  if (m) {
    let d = new Date(td.getFullYear(), Number(m[1]) - 1, Number(m[2]));
    if (d < addDays_(td, -30)) d = new Date(td.getFullYear() + 1, Number(m[1]) - 1, Number(m[2]));
    if (!isNaN(d)) return { due: dateStr_(d), rest: s.slice(m[0].length) };
  }
  m = s.match(/^(下?)(?:週|星期|禮拜)([一二三四五六日天])\s*/);
  if (m) {
    const want = '日一二三四五六'.indexOf(m[2] === '天' ? '日' : m[2]);
    let k = (want - td.getDay() + 7) % 7; if (k === 0) k = 7; if (m[1]) k += 7;
    return { due: dateStr_(addDays_(td, k)), rest: s.slice(m[0].length) };
  }
  return { due: '', rest: s };
}
function lxTodoList_(intro) {
  const ow = todoOwners_(), oi = function (x) { const i = ow.indexOf(x.who); return i < 0 ? 99 : i; };
  const L = boardTodo_().filter(function (x) { return !x.done; }).sort(function (a, b) { return oi(a) - oi(b) || (b.urgent ? 1 : 0) - (a.urgent ? 1 : 0) || ((a.due || '9999') < (b.due || '9999') ? -1 : 1); }).slice(0, 20);
  const A = boardAnn_();
  let last = null;
  let t = (intro ? intro + '\n\n' : '') + '📝 電視上的待辦（' + L.length + ' 件）' + (L.length ? '：' + L.map(function (x, i) {
    const h = ow.length && x.who !== last ? '\n\n👤 ' + (x.who || '沒分') : (i ? '' : '\n'); last = x.who;
    return h + '\n' + (i + 1) + '. ' + (x.urgent ? '🔴急件 ' : '') + x.text + (x.due ? '（' + x.due.slice(5).replace('-', '/') + '）' : '') + (x.by && !ow.length ? ' — ' + x.by : '');
  }).join('') : '：沒有') + (A.length ? '\n\n📢 公告（' + A.length + ' 則）：\n' + A.map(function (x, i) { return '・' + x.text + (x.until ? '（到 ' + x.until.slice(5).replace('-', '/') + '）' : ''); }).join('\n') : '');
  t += '\n\n做完了傳「完成 1」（數字是上面的編號）。';
  return { text: t, list: L };
}
function lxTodo_(t, account) {
  let m = t.match(/^(?:📝\s*)?(待辦|急件|公告)(?:事項)?\s*([\s\S]*)$/);
  const done = t.match(/^(?:✅\s*)?(?:完成|做完|做完了)\s*(\d{1,2})$/);
  if (!m && !done) return null;
  if (!account) return [lxText_('要先綁定 LINE 才能用（登入訂貨網 →「我的課」→「綁定我的 LINE」）。')];
  if (!lxCanTodo_(account)) return [lxText_('待辦、公告只有管理者可以用 LINE 加。老師要加待辦請用管理者給的待辦網址。')];
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (done) {
      const L = lxTodoList_('').list, it = L[Number(done[1]) - 1];
      if (!it) return [lxText_('找不到第 ' + done[1] + ' 件。傳「待辦」看編號。')];
      const all = boardTodo_(), x = all.filter(function (y) { return y.id === it.id; })[0];
      if (x) { x.done = true; x.doneBy = account; x.doneAt = todoNow_(); todoSave_(all); }
      return [lxText_(lxTodoList_('✅ 已打勾：「' + it.text + '」').text, [{ label: '📝 看待辦', text: '待辦' }])];
    }
    const body = String(m[2] || '').replace(/\s+/g, ' ').trim();
    if (!body) return [lxText_(lxTodoList_('').text + '\n\n要新增：傳「待辦 明天 10點開會」；很急傳「急件 …」；電視公告傳「公告 下週一停課」。', [{ label: '📝 看待辦', text: '待辦' }])];
    if (m[1] === '公告') {
      const p = lxDue_(body), text = p.rest.slice(0, 100);
      if (!text) return [lxText_('請打公告內容，例如「公告 下週一停課」。')];
      let A = boardAnn_();
      if (A.length >= 10) return [lxText_('公告已經 10 則了，請先到訂貨網「系統設定」刪掉舊的。')];
      const until = p.due && p.due >= dateStr_(today_()) ? p.due : dateStr_(addDays_(today_(), 3));
      A.unshift({ id: todoId_(), text: text, until: until, by: account, at: todoNow_() });
      annSave_(A);
      return [lxText_('📢 已放上電視公告：「' + text + '」\n顯示到 ' + until.slice(5).replace('-', '/') + '（要指定到哪天：「公告 1/10 期末考週」）。', [{ label: '📝 看待辦', text: '待辦' }])];
    }
    const ow = todoOwners_(); let op = ownerPrefix_(body, ow);
    const p = lxDue_(op.rest); if (!op.who) op = ownerPrefix_(p.rest, ow);
    const who = op.who || ownerOf_(account, ow), text = (op.who ? op.rest : p.rest).slice(0, 120), urgent = m[1] === '急件' || /^急件\s*/.test(text);
    if (!text) return [lxText_('請打待辦內容，例如「待辦 明天 10點開會」。')];
    const all = boardTodo_();
    if (all.filter(function (x) { return !x.done; }).length >= 40) return [lxText_('待辦已經 40 件了，先把做完的打勾（傳「完成 1」）再加。')];
    all.push({ id: todoId_(), src: 'LINE', who: who, text: text.replace(/^急件\s*/, ''), due: p.due, urgent: urgent, done: false, by: account, at: todoNow_(), doneBy: '', doneAt: '' });
    todoSave_(all);
    return [lxText_((urgent ? '🔴 急件' : '📝 待辦') + '已放上電視' + (who ? '（👤 ' + who + '）' : '') + '：「' + text.replace(/^急件\s*/, '') + '」' + (p.due ? '（' + p.due.slice(5).replace('-', '/') + '）' : '') + (ow.length > 1 && !op.who ? '\n要記別人的：開頭打名字，例如「待辦 ' + ownerToks_(ow[1]).slice(-1)[0] + ' …」' : ''), [{ label: '📝 看待辦', text: '待辦' }])];
  } finally { lock.releaseLock(); }
}
/** 2. 查食材 */
function lxItem_(t, userId) {
  if (/^(?:🥕\s*)?(查食材|查|食材)$/.test(t)) return [lxText_('🥕 在「查」後面打食材名稱，例如：\n查 雞蛋\n查 奶油\n\n會告訴你要用什麼單位、有哪些別名。', [{ label: '🥚 查 雞蛋', text: '查 雞蛋' }, { label: '🧈 查 奶油', text: '查 奶油' }])];
  const m = t.match(/^(?:🥕\s*)?(?:查食材|查|食材)\s*(.{1,20})$/);
  if (!m || /^(老師|詢老師)/.test(m[1])) return null;
  const ia = lineAccountOf_(userId), adm = !!ia && isAdmin_(ia);
  if (!ia && !lineIsCrew_(userId)) return [lxText_('要先綁定 LINE 才能查（登入訂貨網 →「我的課」→「綁定我的 LINE」）。')];
  const q = m[1].replace(/\s+/g, '');
  const items = readItems_(), hit = items.filter(function (x) { return x.name.indexOf(q) >= 0 || (x.alias && x.alias.indexOf(q) >= 0); });
  hit.sort(function (a, b) { return (a.name === q ? -1 : 0) - (b.name === q ? -1 : 0) || a.name.length - b.name.length; });
  if (!hit.length) return [lxText_('食材總表裡找不到「' + q + '」。\n試試別的寫法（例如「蛋」「雞蛋」），或在訂貨網訂貨時直接打新的名字，管理者會審核。')];
  return [lxText_('🥕 「' + q + '」找到 ' + hit.length + ' 樣' + (hit.length > 15 ? '（先列 15 樣）' : '') + '：\n' + hit.slice(0, 15).map(function (x) {
    return '・' + x.name + '｜' + (x.unit || '—') + (x.units && x.units.length ? '（也可以用 ' + x.units.filter(function (u) { return u !== x.unit; }).slice(0, 4).join('、') + '）' : '') +
      (adm ? '｜' + (x.vendor || '沒有固定廠商') : '') + (x.alias ? '\n　別名：' + x.alias.slice(0, 40) : '') + (x.prefer ? '\n　⚠ 學校統一改用：' + x.prefer : '');
  }).join('\n'))];
}
/** 3. 再訂一次：最近 60 天的料單（同一個實作項目只列最新的一張） */
function lxReorder_(t, userId) {
  if (!/^(?:🔁\s*)?(再訂一次|照上次訂|重訂|再訂)$/.test(t)) return null;
  const account = lineAccountOf_(userId);
  if (!account) return [lxText_('要先綁定 LINE 才能用（登入訂貨網 →「我的課」→「綁定我的 LINE」）。')];
  const since = addDays_(today_(), -60);
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    const d = toDate_(r['使用日期']);
    return (String(r['操作老師']).trim() === account || String(r['代訂對象老師'] || '').trim() === account) && d && d >= since;
  });
  const hidden = hiddenOrders_(), seen = {};
  const orders = groupOrders_(rows, account).filter(function (o) { return !hidden[o.orderNo] && o.status !== '已取消'; })
    .sort(function (a, b) { return String(b.useDate).localeCompare(String(a.useDate)); })
    .filter(function (o) { const k = (o.className || '') + '|' + (o.project || ''); if (seen[k]) return false; seen[k] = 1; return true; });
  if (!orders.length) return [lxText_(account + ' 老師，最近 60 天沒有可以再訂的料單。更早的請到訂貨網「我的訂單」找。')];
  const bubbles = orders.slice(0, 10).map(function (o) {
    const food = o.items.filter(function (i) { return i.status !== '已取消' && i.id !== TOOL_ID; });
    const link = lineLoginLink_(account, 'copy-' + o.orderNo);
    return fxB_((o.project || '（沒有實作項目）'), shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.className || '') + '・' + food.length + ' 樣',
      [fxT_(food.slice(0, 8).map(function (i) { return i.name; }).join('、') + (food.length > 8 ? '…' : ''), { size: 'sm', color: FX_MUTED, wrap: true })],
      link ? [{ type: 'button', style: 'primary', color: FX_BRAND, height: 'sm', action: { type: 'uri', label: '🔁 照這張再訂', uri: link } }] : null);
  });
  return [lxText_('要照哪一張再訂？按下去會直接登入訂貨網、食材都帶好，只要選新的上課日期、確認數量後送出。（連結 ' + LINE_LOGIN_MINUTES + ' 分鐘內有效）'), fxFlexMsg_('再訂一次', bubbles)];
}
/** 5. 誰有課、空教室 */
function lxRooms_(t, userId) {
  const who = t.match(/^(?:👩‍🍳\s*)?(今天|明天|後天|這週|本週|下週)?\s*(?:誰有課|誰上課|有誰上課|上課老師)$/);
  const free = t.match(/^(?:🚪\s*)?(今天|明天|後天)?\s*(?:空教室|哪間教室空著|教室空著|哪裡有空教室|空的教室)$/);
  if (!who && !free) return null;
  const ra = lineAccountOf_(userId);
  if (!ra || !isAdmin_(ra)) return [lxText_('這個功能只有管理者可以用。')];   // 誰有課、空教室：會影響老師上課權益，不給老師、校隊看
  const td = today_(), w = (who || free)[1] || '今天';
  let from = td, to = td;
  if (w === '明天') from = to = addDays_(td, 1);
  else if (w === '後天') from = to = addDays_(td, 2);
  else if (w === '這週' || w === '本週' || w === '下週') { const wd = td.getDay(); from = addDays_(td, (wd === 0 ? 1 : wd === 6 ? 2 : 1 - wd) + (w === '下週' ? 7 : 0)); to = addDays_(from, 4); }
  const B = boardLessons_(from, to), qr = [{ label: '今天誰有課', text: '今天誰有課' }, { label: '明天誰有課', text: '明天誰有課' }, { label: '這週誰有課', text: '這週誰有課' }, { label: '🚪 今天空教室', text: '空教室' }, { label: '🚪 明天空教室', text: '明天空教室' }];
  const wdName = function (ds) { return '日一二三四五六'.charAt(parseDate_(ds).getDay()); };
  const label = function (ds) { return ds.slice(5).replace('-', '/') + '（' + wdName(ds) + '）'; };
  if (who) {
    if (!B.lessons.length) return [lxText_(w + '沒有課' + (Object.keys(B.holidays).length ? '（' + Object.keys(B.holidays).map(function (d) { return label(d) + B.holidays[d]; }).join('、') + '）' : '') + '。', qr)];
    const byDay = {};
    B.lessons.forEach(function (x) { (byDay[x.date] = byDay[x.date] || []).push(x); });
    const order = function (s) { const i = SESSIONS.indexOf(s); return i < 0 ? 9 : i; };
    const days = Object.keys(byDay).sort();
    let text = '👩‍🍳 ' + w + '誰有課：\n' + days.map(function (d) {
      const L = byDay[d].sort(function (a, b) { return order(a.session) - order(b.session) || String(a.room).localeCompare(String(b.room)); });
      const one = w === '這週' || w === '本週' || w === '下週';
      return (days.length > 1 ? '\n【' + label(d) + '】\n' : '') + L.map(function (x) {
        return (one ? '' : '') + x.session + (x.periods ? ' ' + x.periods + '節' : '') + '｜' + (x.room || '') + '｜' + (x.teacher || '') + ' ' + (x.className || '') + (x.project || x.course ? ' ' + (x.project || x.course) : '');
      }).join('\n');
    }).join('\n');
    if (text.length > 4800) text = text.slice(0, 4790) + '\n…太長了，請看電視或訂貨網總課表。';
    return [lxText_(text, qr)];
  }
  const ds = dateStr_(from);
  if (from.getDay() === 0 || from.getDay() === 6) return [lxText_(label(ds) + '是週末。', qr)];
  if (B.holidays[ds]) return [lxText_(label(ds) + '放假（' + B.holidays[ds] + '），教室都空著。', qr)];
  const used = {};
  B.lessons.forEach(function (x) { used[x.session + '|' + x.room] = (x.teacher || '') + (x.periods ? ' ' + x.periods + '節' : ''); });
  const text = '🚪 ' + label(ds) + ' 空教室：\n' + SESSIONS.slice(0, 2).concat(B.lessons.some(function (x) { return x.session === '晚上'; }) ? ['晚上'] : []).map(function (s) {
    const fr = BOARD_ROOM_ORDER.filter(function (r) { return !used[s + '|' + r]; });
    return '【' + s + '】' + (fr.length ? fr.join('、') : '全部有課');
  }).join('\n') + '\n\n※ 照課表算（「上午」有課的教室，就算只上 2 節也算有課）。';
  return [lxText_(text, qr)];
}
/** 管理者問答：今天、沒審、到貨、明天、週報（LINE 回覆免費，不算則數） */
const LX_ADM_QR_ = [{ label: '☀️ 今天', text: '今天' }, { label: '📡 現在', text: '現在' }, { label: '✅ 沒審', text: '沒審' }, { label: '🚚 到貨', text: '到貨' }, { label: '📅 明天', text: '明天' }, { label: '❗ 誰還沒訂', text: '誰還沒訂' }, { label: '📊 週報', text: '週報' }, { label: '📝 待辦', text: '待辦' }];
function lxAdmin_(t, account) {
  const k = t.replace(/^[☀️✅🚚📅📊🚦📡\s]+/u, '').replace(/[？?！!]$/, '');
  const map = { '現在': 'nw', '即時狀態': 'nw', '誰在線上': 'nw', '今天': 'td', '今天要做什麼': 'td', '狀況': 'td', '紅燈': 'td', '警示燈': 'td', '沒審': 'ap', '沒審核': 'ap', '待審核': 'ap', '審核': 'ap', '到貨': 'ar', '驗收': 'ar', '今天到貨': 'ar', '明天': 'tm', '明天要做什麼': 'tm', '週報': 'wk', '這週': 'wk' };
  const op = map[k]; if (!op) return null;
  if (!account || !isAdmin_(account)) return null;
  const td = today_(), tds = dateStr_(td), qr = LX_ADM_QR_;
  if (op === 'nw') return liveLine_(qr);
  if (op === 'td') {
    const st = alertStatus_(true), it = (st.items || []).filter(function (x) { return !x.soft; });
    const R = it.filter(function (x) { return x.lv === 'r'; }), Y = it.filter(function (x) { return x.lv === 'y'; });
    const one = function (x) { return '・' + String(x.text || '').replace(/（[^（）]*→[^（）]*）$/, ''); };
    const T = todayTasks_(), ord = T.toOrder.filter(function (x) { return x.lines; }), dv = T.deliveries;
    let text = '☀️ ' + shortDateTw_(td) + ' 今天\n';
    text += '\n🛒 要叫貨：' + (ord.length ? ord.map(function (x) { return x.vendor + (x.status === 'done' ? ' ✓' : ''); }).join('、') : '沒有');
    text += '\n🚚 要驗收：' + (dv.length ? dv.map(function (x) { return x.vendor + (x.group ? '（' + x.group + '）' : '') + (x.checked ? ' ✓' : ''); }).join('、') : '沒有');
    text += R.length ? '\n\n🔴 要馬上處理：\n' + R.map(one).join('\n') : '';
    text += Y.length ? '\n\n🟡 要留意：\n' + Y.map(one).join('\n') : '';
    if (!R.length && !Y.length) text += '\n\n🟢 一切正常';
    return [lxText_(text.slice(0, 4800), qr)];
  }
  if (op === 'ap') {
    const rows = readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.filter(function (r) { const d = toDate_(r['使用日期']); return d && d >= td; });
    const L = groupOrders_(rows, null).filter(function (o) { return o.items.some(function (x) { return x.status === '待處理'; }); }).sort(function (a, b) { return a.useDate < b.useDate ? -1 : 1; });
    if (!L.length) return [lxText_('✅ 料單都審好了 👍', qr)];
    const pend = function (o) { return o.items.some(function (x) { return x.id === PENDING_ID; }); };
    const okNos = L.filter(function (o) { return !pend(o); }).map(function (o) { return o.orderNo; });
    CacheService.getScriptCache().put('lxok:' + account, JSON.stringify(okNos.slice(0, 200)), 1800);
    const md = function (ds) { const d = parseDate_(ds); return (d.getMonth() + 1) + '/' + d.getDate() + '（' + '日一二三四五六'.charAt(d.getDay()) + '）'; };
    let text = '✅ ' + L.length + ' 張料單還沒審核：\n' + L.slice(0, 15).map(function (o, i) {
      return (i + 1) + '. ' + md(o.useDate) + ' ' + (o.onBehalfOf || o.teacher) + (o.className ? ' ' + o.className : '') + (o.project ? ' ' + o.project : '') + (pend(o) ? '（⚠️ 有新食材）' : '');
    }).join('\n') + (L.length > 15 ? '\n…還有 ' + (L.length - 15) + ' 張' : '');
    text += okNos.length ? '\n\n按下面「全部通過」會審核 ' + okNos.length + ' 張（有新食材的要先到網站審新食材）。' : '\n\n這些都有新食材，要先到網站審新食材。';
    const b = okNos.length ? [{ label: '✓ 全部通過（' + okNos.length + ' 張）', data: 'lxp=okall', show: '全部審核通過' }] : [];
    return [lxText_(text.slice(0, 4800), b.concat(qr.filter(function (q) { return q.text !== '沒審'; })))];
  }
  if (op === 'ar') {
    const dv = todayTasks_().deliveries;
    if (!dv.length) return [lxText_('🚚 今天沒有要到的貨。', qr)];
    const no = dv.filter(function (x) { return !x.checked; }), ok = dv.filter(function (x) { return x.checked; });
    const nm = function (x) { return '・' + x.vendor + (x.group ? '（' + x.group + '）' : ''); };
    return [lxText_('🚚 今天的貨\n' + (no.length ? '\n⏳ 還沒驗收：\n' + no.map(nm).join('\n') : '') + (ok.length ? '\n\n✓ 驗收好了：\n' + ok.map(nm).join('\n') : '') + (no.length ? '' : '\n\n全部都驗收好了 👍'), qr)];
  }
  if (op === 'tm') {
    let d = addDays_(td, 1); while (d.getDay() === 0 || d.getDay() === 6) d = addDays_(d, 1);
    const B = boardLessons_(d, d), ds = dateStr_(d), lab = shortDateTw_(d);
    const ord = {}; readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) { if (purchaseDate_(x['送貨日期']) === ds && String(x['狀態'] || '').trim() !== '草稿') ord[String(x['廠商'] || '').trim() + (String(x['送貨組別'] || '').trim() ? '（' + String(x['送貨組別']).trim() + '）' : '')] = 1; });
    const T = boardTodo_().filter(function (x) { return !x.done && x.due === ds; });
    let text = '📅 ' + lab + (B.holidays[ds] ? '（' + B.holidays[ds] + '）' : '') + '\n\n👩‍🍳 課：' + (B.lessons.length ? B.lessons.length + ' 堂（打「明天誰有課」看是誰）' : '沒有');
    text += '\n🚚 會到的貨：' + (Object.keys(ord).length ? Object.keys(ord).join('、') : '沒有');
    text += T.length ? '\n\n📝 到期的待辦：\n' + T.map(function (x) { return '・' + x.text; }).join('\n') : '';
    return [lxText_(text, [{ label: '👩‍🍳 明天誰有課', text: '明天誰有課' }].concat(qr))];
  }
  if (op === 'wk') { const w = ntfyWeek_(td); return [lxText_('📊 這週（' + w.range + '）\n\n' + w.text, qr)]; }
  return null;
}
/** 「功能」：列出全部可以打的字（按下面的按鈕直接用） */
function lxMenu_(t, userId) {
  if (!/^(功能|功能表|說明|怎麼用|指令|❓)$/.test(t)) return null;
  const acc = lineAccountOf_(userId), adm = acc && isAdmin_(acc);
  if (adm) return [lxText_('💬 管理者在這裡打字就能用（都免費）：\n' +
    '・☀️「今天」要做的事和紅黃燈、「明天」、「到貨」誰還沒驗收、「沒審」（可以一次全部通過）、「週報」\n' +
    '・📝「待辦 明天 10點開會」→ 放上電視待辦；很急打「急件 …」\n・📢「公告 下週一停課」→ 電視公告\n・「待辦」看清單、「完成 1」打勾\n' +
    '・🥕「查 雞蛋」→ 單位、廠商\n・🔁「再訂一次」→ 照以前的料單再訂\n・👩‍🍳「今天誰有課」「這週誰有課」\n・❗「誰還沒訂」→ 下週還沒交料單的課（加「下下週」看更後面）\n・🚪「空教室」「明天空教室」\n・📷 傳照片 → 選要放到哪一筆核銷發票\n\n（老師只能用：查食材〔看不到廠商〕、再訂一次）',
    [{ label: '❗ 誰還沒訂', text: '誰還沒訂' }, { label: '📝 待辦', text: '待辦' }, { label: '🔁 再訂一次', text: '再訂一次' }, { label: '👩‍🍳 今天誰有課', text: '今天誰有課' }, { label: '🚪 空教室', text: '空教室' }, { label: '🥕 查食材', text: '查 雞蛋' }])];
  return [lxText_('💬 在這裡打字就能用（免費）：\n・🛒 直接打「洋蔥 2斤、雞蛋 30顆」→ 放進購物車\n・✏️「改訂單」→ 改還沒截止的料單\n・🔁「調課」→ 要改上課日期，送給管理者同意（過了截止也可以）\n・🆕「新功能」→ 看系統最近新增了什麼\n・⏰「截止」→ 還剩多久、哪幾堂還沒訂\n・📋「今天料單」→ 今天訂了什麼（對貨用）\n・🆘「回報」＋發生什麼事 → 告訴管理者（可附照片）\n・🔁「再訂一次」→ 照以前的料單再訂\n・🥕「查 雞蛋」→ 單位、別名\n・「我的訂單」',
    [{ label: '🛒 打字訂貨', text: '打字訂貨' }, { label: '✏️ 改訂單', text: '改訂單' }, { label: '🔁 調課', text: '調課' }, { label: '⏰ 截止', text: '截止' }, { label: '📋 今天料單', text: '今天料單' }, { label: '🆘 回報', text: '怎麼回報？' }, { label: '🔁 再訂一次', text: '再訂一次' }, { label: '🥕 查食材', text: '查 雞蛋' }])];
}
function lineExtraReply_(text, userId) {
  const t = String(text || '').trim(), account = lineAccountOf_(userId);
  return lxMenu_(t, userId) || lxAdmin_(t, account) || lxTodo_(t, account) || lxExtraText_(t, userId, account) || lxReorder_(t, userId) || lxRooms_(t, userId) || lxItem_(t, userId) ||
    lxEditList_(t, userId) || lxResch_(t, userId) || lxDeadline_(t, userId) || lxNews_(t, userId) || lxReport_(t, userId) || lxSheet_(t, userId) || lxTypeOrder_(t, userId);
}

// ---- 老師端 ----
function lxNeedBind_() { return [lxText_('要先綁定 LINE 才能用（登入訂貨網 →「我的課」→「綁定我的 LINE」，或傳「你好」）。')]; }
function lxMyOrders_(account, since) {
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    const d = toDate_(r['使用日期']);
    return (String(r['操作老師']).trim() === account || String(r['代訂對象老師'] || '').trim() === account) && d && d >= since;
  });
  const hidden = hiddenOrders_();
  return groupOrders_(rows, account).filter(function (o) { return !hidden[o.orderNo]; });
}
/** 1. 打字直接訂貨：「洋蔥 2斤、雞蛋 30顆」→ 對食材總表，點連結登入後放進購物車 */
function lxParseLine_(t) {
  const body = String(t).replace(/^(?:🛒\s*)?(?:我要訂|訂貨|訂|叫貨|叫)\s*[:：]?\s*/, '');
  const parts = body.split(/[、，,;；\n]+/).map(function (x) { return x.trim(); }).filter(Boolean);
  const out = [];
  out.skip = [];   // 看不懂的（標題、課名…）：跳過並告訴他，不要整份都不理
  parts.forEach(function (p) {
    const nt = p.match(/\s*[(（]([^)）]*)[)）]?$/), x = nt ? p.slice(0, nt.index).trim() : p;   // 「楓糖 700毫升 (一瓶)」→ 括號放備註
    const m = x.match(/^(.{1,30}?)\s*[x×*]?\s*(\d+(?:\.\d+)?|半)\s*([^\d\s]{0,4})$/) || p.match(/^(.{1,30}?)\s*[x×*]?\s*(\d+(?:\.\d+)?|半)\s*([^\d\s]{0,4})$/);
    const few = !m && x.match(/^([^\d\s].{0,29}?)\s*(少許|適量|些許|少量|酌量)$/);   // 沒寫數量的：放進去，數量讓他自己填
    if (few) { out.push({ name: few[1].trim(), qty: '', unit: '', note: few[2] }); return; }
    if (!m || /^\d/.test(m[1])) { out.skip.push(p); return; }
    out.push({ name: m[1].trim(), qty: m[2] === '半' ? 0.5 : Number(m[2]), unit: m[3].trim(), note: nt && x !== p && m[0] === x ? nt[1].trim().slice(0, 30) : '' });
  });
  return out;
}
function lxTypeOrder_(t, userId) {
  const pre = /^(?:🛒\s*)?(?:我要訂|訂貨|訂|叫貨|叫)\s*[:：]?\s*\S/.test(t);
  if (/^(?:🛒\s*)?(?:打字訂貨|我要訂|訂貨)$/.test(t)) return [lxText_('🛒 直接打要訂的東西和數量，用「、」或換行分開，例如：\n洋蔥 2斤、雞蛋 30顆、無鹽奶油 1條\n\n我會對食材總表，給你一個按鈕，點開訂貨網東西就放進購物車了，再選上課日期送出。')];
  const list = lxParseLine_(t);
  if (!list.length) return null;
  const many = list.length >= 4 && list.length > list.skip.length;   // 看起來就是一份料單：有問題要講，不要沒反應
  if (list.length > 40) return pre || many ? [lxText_('一次最多 40 樣，這份有 ' + list.length + ' 樣，請分兩次傳。')] : null;
  const items = readItems_(), norm = function (x) { return String(x || '').replace(/\s+/g, ''); };
  const find = function (n) {
    const q = norm(n);
    return items.filter(function (x) { return norm(x.name) === q; })[0] ||
      items.filter(function (x) { return String(x.alias || '').split(/[、,，\s]+/).map(norm).indexOf(q) >= 0; })[0] || null;
  };
  // 找不到時：列出名字像的（杏仁果 → 熟杏仁果、楓糖 → 楓糖漿）
  const near = function (n) {
    const q = norm(n);
    return q.length < 2 ? [] : items.filter(function (x) { return norm(x.name).indexOf(q) >= 0; }).sort(function (a, b) { return a.name.length - b.name.length; }).slice(0, 3).map(function (x) { return x.name; });
  };
  const missText = function (x) { const l = near(x.name); return x.name + (l.length ? '（有：' + l.join('、') + '）' : ''); };
  const got = [], miss = [];
  list.forEach(function (x) {
    const c = find(x.name);
    if (!c) { miss.push(x); return; }
    // 食材有設「可用單位」就照它；沒設＝不限制，單位選單裡有的都可以
    const u = normUnit_(x.unit), ok = !u || u === c.unit || (c.units.length ? c.units.indexOf(u) >= 0 : unitLists_().all.indexOf(u) >= 0);
    got.push({ id: c.id, name: c.name, vendor: c.vendor || '', qty: x.qty, unit: ok ? (u || c.unit || '') : '', want: ok ? '' : x.unit, note: x.note || '' });
  });
  if (!pre && !many && got.length * 2 < list.length + list.skip.length) return null;   // 不像在訂貨（例如聊天剛好有數字）就不理
  const account = lineAccountOf_(userId);
  if (!account) return lxNeedBind_();
  if (!got.length) return [lxText_('食材總表裡找不到：' + miss.map(missText).join('、') + '\n試試別的寫法（傳「查 名字」可以查），或到訂貨網直接打新的名字。')];
  const code = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  CacheService.getScriptCache().put('lxcart:' + code, JSON.stringify({ a: account, items: got }), 21600);
  const link = lineLoginLink_(account, 'cart-' + code);
  const rows = got.map(function (x) { 
    if (x.qty === '') return fxT_('・' + x.name + '（' + x.note + '：數量要自己填）', { size: 'sm', color: FX_BAD });
    return fxT_('・' + x.name + ' ' + x.qty + ' ' + (x.unit || (x.want ? '（單位請重選：' + x.want + ' 不能用）' : '（單位沒寫，請自己選）')) + (x.note ? '（' + x.note + '）' : ''), { size: 'sm', color: x.unit ? '#333333' : FX_BAD });
  });
  if (miss.length) rows.push(fxT_('找不到（要自己在訂貨網加）：' + miss.map(function (x) { return missText(x) + (x.qty === '' ? '' : ' ' + x.qty + x.unit); }).join('、'), { size: 'xs', color: FX_BAD }));
  if (list.skip.length) rows.push(fxT_('這幾行沒有放進去：' + list.skip.join('、').slice(0, 120), { size: 'xs', color: '#888888' }));
  return [fxFlexMsg_('打字訂貨 ' + got.length + ' 樣', [fxB_('🛒 找到 ' + got.length + ' 樣', '點下面按鈕，放進購物車後選上課日期、送出', rows,
    link ? [{ type: 'button', style: 'primary', color: FX_BRAND, height: 'sm', action: { type: 'uri', label: '🛒 放進購物車', uri: link } }] : null)])];
}
/** 訂貨網：拿 LINE 打字訂貨的清單（只給同一位老師） */
function getLineCart(token, code) {
  const account = auth_(token);
  const raw = CacheService.getScriptCache().get('lxcart:' + String(code || '').replace(/[^0-9a-f]/g, ''));
  if (!raw) throw new Error('這個連結過期了（6 小時），請在 LINE 再打一次。');
  const o = JSON.parse(raw);
  if (o.a !== account) throw new Error('這是別的老師的清單。');
  return o.items;
}
/** 2. 改訂單：還沒截止、還沒處理的料單 */
function lxEditList_(t, userId) {
  if (!/^(?:✏️?\s*)?(改訂單|修改訂單|改料單|修改料單)$/.test(t)) return null;
  const account = lineAccountOf_(userId);
  if (!account) return lxNeedBind_();
  const list = lxMyOrders_(account, today_()).filter(function (o) { return o.status !== '已取消'; })
    .sort(function (a, b) { return String(a.useDate).localeCompare(String(b.useDate)); });
  const can = list.filter(function (o) { return o.canEdit; });
  if (!can.length) return [lxText_(account + ' 老師，現在沒有可以改的料單。' + (list.length ? '\n（' + list.length + ' 張已經過截止或管理者處理了，要改請找管理者）' : ''))];
  const bubbles = can.slice(0, 10).map(function (o) {
    const food = o.items.filter(function (i) { return i.status !== '已取消' && i.id !== TOOL_ID; });
    const link = lineLoginLink_(account, 'edit-' + o.orderNo);
    return fxB_(o.project || '（沒有實作項目）', shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.className || '') + '・' + food.length + ' 樣',
      [fxT_(food.slice(0, 8).map(function (i) { return i.name; }).join('、') + (food.length > 8 ? '…' : ''), { size: 'sm', color: FX_MUTED })],
      link ? [{ type: 'button', style: 'primary', color: FX_BRAND, height: 'sm', action: { type: 'uri', label: '✏️ 改這張', uri: link } }] : null);
  });
  return [lxText_('要改哪一張？按下去直接打開那張，改好按「儲存修改」。（截止 ' + nextDeadline_(new Date()).label + '）'), fxFlexMsg_('改訂單', bubbles)];
}
/** 3. 截止倒數＋還沒訂的課 */
/** 🆕 傳「新功能」：回最近的「🆕 新功能」留言（管理者在 系統設定 → 給老師的留言 發，樣式選 🆕 新功能）。回覆＝免費 */
function lxNews_(t, userId) {
  if (!/^(?:🆕\s*)?(新功能|最新功能|有什麼新功能|更新了什麼|系統更新|更新內容)[？?！!]?$/.test(t)) return null;
  const account = lineAccountOf_(userId), today = dateStr_(today_());
  const list = notesAll_().filter(function (n) {
    return n.style === 'new' && (!n.start || n.start <= today) && (!account || isAdmin_(account) || !n.to || !n.to.length || n.to.indexOf(account) >= 0);
  }).slice(0, 5);
  if (!list.length) return [lxText_('🆕 最近沒有新功能公告。\n不會用可以傳「教學影片」看一分鐘教學。', [{ label: '🎬 教學影片', text: '教學影片' }])];
  const text = '🆕 系統新功能\n\n' + list.map(function (n) {
    const m = String(n.start || n.at || '').match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
    return (m ? '【' + (+m[2]) + '/' + (+m[3]) + '】\n' : '') + n.text;
  }).join('\n\n').slice(0, 4800);
  return [lxText_(text, [{ label: '🎬 教學影片', text: '教學影片' }, { label: '⏰ 截止', text: '截止' }])];
}

function lxDeadline_(t, userId) {
  if (!/^(?:⏰\s*)?(截止|截止時間|幾點截止|什麼時候截止|訂貨截止|截止倒數)[？?]?$/.test(t)) return null;
  const now = new Date(), d = nextDeadline_(now), left = Math.max(0, d.at - now.getTime());
  const day = Math.floor(left / 86400000), hr = Math.floor(left % 86400000 / 3600000), min = Math.floor(left % 3600000 / 60000);
  let text = '⏰ 下次訂貨截止：' + d.label + '\n（' + shortDateTw_(parseDate_(d.from)) + '～' + shortDateTw_(parseDate_(d.to)) + ' 的課）\n還剩 ' + (day ? day + ' 天 ' : '') + hr + ' 小時 ' + min + ' 分';
  const account = lineAccountOf_(userId);
  if (account && !isAdmin_(account)) {
    const todo = lessonsWithStatus_(d.from, d.to, account).filter(function (x) { return x.status === 'todo'; });
    text += todo.length ? '\n\n⚠ 你還有 ' + todo.length + ' 堂沒訂：\n' + todo.slice(0, 10).map(function (x) { return '・' + shortDateTw_(parseDate_(x.date)) + x.session + ' ' + (x.course || '') + (x.className ? ' ' + x.className : ''); }).join('\n')
      : '\n\n👍 你那週的課都訂好了。';
  }
  return [lxText_(text, [{ label: '✏️ 改訂單', text: '改訂單' }, { label: '🔁 再訂一次', text: '再訂一次' }])];
}
/** 4. 回報問題 → 記到許願箱（類型「其他」），10 分鐘內傳的照片一起附上 */
function lxReport_(t, userId) {
  const m = t.match(/^(?:🆘\s*)?(?:問題回報|(?:我要)?(?:怎麼)?回報)\s*[:：？?]?\s*([\s\S]*)$/);
  if (!m) return null;
  const account = lineAccountOf_(userId);
  if (!account) return lxNeedBind_();
  const body = m[1].trim().slice(0, 280);
  // 只按了選單、還沒打內容：開頭就寫「還沒回報」，例子不寫像真的事情（管理者在官方帳號看到，曾經以為真的烤箱壞了、白跑一趟）
  if (!body || /^(怎麼用|怎麼回報|怎麼打|說明|教學)[？?]?$/.test(body)) return [lxText_('📖 這是使用說明，老師還沒有回報任何事。\n\n要回報的話，請自己打一行：\n回報（空一格）教室＋發生什麼事\n\n看到「✅ 回報成功」才算送出。送出後 10 分鐘內可以再傳照片，會一起附上。')];
  const lock = scriptLock_(); lock.waitLock(20000);
  const id = 'W' + Date.now() + Math.random().toString(36).slice(2, 5);
  try {
    ensureSheet_(WISH_SHEET_, WISH_HEADERS_);
    appendRows_(WISH_SHEET_, [{ 'ID': id, '時間': new Date(), '老師': account, '類型': '其他', '內容': '【LINE回報】' + body, '狀態': '待處理' }], { '時間': 'yyyy/mm/dd hh:mm' });
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().put('lxrep:' + userId, id, 600);
  // 真的有回報才跳手機（不寫老師名字）
  try { actLog_('🆘', '老師用 LINE 回報狀況', true); if (pushOn_() && ntfyCfg_().lmsg !== false) ntfySend_('🆘 老師用 LINE 回報狀況', body + '\n\n（是哪位老師，到訂貨網「建議信箱」看）', 4, ['sos']); } catch (e) {}
  return [lxText_('✅ 回報成功：「' + body + '」\n已經通知管理者。有照片的話，現在直接傳（10 分鐘內），會附在這則回報。')];
}
function lxReportPhoto_(ev, userId, id) {
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + encodeURIComponent(ev.message.id) + '/content', { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } });
  if (res.getResponseCode() !== 200) { lineReply_(ev.replyToken, '照片下載失敗，請再傳一次。'); return; }
  const week = dateStr_(today_()), blob = res.getBlob();
  blob.setName(week + ' 老師回報 ' + Utilities.formatDate(new Date(), tz_(), 'HHmmss') + (/png/.test(blob.getContentType() || '') ? '.png' : '.jpg'));
  const url = lxWeekFolder_(week).createFile(blob).getUrl();
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const r = wishRows_().filter(function (x) { return x.id === id; })[0];
    if (r) {
      const sh = ss_().getSheetByName(WISH_SHEET_), col = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].indexOf('內容') + 1;
      if (col > 0) wrSet_(sh.getRange(r._row, col), [[r.text + '\n📷 ' + url]]);
    }
  } finally { lock.releaseLock(); }
  lineReply_(ev.replyToken, '📷 照片已附在回報上。');
}
/** 5. 料單小抄：今天（明天、後天）我訂了什麼 */
function lxSheet_(t, userId) {
  const m = t.match(/^(?:📋\s*)?(今天|明天|後天)?\s*(?:的)?(料單|我的料單|料單小抄|訂了什麼)$/);
  if (!m) return null;
  const account = lineAccountOf_(userId);
  if (account && isAdmin_(account) && /^(今天|明天|後天)?\s*料單$/.test(t)) return null;   // 管理者打「料單」走原本的全部料單
  if (!account) return lxNeedBind_();
  const w = m[1] || '今天', day = addDays_(today_(), w === '明天' ? 1 : w === '後天' ? 2 : 0), ds = dateStr_(day);
  const list = lxMyOrders_(account, day).filter(function (o) { return o.useDate === ds && o.status !== '已取消'; });
  const qr = [{ label: '今天料單', text: '今天料單' }, { label: '明天料單', text: '明天料單' }, { label: '後天料單', text: '後天料單' }];
  if (!list.length) return [lxText_(account + ' 老師，' + w + '（' + shortDateTw_(day) + '）沒有料單。', qr)];
  const bubbles = list.slice(0, 10).map(function (o) {
    const live = o.items.filter(function (i) { return i.status !== '已取消'; });
    const food = live.filter(function (i) { return i.id !== TOOL_ID; }), tools = live.filter(function (i) { return i.id === TOOL_ID; });
    const rows = food.map(function (i) { return fxT_('・' + i.name + '　' + (i.qty || '') + ' ' + (i.unit || '') + (i.noOrder ? '（有貨）' : ''), { size: 'sm' }); });
    if (tools.length) rows.push(fxT_('🍳 器具：' + tools.map(function (i) { return i.name + (i.qty ? ' ' + i.qty : ''); }).join('、'), { size: 'xs', color: FX_MUTED }));
    return fxB_(o.project || '（沒有實作項目）', shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.classTime || '') + ' ' + (o.className || '') + (o.room ? ' ' + o.room : ''), rows.slice(0, 40));
  });
  return [fxFlexMsg_(w + '料單', bubbles), lxText_('要對貨就照上面勾。', qr)];
}

// ---- 4. 📷 管理者傳照片 → 放到核銷發票 ----
const LX_PHOTO_ROOT = '三信家商餐飲科進貨銷貨單';   // 跟驗收系統同一個資料夾（驗收系統才看得到）
const LX_PHOTO_COL = { inv: '發票照片', slip: '銷貨單照片', del: '送貨照片' };
function lxPhotoEvent_(ev, userId) {
  const acc = lineAccountOf_(userId);
  if (!acc || !isAdmin_(acc)) {
    const rep = acc ? CacheService.getScriptCache().get('lxrep:' + userId) : '';
    if (rep) { lxReportPhoto_(ev, userId, rep); return; }
    lineReply_(ev.replyToken, acc ? '要附照片，請先打「回報 發生什麼事」，再傳照片。' : '照片只有管理者可以傳（存到核銷發票）。'); return;
  }
  const cache = CacheService.getScriptCache(), key = 'lxph:' + userId;
  let ids = []; try { ids = JSON.parse(cache.get(key) || '[]'); } catch (e) {}
  const first = !ids.length;
  ids.push(String(ev.message.id)); ids = ids.slice(-10);
  cache.put(key, JSON.stringify(ids), 1800);
  if (!first) return;   // 一次傳好幾張：只回第一張，按按鈕時全部一起存
  const invs = lxRecentInvoices_();
  const items = [{ label: '📄 銷貨單（驗收網）', data: 'lxp=sl', show: '放到驗收網的銷貨單' }, { label: '🛒 另外叫的銷貨單', data: 'lxp=ex', show: '另外叫的（叫貨單沒有）' }].concat(invs.slice(0, 9).map(function (x) { return { label: (x.vendor + ' ' + (x.amount ? x.amount : '') + ' ' + x.date.slice(5)).slice(0, 20), data: 'lxp=i&id=' + encodeURIComponent(x.id), show: '放到：' + x.vendor + ' ' + (x.no || '') + ' ' + x.date + ' $' + x.amount }; }));
  items.push({ label: '只存雲端（不配發票）', data: 'lxp=i&id=', show: '只存到雲端硬碟' });
  items.push({ label: '❌ 取消', data: 'lxp=x', show: '取消' });
  lineReplyMsgs_(ev.replyToken, [lxText_('📷 收到照片（一次傳好幾張也可以，會一起存）。\n銷貨單照片按「📄 銷貨單（驗收網）」，會放到驗收網「💰 銷貨單」那一筆；叫貨單沒有、另外叫的按「🛒 另外叫的銷貨單」。\n發票要放到哪一筆核銷發票？（列最近建立的；找不到的話先到驗收網建立發票，再傳一次）', items)]);
}
function lxRecentInvoices_() {
  if (!ss_().getSheetByName('核銷發票')) return [];
  return readTable_('核銷發票', ['發票編號']).rows.filter(function (r) { return String(r['發票編號']).trim(); }).map(function (r) {
    const d = r['發票日期'] instanceof Date ? dateStr_(r['發票日期']) : String(r['發票日期'] || '').replace(/^'/, '');
    const c = r['建立時間'] instanceof Date ? r['建立時間'].getTime() : 0;
    return { id: String(r['發票編號']).trim(), vendor: String(r['廠商'] || ''), no: String(r['發票號碼'] || '').replace(/^'/, ''), date: d, amount: Number(r['發票金額']) || 0, c: c, row: r._row };
  }).sort(function (a, b) { return b.c - a.c || (a.date < b.date ? 1 : -1); });
}
function lxPostback_(ev, userId) {
  const p = {}; String(ev.postback && ev.postback.data || '').split('&').forEach(function (kv) { const i = kv.indexOf('='); if (i > 0) p[kv.slice(0, i)] = decodeURIComponent(kv.slice(i + 1)); });
  if (p.rs) { lxReschPostback_(ev, userId, p); return true; }
  if (!p.lxp) return false;
  const acc = lineAccountOf_(userId);
  if (!acc || !isAdmin_(acc)) { lineReply_(ev.replyToken, '只有管理者可以用。'); return true; }
  const cache = CacheService.getScriptCache(), key = 'lxph:' + userId;
  if (p.lxp === 'x') { cache.remove(key); lineReply_(ev.replyToken, '已取消，照片沒有存。'); return true; }
  if (p.lxp === 'i') {
    if (!p.id) { lineReply_(ev.replyToken, lxPhotoSave_(userId, '', '')); return true; }
    lineReplyMsgs_(ev.replyToken, [lxText_('這張是哪一種照片？', [{ label: '🧾 發票', data: 'lxp=f&id=' + encodeURIComponent(p.id) + '&f=inv', show: '發票照片' },
      { label: '📄 銷貨單', data: 'lxp=f&id=' + encodeURIComponent(p.id) + '&f=slip', show: '銷貨單照片' }, { label: '🚚 送貨照片', data: 'lxp=f&id=' + encodeURIComponent(p.id) + '&f=del', show: '送貨照片' },
      { label: '❌ 取消', data: 'lxp=x', show: '取消' }])]);
    return true;
  }
  if (p.lxp === 'sl') {   // 📄 銷貨單照片 → 一定先選哪一週（星期一常常在傳上一週的）→ 再選哪一家
    const B = lxSlipBatches_(), W = lxSlipWeeks_().filter(function (w) { return B.some(function (b) { return b.wk === w.mon; }); });
    if (!B.length) { lineReply_(ev.replyToken, '最近 4 週都沒有叫貨紀錄，找不到要放的銷貨單。照片還留著 30 分鐘。'); return true; }
    if (!p.w) {
      lineReplyMsgs_(ev.replyToken, [lxText_('📅 銷貨單上的日期是哪一週？\n（看單子上印的「日期」，不是上課那天）', W.map(function (w) {
        return { label: w.label.slice(0, 20), data: 'lxp=sl&w=' + w.mon, show: '銷貨單：' + w.label };
      }).concat([{ label: '🛒 另外叫的', data: 'lxp=ex', show: '另外叫的（叫貨單沒有）' }, { label: '❌ 取消', data: 'lxp=x', show: '取消' }]))]);
      return true;
    }
    const wk = W.filter(function (w) { return w.mon === p.w; })[0], V = B.filter(function (b) { return b.wk === p.w; });
    if (!wk) { lineReply_(ev.replyToken, '找不到那一週的叫貨紀錄，照片還留著，請再傳一張照片重新選。'); return true; }
    lineReplyMsgs_(ev.replyToken, [lxText_('📄 ' + wk.label + '，放到哪一家？\n（後面是送到的日子，選跟單子日期最近的）', V.slice(0, 11).map(function (b) {
      const nm = b.vendor + (/生涯$/.test(b.group) ? ' ' + b.group : ''), ds = b.days.map(function (d) { return shortDateTw_(parseDate_(d)); }).join('、');
      return { label: (nm + ' ' + ds).length <= 20 ? nm + ' ' + ds : nm.slice(0, 20), data: 'lxp=ss&id=' + encodeURIComponent(b.id), show: '銷貨單：' + b.label };
    }).concat([{ label: '🚚 提早／晚到', data: 'lxp=se', show: '提早或晚到的貨' }], V.length > 10 ? [] : [{ label: '📅 重選哪一週', data: 'lxp=sl', show: '重選哪一週' }], [{ label: '❌ 取消', data: 'lxp=x', show: '取消' }]))]);
    return true;
  }
  if (p.lxp === 'ex') { lineReplyMsgs_(ev.replyToken, lxExtraAsk_(userId, p.v || '', p.d || (ev.postback.params && ev.postback.params.date) || '')); return true; }
  if (p.lxp === 'se') {   // 🚚 提早送、晚送：不看單子日期，直接選哪一家、哪一次叫的貨（含下週的）
    const A = lxSlipBatches_(true);
    if (!p.v) {
      const vs = A.map(function (b) { return b.vendor; }).filter(function (v, i, a) { return a.indexOf(v) === i; }).sort();
      if (!vs.length) { lineReply_(ev.replyToken, '最近都沒有叫貨紀錄，找不到要放的銷貨單。照片還留著 30 分鐘。'); return true; }
      lineReplyMsgs_(ev.replyToken, [lxText_('🚚 提早到或晚到的貨，是哪一家？', vs.slice(0, 12).map(function (v) {
        return { label: v.slice(0, 20), data: 'lxp=se&v=' + encodeURIComponent(v), show: v };
      }).concat([{ label: '❌ 取消', data: 'lxp=x', show: '取消' }]))]);
      return true;
    }
    const td = today_(), far = function (b) { return Math.abs(parseDate_(b.days[0]) - td); };
    const L = A.filter(function (b) { return b.vendor === p.v; }).sort(function (a, b) { return far(a) - far(b); }).slice(0, 10).sort(function (a, b) { return b.days[0].localeCompare(a.days[0]); });
    if (!L.length) { lineReply_(ev.replyToken, '找不到「' + p.v + '」的叫貨紀錄，照片還留著，請再傳一張照片重新選。'); return true; }
    lineReplyMsgs_(ev.replyToken, [lxText_('📄 ' + p.v + '：這批貨「本來」是哪一天要進貨的？\n（例如星期五的貨，星期二就先到 → 選星期五那個）', L.map(function (b) {
      const ds = b.days.map(function (d) { return shortDateTw_(parseDate_(d)); }).join('、') + (/生涯$/.test(b.group) ? ' 生涯' : '');
      return { label: ds.slice(0, 20), data: 'lxp=ss&e=1&id=' + encodeURIComponent(b.id), show: '銷貨單：' + b.vendor + '，本來 ' + ds + ' 進貨' };
    }).concat([{ label: '◀ 重選哪一家', data: 'lxp=se', show: '重選哪一家' }, { label: '❌ 取消', data: 'lxp=x', show: '取消' }]))]);
    return true;
  }
  if (p.lxp === 'ss') { lineReply_(ev.replyToken, lxSlipSave_(userId, p.id, p.e)); return true; }
  if (p.lxp === 'f') { lineReply_(ev.replyToken, lxPhotoSave_(userId, p.id, LX_PHOTO_COL[p.f] ? p.f : 'inv')); return true; }
  if (p.lxp === 'okall') {   // 「沒審」列表的「全部通過」
    let nos = []; try { nos = JSON.parse(cache.get('lxok:' + acc) || '[]') || []; } catch (e) {}
    if (!nos.length) { lineReply_(ev.replyToken, '清單過期了，請再打一次「沒審」。'); return true; }
    const r = approveOrderNos_(nos, acc); cache.remove('lxok:' + acc);
    try { cache.remove('alertStatus'); } catch (e) {}
    lineReplyMsgs_(ev.replyToken, [lxText_('✓ 審核通過 ' + (r.done || []).length + ' 張。', LX_ADM_QR_)]);
    return true;
  }
  return true;
}
/** 從 LINE 下載照片 → 存到雲端硬碟 → 加到那筆核銷發票的照片欄位 */
function lxPhotoSave_(userId, invId, f) {
  const cache = CacheService.getScriptCache(), key = 'lxph:' + userId;
  let ids = []; try { ids = JSON.parse(cache.get(key) || '[]'); } catch (e) {}
  if (!ids.length) return '找不到剛才的照片（超過 30 分鐘或已經存過了），請再傳一次。';
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  const inv = invId ? lxRecentInvoices_().filter(function (x) { return x.id === invId; })[0] : null;
  if (invId && !inv) return '找不到這筆核銷發票（可能被刪掉了），照片還留著，請再傳一張照片重新選。';
  const week = dateStr_(today_()), folder = lxWeekFolder_(week), urls = [];
  ids.forEach(function (id, i) {
    try {
      const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + encodeURIComponent(id) + '/content', { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } });
      if (res.getResponseCode() !== 200) return;
      const blob = res.getBlob(), ext = /png/.test(blob.getContentType() || '') ? 'png' : 'jpg';
      blob.setName(week + ' ' + (inv ? inv.vendor + ' ' : '') + (f === 'slip' ? '銷貨單' : f === 'del' ? '送貨' : inv ? '發票' : 'LINE照片') + ' ' + Utilities.formatDate(new Date(), tz_(), 'HHmmss') + (i ? '-' + (i + 1) : '') + '.' + ext);
      urls.push(folder.createFile(blob).getUrl());
    } catch (e) { console.error('lxPhotoSave_ ' + e.message); }
  });
  cache.remove(key);
  if (!urls.length) return '照片下載失敗（LINE 只保留一段時間），請再傳一次。';
  if (inv) {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const sh = ss_().getSheetByName('核銷發票'), head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      const col = head.indexOf(LX_PHOTO_COL[f]) + 1;
      if (col < 1) return '核銷發票分頁沒有「' + LX_PHOTO_COL[f] + '」欄，照片已存到雲端硬碟：\n' + urls.join('\n');
      const cell = sh.getRange(inv.row, col), old = String(cell.getValue() || '').trim();
      wrSet_(cell, [[(old ? old + '\n' : '') + urls.join('\n')]]);
    } finally { lock.releaseLock(); }
    logError_(lineAccountOf_(userId), 'LINE 傳照片', '操作紀錄', urls.length + ' 張' + LX_PHOTO_COL[f] + ' → 核銷發票 ' + inv.id, 'LINE');
    return '✅ 已存 ' + urls.length + ' 張' + LX_PHOTO_COL[f] + '到「' + inv.vendor + ' ' + (inv.no || '') + ' ' + inv.date + '」。到驗收網「核銷」打開這筆就看得到。';
  }
  return '✅ 已存 ' + urls.length + ' 張到雲端硬碟「' + LX_PHOTO_ROOT + '」資料夾（' + week + ' 那週）。';
}
/** 銷貨單照片可以選的 4 週：這週、上週、再往前兩週（叫貨紀錄留 30 天） */
function lxSlipWeeks_() {
  const td = today_(), mon = addDays_(td, -((td.getDay() + 6) % 7)), md = function (d) { return (d.getMonth() + 1) + '/' + d.getDate(); };
  return ['這週', '上週', '上上週', '3 週前'].map(function (n, k) { const m = addDays_(mon, -7 * k); return { mon: dateStr_(m), label: n + ' ' + md(m) + '～' + md(addDays_(m, 4)) }; });
}
/**
 * 最近 4 週「送到」的叫貨單（驗收編號跟驗收網一樣：R＋上課那週星期一＋廠商＋組別）。
 * 週別照送到的日子（＝銷貨單上的日期），跟驗收網「💰 銷貨單」的分週一樣，不是上課那週：
 *   一二組、一週一次的（蛋、乾貨、飲調、統清）＝前一週星期五送、下週上課用；三四五組＝那週星期二送；生涯實作照叫貨紀錄的日期
 */
function lxSlipBatches_(all) {   // all：連下週才要進貨的也列（提早送來的）
  const W = lxSlipWeeks_(), f = W[W.length - 1].mon, t = dateStr_(addDays_(parseDate_(W[0].mon), all ? 20 : 13)), out = {};
  readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows.forEach(function (x) {
    const d = purchaseDate_(x['送貨日期']);
    if (!/^\d{4}-/.test(d) || d < f || d > t || String(x['狀態'] || '').trim() === '草稿') return;
    const vg = rcvVendor_(String(x['廠商'] || '').trim(), String(x['送貨組別'] || '').trim()), v = vg[0], g = vg[1];
    if (!v) return;
    const m = lxMonday_(d), id = 'R' + m.replace(/-/g, '') + '-' + v + (g ? '-' + g : '');
    if (!out[id]) out[id] = { id: id, mon: m, vendor: v, group: g, days: [] };
    const got = /生涯$/.test(g) ? d : dateStr_(addDays_(parseDate_(m), g.charAt(0) === '三' ? 1 : -3));
    if (out[id].days.indexOf(got) < 0) out[id].days.push(got);
  });
  return Object.keys(out).map(function (k) {
    const b = out[k]; b.days.sort(); b.wk = lxMonday_(b.days[0]);
    b.label = b.vendor + (/生涯$/.test(b.group) ? ' ' + b.group : '') + '，' + b.days.map(function (d) { return shortDateTw_(parseDate_(d)); }).join('、') + '送到';
    return b;
  }).filter(function (b) { return all || W.some(function (w) { return w.mon === b.wk; }); })
    .sort(function (a, b) { return b.wk.localeCompare(a.wk) || a.vendor.localeCompare(b.vendor) || a.days[0].localeCompare(b.days[0]); });
}
function lxMonday_(ds) { const d = parseDate_(ds); return dateStr_(addDays_(d, -((d.getDay() + 6) % 7))); }
/**
 * 🛒 另外叫的（叫貨單沒有）：選廠商 → 選單子上的日期 → 開一張「臨時銷貨單」放照片（編號 S 開頭，跟驗收網「＋ 新增銷貨單」一樣）。
 * 選單沒有的店：管理者直接打「另外叫 全聯」
 */
function lxExtraAsk_(userId, vendor, date) {
  let ids = []; try { ids = JSON.parse(CacheService.getScriptCache().get('lxph:' + userId) || '[]'); } catch (e) {}
  if (!ids.length) return [lxText_('請先傳銷貨單的照片，再選「🛒 另外叫的銷貨單」。（照片只留 30 分鐘，存過的要重傳）')];
  const no = { label: '❌ 取消', data: 'lxp=x', show: '取消' }, td = today_();
  vendor = String(vendor || '').replace(/\s+/g, ' ').trim().slice(0, 30);
  if (!vendor) {
    const vs = ['A菜商', 'B肉商', 'C蛋商', 'D海鮮', 'E中餐乾貨', 'E烘焙乾貨', 'F飲調', 'G統清', CONSUM_VENDOR];
    if (ss_().getSheetByName('銷貨單紀錄')) readTable_('銷貨單紀錄', ['驗收編號', '廠商']).rows.slice().reverse().forEach(function (r) {   // 以前開過臨時單的店，最近的 3 家
      const v = String(r['廠商'] || '').trim(); if (/^S\d{8}-/.test(String(r['驗收編號'])) && v && vs.indexOf(v) < 0 && vs.length < 11) vs.push(v);
    });
    return [lxText_('🛒 另外叫的，是哪一家？\n按鈕沒有的店，直接打「另外叫 店名」，例如：另外叫 全聯', vs.map(function (v) { return { label: v, data: 'lxp=ex&v=' + encodeURIComponent(v), show: '另外叫：' + v }; }).concat([no]))];
  }
  const d = parseDate_(date), V = 'lxp=ex&v=' + encodeURIComponent(vendor);
  if (!d || d > td) return [lxText_('📅 ' + vendor + '：單子上的日期是哪一天？' + (d ? '\n（還沒到的日期不能選）' : ''), [0, 1, 2, 3, 4, 5, 6].map(function (k) {
    const x = addDays_(td, -k); return { label: (k < 3 ? ['今天 ', '昨天 ', '前天 '][k] : '') + shortDateTw_(x), data: V + '&d=' + dateStr_(x), show: vendor + ' ' + shortDateTw_(x) };
  }).concat([{ label: '📅 選別天', data: V, pick: dateStr_(td), max: dateStr_(td) }, { label: '◀ 重選哪一家', data: 'lxp=ex', show: '重選哪一家' }, no]))];
  const ds = dateStr_(d), folder = lxWeekFolder_(lxMonday_(ds)), urls = lxFetchPhotos_(ids, folder, ds + ' ' + vendor + ' 臨時銷貨單 ');
  CacheService.getScriptCache().remove('lxph:' + userId);
  if (!urls.length) return [lxText_('照片下載失敗（LINE 的照片可能過期了），請再傳一次。')];
  // 同一家同一天已經有一張還沒填金額的：照片加進去，不重複開
  const old = ss_().getSheetByName('銷貨單紀錄') ? readTable_('銷貨單紀錄', ['驗收編號']).rows.filter(function (r) {
    return String(r['驗收編號']).indexOf('S' + ds.replace(/-/g, '') + '-') === 0 && String(r['廠商'] || '').trim() === vendor && !(Number(r['銷貨單金額']) > 0);
  })[0] : null;
  const id = old ? String(old['驗收編號']).trim() : 'S' + ds.replace(/-/g, '') + '-' + vendor + '-' + Utilities.formatDate(new Date(), tz_(), 'HHmmss');
  lxSlipPhotoPut_(userId, { id: id, mon: ds, vendor: vendor, group: '' }, urls);
  return [lxText_('✅ 已' + (old ? '加到' : '開') + '一張臨時銷貨單：' + vendor + '，' + shortDateTw_(d) + '，' + urls.length + ' 張照片。\n到驗收網「💰 銷貨單」，選 ' + shortDateTw_(parseDate_(lxMonday_(ds))) + ' 那一週，打開有「臨時」標籤的「' + vendor + '」，填好金額再按「💾 儲存銷貨單」。')];
}
/** 管理者打「另外叫 全聯」：選單沒有的店 */
function lxExtraText_(t, userId, account) {
  const m = t.match(/^(?:🛒\s*)?另外叫(?:的|料)?(?:\s+|[:：]\s*)(\S[\s\S]*)$/);
  return m && account && isAdmin_(account) ? lxExtraAsk_(userId, m[1], '') : null;
}
/** 從 LINE 下載照片存到資料夾，回傳網址 */
function lxFetchPhotos_(ids, folder, name) {
  const lineToken = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN'), urls = [];
  ids.forEach(function (mid, i) {
    try {
      const res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + encodeURIComponent(mid) + '/content', { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } });
      if (res.getResponseCode() !== 200) return;
      const blob = res.getBlob(), ext = /png/.test(blob.getContentType() || '') ? 'png' : 'jpg';
      blob.setName(name + Utilities.formatDate(new Date(), tz_(), 'HHmmss') + (i ? '-' + (i + 1) : '') + '.' + ext);
      urls.push(folder.createFile(blob).getUrl());
    } catch (e) { console.error('lxFetchPhotos_ ' + e.message); }
  });
  return urls;
}
/** 照片加到「銷貨單紀錄」那一筆（沒有就新增一筆）；b＝{ id, mon 送貨日期（起）, vendor, group } */
function lxSlipPhotoPut_(userId, b, urls) {
  const H = ['驗收編號', '送貨日期（起）', '廠商', '送貨組別', '銷貨單照片', '銷貨單金額', '銷貨單合計', '備註', '更新時間', '更新人'];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName('銷貨單紀錄') || ensureSheet_('銷貨單紀錄', H);
    const rows = readTable_('銷貨單紀錄', ['驗收編號']).rows.filter(function (r) { return String(r['驗收編號']).trim() === b.id; });
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], col = function (n) { return head.indexOf(n) + 1; };
    const who = lineAccountOf_(userId) + '（LINE）';
    if (rows.length) {
      const r = rows[0], c = col('銷貨單照片'), old = String(r['銷貨單照片'] || '').trim();
      wrSet_(sh.getRange(r._row, c), [[(old ? old + '\n' : '') + urls.join('\n')]]);
      if (col('更新時間') > 0) wrSet_(sh.getRange(r._row, col('更新時間')), [[new Date()]]);   // 別人正開著這張：存的時候會提醒「有人改過」，照片才不會被蓋掉
      if (col('更新人') > 0) wrSet_(sh.getRange(r._row, col('更新人')), [[who]]);
    } else appendRows_('銷貨單紀錄', [{ '驗收編號': b.id, '送貨日期（起）': b.mon, '廠商': b.vendor, '送貨組別': b.group, '銷貨單照片': urls.join('\n'), '更新時間': new Date(), '更新人': who }]);
  } finally { lock.releaseLock(); }
  logError_(lineAccountOf_(userId), 'LINE 傳照片', '操作紀錄', urls.length + ' 張銷貨單 → ' + b.id, 'LINE');
}
/** 從 LINE 下載照片 → 存到那週的雲端資料夾 → 加到「銷貨單紀錄」那一筆的銷貨單照片（驗收網「💰 銷貨單」看得到） */
function lxSlipSave_(userId, id, early) {
  const cache = CacheService.getScriptCache(), key = 'lxph:' + userId;
  let ids = []; try { ids = JSON.parse(cache.get(key) || '[]'); } catch (e) {}
  if (!ids.length) return '找不到剛才的照片（超過 30 分鐘或已經存過了），請再傳一次。';
  const b = lxSlipBatches_(true).filter(function (x) { return x.id === id; })[0];
  if (!b) return '找不到這一家的叫貨紀錄，照片還留著，請再傳一張照片重新選。';
  const urls = lxFetchPhotos_(ids, lxWeekFolder_(b.mon), b.mon + ' ' + b.vendor + ' 銷貨單 ');
  cache.remove(key);
  if (!urls.length) return '照片下載失敗（LINE 的照片可能過期了），請再傳一次。';
  lxSlipPhotoPut_(userId, b, urls);
  return '✅ 已放 ' + urls.length + ' 張銷貨單照片到驗收網：' + (early ? b.label.replace(/送到$/, '進貨的那張') : b.label) + '。\n到驗收網「💰 銷貨單」，選 ' + shortDateTw_(parseDate_(b.wk)) + ' 那一週，打開「' + b.vendor + '」（' + (/生涯$/.test(b.group) ? b.group : b.group.charAt(0) === '三' ? '星期二進貨' : '星期五進貨') + '），按「🔎 自動讀銷貨單」或「🤖 AI 讀取」讀金額，再按「💾 儲存銷貨單」。' + (early ? '\n日期照單子上的填就好；跳出黃色提醒時，按「✓ 是這張」。' : '');
}
function lxWeekFolder_(week) {
  const P = PropertiesService.getScriptProperties();
  let root = null; const rid = P.getProperty('LX_PHOTO_ROOT_ID');
  if (rid) { try { root = DriveApp.getFolderById(rid); if (root.isTrashed()) root = null; } catch (e) { root = null; } }
  if (!root) { const it = DriveApp.getFoldersByName(LX_PHOTO_ROOT); root = it.hasNext() ? it.next() : DriveApp.createFolder(LX_PHOTO_ROOT); P.setProperty('LX_PHOTO_ROOT_ID', root.getId()); }
  const it2 = root.getFoldersByName(week + ' 那週');
  return it2.hasNext() ? it2.next() : root.createFolder(week + ' 那週');
}

/** 老師在官方帳號按選單（或打字）時的免費回覆 */
function lineAutoReply_(text, userId) {
  const t = String(text || '').trim();
  const account = lineAccountOf_(userId);
  const url = lineUrl_('');
  if (/截止|規則/.test(t) && t.length <= 10) {
    const now = new Date(), from = earliestClassDate_(now), dl = currentDeadline_(now) > now ? currentDeadline_(now) : addDays_(currentDeadline_(now), 7);
    return '【訂貨規則】' + lockRuleText_() + '。\n' +
      '下一個截止：' + shortDateTw_(dl) + ' ' + lockTime_() + '\n' +
      '目前最早可以訂：' + shortDateTw_(from) + ' 的課，最晚可以訂 ' + MAX_DAYS_AHEAD + ' 天內的課。' + (url ? '\n' + url : '');
  }
  if (/網站|訂貨系統/.test(t) && t.length <= 10) return url ? '訂貨網站：' + url : '訂貨網站還沒部署。';
  if (/教學|影片|怎麼用|使用說明|操作說明/.test(t) && t.length <= 10) {
    if (!url) return '訂貨網站還沒部署。';
    let first = null;   // 檔名排第一的老師影片（「老師教學0_一分鐘快速上手」）直接給連結，按一下就能看
    try { first = (getHelpVideos('').videos || [])[0] || null; } catch (e) {}
    return (first ? '🎬 先看這個（' + first.name.replace(/^老師教學\d+_/, '') + '）：\nhttps://drive.google.com/file/d/' + first.id + '/view\n\n' : '') +
      '▶ 全部教學影片（不用登入就可以看，用瀏覽器打開）：\n' + lineUrl_('help');
  }
  const wantLessons = /未訂貨|還沒訂|我的課/.test(t) && t.length <= 12;
  const wantOrders = /我的訂單|訂單狀態/.test(t) && t.length <= 12;
  if (!wantLessons && !wantOrders) return '';
  if (!account) return '還沒綁定帳號，請先登入訂貨網站 →「我的課」→「綁定我的 LINE」，再把綁定碼傳給我。' + (url ? '\n' + url : '');
  if (wantLessons) {
    const from = earliestClassDate_(new Date()), to = addDays_(today_(), MAX_DAYS_AHEAD);
    const todo = lessonsWithStatus_(from, to, account).filter(function (x) { return x.status === 'todo'; })
      .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session); });
    if (!todo.length) return account + ' 老師，接下來 ' + MAX_DAYS_AHEAD + ' 天的課都已經訂貨或標記不用訂貨了。';
    return account + ' 老師，還有 ' + todo.length + ' 堂課沒訂貨：\n' + todo.slice(0, 20).map(function (x) {
      return '・' + shortDateTw_(parseDate_(x.date)) + x.session + ' ' + x.course + (x.className ? ' ' + x.className : '');
    }).join('\n') + (todo.length > 20 ? '\n…' : '') + (url ? '\n\n去訂貨：' + lineUrl_('lessons') : '');
  }
  const since = addDays_(today_(), -7);
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    const d = toDate_(r['使用日期']);
    return (String(r['操作老師']).trim() === account || String(r['代訂對象老師'] || '').trim() === account) && d && d >= since;
  });
  const orders = groupOrders_(rows, account).sort(function (a, b) { return a.useDate < b.useDate ? -1 : 1; });
  if (!orders.length) return account + ' 老師，最近沒有訂單。' + (url ? '\n' + url : '');
  return account + ' 老師最近的訂單：\n' + orders.slice(0, 15).map(function (o) {
    return '・' + shortDateTw_(parseDate_(o.useDate)) + ' ' + o.className + '「' + o.project + '」' + o.status;
  }).join('\n') + (url ? '\n\n' + url : '');
}

/** 管理者：建立官方帳號圖文選單並設為預設。
 *  有 teacherPng2 → 老師選單做成兩個分頁「訂貨｜更多」：上面一排分頁（點了切換），下面是按鈕；沒有就是舊的 6 格 */
function adminSetupRichMenu(token, adminPng, crewPng, teacherPng, teacherPng2, season, teacherPng3) {
  return prof_('adminSetupRichMenu', function () {
    const r = adminSetupRichMenu0_(token, adminPng, crewPng, teacherPng, teacherPng2, teacherPng3);
    PropertiesService.getScriptProperties().setProperty('MENU_SEASON', ['xmas', 'newyear'].indexOf(String(season || '')) >= 0 ? String(season) : '');   // 記下這次選單圖是哪個季節
    r.menuSeason = PropertiesService.getScriptProperties().getProperty('MENU_SEASON');
    return r;
  });
}
function adminSetupRichMenu0_(token, adminPng, crewPng, teacherPng, teacherPng2, teacherPng3) {
  let t0 = Date.now();
  const step = function (label) { profStep_(label, Date.now() - t0); t0 = Date.now(); };
  auth_(token, true);
  const props = PropertiesService.getScriptProperties();
  const lineToken = props.getProperty('LINE_TOKEN');
  if (!lineToken) throw new Error('請先儲存 Channel access token。');
  const url = webAppUrl_();
  if (!url) throw new Error('請先部署網站，再回來設定選單。');
  const auth = { Authorization: 'Bearer ' + lineToken };
  const btnA = [
    { type: 'message', label: '我的未訂貨課程', text: '我的未訂貨課程' },
    { type: 'uri', label: '打開訂貨網站', uri: lineUrl_('') },
    { type: 'message', label: '我的訂單', text: '我的訂單' },
    { type: 'message', label: '截止時間說明', text: '截止時間說明' },
    { type: 'message', label: '今天的課', text: '今天的課' },
    { type: 'uri', label: '我的課表', uri: lineUrl_('lessons') },
  ];
  const btnB = [
    { type: 'message', label: '打字訂貨', text: '打字訂貨' },
    { type: 'message', label: '改訂單', text: '改訂單' },
    { type: 'message', label: '明天的課', text: '明天的課' },
    { type: 'message', label: '下週的課', text: '下週的課' },
    { type: 'message', label: '教學影片', text: '教學影片' },
    { type: 'message', label: '忘記密碼', text: '忘記密碼' },
  ];
  // 第 3 頁「好用」：原本要自己打字的功能（調課、再訂一次、今天料單、回報、查食材、全部功能）
  const btnC = [
    { type: 'message', label: '調課', text: '調課' },
    { type: 'message', label: '再訂一次', text: '再訂一次' },
    { type: 'message', label: '今天料單', text: '今天料單' },
    { type: 'message', label: '回報', text: '怎麼回報？' },
    { type: 'message', label: '查食材', text: '查食材' },
    { type: 'message', label: '全部功能', text: '功能' },
  ];
  const tabbed = lineImg_(teacherPng2) && lineImg_(teacherPng), three = tabbed && lineImg_(teacherPng3);
  let id, idB = '', idC = '';
  if (tabbed) {
    const tabs = [{ type: 'richmenuswitch', label: '訂貨', richMenuAliasId: TEACHER_TAB_A, data: 'tab=a' }, { type: 'richmenuswitch', label: '更多', richMenuAliasId: TEACHER_TAB_B, data: 'tab=b' }];
    if (three) tabs.push({ type: 'richmenuswitch', label: '好用', richMenuAliasId: TEACHER_TAB_C, data: 'tab=c' });
    id = lineMakeMenu_(auth, '訂貨系統選單（訂貨）', '訂貨選單', lineTabAreas_(tabs, btnA, 3), teacherPng);
    idB = lineMakeMenu_(auth, '訂貨系統選單（更多）', '訂貨選單', lineTabAreas_(tabs, btnB, 3), teacherPng2);
    if (three) idC = lineMakeMenu_(auth, '訂貨系統選單（好用）', '訂貨選單', lineTabAreas_(tabs, btnC, 3), teacherPng3);
    lineAlias_(auth, TEACHER_TAB_A, id); lineAlias_(auth, TEACHER_TAB_B, idB); if (three) lineAlias_(auth, TEACHER_TAB_C, idC);
    step('老師選單（' + (three ? 3 : 2) + ' 頁，建立＋上傳圖片）');
  } else {
    // 舊版（6 格）：網頁沒畫圖就用舊的 RichMenu 檔
    const png = lineImg_(teacherPng) ? teacherPng : 'data:image/png;base64,' + HtmlService.createHtmlOutputFromFile('RichMenu').getContent().replace(/\s+/g, '');
    id = lineMakeMenu_(auth, '訂貨系統選單', '訂貨選單', lineTabAreas_([], btnA, 3), png);
  }
  const def = UrlFetchApp.fetch('https://api.line.me/v2/bot/user/all/richmenu/' + id, { method: 'post', muteHttpExceptions: true, headers: auth });
  step('設成預設選單');
  if (def.getResponseCode() !== 200) throw new Error('設定預設選單失敗：' + def.getContentText().slice(0, 200));
  // 刪掉舊的選單（分頁的別名已經指到新的，才刪）
  [['RICH_MENU_ID', id], ['RICH_MENU_ID_B', idB], ['RICH_MENU_ID_C', idC]].forEach(function (x) {
    const old = props.getProperty(x[0]);
    if (old && old !== x[1]) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + old, { method: 'delete', muteHttpExceptions: true, headers: auth });
    if (x[1]) props.setProperty(x[0], x[1]); else props.deleteProperty(x[0]);
  });
  if (!three) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/alias/' + TEACHER_TAB_C, { method: 'delete', muteHttpExceptions: true, headers: auth });
  if (!tabbed) [TEACHER_TAB_A, TEACHER_TAB_B].forEach(function (a) { UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/alias/' + a, { method: 'delete', muteHttpExceptions: true, headers: auth }); });
  step('刪掉舊選單');
  if (adminPng) { lineSetupAdminMenu_(adminPng); step('管理者選單（建立＋換到每位管理者）'); }
  if (crewPng) { lineSetupCrewMenu_(crewPng); step('校隊選單（建立＋換到每位校隊）'); }
  const st = automationStatus_();
  step('讀自動化狀態');
  return st;
}
const TEACHER_TAB_A = 'teacher-order', TEACHER_TAB_B = 'teacher-more', TEACHER_TAB_C = 'teacher-tools', MENU_TAB_H = 260;
/** 網頁畫好的選單圖（data URL）→ 合不合用（LINE 最大 1 MB） */
function lineImg_(d) { const b = String(d || '').replace(/^data:image\/(png|jpeg);base64,/, ''); return b.length > 1000 && b.length < 1300000; }
/** 選單按鈕位置：有分頁時上面一排 MENU_TAB_H 高放分頁，下面兩排按鈕（cols 欄） */
function lineTabAreas_(tabs, btns, cols) {
  const w = 2500, h = 1686, top = tabs.length ? MENU_TAB_H : 0, rows = Math.ceil(btns.length / cols), rh = Math.floor((h - top) / rows), cw = Math.floor(w / cols);
  const tw = tabs.length ? Math.floor(w / tabs.length) : 0;
  return tabs.map(function (a, i) { return { bounds: { x: i * tw, y: 0, width: i === tabs.length - 1 ? w - i * tw : tw, height: top }, action: a }; })
    .concat(btns.map(function (a, i) {
      const c = i % cols, r = Math.floor(i / cols);
      return { bounds: { x: c * cw, y: top + r * rh, width: c === cols - 1 ? w - c * cw : cw, height: r === rows - 1 ? h - top - r * rh : rh }, action: a };
    }));
}
/** 建一個選單＋上傳圖片，回傳 richMenuId */
function lineMakeMenu_(auth, name, bar, areas, img) {
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: auth,
    payload: JSON.stringify({ size: { width: 2500, height: 1686 }, selected: true, name: name, chatBarText: bar, areas: areas }) });
  if (res.getResponseCode() !== 200) throw new Error('建立選單失敗：' + res.getContentText().slice(0, 200));
  const id = JSON.parse(res.getContentText()).richMenuId;
  const s = String(img || ''), mime = /^data:image\/jpeg/.test(s) ? 'image/jpeg' : 'image/png';
  const up = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + id + '/content', { method: 'post', contentType: mime, muteHttpExceptions: true, headers: auth,
    payload: Utilities.base64Decode(s.replace(/^data:image\/(png|jpeg);base64,/, '')) });
  if (up.getResponseCode() !== 200) throw new Error('上傳選單圖片失敗：' + up.getContentText().slice(0, 200));
  return id;
}
/** 分頁別名：已經有就改指到新選單，沒有就建 */
function lineAlias_(auth, alias, id) {
  const u = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/alias/' + alias, { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: auth, payload: JSON.stringify({ richMenuId: id }) });
  if (u.getResponseCode() === 200) return;
  const c = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/alias', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: auth, payload: JSON.stringify({ richMenuAliasId: alias, richMenuId: id }) });
  if (c.getResponseCode() !== 200) throw new Error('設定選單分頁失敗：' + c.getContentText().slice(0, 200));
}
// ---- 校隊：加官方 LINE、傳「校隊 綁定碼」，選單只有看料單、看課表（唯讀，不能訂貨）----
/** 管理者：清掉全部校隊的 LINE（換屆、畢業）。選單換回一般版 */
function adminCrewLineClear(token) {
  auth_(token, true);
  const props = PropertiesService.getScriptProperties(), all = props.getProperties(), lineToken = props.getProperty('LINE_TOKEN');
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('CL:') !== 0) return;
    if (lineToken) { try { UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + k.slice(3) + '/richmenu', { method: 'delete', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } }); } catch (e) {} }
    props.deleteProperty(k);
  });
  props.deleteProperty('CREW_CODE');
  const list = crewRoster_(); list.forEach(function (x) { x.uid = ''; x.t = ''; }); crewRosterSave_(list);   // 名單留著，要用時再給新的碼
  return automationStatus_();
}
const CREW_TEAMS = ['中餐', '烘焙', '飲調', '咖啡', '餐飲服務', '西餐'];
/** 「中餐 王同學」「烘焙校隊 李同學」→ { team, name }（組別認不出來就是空的） */
function crewWho_(s) {
  s = String(s || '').replace(/[，,、:：]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 30);
  let team = '';
  CREW_TEAMS.forEach(function (t) { if (!team && s.indexOf(t) >= 0) team = t; });
  const name = s.replace(/(中餐|烘焙|飲調|咖啡|餐飲服務|西餐)\s*(校隊|組)?/, '').replace(/^我是\s*/, '').trim().slice(0, 12);
  return { team: team, name: name };
}
/** 校隊 LINE：{ t: 綁定時間, team, name }（舊的只存時間） */
function crewLineInfo_(userId) {
  const v = userId ? PropertiesService.getScriptProperties().getProperty('CL:' + userId) : null;
  if (!v) return null;
  try { const o = JSON.parse(v); if (o && typeof o === 'object') return { t: o.t || '', team: o.team || '', name: o.name || '', rid: o.rid || '' }; } catch (e) {}
  return { t: v, team: '', name: '', rid: '' };
}
function crewLineSave_(userId, info) {
  PropertiesService.getScriptProperties().setProperty('CL:' + userId, JSON.stringify({ t: info.t, team: info.team || '', name: info.name || '' }));
}
// ---- 校隊名單：管理者先新增名字，每人一組綁定碼（7 天、用一次），確定是誰綁的 ----
const CREW_CODE_DAYS = 7;
function crewRoster_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('CREW_ROSTER') || '[]') || []; } catch (e) { return []; } }
function crewRosterSave_(list) { PropertiesService.getScriptProperties().setProperty('CREW_ROSTER', JSON.stringify(list)); }
function crewNewCode_(list) {
  const used = {}; list.forEach(function (x) { if (x.code) used[x.code] = true; });
  let c; do { c = String(Math.floor(100000 + Math.random() * 900000)); } while (used[c]);
  return c;
}
function lineCrewBind_(code, src) {
  if (!src || src.type !== 'user' || !src.userId) return '請用個人聊天室（不是群組）傳「校隊 綁定碼」。';
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const list = crewRoster_(), now = Date.now();
    const r = list.find(function (x) { return x.code && x.code === code; });
    if (!r || !(r.until > now)) return '校隊綁定碼不正確或已過期，請找管理者拿新的（每個人的碼都不一樣，不能用別人的）。';
    // 這支 LINE 之前綁過別人：先解除那個名字
    list.forEach(function (x) { if (x.uid === src.userId && x.id !== r.id) { x.uid = ''; x.t = ''; } });
    if (r.uid && r.uid !== src.userId) PropertiesService.getScriptProperties().deleteProperty('CL:' + r.uid);   // 同一個名字換手機
    r.uid = src.userId; r.t = Utilities.formatDate(new Date(), tz_(), 'yyyy/MM/dd HH:mm'); r.code = ''; r.until = 0;
    crewRosterSave_(list);
    PropertiesService.getScriptProperties().setProperty('CL:' + src.userId, JSON.stringify({ t: r.t, team: r.team, name: r.name, rid: r.id }));
  } finally { lock.releaseLock(); }
  lineLinkMenu_(src.userId, 'CREW_RICH_MENU_ID');
  const me = crewLineInfo_(src.userId);
  return '校隊綁定完成，' + (me.team ? me.team + '校隊 ' : '') + me.name + '！\n下方選單按「🗓 總課表」可以打開網頁，看總課表和每張料單（今天、明天、這週、下週或指定日期都可以）；也可以看今天／明天料單、課表、「🔍 查老師」（選單沒換的話，關掉聊天室再打開）。';
}
/** 組別的共用訂貨帳號：「中餐校隊」「烘焙校隊」…（帳號設定裡有、而且啟用才算） */
function crewTeamAccount_(team) {
  if (!team) return '';
  const name = team + '校隊';
  const r = readTable_(SHEET.accounts, ['帳號', '啟用']).rows.find(function (x) { return String(x['帳號']).trim() === name && isTrue_(x['啟用']); });
  return r ? name : '';
}
/** 名單上這位（LINE userId）能不能用組別帳號訂貨：{ account, label } 或 null */
function crewOrderOf_(uid) {
  const me = crewLineInfo_(uid);
  if (!me || !me.rid) return null;
  const r = crewRoster_().find(function (x) { return x.id === me.rid && x.uid === uid; });
  if (!r || !r.canOrder) return null;
  const acc = crewTeamAccount_(r.team);
  return acc ? { account: acc, label: r.team + '校隊 ' + r.name, name: r.name } : null;
}
/** LINE 校隊訂貨連結（10 分鐘、用一次）：打開就登入組別共用帳號，訂單記學生名字 */
function crewOrderLink_(uid) {
  const code = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  CacheService.getScriptCache().put('colink:' + code, uid, LINE_LOGIN_MINUTES * 60);
  const u = lineUrl_('');
  return u ? u + '&co=' + code : '';
}
function loginByCrewLink(code) {
  code = String(code || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 64);
  const cache = CacheService.getScriptCache(), uid = code ? cache.get('colink:' + code) : null;
  if (!uid) throw new Error('這個訂貨連結已經過期或用過了，請在 LINE 再按一次「🛒 校隊訂貨」。');
  cache.remove('colink:' + code);
  const c = crewOrderOf_(uid);
  if (!c) throw new Error('你沒有訂貨權限（或組別帳號停用了），請找管理者。');
  const token = Utilities.getUuid();
  cache.put('session:' + token, c.account, SESSION_HOURS * 3600);
  cache.put('sessstu:' + token, c.name, SESSION_HOURS * 3600);
  try { logLogin_(c.account, '成功（LINE 校隊：' + c.label + '）'); } catch (e) {}
  CUR_STUDENT_ = c.name;
  const data = getBootstrap(token);
  data.student = c.name;
  return { token: token, account: c.account, isAdmin: false, mustChange: false, data: data };
}
/** 管理者：校隊名單（每人狀態：等綁定＋碼／已綁定）＋沒在名單上、以前用共用碼綁的 */
function adminCrewRoster(token) {
  auth_(token, true);
  const now = Date.now(), list = crewRoster_(), props = PropertiesService.getScriptProperties().getProperties();
  const out = list.map(function (x) {
    return { id: x.id, team: x.team, name: x.name, bound: !!(x.uid && props['CL:' + x.uid]), t: x.t || '', canOrder: !!x.canOrder,
      code: x.code && x.until > now ? x.code : '', until: x.code && x.until > now ? Utilities.formatDate(new Date(x.until), tz_(), 'MM/dd') : '', expired: !!(x.code && !(x.until > now)) };
  });
  const inRoster = {}; list.forEach(function (x) { if (x.uid) inRoster[x.uid] = true; });
  Object.keys(props).forEach(function (k) {
    if (k.indexOf('CL:') !== 0 || inRoster[k.slice(3)]) return;
    const me = crewLineInfo_(k.slice(3));
    out.push({ id: 'L:' + k.slice(3), team: me.team, name: me.name || '（沒有名字）', bound: true, t: me.t, legacy: true });
  });
  return out.sort(function (a, b) { return (CREW_TEAMS.indexOf(a.team) + 99 * !a.team) - (CREW_TEAMS.indexOf(b.team) + 99 * !b.team) || a.name.localeCompare(b.name, 'zh-Hant'); });
}
/**
 * 管理者：名單操作。action：'add'（names 可以好幾個，「、」隔開）、'code'（重新產生這個人的碼）、'save'（改組別、名字）、'remove'（移除，LINE 也解除）
 */
function adminCrewRosterEdit(token, action, id, team, names) {
  auth_(token, true);
  if (CREW_TEAMS.indexOf(String(team || '')) < 0) team = '';
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const list = crewRoster_(), until = Date.now() + CREW_CODE_DAYS * 86400000, props = PropertiesService.getScriptProperties();
    const unlink = function (uid) {
      if (!uid) return;
      const lineToken = props.getProperty('LINE_TOKEN');
      if (lineToken) { try { UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + uid + '/richmenu', { method: 'delete', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } }); } catch (e) {} }
      props.deleteProperty('CL:' + uid);
    };
    if (action === 'import') {
      // 一次貼整份名單：每一行「組別 名字 名字…」或「組別：名字、名字」；同組已經有的跳過，不會重複
      let cur = '', added = 0, skipped = 0;
      String(names || '').split(/\n+/).forEach(function (line) {
        line = String(line).replace(/[（(][^）)]*[）)]/g, ' ').replace(/[，,、:：\t]/g, ' ').replace(/\s+/g, ' ').trim();
        if (!line) return;
        const tm = CREW_TEAMS.filter(function (t) { return line.indexOf(t) === 0; }).sort(function (a, b) { return b.length - a.length; })[0];
        if (tm) { cur = tm; line = line.slice(tm.length).replace(/^\s*(校隊|組)/, '').trim(); }
        if (!cur) throw new Error('第一行要先寫組別（' + CREW_TEAMS.join('、') + '）。');
        line.split(' ').map(function (n) { return clean_(n.replace(/^\d+$/, ''), 12); }).filter(Boolean).forEach(function (n) {
          if (list.some(function (x) { return x.team === cur && x.name === n; })) { skipped++; return; }
          list.push({ id: Utilities.getUuid().slice(0, 8), team: cur, name: n, code: crewNewCode_(list), until: until, uid: '', t: '' });
          added++;
        });
      });
      if (!added && !skipped) throw new Error('沒有讀到名字。');
      crewRosterSave_(list);
      return { list: adminCrewRoster(token), imported: { added: added, skipped: skipped } };
    }
    if (action === 'add') {
      if (!team) throw new Error('請選組別。');
      const ns = String(names || '').split(/[、,，\s\n]+/).map(function (n) { return clean_(n, 12); }).filter(Boolean);
      if (!ns.length) throw new Error('請輸入名字。');
      ns.forEach(function (n) {
        if (list.some(function (x) { return x.team === team && x.name === n; })) throw new Error(team + '校隊已經有「' + n + '」了。');
        list.push({ id: Utilities.getUuid().slice(0, 8), team: team, name: n, code: crewNewCode_(list), until: until, uid: '', t: '' });
      });
    } else if (String(id || '').indexOf('L:') === 0) {   // 以前用共用碼綁的
      const uid = String(id).slice(2).replace(/[^A-Za-z0-9]/g, '');
      if (action === 'remove') unlink(uid);
      else if (action === 'save') { const me = crewLineInfo_(uid); if (me) crewLineSave_(uid, { t: me.t, team: team, name: clean_(names, 12) }); }
      else throw new Error('以前用共用碼綁的請先移除，再加到名單、給新的碼。');
    } else {
      const r = list.find(function (x) { return x.id === id; });
      if (!r) throw new Error('找不到這位校隊，請重新整理。');
      if (action === 'code') { r.code = crewNewCode_(list); r.until = until; }
      else if (action === 'order-on' || action === 'order-off') {
        if (action === 'order-on' && !crewTeamAccount_(r.team)) throw new Error('帳號設定裡沒有「' + r.team + '校隊」這個帳號（或停用了），請先建立，校隊才能用它訂貨。');
        r.canOrder = action === 'order-on';
      }
      else if (action === 'save') {
        r.team = team || r.team; r.name = clean_(names, 12) || r.name;
        if (r.uid && props.getProperty('CL:' + r.uid)) props.setProperty('CL:' + r.uid, JSON.stringify({ t: r.t, team: r.team, name: r.name, rid: r.id }));
      } else if (action === 'remove') { unlink(r.uid); list.splice(list.indexOf(r), 1); }
      else throw new Error('動作不正確。');
    }
    crewRosterSave_(list);
  } finally { lock.releaseLock(); }
  return adminCrewRoster(token);
}
/** 校隊改名字、組別：「我是 中餐 王同學」 */
function lineCrewName_(text, userId) {
  const me = crewLineInfo_(userId);
  if (!me) return null;
  if (me.rid) return '你是「' + (me.team ? me.team + '校隊 ' : '') + me.name + '」，名字由管理者設定；要改請找管理者。';
  const w = crewWho_(text);
  if (!w.name && !w.team) return '請傳「我是 中餐 王同學」（組別：中餐／烘焙／飲調／西餐）。';
  crewLineSave_(userId, { t: me.t, team: w.team || me.team, name: w.name || me.name });
  const n = crewLineInfo_(userId);
  return '已登記：' + (n.team ? n.team + '校隊 ' : '') + (n.name || '（沒有名字）') + '。' + (n.team ? '' : '\n組別還沒登記，請傳「我是 中餐 ' + (n.name || '王同學') + '」。');
}
/** 校隊網頁查詢的連結（12 小時內可以重複打開；管理者移除這位校隊就失效） */
const CREW_VIEW_HOURS = 12;
function crewViewLink_(userId) {
  const code = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  CacheService.getScriptCache().put('cvlink:' + code, userId, CREW_VIEW_HOURS * 3600);
  const u = lineUrl_('');
  return u ? u + '&cv=' + code : '';
}
/** 網頁：校隊用 LINE 連結打開查詢頁（不用帳號密碼，只能看） */
function crewViewLogin(code) {
  code = String(code || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 64);
  const uid = code ? CacheService.getScriptCache().get('cvlink:' + code) : null;
  const me = uid ? crewLineInfo_(uid) : null;
  if (!me) throw new Error('這個連結已經過期（' + CREW_VIEW_HOURS + ' 小時），或你已經不是校隊了。請在 LINE 再按一次「🗓 總課表」。');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('cview:' + token, uid, CREW_VIEW_HOURS * 3600);
  return { token: token, team: me.team, name: me.name, label: (me.team ? me.team + '校隊 ' : '校隊 ') + (me.name || '') };
}
/** 誰可以看校隊查詢頁：LINE 校隊（cview）、校隊帳號、管理者 */
function crewViewer_(token) {
  const cache = CacheService.getScriptCache(), t = String(token || '');
  const uid = t ? cache.get('cview:' + t) : null;
  if (uid) {
    const me = crewLineInfo_(uid);
    if (!me) throw new Error('你已經不是校隊了（管理者移除了），請找管理者。');
    return (me.team ? me.team + '校隊 ' : '校隊 ') + (me.name || '');
  }
  const account = t ? cache.get('session:' + t) : null;
  if (!account) throw new Error('SESSION_EXPIRED');
  if (!isAdmin_(account) && !isCrew_(account)) throw new Error('只有校隊和管理者可以看。');
  return account;
}
/**
 * 校隊查詢：一週（週一～週五）每堂課、叫料了沒、每張料單的食材。mon：那週的週一 'yyyy-MM-dd'
 * 只能看，不回傳成本、單價。
 */
function crewWeek(token, mon, to) {
  fastReads_();
  const who = crewViewer_(token);
  let m = parseDate_(mon) || today_(), fri;
  const t2 = parseDate_(to);
  if (t2) {   // 指定日期：從 mon 到 to（最多 31 天）
    if (t2 < m) throw new Error('結束日期要在開始日期之後。');
    if ((t2 - m) / 86400000 > 31) throw new Error('一次最多查 31 天，請把日期縮短一點。');
    fri = t2;
  } else {
    m = addDays_(m, -((m.getDay() + 6) % 7));
    fri = addDays_(m, 4);
  }
  // 科別（中餐／烘焙／飲調）：有料單照料單的科別，沒有就照教室、課程名稱猜
  const deptOf = function (room, course, os) {
    const d = (os || []).map(function (o) { return String(o.dept || ''); }).filter(Boolean)[0];
    if (d) return /烘焙|西點/.test(d) ? '烘焙' : /飲|調|咖啡/.test(d) ? '飲調' : /中餐|中式|西餐|餐/.test(d) ? '中餐' : d;
    const t = String(room || '') + ' ' + String(course || '');
    return /烘|麵包|西點|蛋糕|點心/.test(t) ? '烘焙' : /飲調|飲料|調酒|咖啡|吧檯|茶|調[一二三四五六]|迦/.test(t) ? '飲調' : /中|餐|廚|烹|料理/.test(t) ? '中餐' : '';   // 「烹調」不算飲調
  };
  const lessons = lessonsWithStatus_(m, fri, null).map(function (x) {
    return { date: x.date, session: x.session, teacher: x.teacher, className: x.className || '', course: x.course || '', room: x.room || '', status: x.status, holiday: x.holiday || '',
      dept: deptOf(x.room, x.course, x.orders), orders: (x.orders || []).map(function (o) { return o.orderNo; }) };
  });
  const orders0 = ordersBetween_(m, fri).filter(function (o) { return o.status !== '已取消'; });
  const ded = deductNotes_(orders0);   // 扣貨扣掉的：旁邊標「扣貨已扣掉」，校隊才不會以為廠商沒送
  const orders = orders0.map(function (o) {
    return { orderNo: o.orderNo, date: o.useDate, session: o.classTime, teacher: o.onBehalfOf || o.teacher, className: o.className || '', project: o.project || '', groups: o.groups || '', room: o.room || '', status: o.status, dept: o.dept || '', career: !!o.career,
      items: o.items.filter(function (i) { return i.status !== '已取消' && i.name; }).map(function (i) { return { name: i.name, qty: Math.round(Number(i.qty) * 100) / 100, unit: i.unit || '', vendor: i.vendor || '', noOrder: !!i.noOrder, tool: i.id === TOOL_ID, note: i.note || '', ded: ded[o.orderNo + '|' + i.name] || '' }; }) };
  });
  return { who: who, mon: dateStr_(m), fri: dateStr_(fri), lessons: lessons, orders: orders, holidays: holidaysBetween_(m, fri) };
}
function lineIsCrew_(userId) { return !!(userId && PropertiesService.getScriptProperties().getProperty('CL:' + userId)); }
function lineLinkMenu_(userId, key) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(key), lineToken = props.getProperty('LINE_TOKEN');
  if (!id || !lineToken || !userId) return;
  try { UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + userId + '/richmenu/' + id, { method: 'post', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } }); } catch (e) {}
}
/** 校隊選單（2×2）：今天料單、明天料單、今天課表、明天課表 */
function lineSetupCrewMenu_(png) {
  const props = PropertiesService.getScriptProperties(), lineToken = props.getProperty('LINE_TOKEN');
  const b64 = String(png || '').replace(/^data:image\/(png|jpeg);base64,/, ''), mime = /^data:image\/jpeg/.test(String(png || '')) ? 'image/jpeg' : 'image/png';   // 七彩的用 JPG（LINE 選單圖片最大 1 MB）
  if (!lineToken || b64.length < 1000 || b64.length > 1300000) return;
  const auth = { Authorization: 'Bearer ' + lineToken };
  const w = 2500, h = 1686, cw = Math.floor(w / 3), rh = h / 2;
  const areas = [['今天料單', '今天料單'], ['明天料單', '明天料單'], ['查老師', '查老師'], ['今天課表', '今天課表'], ['明天課表', '明天課表'], ['總課表', '總課表']].map(function (a, i) {
    const c = i % 3, r = Math.floor(i / 3);
    return { bounds: { x: c * cw, y: r * rh, width: c === 2 ? w - 2 * cw : cw, height: rh }, action: { type: 'message', label: a[0], text: a[1] } };
  });
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: auth,
    payload: JSON.stringify({ size: { width: w, height: h }, selected: true, name: '訂貨系統校隊選單', chatBarText: '校隊選單', areas: areas }) });
  if (res.getResponseCode() !== 200) throw new Error('建立校隊選單失敗：' + res.getContentText().slice(0, 200));
  const id = JSON.parse(res.getContentText()).richMenuId;
  const up = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + id + '/content', { method: 'post', contentType: mime, muteHttpExceptions: true, headers: auth, payload: Utilities.base64Decode(b64) });
  if (up.getResponseCode() !== 200) throw new Error('上傳校隊選單圖片失敗：' + up.getContentText().slice(0, 200));
  const old = props.getProperty('CREW_RICH_MENU_ID');
  if (old && old !== id) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + old, { method: 'delete', muteHttpExceptions: true, headers: auth });
  props.setProperty('CREW_RICH_MENU_ID', id);
  const all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('CL:') === 0) lineLinkMenu_(k.slice(3), 'CREW_RICH_MENU_ID'); });
}
/** 管理者專用選單（2×3）：補訂貨、訂貨系統、驗收系統／查看課表、查看料單、查看叫貨單。圖片在瀏覽器畫好傳上來 */
const ADMIN_TABS = ['admin-today', 'admin-nag', 'admin-sys'];
/** 管理者分頁選單（今天｜催料｜系統，每頁 2×3）：pngs = 三張圖。設好後已綁定的管理者換成第一頁 */
function lineSetupAdminTabs_(pngs) {
  const props = PropertiesService.getScriptProperties(), auth = { Authorization: 'Bearer ' + props.getProperty('LINE_TOKEN') };
  const m = function (label, text) { return { type: 'message', label: label, text: text || label }; };
  const pages = [
    [m('今天課表'), m('今天料單'), m('今天叫貨單'), m('明天料單'), m('明天叫貨單'), m('補訂貨')],
    [m('還沒叫料'), m('訂貨進度'), m('名單文字版', '還沒叫料文字版'), m('下下週未叫料', '還沒叫料 下下週'), m('查老師'), m('本週未叫料', '還沒叫料文字版 本週')],
    [m('訂貨網', '訂貨系統'), m('驗收網', '驗收系統'), m('驗證碼'), m('明天課表'), m('管理者說明'),
      props.getProperty('RICH_MENU_ID_B') ? { type: 'richmenuswitch', label: '老師選單', richMenuAliasId: TEACHER_TAB_A, data: 'tab=teacher' } : m('管理者說明')],
  ];
  const tabs = [['今天', 'today'], ['催料', 'nag'], ['系統', 'sys']].map(function (x, i) { return { type: 'richmenuswitch', label: x[0], richMenuAliasId: ADMIN_TABS[i], data: 'admin=' + x[1] }; });
  const ids = pages.map(function (btns, i) { return lineMakeMenu_(auth, '管理者選單（' + tabs[i].label + '）', '管理者選單', lineTabAreas_(tabs, btns, 3), pngs[i]); });
  ids.forEach(function (id, i) { lineAlias_(auth, ADMIN_TABS[i], id); });
  [['ADMIN_RICH_MENU_ID', ids[0]], ['ADMIN_RICH_MENU_ID_B', ids[1]], ['ADMIN_RICH_MENU_ID_C', ids[2]]].forEach(function (x) {
    const old = props.getProperty(x[0]);
    if (old && ids.indexOf(old) < 0) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + old, { method: 'delete', muteHttpExceptions: true, headers: auth });
    props.setProperty(x[0], x[1]);
  });
  const all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('LU:') === 0 && isAdmin_(k.slice(3))) lineLinkAdminMenu_(all[k]); });
}
function lineSetupAdminMenu_(png) {
  if (Array.isArray(png)) { if (png.length === 3 && png.every(lineImg_) && PropertiesService.getScriptProperties().getProperty('LINE_TOKEN')) lineSetupAdminTabs_(png); return; }
  const props = PropertiesService.getScriptProperties(), lineToken = props.getProperty('LINE_TOKEN');
  const b64 = String(png || '').replace(/^data:image\/(png|jpeg);base64,/, ''), mime = /^data:image\/jpeg/.test(String(png || '')) ? 'image/jpeg' : 'image/png';   // 七彩的用 JPG（LINE 選單圖片最大 1 MB）
  if (!lineToken || b64.length < 1000 || b64.length > 1300000) return;
  const auth = { Authorization: 'Bearer ' + lineToken };
  const w = 2500, h = 1686, cw = Math.floor(w / 3), rh = h / 2;
  const areas = [
    { action: { type: 'message', label: '還沒叫料的老師', text: '還沒叫料' } },
    { action: { type: 'message', label: '下週訂貨進度', text: '訂貨進度' } },
    { action: { type: 'message', label: '驗證碼', text: '驗證碼' } },
    { action: { type: 'message', label: '訂貨網', text: '訂貨系統' } },
    { action: { type: 'message', label: '驗收網', text: '驗收系統' } },
    { action: { type: 'message', label: '快速補訂貨', text: '補訂貨' } },
  ].map(function (a, i) { const c = i % 3, r = Math.floor(i / 3); a.bounds = { x: c * cw, y: r * rh, width: c === 2 ? w - 2 * cw : cw, height: rh }; return a; });
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: auth,
    payload: JSON.stringify({ size: { width: w, height: h }, selected: true, name: '訂貨系統管理者選單', chatBarText: '管理者選單', areas: areas }) });
  if (res.getResponseCode() !== 200) throw new Error('建立管理者選單失敗：' + res.getContentText().slice(0, 200));
  const id = JSON.parse(res.getContentText()).richMenuId;
  const up = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + id + '/content', { method: 'post', contentType: mime, muteHttpExceptions: true, headers: auth, payload: Utilities.base64Decode(b64) });
  if (up.getResponseCode() !== 200) throw new Error('上傳管理者選單圖片失敗：' + up.getContentText().slice(0, 200));
  const old = props.getProperty('ADMIN_RICH_MENU_ID');
  if (old && old !== id) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + old, { method: 'delete', muteHttpExceptions: true, headers: auth });
  props.setProperty('ADMIN_RICH_MENU_ID', id);
  ['ADMIN_RICH_MENU_ID_B', 'ADMIN_RICH_MENU_ID_C'].forEach(function (k) { const o = props.getProperty(k); if (o) UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu/' + o, { method: 'delete', muteHttpExceptions: true, headers: auth }); props.deleteProperty(k); });
  // 已經綁定 LINE 的管理者，選單換成管理者版
  const all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('LU:') === 0 && isAdmin_(k.slice(3))) lineLinkAdminMenu_(all[k]); });
}
function lineLinkAdminMenu_(userId) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('ADMIN_RICH_MENU_ID'), lineToken = props.getProperty('LINE_TOKEN');
  if (!id || !lineToken || !userId) return;
  try { UrlFetchApp.fetch('https://api.line.me/v2/bot/user/' + userId + '/richmenu/' + id, { method: 'post', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + lineToken } }); } catch (e) {}
}

// ---- 管理者在 LINE 查：課表、料單、補訂貨（卡片，回覆不算則數）----
const FX_BRAND = '#8a2b1a', FX_MUTED = '#78716c', FX_BAD = '#b42318', FX_OK = '#067647';
function fxT_(t, o) { return Object.assign({ type: 'text', text: String(t == null || t === '' ? ' ' : t).slice(0, 2000), wrap: true }, o || {}); }
function fxB_(title, sub, rows, footer) {
  const b = { type: 'bubble', size: 'mega',
    header: { type: 'box', layout: 'vertical', backgroundColor: FX_BRAND, paddingAll: '14px', contents: [fxT_(title, { color: '#ffffff', weight: 'bold', size: 'lg' })].concat(sub ? [fxT_(sub, { color: '#ffffffcc', size: 'sm', margin: 'xs' })] : []) },
    body: { type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '14px', contents: rows.length ? rows : [fxT_('（沒有）', { color: FX_MUTED })] } };
  if (footer && footer.length) b.footer = { type: 'box', layout: footer.length <= 3 ? 'horizontal' : 'vertical', spacing: 'xs', paddingAll: '8px', contents: footer };
  return b;
}
function fxBtn_(label, text) { return { type: 'button', style: 'link', height: 'sm', action: { type: 'message', label: String(label).slice(0, 20), text: text } }; }
function fxFlexMsg_(alt, bubbles) { return { type: 'flex', altText: String(alt).slice(0, 380), contents: bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles.slice(0, 12) } }; }
/** 「今天」「明天」「11/12」「2026-11-12」→ Date；沒寫＝今天 */
function lineDateArg_(s) {
  s = String(s || '').trim();
  const t = today_();
  if (!s || /^(今天|今日)$/.test(s)) return t;
  if (/^(明天|明日)$/.test(s)) return addDays_(t, 1);
  if (s === '後天') return addDays_(t, 2);
  if (/^(昨天|昨日)$/.test(s)) return addDays_(t, -1);
  let m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  if (m) return new Date(+m[1], m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})[\/.月-](\d{1,2})日?$/);
  if (m) { const d = new Date(t.getFullYear(), m[1] - 1, +m[2]); return d < addDays_(t, -180) ? new Date(t.getFullYear() + 1, m[1] - 1, +m[2]) : d; }
  return null;
}
let LINE_VIEW_CREW_ = false;   // 這次回覆是給校隊看（快速按鈕不放叫貨單）
/** 老師名單（帳號設定裡啟用的老師，不含管理者、校隊） */
function lineTeacherNames_() {
  return readTable_(SHEET.accounts, ['帳號', '啟用']).rows
    .filter(function (r) { return isTrue_(r['啟用']); })
    .map(function (r) { return String(r['帳號']).trim(); })
    .filter(function (a) { return a && ADMIN_ACCOUNTS.indexOf(a) < 0 && crewAccounts_().indexOf(a) < 0; });
}
/** 🔍 查老師：這週＋下週每一堂課（叫料了沒、做什麼）；沒打名字就列這兩週有課的老師讓他點 */
function lineTeacherMsgs_(q) {
  const t0 = today_(), mon = addDays_(t0, -((t0.getDay() + 6) % 7)), fri2 = addDays_(mon, 11);
  const all = lessonsWithStatus_(mon, fri2, null);
  const names = lineTeacherNames_();
  all.forEach(function (x) { if (x.teacher && names.indexOf(x.teacher) < 0) names.push(x.teacher); });
  const qr = function (list) { return { items: list.slice(0, 13).map(function (n) { return { type: 'action', action: { type: 'message', label: String(n).slice(0, 20), text: '老師 ' + n } }; }) }; };
  if (!q) {
    const busy = {};
    all.forEach(function (x) { if (x.teacher) busy[x.teacher] = (busy[x.teacher] || 0) + 1; });
    const list = Object.keys(busy).sort(function (a, b) { return busy[b] - busy[a] || a.localeCompare(b); });
    if (!list.length) return [{ type: 'text', text: '這週和下週沒有課。' }];
    return [{ type: 'text', text: '要查哪位老師？點下面的名字，或直接打「老師 王小明」。\n這週和下週有課的老師：' + list.join('、'), quickReply: qr(list) }];
  }
  let hit = names.filter(function (n) { return n === q; });
  if (!hit.length) hit = names.filter(function (n) { return n.indexOf(q) >= 0 || q.indexOf(n) >= 0; });
  if (!hit.length) return [{ type: 'text', text: '找不到「' + q + '」老師，名字要跟訂貨系統的帳號一樣。打「查老師」可以看名單。' }];
  if (hit.length > 1) return [{ type: 'text', text: '有好幾位：' + hit.join('、') + '，請點一位。', quickReply: qr(hit) }];
  const name = hit[0];
  const list = all.filter(function (x) { return x.teacher === name; })
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session); });
  const ST = { ordered: ['✓ 有料單', FX_OK], skipped: ['不用訂', FX_MUTED], holiday: ['放假', FX_MUTED], todo: ['✗ 還沒訂', FX_BAD] };
  const nextMon = dateStr_(addDays_(mon, 7));
  const rows = [];
  ['這週', '下週'].forEach(function (lab, wi) {
    const part = list.filter(function (x) { return wi ? x.date >= nextMon : x.date < nextMon; });
    rows.push(fxT_(lab + '（' + shortDateTw_(addDays_(mon, wi * 7)) + ' 起）', { size: 'xs', color: FX_MUTED, weight: 'bold' }));
    if (!part.length) { rows.push(fxT_('沒有課', { size: 'sm', color: FX_MUTED })); return; }
    part.forEach(function (x) {
      const st = ST[x.status] || ['', FX_MUTED];
      rows.push({ type: 'box', layout: 'horizontal', contents: [
        { type: 'box', layout: 'vertical', flex: 6, contents: [fxT_(shortDateTw_(parseDate_(x.date)) + ' ' + (x.session === '晚上' ? '夜間' : x.session) + '　' + (x.className || ''), { size: 'sm', weight: 'bold' }),
          fxT_(x.course + (x.orders && x.orders.length ? '「' + x.orders.map(function (o) { return o.project; }).join('、') + '」' : '') + (x.holiday ? '（' + x.holiday + '）' : ''), { size: 'xs', color: FX_MUTED })] },
        fxT_(st[0], { size: 'sm', color: st[1], align: 'end', flex: 3, gravity: 'center', weight: x.status === 'todo' ? 'bold' : 'regular' })] });
    });
    if (!wi) rows.push({ type: 'separator' });
  });
  const todo = list.filter(function (x) { return x.status === 'todo'; }).length;
  return [fxFlexMsg_(name + ' 老師：這週和下週 ' + list.length + ' 堂課', [fxB_('👩‍🍳 ' + name + ' 老師', '這週＋下週 ' + list.length + ' 堂課' + (todo ? '・' + todo + ' 堂還沒訂' : ''), rows,
    [fxBtn_('看他的料單（7 天內）', '料單 ' + name), fxBtn_('查別的老師', '查老師')])])];
}
function lineAdminReply_(text, userId) {
  const t = String(text || '').trim();
  // 從「老師選單」切回來
  if (/^管理者選單$/.test(t) && isAdmin_(lineAccountOf_(userId))) { lineLinkAdminMenu_(userId); return [{ type: 'text', text: '選單換回管理者版了（沒換的話，關掉聊天室再打開）。' }]; }
  if (/^(📋\s*)?(還沒叫料|未叫料)(名單)?\s*文字(版)?(\s*(下下週|本週))?(\s*簡短)?$/.test(t) && isAdmin_(lineAccountOf_(userId))) return [{ type: 'text', text: todoTeachersText_(/本週/.test(t) ? 'this' : /下下週/.test(t), /簡短/.test(t)).text.slice(0, 4900) }];
  if (/^(❗\s*)?(還沒叫料|未叫料|還沒訂貨|沒叫料的老師|還沒叫料的老師|誰還沒訂(貨|料單)?|誰沒訂(貨)?|誰還沒叫料)(\s*下下週)?[？?]?$/.test(t) && isAdmin_(lineAccountOf_(userId))) return lineTodoTeachersMsgs_(/下下週/.test(t));
  if (/^(📊\s*)?(下週)?訂貨進度(\s*下下週)?$/.test(t) && isAdmin_(lineAccountOf_(userId))) return lineWeekProgressMsgs_(/下下週/.test(t));
  const m = t.match(/^(今天|明天|後天|昨天)?\s*(課表|料單|叫貨單)\s*(.{0,20})$/);
  const help = /^管理者說明$/.test(t), go = /^(補訂貨|訂貨系統)$/.test(t);
  if (t === '驗收系統' && isAdmin_(lineAccountOf_(userId))) {
    const ru = PropertiesService.getScriptProperties().getProperty('RECEIVE_URL'), acc = lineAccountOf_(userId);
    if (!ru) return [{ type: 'text', text: '進貨驗收網站還沒部署（到訂貨網「⟳ 更新程式」按「更新進貨驗收」）。' }];
    const code = rcvLoginCode_(acc);
    return [fxFlexMsg_('驗收系統：按按鈕直接登入', [fxB_('✅ 驗收系統', '不用打帳號密碼，直接登入成「' + acc + '」',
      [fxT_('打開後就是登入好的進貨驗收（驗收、銷貨單、核銷）。', { size: 'sm' }), fxT_('⚠ 這個連結 ' + LINE_LOGIN_MINUTES + ' 分鐘內有效、只能用一次，不要轉傳給別人。', { size: 'xs', color: FX_BAD })],
      [{ type: 'button', style: 'primary', color: '#475467', action: { type: 'uri', label: '打開（直接登入）', uri: ru + '?openExternalBrowser=1&lt=' + code } }])])];
  }
  // 🔍 查老師：這週＋下週有沒有課、叫料了沒（校隊、管理者都可以）
  const tq = t.match(/^(?:🔍\s*)?(?:查老師|查詢老師|找老師|老師)\s*(.{0,12})$/) || t.match(/^(?:查\s*)?([一-鿿]{2,4})\s*老師$/);
  const crewHelp = /^校隊說明$/.test(t);
  // 📱 網頁查詢：校隊打開查詢網頁（上週／這週／下週的課表、每張料單）
  if (/^(📱\s*|🗓\s*)?(網頁查詢|網頁|查詢網頁|總課表|看總課表|課表網頁)$/.test(t)) {
    const a1 = lineAccountOf_(userId);
    if (!lineIsCrew_(userId)) return a1 && isAdmin_(a1) ? [{ type: 'text', text: '「網頁查詢」是給校隊用的；管理者請用「訂貨系統」打開網站看總課表、訂單彙整。' }] : null;
    const link = crewViewLink_(userId), me = crewLineInfo_(userId);
    if (!link) return [{ type: 'text', text: '訂貨網站還沒部署。' }];
    return [fxFlexMsg_('校隊總課表', [fxB_('🗓 總課表', (me.team ? me.team + '校隊 ' : '') + (me.name || ''),
      [fxT_('按下面的按鈕打開總課表：一天一欄，看每堂課的老師、班級、教室、有沒有叫料；可以選中餐／烘焙／飲調、老師、日期，點一堂課看整張料單。', { size: 'sm', wrap: true }),
       fxT_('連結 ' + CREW_VIEW_HOURS + ' 小時內有效，過了再按一次選單就好。只能看，不能訂貨。', { size: 'xs', color: FX_MUTED, wrap: true })].concat(me.name && me.team ? [] : [fxT_('⚠ 還沒登記名字或組別：請傳「我是 中餐 王同學」。', { size: 'xs', color: FX_BAD, wrap: true })]),
      [{ type: 'button', style: 'primary', color: '#8a2b1a', action: { type: 'uri', label: '🗓 打開總課表', uri: link } }].concat(crewOrderOf_(userId) ? [{ type: 'button', style: 'secondary', action: { type: 'message', label: '🛒 校隊訂貨', text: '校隊訂貨' } }] : []))])];
  }
  // 🛒 校隊訂貨：名單上打勾的學生，用組別共用帳號訂貨（訂單記學生名字）
  if (/^(🛒\s*)?校隊訂貨$/.test(t)) {
    if (!lineIsCrew_(userId)) return null;
    const c = crewOrderOf_(userId);
    if (!c) return [{ type: 'text', text: '你沒有訂貨權限，要訂貨請找管理者在校隊名單幫你打勾。' }];
    const link = crewOrderLink_(userId);
    if (!link) return [{ type: 'text', text: '訂貨網站還沒部署。' }];
    return [fxFlexMsg_('校隊訂貨', [fxB_('🛒 校隊訂貨', c.label, [fxT_('打開後直接登入「' + c.account + '」，送出的訂單會記上你的名字（' + c.name + '）。', { size: 'sm', wrap: true }),
      fxT_('⚠ 連結 ' + LINE_LOGIN_MINUTES + ' 分鐘內有效、只能用一次，不要轉傳給別人。', { size: 'xs', color: FX_BAD, wrap: true })],
      [{ type: 'button', style: 'primary', color: '#b45309', action: { type: 'uri', label: '打開訂貨網（直接登入）', uri: link } }])])];
  }
  if (tq || crewHelp) {
    const acc0 = lineAccountOf_(userId);
    if (!(acc0 && isAdmin_(acc0)) && !lineIsCrew_(userId)) return tq && /^(查老師|查詢老師|找老師)/.test(t) ? [{ type: 'text', text: '這個功能要先綁定（校隊請找管理者拿「校隊綁定碼」）。' }] : null;
    if (crewHelp) return [{ type: 'text', text: '【校隊 LINE 功能】\n・🗓 總課表：打開網頁看上週、這週、下週的課表和每張料單（最好用）。\n・🔍 查老師：點老師名字，看他這週和下週每一堂課、叫料了沒、做什麼。也可以直接打「老師 王小明」。\n・今天料單／明天料單：每張料單的食材和數量，左右滑動看。也可以打「料單 11/20」「料單 王小明」。\n・今天課表／明天課表：每堂課哪位老師、哪一班。也可以打「課表 11/20」。\n只能看，不能訂貨。' }];
    LINE_VIEW_CREW_ = !(acc0 && isAdmin_(acc0));
    return lineTeacherMsgs_(String(tq[1] || '').replace(/老師$/, '').trim());
  }
  if (!m && !help && !go) return null;
  const account = lineAccountOf_(userId);
  // 校隊：只能看料單、課表（唯讀）
  if ((!account || !isAdmin_(account)) && lineIsCrew_(userId) && m && (m[2] === '課表' || m[2] === '料單')) LINE_VIEW_CREW_ = true;
  else if (!account || !isAdmin_(account)) return m || go && t === '補訂貨' ? [{ type: 'text', text: '這個功能只有管理者可以用。' }] : null;
  else LINE_VIEW_CREW_ = false;
  if (go) {
    const link = lineLoginLink_(account, t === '補訂貨' ? 'quick' : '');
    if (!link) return [{ type: 'text', text: '訂貨網站還沒部署。' }];
    return [fxFlexMsg_(t + '：按按鈕直接登入', [fxB_(t === '補訂貨' ? '➕ 補訂貨' : '🛒 訂貨系統', '不用打帳號密碼，直接登入成「' + account + '」',
      [fxT_(t === '補訂貨' ? '打開是很簡單的補訂貨頁：選送貨日期、打食材、數量，按送出，就加到那天那家廠商的叫貨單。' : '打開後就是登入好的訂貨系統。', { size: 'sm' }),
        fxT_('⚠ 這個連結 ' + LINE_LOGIN_MINUTES + ' 分鐘內有效、只能用一次，不要轉傳給別人。', { size: 'xs', color: FX_BAD })],
      [{ type: 'button', style: 'primary', color: FX_BRAND, action: { type: 'uri', label: '打開（直接登入）', uri: link } }])])];
  }
  if (help) return [{ type: 'text', text: '【管理者 LINE 功能】\n・補訂貨、訂貨系統：回一個登入連結，按了直接登入（10 分鐘內、用一次）。\n・驗收系統：一樣回一個登入連結，按了直接登入進貨驗收。\n・叫貨單：今天送貨的各廠商叫貨內容，也可以傳「叫貨單 11/12」。\n・今天課表／明天課表：每堂課哪位老師、哪一班、叫料了沒。也可以傳「課表 11/12」查某一天。\n・今天料單／明天料單：每張料單的食材和數量，左右滑動看。也可以傳「料單 11/12」或「料單 王小明」（那位老師接下來 7 天的）。\n・補訂貨：直接打開訂貨網站下單（代訂、補訂）。\n這些都是回覆，不花 LINE 則數。' }];
  const arg = (m[3] || '').trim();
  if (m[2] === '課表') {
    const d = lineDateArg_(m[1] || arg);
    if (!d) return [{ type: 'text', text: '日期看不懂，請傳「課表 11/12」這樣的格式。' }];
    return lineLessonsMsgs_(d);
  }
  if (m[2] === '叫貨單') {
    const dd = lineDateArg_(m[1] || arg);
    if (!dd) return [{ type: 'text', text: '日期看不懂，請傳「叫貨單 11/12」這樣的格式。' }];
    return linePurchaseMsgs_(dd);
  }
  const d = lineDateArg_(m[1] || arg);
  if (d) return lineOrdersMsgs_(d, d, '');
  return lineOrdersMsgs_(today_(), addDays_(today_(), 6), arg);   // 料單 王小明
}
function lineLessonsMsgs_(d) {
  const ds = dateStr_(d);
  const nav = [fxBtn_('◀ 前一天', '課表 ' + dateStr_(addDays_(d, -1))), fxBtn_('這天料單', '料單 ' + ds), fxBtn_('後一天 ▶', '課表 ' + dateStr_(addDays_(d, 1)))];
  const list = lessonsWithStatus_(d, d, null).sort(function (a, b) { return SESSIONS.indexOf(a.session) - SESSIONS.indexOf(b.session) || String(a.teacher).localeCompare(String(b.teacher)); });
  const title = '📅 ' + shortDateTw_(d) + ' 課表';
  if (!list.length) return [fxFlexMsg_(title + '：沒有課', [fxB_(title, holidayOf_(ds) ? '放假：' + holidayOf_(ds) : '這天沒有課', [], nav)])];
  const ST = { ordered: ['✓ 已叫料', FX_OK], skipped: ['不用訂', FX_MUTED], holiday: ['放假', FX_MUTED], todo: ['✗ 未叫料', FX_BAD] };
  const todo = list.filter(function (x) { return x.status === 'todo'; }).length;
  const rows = [];
  SESSIONS.forEach(function (ses) {
    const part = list.filter(function (x) { return x.session === ses; });
    if (!part.length) return;
    if (rows.length) rows.push({ type: 'separator' });
    rows.push(fxT_(ses === '晚上' ? '夜間' : ses, { size: 'xs', color: FX_MUTED, weight: 'bold' }));
    part.forEach(function (x) {
      const st = ST[x.status] || ['', FX_MUTED];
      rows.push({ type: 'box', layout: 'horizontal', contents: [
        { type: 'box', layout: 'vertical', flex: 6, contents: [fxT_(x.teacher + '　' + (x.className || ''), { size: 'sm', weight: 'bold' }), fxT_(x.course + (x.orders && x.orders.length ? '「' + x.orders.map(function (o) { return o.project; }).join('、') + '」' : ''), { size: 'xs', color: FX_MUTED })] },
        fxT_(st[0], { size: 'sm', color: st[1], align: 'end', flex: 3, gravity: 'center', weight: x.status === 'todo' ? 'bold' : 'regular' })] });
    });
  });
  if (rows.length > 60) { rows.length = 60; rows.push(fxT_('…課太多了，其他請到網站「總課表」看。', { size: 'xs', color: FX_MUTED })); }
  return [fxFlexMsg_(title + '：' + list.length + ' 堂' + (todo ? '，' + todo + ' 堂未叫料' : ''), [fxB_(title, list.length + ' 堂課' + (todo ? '・' + todo + ' 堂未叫料' : '・都叫料了'), rows, nav)])];
}
function lineOrdersMsgs_(from, to, teacher) {
  const orders = ordersBetween_(from, to).filter(function (o) { return o.status !== '已取消' && (!teacher || o.teacher === teacher || o.onBehalfOf === teacher); })
    .sort(function (a, b) { return a.useDate < b.useDate ? -1 : a.useDate > b.useDate ? 1 : SESSIONS.indexOf(a.classTime) - SESSIONS.indexOf(b.classTime); });
  const one = dateStr_(from) === dateStr_(to);
  const title = '📋 ' + (teacher ? teacher + ' 的料單（' + shortDateTw_(from) + '～' + shortDateTw_(to) + '）' : shortDateTw_(from) + ' 料單');
  if (!orders.length) return [{ type: 'text', text: (teacher ? teacher + ' 接下來 7 天沒有料單（名字要跟帳號一樣）。' : shortDateTw_(from) + ' 沒有料單。') }];
  const ded = deductNotes_(orders.slice(0, 12));
  const bubbles = orders.slice(0, 12).map(function (o) {
    const its = o.items.filter(function (i) { return i.status !== '已取消' && i.name; });
    const rows = its.slice(0, 25).map(function (i) {
      const dn = ded[o.orderNo + '|' + i.name];
      return { type: 'box', layout: 'horizontal', contents: [fxT_(i.name + (i.noOrder ? '（有貨）' : dn ? '（' + dn + '）' : ''), { size: 'sm', flex: 6, color: i.noOrder ? FX_MUTED : '#111111' }), fxT_((Math.round(i.qty * 100) / 100) + ' ' + i.unit, { size: 'sm', align: 'end', flex: 3 })] };
    });
    if (its.length > 25) rows.push(fxT_('…還有 ' + (its.length - 25) + ' 項', { size: 'xs', color: FX_MUTED }));
    return fxB_((o.onBehalfOf || o.teacher) + '　' + o.className, (one ? '' : shortDateTw_(parseDate_(o.useDate)) + ' ') + (o.classTime === '晚上' ? '夜間' : o.classTime) + '・' + (o.project || '（沒填實作項目）') + (o.groups ? '・' + o.groups + ' 組' : '') + '・' + o.status,
      [fxT_(its.length + ' 項食材', { size: 'xs', color: FX_MUTED })].concat(rows));
  });
  const ds0 = dateStr_(from);
  const qr = one ? { items: [['◀ 前一天', '料單 ' + dateStr_(addDays_(from, -1))], ['後一天 ▶', '料單 ' + dateStr_(addDays_(from, 1))], ['這天課表', '課表 ' + ds0]].concat(LINE_VIEW_CREW_ ? [] : [['這天叫貨單', '叫貨單 ' + ds0]]).map(function (x) { return { type: 'action', action: { type: 'message', label: x[0], text: x[1] } }; }) } : null;
  const msgs = [{ type: 'text', text: title.replace(/^📋 /, '') + '：共 ' + orders.length + ' 張' + (orders.length > 1 ? '，左右滑動看每一張' : '') + (orders.length > 12 ? '（先列 12 張，其他請到網站「訂單彙整」看）' : '') }, fxFlexMsg_(title, bubbles)];
  if (qr) msgs[msgs.length - 1].quickReply = qr;
  return msgs;
}
/** 叫貨單：那一天送貨的，每家廠商一張卡片（同一樣食材加總） */
function linePurchaseMsgs_(d) {
  const ds = dateStr_(d);
  const qr = { items: [['◀ 前一天', '叫貨單 ' + dateStr_(addDays_(d, -1))], ['後一天 ▶', '叫貨單 ' + dateStr_(addDays_(d, 1))], ['這天料單', '料單 ' + ds], ['這天課表', '課表 ' + ds]].map(function (x) { return { type: 'action', action: { type: 'message', label: x[0], text: x[1] } }; }) };
  let rows = [];
  try { if (ss_().getSheetByName(SHEET.purchase)) rows = purWithHist_(readTable_(SHEET.purchase, ['送貨日期', '廠商', '食材名稱']).rows, ds); } catch (e) { rows = []; }
  rows = rows.filter(function (r) { const x = r['送貨日期'] instanceof Date ? r['送貨日期'] : parseDate_(String(r['送貨日期'] || '').replace(/^'/, '')); return x && dateStr_(x) === ds && Number(r['叫貨量']) > 0; });
  if (!rows.length) return [Object.assign({ type: 'text', text: shortDateTw_(d) + ' 沒有要送貨的叫貨單（或還沒產生／還沒確定）。' }, { quickReply: qr })];
  const by = {}, order = [];
  rows.forEach(function (r) {
    const v = String(r['廠商'] || '').trim(), nm = String(r['食材名稱'] || '').trim();
    const nt = v === CONSUM_VENDOR ? consumNote_(nm, r['備註']) : String(r['備註'] || '').trim();   // 備註一起給廠商看（例如 6 公分長）；消耗品補上尺寸，每一種尺寸各一行
    const k = nm + '|' + String(r['叫貨單位'] || '').trim() + (v === CONSUM_VENDOR ? '|' + nt : '');
    const g = by[v] = by[v] || (order.push(v), { items: {}, keys: [], draft: false, groups: {}, notes: {} });
    if (!g.items[k]) { g.items[k] = 0; g.keys.push(k); }
    g.items[k] += Number(r['叫貨量']) || 0;
    if (nt) { const a = g.notes[k] = g.notes[k] || []; if (a.indexOf(nt) < 0) a.push(nt); }
    if (/草稿/.test(String(r['狀態'] || ''))) g.draft = true;
    if (String(r['送貨組別'] || '').trim()) g.groups[String(r['送貨組別']).trim()] = true;
  });
  order.sort();
  const bubbles = order.map(function (v) {
    const g = by[v];
    const items = g.keys.map(function (k) { const p = k.split('|'); return { type: 'box', layout: 'horizontal', contents: [fxT_(p[0] + (g.notes[k] ? '（' + g.notes[k].join('；') + '）' : ''), { size: 'sm', flex: 6, wrap: true }), fxT_((Math.round(g.items[k] * 100) / 100) + ' ' + p[1], { size: 'sm', align: 'end', flex: 3 })] }; });
    if (items.length > 30) { items.length = 30; items.push(fxT_('…還有 ' + (g.keys.length - 30) + ' 樣，請到網站「廠商訂貨單」看。', { size: 'xs', color: FX_MUTED })); }
    return fxB_('🚚 ' + v, shortDateTw_(d) + ' 送貨・' + g.keys.length + ' 樣' + (Object.keys(g.groups).length ? '・組別 ' + Object.keys(g.groups).join('、') : '') + (g.draft ? '・⚠ 還是草稿' : ''), items);
  });
  return [Object.assign({ type: 'text', text: shortDateTw_(d) + ' 叫貨單：' + order.length + ' 家廠商' + (order.length > 1 ? '，左右滑動看每一家' : '') }, {}), Object.assign(fxFlexMsg_(shortDateTw_(d) + ' 叫貨單', bubbles.slice(0, 12)), { quickReply: qr })];
}


// ---- 廠商訂貨單 ----

/** 「下週」：今天之後的第一個星期一到星期五（今天是星期一也算下週一） */
function nextWeekRange_() {
  const today = today_();
  const monday = addDays_(today, ((8 - today.getDay()) % 7) || 7);
  return { from: monday, to: addDays_(monday, 4) };
}

// 1 大T＝15 g、1 小T＝5 g、1 杯＝240 g、1 ml≈1 g（配方單位給廠商時換成重量；老師的料單照原本的單位）（跟網頁的 GRAMS 一樣）
const GRAMS_ = { 'g': 1, '公斤': 1000, '斤': 600, '兩': 37.5, 'T': 15, 't': 5, '杯': 240, 'ml': 1, 'cc': 1 };
// 合計時計數單位同一種的算在一起（個／顆／粒→顆，根／支／條→條）
const COUNT_UNITS_ = { '個': '顆', '粒': '顆', '顆': '顆', '根': '條', '支': '條', '條': '條' };
// 給廠商的合計：菜商、肉商的重量用「兩」加總、顯示成「1 斤 4 兩」；雞蛋用克訂的換成顆（1 顆 50 克）；其他廠商換成公斤
const EGG_GRAMS_ = 50;
function isEgg_(name) { return String(name || '').trim() === '雞蛋'; }
function convertUnit_(qty, unit, vendor, name) {
  unit = vendUnit_(unit);   // 管理者設的單位合併（隻 → 條）
  if (GRAMS_[unit] && isEgg_(name)) return { qty: Math.round(qty * GRAMS_[unit] / EGG_GRAMS_ * 100) / 100, unit: '顆' };
  if (!GRAMS_[unit]) return { qty: qty, unit: COUNT_UNITS_[unit] || unit };
  const target = /^[AB]/.test(vendor || '') ? '兩' : /^[EF]/.test(vendor || '') ? 'g' : '公斤';   // 乾貨、飲調換成克（跟網頁一樣）
  return { qty: Math.round(qty * GRAMS_[unit] / GRAMS_[target] * 100) / 100, unit: target };
}
/** 給廠商的明細（單筆）：菜商、肉商的重量換成斤兩、雞蛋的克換成顆，其他照老師原本的單位 */
function vendorLineQty_(qty, unit, vendor, name) {
  const cv = convertUnit_(Number(qty), unit, vendor, name);
  if (cv.unit === '兩' || (cv.unit === '顆' && isEgg_(name) && GRAMS_[unit])) return totalText_(cv.qty, cv.unit, name);
  return { qty: qty, unit: vendUnit_(unit) };
}
/** 合計顯示：{ qty, unit }；兩無條件進位到整兩、滿 16 兩進成斤，雞蛋進位到整顆 */
function totalText_(qty, unit, name) {
  if (unit === '兩') {
    const n = Math.ceil(qty - 1e-6), jin = Math.floor(n / 16), liang = n % 16;
    return jin ? { qty: jin + '斤' + (liang ? liang + '兩' : ''), unit: liang ? '斤兩' : '斤' } : { qty: String(n), unit: '兩' };
  }
  if (unit === '顆' && isEgg_(name)) return { qty: String(Math.ceil(qty - 1e-6)), unit: '顆' };
  return { qty: qty, unit: unit };
}

function ordersBetween_(from, to) {
  const rows = readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.filter(function (r) {
    const d = toDate_(r['使用日期']);
    return d && d >= from && d <= to;
  });
  return groupOrders_(rows, null);
}

/** 依廠商整理：{ 廠商: { totals: [...], lines: [...] } }（不含已取消、有貨、器具） */
function vendorBook_(orders) {
  const by = {};
  orders.forEach(function (o) {
    if (o.status === '已取消') return;
    o.items.forEach(function (it) {
      if (it.id === TOOL_ID || it.noOrder || it.status === '已取消') return;
      const v = by[it.vendor] = by[it.vendor] || { totals: {}, lines: [] };
      const cv = convertUnit_(it.qty, it.unit, it.vendor, it.name);
      const k = it.name + '|' + cv.unit;
      v.totals[k] = v.totals[k] || { name: it.name, unit: cv.unit, qty: 0 };
      v.totals[k].qty = Math.round((v.totals[k].qty + cv.qty) * 100) / 100;
      const lq = vendorLineQty_(it.qty, it.unit, it.vendor, it.name);
      const line = [o.useDate, it.group, o.className, it.name, lq.qty, lq.unit, o.onBehalfOf || o.teacher, it.note];
      line.block = [o.useDate, o.className, o.orderNo, it.group].join('|');   // 同一張訂單、同一送貨組別 = 明細合併成一塊
      v.lines.push(line);
    });
  });
  Object.keys(by).forEach(function (v) {
    by[v].totals = Object.keys(by[v].totals).sort().map(function (k) { return by[v].totals[k]; });
    by[v].lines.sort(function (a, b) { return a.block === b.block ? String(a[3]).localeCompare(String(b[3])) : (a.block < b.block ? -1 : 1); });
  });
  return by;
}

/** 明細：同一張訂單的上課日期、組別、班級、老師合併成一格，訂單和訂單之間畫粗線 */
function mergeDetailBlocks_(sh, firstRow, lines) {
  let start = 0;
  for (let i = 1; i <= lines.length; i++) {
    if (i < lines.length && lines[i].block === lines[start].block) continue;
    const row = firstRow + start, n = i - start;
    sh.getRange(row, 1, 1, 8).setBorder(true, null, null, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_THICK);
    if (n > 1) [1, 2, 3, 7].forEach(function (c) { sh.getRange(row, c, n, 1).merge(); });
    start = i;
  }
  if (lines.length) sh.getRange(firstRow, 1, lines.length, 8).setVerticalAlignment('middle');
}

function runVendorOrders_() {
  const r = nextWeekRange_();
  const range = shortDateTw_(r.from) + '～' + shortDateTw_(r.to);
  // 截止了：先把沒問題的訂單自動審核，有疑問的列在通知裡給管理者看
  let aa = { done: [], held: [] };
  try { aa = autoApproveOrders_(r.from, r.to, '系統自動審核'); } catch (e) { console.error('autoApprove ' + e.message); }
  const aaHtml = '<p>✅ 自動審核 ' + aa.done.length + ' 張' + (aa.held.length ? '；⚠️ 有 ' + aa.held.length + ' 張要你看一下：' : '。') + '</p>' +
    (aa.held.length ? '<ul>' + aa.held.map(function (x) { return '<li>' + escHtml_(x.text) + '：' + escHtml_(x.why) + '</li>'; }).join('') + '</ul>' : '');
  const aaLine = '\n✅ 自動審核 ' + aa.done.length + ' 張' + (aa.held.length ? '\n⚠️ 待你確認 ' + aa.held.length + ' 張：\n' + aa.held.slice(0, 15).map(function (x) { return '・' + x.text + '（' + x.why + '）'; }).join('\n') : '');
  const book = vendorBook_(ordersBetween_(r.from, r.to));
  const vendors = Object.keys(book).sort();
  if (!vendors.length) {
    const n = notify_('【訂貨單】' + range + ' 沒有需要叫貨的品項',
      '<p>' + range + ' 目前沒有需要跟廠商叫貨的品項，所以沒有產生訂貨單。</p>' + aaHtml,
      '【訂貨單】' + range + ' 沒有需要叫貨的品項，沒有產生訂貨單。' + aaLine);
    return { url: '', vendors: [], notify: n };
  }

  const name = '廠商訂貨單 ' + dateStr_(r.from) + '～' + dateStr_(r.to);
  const book_ss = SpreadsheetApp.create(name);
  const first = book_ss.getSheets()[0];
  vendors.forEach(function (v) {
    const sh = book_ss.insertSheet(v.slice(0, 90));
    const d = book[v];
    const rows = [[v + ' 訂貨單', '', '', '', '', '', '', ''], [range, '', '', '', '', '', '', ''], ['', '', '', '', '', '', '', ''],
      ['【食材合計】', '', '', '', '', '', '', ''], ['食材', '單位', '合計', '', '', '', '', '']];
    d.totals.forEach(function (t) { const x = totalText_(t.qty, t.unit, t.name); rows.push([t.name, x.unit, x.qty, '', '', '', '', '']); });
    rows.push(['', '', '', '', '', '', '', '']);
    rows.push(['【明細】', '', '', '', '', '', '', '']);
    const detailHead = rows.length + 1;
    rows.push(['上課日期', '組別', '上課班級', '食材', '數量', '單位', '老師', '備註']);
    d.lines.forEach(function (l) { rows.push(l); });
    sh.getRange(1, 1, rows.length, 8).setNumberFormat('@').setValues(rows.map(function (row) {   // 別的檔案（不是訂貨表）
      return row.map(function (c) { return c === '' ? '' : String(c); });
    }));
    sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
    sh.getRange(5, 1, 1, 3).setFontWeight('bold').setBackground('#eeeeee');
    sh.getRange(detailHead, 1, 1, 8).setFontWeight('bold').setBackground('#eeeeee');
    sh.setColumnWidth(1, 140); sh.setColumnWidth(4, 160); sh.setColumnWidth(8, 160);
    mergeDetailBlocks_(sh, detailHead + 1, d.lines);
  });
  book_ss.deleteSheet(first);

  const file = DriveApp.getFileById(book_ss.getId());
  const folders = DriveApp.getFoldersByName(AUTO_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(AUTO_FOLDER_NAME);
  file.moveTo(folder);
  const url = book_ss.getUrl();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('LAST_VENDOR_URL', url);
  props.setProperty('LAST_VENDOR_TIME', fmtDateTime_(new Date()));

  const summary = vendors.map(function (v) { return v + ' ' + book[v].totals.length + ' 項'; });
  const n = notify_('【訂貨單】' + range + ' 廠商訂貨單已產生',
    '<p>' + range + ' 的訂貨已截止，廠商訂貨單已經產生：</p><ul>' +
      summary.map(function (x) { return '<li>' + escHtml_(x) + '</li>'; }).join('') + '</ul>' +
      '<p><a href="' + url + '">打開廠商訂貨單（Google 試算表）</a></p>' +
      '<p>每家廠商一個分頁，上面是食材合計、下面是各班明細。</p>' + aaHtml,
    '【訂貨單已產生】' + range + '\n' + summary.join('\n') + aaLine + '\n\n' + url);
  return { url: url, vendors: summary, notify: n };
}

// ---- 每日摘要 ----

function runDigest_(force) {
  const props = PropertiesService.getScriptProperties();
  const now = new Date();
  const since = props.getProperty('DIGEST_LAST') ? new Date(Number(props.getProperty('DIGEST_LAST'))) : new Date(now.getTime() - 24 * 3600 * 1000);
  const all = groupOrders_(readTable_(SHEET.orders, ['訂單編號']).rows, null);
  const newOrders = all.filter(function (o) {
    const t = parseDateTime_(o.submitted);
    return t && t > since;
  });
  const pendItems = readTable_(SHEET.pending, ['食材名稱', '審核狀態']).rows.filter(function (r) {
    const s = String(r['審核狀態'] || '').trim(); return !s || s === '待審核';
  }).length;
  const pendUnits = readCustomUnits_().filter(function (r) { return r.status === '待審核'; }).length;
  const r = nextWeekRange_();
  const nextWeek = all.filter(function (o) {
    const d = parseDate_(o.useDate);
    return d && d >= r.from && d <= r.to && o.status !== '已取消';
  });

  const edits = JSON.parse(props.getProperty('ORDER_EDITS') || '[]');
  const errors = recentSystemErrors_(since);
  if (!force && !newOrders.length && !pendItems && !pendUnits && !edits.length && !errors.length) {
    props.setProperty('DIGEST_LAST', String(now.getTime()));
    return { sent: false, reason: '沒有新訂單或待審核項目，今天不寄。' };
  }

  const day = shortDateTw_(today_());
  const lineOrders = newOrders.slice(0, 15).map(function (o) {
    return '・' + (o.onBehalfOf || o.teacher) + ' ' + o.className + ' ' + o.project + '（' + shortDateTw_(parseDate_(o.useDate)) + (o.status === '已取消' ? '，已取消' : '') + '）';
  });
  const editLines = edits.slice(-10).map(function (e) { return '・' + e.who + ' 修改 ' + e.no + '（' + e.text + '）'; });
  const lineText = '【訂貨每日摘要 ' + day + '】\n' +
    (edits.length ? '老師修改了 ' + edits.length + ' 張訂單：\n' + editLines.join('\n') + (edits.length > 10 ? '\n…' : '') + '\n' : '') +
    '新訂單 ' + newOrders.length + ' 張' + (lineOrders.length ? '：\n' + lineOrders.join('\n') + (newOrders.length > 15 ? '\n…' : '') : '') + '\n' +
    '待審核：新食材 ' + pendItems + '、新單位 ' + pendUnits + '\n' +
    '下週（' + shortDateTw_(r.from) + '～' + shortDateTw_(r.to) + '）已收到 ' + nextWeek.length + ' 張訂單' +
    (errors.length ? '\n⚠ 系統錯誤 ' + errors.length + ' 筆（詳見試算表「錯誤紀錄」分頁）：\n' + errors.slice(-3).map(function (e) {
      return '・' + e.account + ' ' + e.fn + '：' + e.message.slice(0, 60);
    }).join('\n') : '') +
    (lineUrl_('') ? '\n\n' + lineUrl_('') : '');
  const html = '<h3>訂貨每日摘要 ' + escHtml_(day) + '</h3>' +
    '<p><b>新訂單 ' + newOrders.length + ' 張</b>（' + escHtml_(fmtDateTime_(since)) + ' 之後送出）</p>' +
    (newOrders.length ? '<table border="1" cellpadding="4" style="border-collapse:collapse;font-size:14px"><tr><th>送出時間</th><th>老師</th><th>班級</th><th>實作項目</th><th>上課日期</th><th>品項</th><th>狀態</th></tr>' +
      newOrders.map(function (o) {
        return '<tr><td>' + escHtml_(o.submitted) + '</td><td>' + escHtml_(o.onBehalfOf || o.teacher) + '</td><td>' + escHtml_(o.className) + '</td><td>' +
          escHtml_(o.project) + '</td><td>' + escHtml_(o.useDate) + '</td><td>' + o.items.length + '</td><td>' + escHtml_(o.status) + '</td></tr>';
      }).join('') + '</table>' : '') +
    '<p><b>待審核：</b>新食材 ' + pendItems + ' 項、新單位 ' + pendUnits + ' 個</p>' +
    '<p><b>下週</b>（' + escHtml_(shortDateTw_(r.from) + '～' + shortDateTw_(r.to)) + '）已收到 ' + nextWeek.length + ' 張訂單；' + escHtml_(lockRuleText_()) + '。</p>' +
    (webAppUrl_() ? '<p><a href="' + webAppUrl_() + '">打開訂貨網站</a></p>' : '');
  const editHtml = edits.length ? '<p><b>老師修改的訂單 ' + edits.length + ' 張</b></p><ul>' +
    edits.map(function (e) { return '<li>' + escHtml_(e.t + ' ' + e.who + ' 修改 ' + e.no + '：' + e.text) + '</li>'; }).join('') + '</ul>' : '';
  const errHtml = errors.length ? '<p><b style="color:#b91c1c">系統錯誤 ' + errors.length + ' 筆</b>（試算表「錯誤紀錄」分頁有完整紀錄）</p><ul>' +
    errors.slice(-20).map(function (e) { return '<li>' + escHtml_(e.time + ' ' + e.account + ' ' + e.fn + '：' + e.message) + '</li>'; }).join('') + '</ul>' : '';
  const n = notify_('【訂貨每日摘要】' + day + '：新訂單 ' + newOrders.length + ' 張' + (edits.length ? '、修改 ' + edits.length + ' 張' : '') + (errors.length ? '、系統錯誤 ' + errors.length + ' 筆' : ''), html + editHtml + errHtml, null);   // 只寄 Email，不傳 LINE（省則數）
  props.setProperty('DIGEST_LAST', String(now.getTime()));
  props.deleteProperty('ORDER_EDITS');
  return { sent: true, newOrders: newOrders.length, pendItems: pendItems, pendUnits: pendUnits, errors: errors.length, notify: n };
}

function shortDateTw_(d) {
  return d ? (d.getMonth() + 1) + '/' + d.getDate() + '（' + WEEKDAY[d.getDay()] + '）' : '';
}

function parseDateTime_(s) {
  const m = String(s || '').match(/^(\d{4})\/(\d{2})\/(\d{2}) (\d{2}):(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) : null;
}

function escHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
}

// =====================================================================
// 共用：訂單
// =====================================================================

// 🎓 生涯實作：管理者標記的訂單（訂單編號 → 誰、何時），存在指令碼屬性；這些訂單的料另外叫（送貨組別後面加「生涯」）
const CAREER_TAG_ = '生涯';
function careerOrders_() {
  try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty('CAREER_ORDERS') || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; }
}
/** 管理者：把一張訂單標成／取消「生涯實作」。回傳 { on, purchased: 這張已經產生叫貨紀錄的行數 } */
function adminSetCareer(token, orderNo, on) {
  const admin = auth_(token, true);
  orderNo = String(orderNo || '').trim();
  if (!/^O\d{10,}/.test(orderNo)) throw new Error('訂單編號不對。');
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    const m = careerOrders_(), now = new Date();
    if (on) m[orderNo] = { by: admin, at: fmtDateTime_(now) }; else delete m[orderNo];
    // 清掉半年前的（訂單編號就是送出時間）
    const old = dateStr_(addDays_(now, -200)).replace(/-/g, '');
    Object.keys(m).forEach(function (k) { if (k.slice(1, 9) < old) delete m[k]; });
    PropertiesService.getScriptProperties().setProperty('CAREER_ORDERS', JSON.stringify(m));
  } finally { lock.releaseLock(); }
  let purchased = 0;
  if (ss_().getSheetByName(SHEET.purchase)) purWithHist_(readTable_(SHEET.purchase, ['訂單編號']).rows, orderNoDate_(orderNo)).forEach(function (r) { if (String(r['訂單編號']).trim() === orderNo && String(r['狀態'] || '').trim() !== '草稿') purchased++; });
  return { on: !!on, purchased: purchased };
}

function groupOrders_(rows, account) {
  const map = {};
  const list = [];
  const selfIds = rows.length ? selfItemIds_() : {};
  const vendorGroups = readVendorGroups_();
  // 舊訂單可能所有廠商都寫了送貨組別；廠商設定沒有分組別的廠商一律不分
  const career = careerOrders_();
  const groupOf = function (r) {
    const v = String(r['廠商'] || '').trim(), g = vendorGroups[v] ? String(r['送貨組別'] || '') : '';
    return career[String(r['訂單編號']).trim()] ? g + CAREER_TAG_ : g;   // 🎓 生涯實作：送貨組別加「生涯」，叫貨單、驗收、核銷自動另外一張
  };
  rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim();
    if (!no) return;
    if (!map[no]) {
      map[no] = {
        orderNo: no,
        submitted: fmtDateTime_(r['送出時間']),
        useDate: dateStr_(toDate_(r['使用日期'])),
        weekday: String(r['星期'] || ''),
        teacher: String(r['操作老師'] || ''),
        onBehalfOf: String(r['代訂對象老師'] || ''),
        dept: String(r['科別'] || ''),
        classTime: String(r['上課時間'] || ''),
        room: String(r['上課教室'] || ''),
        className: String(r['上課班級'] || ''),
        project: String(r['實作項目'] || ''),
        groups: r['組數'] === '' || r['組數'] === undefined ? '' : Number(r['組數']) || '',
        reviewer: String(r['審核人'] || ''),
        student: String(r['操作學生'] || '').trim(),
        career: !!career[no],
        items: [],
      };
      list.push(map[no]);
    }
    const iid = String(r['食材ID'] || '').trim(), self = !!selfIds[iid];
    map[no].items.push({
      d: map[no].useDate,   // 上課日期：估成本時用「那時候」的單價（雞蛋 10 月 840、11 月 880 要分開看）
      id: String(r['食材ID'] || ''),
      name: String(r['食材名稱'] || ''),
      vendor: self ? SELF_VENDOR : String(r['廠商'] || ''),
      group: groupOf(r),
      qty: Number(r['數量']) || 0,
      unit: String(r['單位'] || ''),
      note: String(r['備註'] || ''),
      status: String(r['狀態'] || ''),
      noOrder: isTrue_(r['不叫貨']) || self,
      section: String(r['段落'] || ''),
      row: r._archived ? null : r._row,
    });
    if (r._archived) map[no].archived = true;
  });
  list.forEach(function (o) {
    // 狀態以沒取消的品項為準（管理者刪掉個別品項時，訂單本身不算「部分處理」）
    let s = o.items.map(function (i) { return i.status; });
    const active = s.filter(function (x) { return x !== '已取消'; });
    if (active.length) s = active;
    o.status = s.every(function (x) { return x === s[0]; }) ? s[0] : '部分處理';
    o.archived = !!o.archived;
    o.locked = o.archived || isLocked_(parseDate_(o.useDate), account);
    o.canCancel = !!account && o.status === '待處理' && !o.locked;
    o.canEdit = o.canCancel;
  });
  return list;
}

function updateOrderStatus_(orderNo, status, check, reviewer) {
  orderNo = String(orderNo || '').trim();
  if (!orderNo) throw new Error('缺少訂單編號。');
  const lock = scriptLock_();
  lock.waitLock(20000);
  try {
    const t = readTable_(SHEET.orders, ['訂單編號', '狀態']);
    const rows = t.rows.filter(function (r) { return String(r['訂單編號']).trim() === orderNo; });
    if (!rows.length) throw new Error('找不到訂單 ' + orderNo + '。');
    if (check) check(rows);
    rows.forEach(function (r) {
      // 管理者已個別取消的品項保持取消
      if (String(r['狀態']).trim() === '已取消' && rows.some(function (x) { return String(x['狀態']).trim() !== '已取消'; })) return;
      setCell_(t, r._row, '狀態', status);
      if (reviewer && t.cols['審核人'] !== undefined) setCell_(t, r._row, '審核人', reviewer);
    });
    SpreadsheetApp.flush();
    return status;
  } finally {
    lock.releaseLock();
  }
}

// =====================================================================
// 共用：試算表讀寫（依標題找欄位）
// =====================================================================

// 同一次執行只開一次試算表（重複 openById 容易出現「試算表服務無法正常運作」）
let SS_CACHE_ = null;
function ss_() {
  if (!SS_CACHE_) {
    SS_CACHE_ = retry_(function () {
      return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
    });
  }
  return SS_CACHE_;
}

/** Google 服務暫時忙碌時自動重試（最多 3 次） */
function retry_(fn) {
  let lastErr;
  for (let i = 0; i < 3; i++) {
    try {
      return fn();
    } catch (e) {
      lastErr = e;
      const m = String(e && e.message || e);
      if (!/Service|服務|無法正常運作|timed out|逾時|Internal error|內部錯誤|try again|稍後再試|RESOURCE_EXHAUSTED|儲存空間|storage/i.test(m)) throw e;
      if (/RESOURCE_EXHAUSTED|儲存空間|storage/i.test(m) && i >= 1) break;   // Google 忙碌：只再試一次，不要卡很久
      Utilities.sleep(800 * (i + 1));
    }
  }
  throw new Error('Google 試算表暫時沒有回應，請稍等一下再試一次。（' + (lastErr && lastErr.message) + '）');
}

let SHEETS_ = {};   // 同一次執行裡分頁物件只找一次
function sheet_(name) {
  const sh = SHEETS_[name] || (SHEETS_[name] = ss_().getSheetByName(name));
  if (!sh) { delete SHEETS_[name]; throw new Error('找不到分頁「' + name + '」，請確認分頁名稱。'); }
  return sh;
}

// 課表、老師課表、國技排班：同一次執行讀一次就好（「我的課」一次要用好幾遍）；網站寫入任何分頁時清掉
let MEMO_ = {};
function memo_(key, fn) { return MEMO_.hasOwnProperty(key) ? MEMO_[key] : (MEMO_[key] = fn()); }
function memoClear_() { MEMO_ = {}; TABLE_RAW_ = {}; TABLE_BATCH_ = {}; TABLE_SUPA_ = {}; }
// 只讀的查詢（訂單彙整、我的課、總課表、基本資料…）：同一次執行裡同一張表只跟 Google 讀一次（每讀一次整張表要 1～3 秒）。
// 寫入的工具（appendRows_、setCell_、deleteRows_…）都會 memoClear_() 清掉，所以不會讀到舊的
var TABLE_RAW_ = {}, TABLE_MEMO_ON_ = false;
function fastReads_() { TABLE_MEMO_ON_ = true; }

// ---- 🔍 主機明細：慢的功能（登入、我的課、訂單彙整…）記下這次讀了哪些分頁、各花多久，存在 Google 暫存（最近 40 筆，6 小時）
// 管理者在系統設定「速度紀錄」按「🔍 主機明細」就看得到，所有人的都有，才知道慢在哪一張表 ----
var PROF_ = null;
function prof_(fn, body) {
  if (PROF_) return body();   // 包在別的裡面（登入會順便讀基本資料）：算在外面那一個
  PROF_ = { fn: fn, t0: Date.now(), steps: [] };
  let ok = true;
  try { return body(); } catch (e) { ok = false; throw e; } finally {
    try {
      const p = PROF_; PROF_ = null;
      const c = CacheService.getScriptCache(); let q = [];
      try { q = JSON.parse(c.get('profq') || '[]'); } catch (e2) {}
      q.push({ f: p.fn, at: Utilities.formatDate(new Date(), tz_(), 'MM/dd HH:mm'), ms: Date.now() - p.t0, ok: ok ? 1 : 0, s: p.steps.slice(0, 40) });
      c.put('profq', JSON.stringify(q.slice(-40)), 21600);
    } catch (e3) { PROF_ = null; }
  }
}
// ---- ⚡ Supabase 快照：算好的「我的課、訂單彙整、總課表」存一份到 Supabase，下次打開網頁先秒開這份，背景再跟試算表對一次 ----
// 只存結果（JSON），試算表還是唯一的正本。網頁用登入的 token 讀，只讀得到自己帳號的。
// 寫入密碼：第一次連線時這個程式自己產生、自己登記（SUPA_W），不用人工貼任何金鑰。關掉：指令碼屬性設 SUPA_OFF。
const SUPA_URL = 'https://orcqeujtqjrctsmnhuny.supabase.co', SUPA_PUB = 'sb_publishable_Fb2kHghhOC5FNjylhhXlVA_u8Jr0ura';   // publishable key：本來就是公開用的
function supaRpc_(fn, body) {
  try {
    const r = UrlFetchApp.fetch(SUPA_URL + '/rest/v1/rpc/' + fn, { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { apikey: SUPA_PUB }, payload: JSON.stringify(body) });
    const code = r.getResponseCode();
    if (code === 204) return true;   // 沒有回傳值的函式（例如 put_snap）成功是 204：以前當成失敗，所以「快照沒變不重存」一直沒生效
    if (code !== 200) return null;
    const t = r.getContentText();
    return t ? JSON.parse(t) : true;
  } catch (e) { return null; }
}
function supaW_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SUPA_OFF')) return '';
  let s = props.getProperty('SUPA_W');
  if (s) return s;
  const c = CacheService.getScriptCache();
  if (c.get('supaRetry')) return '';
  s = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const ok = supaRpc_('claim_writer', { s: s });
  if (ok === true) { props.setProperty('SUPA_W', s); return s; }
  c.put('supaRetry', '1', ok === false ? 21600 : 600);   // 被拒絕（別人先登記）6 小時後再試；連不上 10 分鐘後再試
  if (ok === false) logError_('（系統）', 'Supabase 連線', '系統錯誤', 'Supabase 拒絕登記寫入（可能已經被登記過），快照功能先停用。', '');
  return '';
}
function supaPublic_() { try { return PropertiesService.getScriptProperties().getProperty('SUPA_W') && !PropertiesService.getScriptProperties().getProperty('SUPA_OFF') ? { u: SUPA_URL, k: SUPA_PUB } : (supaW_() ? { u: SUPA_URL, k: SUPA_PUB } : null); } catch (e) { return null; } }
function supaHash_(t) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
/** 這個登入第一次呼叫時，把 token 登記到 Supabase（只存雜湊），網頁才讀得到自己的快照 */
function supaSess_(token, account) {
  const c = CacheService.getScriptCache(), k = 'supas:' + token;
  if (!token || c.get(k)) return;
  const w = supaW_(); if (!w) return;
  if (supaRpc_('put_sess', { s: w, th: supaHash_(token), acct: account, hours: SESSION_HOURS }) === true) c.put(k, '1', SESSION_HOURS * 3600);
}
function supaSnap_(token, kind, arg, v) {
  try {
    const account = token && CacheService.getScriptCache().get('session:' + token);
    if (!account) return;
    if (!supaW_()) return;
    // 跟上次存的一模一樣就不用再送（登入預讀常常同一份算好幾次）
    const k = kind + '|' + account + '|' + arg, c = CacheService.getScriptCache(), hk = supaHash_(k);
    const j = JSON.stringify(v), h = supaHash_(j);
    if (c.get('supah:' + hk) === h) { profStep_('⚡ 快照沒變，不用存', 0); return; }
    // 不在這裡送（Supabase 偶爾要 10 秒）：先放暫存，網頁拿到資料後在背景叫 supaFlush 送
    const t0 = Date.now();
    if (supaQueue_(c, account, hk, k, h, j)) { profStep_('⚡ 快照排隊（背景存）', Date.now() - t0); return; }
    if (supaRpc_('put_snap', { s: supaW_(), k: k, v: v }) !== null) c.put('supah:' + hk, h, 3600);
    profStep_('⚡ 存快照到 Supabase', Date.now() - t0);
  } catch (e) {}
}
const SUPA_CHUNK_ = 30000;   // 暫存一格上限 100KB（中文一個字 3 bytes），切小一點
/** 快照放進暫存排隊（10 分鐘內沒送就算了，下次再算） */
function supaQueue_(c, account, hk, k, h, j) {
  try {
    const n = Math.ceil(j.length / SUPA_CHUNK_), put = {};
    for (let i = 0; i < n; i++) put['snapq:' + hk + ':' + i] = j.slice(i * SUPA_CHUNK_, (i + 1) * SUPA_CHUNK_);
    put['snapq:' + hk] = JSON.stringify({ k: k, h: h, n: n });
    c.putAll(put, 600);
    const lk = 'snapq:list:' + account;
    let list = []; try { list = JSON.parse(c.get(lk) || '[]'); } catch (e) {}
    if (list.indexOf(hk) < 0) list.push(hk);
    c.put(lk, JSON.stringify(list.slice(-20)), 600);
    return true;
  } catch (e) { return false; }
}
/** 網頁背景叫：把這個帳號排隊的快照送到 Supabase */
function supaFlush(token) {
  const account = auth_(token, false, true, true);
  const w = supaW_(); if (!w) return 0;
  const c = CacheService.getScriptCache(), lk = 'snapq:list:' + account;
  let list = []; try { list = JSON.parse(c.get(lk) || '[]'); } catch (e) {}
  if (!list.length) return 0;
  c.remove(lk);
  let sent = 0;
  list.forEach(function (hk) {
    try {
      const meta = JSON.parse(c.get('snapq:' + hk) || 'null'); if (!meta) return;
      const keys = []; for (let i = 0; i < meta.n; i++) keys.push('snapq:' + hk + ':' + i);
      const parts = c.getAll(keys);
      if (!keys.every(function (x) { return parts[x] != null; })) return;
      const j = keys.map(function (x) { return parts[x]; }).join('');
      if (c.get('supah:' + hk) === meta.h) return;   // 別的分頁已經送過一樣的
      if (supaRpc_('put_snap', { s: w, k: meta.k, v: JSON.parse(j) }) !== null) { c.put('supah:' + hk, meta.h, 3600); sent++; }
      c.removeAll(keys.concat(['snapq:' + hk]));
    } catch (e) {}
  });
  return sent;
}
// ---- 📦 一次讀完好幾張表：以前一張一張排隊跟 Google 讀（每張 0.3～1.3 秒），改成一次連線全部拿回來 ----
// 用試算表 API 的 batchGet：一份拿「原始值」、一份拿「畫面上的字」，同時送出；日期靠「畫面上的字長得像日期」認出來，換回跟 getValues 一樣的日期。
// 每天第一次用會跟舊讀法逐格比對一次，對不上就自動停用、記錯誤，回到一張一張讀，不會讀錯資料。關掉：指令碼屬性設 BATCH_OFF。
var TABLE_BATCH_ = {}, BATCH_ERR_ = '';
const BATCH_VER_ = '1';
function prefetchTables_(names) {
  try {
    if (!TABLE_MEMO_ON_) return;
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('BATCH_OFF')) return;
    const need = names.filter(function (n) { return !TABLE_RAW_[n] && !tblCacheOk_(n) && ss_().getSheetByName(n); });
    if (need.length < 2) return;
    const t0 = Date.now(), got = batchValues_(need);
    if (!got) {
      profStep_('📦 一次讀完失敗，改一張一張讀' + (BATCH_ERR_ ? '（' + BATCH_ERR_ + '）' : ''), Date.now() - t0);
      // Google 那邊沒開「試算表 API」（403 has not been used / disabled）：直接停用，不再每 6 小時記一次錯誤（一張一張讀照樣正常）
      if (/has not been used|is disabled|SERVICE_DISABLED/i.test(BATCH_ERR_)) { props.setProperty('BATCH_OFF', '試算表 API 沒開，自動停用（一張一張讀）'); return; }
      try { const c = CacheService.getScriptCache(); if (BATCH_ERR_ && !c.get('batcherr')) { c.put('batcherr', '1', 21600); logError_('（系統）', '一次讀完多張表', '系統錯誤', BATCH_ERR_, ''); } } catch (e) {}
      return;
    }
    const okKey = BATCH_VER_ + '|' + dateStr_(today_());   // 每天第一次再逐格比對一次（資料可能多了新格式）
    if (props.getProperty('BATCH_OK') !== okKey) {
      const bad = batchCompare_(need, got);
      if (bad) {
        props.setProperty('BATCH_OFF', bad.slice(0, 300));
        logError_('（系統）', '一次讀完多張表', '系統錯誤', '跟舊讀法比對不符，已自動停用：' + bad, '');
        profStep_('📦 一次讀完：比對不符，已停用', Date.now() - t0);
        return;
      }
      props.setProperty('BATCH_OK', okKey);
      profStep_('📦 一次讀完：今天第一次逐格比對通過', Date.now() - t0);
    }
    need.forEach(function (n) { TABLE_RAW_[n] = got[n]; TABLE_BATCH_[n] = true; });
    profStep_('📦 一次讀完 ' + need.length + ' 張表', Date.now() - t0);
  } catch (e) { console.error('prefetchTables_ ' + e.message); }
}
/** 回傳 {分頁: 二維陣列（跟 getDataRange().getValues() 一樣）}，失敗回 null */
function batchValues_(names) {
  const ss = ss_(), id = ss.getId(), tz = ss.getSpreadsheetTimeZone();
  const q = names.map(function (n) { return 'ranges=' + encodeURIComponent("'" + n.replace(/'/g, "''") + "'"); }).join('&');
  const base = 'https://sheets.googleapis.com/v4/spreadsheets/' + id + '/values:batchGet?majorDimension=ROWS&' + q;
  let raw = null, fmt = null;
  BATCH_ERR_ = '';
  // 有開「進階服務 Google Sheets API」就用它（Google 會自動開好 API）；沒有才自己連 sheets.googleapis.com
  if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets && Sheets.Spreadsheets.Values) {
    try {
      const rg = names.map(function (n) { return "'" + n.replace(/'/g, "''") + "'"; });
      raw = Sheets.Spreadsheets.Values.batchGet(id, { ranges: rg, majorDimension: 'ROWS', valueRenderOption: 'UNFORMATTED_VALUE', dateTimeRenderOption: 'SERIAL_NUMBER' }).valueRanges;
      fmt = Sheets.Spreadsheets.Values.batchGet(id, { ranges: rg, majorDimension: 'ROWS', valueRenderOption: 'FORMATTED_VALUE' }).valueRanges;
    } catch (e) { BATCH_ERR_ = '進階服務：' + String(e.message || e).slice(0, 120); raw = fmt = null; }
  }
  if (!raw || !fmt) {
    const head = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    const rs = UrlFetchApp.fetchAll([
      { url: base + '&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER', headers: head, muteHttpExceptions: true },
      { url: base + '&valueRenderOption=FORMATTED_VALUE', headers: head, muteHttpExceptions: true }]);
    if (rs[0].getResponseCode() !== 200 || rs[1].getResponseCode() !== 200) {
      const bad = rs[0].getResponseCode() !== 200 ? rs[0] : rs[1];
      let m = ''; try { m = JSON.parse(bad.getContentText()).error.message; } catch (e) { m = bad.getContentText(); }
      BATCH_ERR_ = (BATCH_ERR_ ? BATCH_ERR_ + '；' : '') + bad.getResponseCode() + ' ' + String(m || '').slice(0, 120);
      return null;
    }
    raw = JSON.parse(rs[0].getContentText()).valueRanges; fmt = JSON.parse(rs[1].getContentText()).valueRanges;
  }
  if (!raw || !fmt || raw.length !== names.length || fmt.length !== names.length) { BATCH_ERR_ = '回來的表數不對'; return null; }
  const offs = {};
  const toD = function (serial) {
    const ms = Math.round((serial - 25569) * 86400000);   // 當成 UTC 的「試算表當地時間」
    const yk = Math.floor(serial / 30);
    if (offs[yk] === undefined) {
      const z = Utilities.formatDate(new Date(ms), tz, 'Z');   // 例如 +0800
      offs[yk] = (z[0] === '-' ? -1 : 1) * (Number(z.slice(1, 3)) * 60 + Number(z.slice(3, 5))) * 60000;
    }
    return new Date(ms - offs[yk]);
  };
  const DATE_RE = /^\d{1,4}[\/\-年]\d{1,2}|^\d{1,2}:\d{2}|上午|下午|AM|PM/i;
  const out = {};
  names.forEach(function (n, k) {
    const rv = raw[k].values || [], fv = fmt[k].values || [];
    let w = 0; rv.forEach(function (r) { if (r.length > w) w = r.length; });
    out[n] = rv.map(function (r, i) {
      const fr = fv[i] || [], row = new Array(w);
      for (let j = 0; j < w; j++) {
        let v = j < r.length ? r[j] : '';
        if (v === null || v === undefined) v = '';
        if (typeof v === 'number' && DATE_RE.test(String(fr[j] == null ? '' : fr[j]))) v = toD(v);
        row[j] = v;
      }
      return row;
    });
    if (!out[n].length) out[n] = [['']];
  });
  return out;
}
/** 跟舊讀法逐格比對，一樣回 ''，不一樣回說明 */
function batchCompare_(names, got) {
  for (let k = 0; k < names.length; k++) {
    const n = names[k], a = sheet_(n).getDataRange().getValues(), b = got[n];
    if (a.length !== b.length) return n + ' 列數 ' + a.length + '≠' + b.length;
    for (let i = 0; i < a.length; i++) {
      if (a[i].length !== b[i].length) return n + ' 第' + (i + 1) + '列 欄數 ' + a[i].length + '≠' + b[i].length;
      for (let j = 0; j < a[i].length; j++) {
        const x = a[i][j], y = b[i][j];
        const same = x instanceof Date ? (y instanceof Date && x.getTime() === y.getTime()) : x === y;
        if (!same) return n + ' 第' + (i + 1) + '列第' + (j + 1) + '欄 「' + String(x).slice(0, 40) + '」≠「' + String(y).slice(0, 40) + '」';
      }
    }
  }
  return '';
}
// ---- 🗄 Supabase 搬家（第一階段）：試算表每張分頁原封不動存一份到 Supabase（sh_meta、sh_rows），只同步、網站還沒用它讀 ----
// 只有這個程式（有寫入密碼 SUPA_W）能寫能讀；網頁用公開金鑰讀不到。帳號密碼、LINE 綁定碼這類分頁不同步。
const MIRROR_SKIP_ = ['帳號設定', 'LINE登入碼', '簽核LINE', '驗收暫存'];
const MIRROR_BATCH_ = 1500;
function mirrorVal_(v) { return v instanceof Date ? { $d: v.getTime() } : v; }
/** 把試算表同步到 Supabase；沒變的分頁跳過。快 5 分鐘就先停，再按一次會接著做 */
function mirrorSync_(onlySheets) {
  const w = supaW_(); if (!w) throw new Error('Supabase 還沒連上（沒有寫入密碼），沒辦法同步。');
  const t0 = Date.now(), out = { done: [], same: [], fail: [], left: [] };
  const st = supaRpc_('sync_status', { s: w });
  if (!st || typeof st !== 'object') throw new Error('連不上 Supabase（或寫入密碼不對），沒辦法同步。');
  const sheets = ss_().getSheets().filter(function (sh) {
    const n = sh.getName();
    return MIRROR_SKIP_.indexOf(n) < 0 && (!onlySheets || onlySheets.indexOf(n) >= 0);
  });
  sheets.forEach(function (sh) {
    const name = sh.getName();
    if (Date.now() - t0 > 270000) { out.left.push(name); return; }
    try {
      const readAt = Date.now();
      const values = retry_(function () { return sh.getDataRange().getValues(); });
      const okNow = function () { try { CacheService.getScriptCache().put('mirok:' + name, String(readAt), 21600); } catch (e) {} };
      const header = (values[0] || []).map(mirrorVal_);
      const rows = values.slice(1).map(function (r) { return r.map(mirrorVal_); });
      const hash = supaHash_(JSON.stringify([header, rows]));
      const m = st[name];
      if (m && m.hash === hash && Number(m.rows) === rows.length) { okNow(); out.same.push(name); return; }
      let i = 0;
      do {
        const part = rows.slice(i, i + MIRROR_BATCH_), last = i + MIRROR_BATCH_ >= rows.length;
        const k = supaRpc_('sync_rows', { s: w, sheet: name, header: header, start_rn: i + 2, rows: part, reset: i === 0, total: rows.length, hash: hash, done: last });
        if (typeof k !== 'number' || k < 0) throw new Error('Supabase 沒收到（第 ' + (i + 2) + ' 列起）');
        i += MIRROR_BATCH_;
      } while (i < rows.length);
      okNow();
      out.done.push(name + '（' + rows.length + ' 列）');
    } catch (e) { out.fail.push(name + '：' + e.message); }
  });
  out.ms = Date.now() - t0;
  PropertiesService.getScriptProperties().setProperty('MIRROR_LAST', JSON.stringify({ at: new Date().getTime(), done: out.done.length, same: out.same.length, fail: out.fail.length, left: out.left.length }));
  return out;
}
/** 核對：每張分頁試算表的列數 vs Supabase 的列數 */
function mirrorCheck_() {
  const w = supaW_(); if (!w) throw new Error('Supabase 還沒連上。');
  const st = supaRpc_('sync_status', { s: w }) || {};
  return ss_().getSheets().filter(function (sh) { return MIRROR_SKIP_.indexOf(sh.getName()) < 0; }).map(function (sh) {
    const name = sh.getName(), n = Math.max(sh.getLastRow() - 1, 0), m = st[name];
    return { sheet: name, sheetRows: n, supaRows: m ? Number(m.rows) : null, at: m ? m.at : '', ok: !!m && Number(m.rows) === n && Number(m.n) === n };
  });
}
/** 管理者：🗄 同步到 Supabase（同步完順便核對） */
function adminMirrorSync(token) {
  auth_(token, true);
  const r = mirrorSync_(null), chk = mirrorCheck_();
  const bad = chk.filter(function (x) { return !x.ok; });
  const lines = ['同步 ' + r.done.length + ' 張、沒變 ' + r.same.length + ' 張，花 ' + Math.round(r.ms / 1000) + ' 秒。'];
  if (r.left.length) lines.push('⏳ 時間不夠，還有 ' + r.left.length + ' 張沒做：再按一次會接著做。');
  if (r.fail.length) lines.push('⚠ 失敗：\n' + r.fail.join('\n'));
  lines.push(bad.length ? '🔍 核對：' + bad.length + ' 張列數對不上：\n' + bad.map(function (x) { return x.sheet + '：試算表 ' + x.sheetRows + '、Supabase ' + (x.supaRows == null ? '沒有' : x.supaRows); }).join('\n')
    : '🔍 核對：' + chk.length + ' 張分頁的列數全部一致 ✅');
  const auto = mirrorAutoOn_();
  lines.push(auto ? '⚡ 自動同步：已開啟（有人存檔後約 1 分鐘內同步改到的分頁；另外每小時 6～23 點全部核對一次）' : '⚠ 自動同步沒開成功（建立排程失敗），先用這個按鈕手動同步。');
  return { text: lines.join('\n'), error: !!(r.fail.length || bad.length) };
}
// ---- ⚡ 改了馬上同步：寫入試算表時記下改了哪張分頁（bootDirty_），網頁存檔後在背景叫 mirrorFlush 只同步那幾張；每小時再全部核對補漏 ----
let MIRROR_DIRTY_SEEN_ = {}, MIRW_LAST_ = {};
function mirrorDirty_(name) {
  try {
    name = String(name || '');
    if (!name || MIRROR_SKIP_.indexOf(name) >= 0) return;
    const nowMs = Date.now();   // 同一次執行連續寫很多次：0.5 秒內只記一次，少連幾次 Google 暫存
    if (!(nowMs - (MIRW_LAST_[name] || 0) < 500)) { MIRW_LAST_[name] = nowMs; try { CacheService.getScriptCache().put('mirw:' + name, String(nowMs), 21600); } catch (e) {} }   // 最後一次寫入的時間：比 Supabase 讀的時間新，就不能從 Supabase 讀
    if (MIRROR_DIRTY_SEEN_[name]) return;
    MIRROR_DIRTY_SEEN_[name] = 1;
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('MIRROR_AUTO')) return;
    const c = CacheService.getScriptCache();
    let list = []; try { list = JSON.parse(c.get('mirdirty') || '[]'); } catch (e) {}
    if (list.indexOf(name) < 0) { list.push(name); c.put('mirdirty', JSON.stringify(list), 21600); }
  } catch (e) {}
}
/** 第一次按「🗄 同步到 Supabase」成功後開啟自動同步（建立每小時排程）；回傳有沒有開 */
function mirrorAutoOn_() {
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('MIRROR_AUTO', '1');
    if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'mirrorHourly'; }))
      ScriptApp.newTrigger('mirrorHourly').timeBased().everyHours(1).create();
    return true;
  } catch (e) { return false; }
}
/** 同步「剛改過的分頁」；同時只跑一個、至少隔 45 秒（沒跑到的留著下次） */
function mirrorRunDirty_() {
  const c = CacheService.getScriptCache();
  if (c.get('mirrun')) return { pending: true };
  if (dwOn_() && !c.get('dwrun')) { c.put('dwrun', '1', 45); try { dwFlush_(); } catch (e) { console.error('雙寫送出：' + e.message); } }
  let list = []; try { list = JSON.parse(c.get('mirdirty') || '[]'); } catch (e) {}
  if (!list.length) return { none: true };
  c.put('mirrun', '1', 45);
  c.remove('mirdirty');
  const r = mirrorSync_(list);
  const again = r.left.concat(r.fail.map(function (x) { return x.split('：')[0]; }));
  if (again.length) {   // 失敗的放回去，下次再試
    let now = []; try { now = JSON.parse(c.get('mirdirty') || '[]'); } catch (e) {}
    again.forEach(function (n) { if (now.indexOf(n) < 0) now.push(n); });
    c.put('mirdirty', JSON.stringify(now), 21600);
  }
  if (r.fail.length) logError_('（系統）', 'Supabase 自動同步', '系統錯誤', '同步失敗：' + r.fail.join('；').slice(0, 250), '');
  return { done: r.done.length, fail: r.fail.length, pending: !!c.get('mirdirty') };
}
/** 網頁存檔後背景呼叫（不用等） */
function mirrorFlush(token) {
  auth_(token, false, true, true);
  if (!PropertiesService.getScriptProperties().getProperty('MIRROR_AUTO')) return { off: true };
  return mirrorRunDirty_();
}
/** 排程：每小時（6～23 點）全部核對一次，沒變的分頁跳過；列數對不上記在錯誤紀錄 */
function mirrorHourly(e) {
  if (!fromTrigger_(e)) throw new Error('這個功能只能由排程執行。');
  const h = Number(Utilities.formatDate(new Date(), tz_(), 'H'));
  if (h < 6 || h > 23) { try { if (dwOn_()) dwFlush_(); } catch (e0) { console.error('雙寫送出：' + e0.message); } return; }   // 半夜不比對，但雙寫的動作要送出去（暫存只留 6 小時；星期日晚上 11 點的封存會等到早上就過期）
  if (!PropertiesService.getScriptProperties().getProperty('MIRROR_AUTO') || !supaW_()) return;
  logged_('Supabase 每小時同步', function () {
    CacheService.getScriptCache().remove('mirdirty');
    const r = mirrorSync_(null);
    if (r.fail.length) logError_('（排程）', 'Supabase 每小時同步', '系統錯誤', '同步失敗：' + r.fail.join('；').slice(0, 250), '');
    if (!r.left.length) {
      const bad = mirrorCheck_().filter(function (x) { return !x.ok; });
      if (bad.length) logError_('（排程）', 'Supabase 每小時同步', '系統錯誤', '列數對不上：' + bad.map(function (x) { return x.sheet + '（試算表 ' + x.sheetRows + '、Supabase ' + (x.supaRows == null ? '沒有' : x.supaRows) + '）'; }).join('、').slice(0, 250), '');
      try { mirrorTrial_(); } catch (e2) { console.error('Supabase 試跑：' + e2.message); }
      try { dwCheck_(); } catch (e3) { console.error('雙寫試跑：' + e3.message); }
    }
  });
}
// ---- 🧪 Supabase 搬家（第二階段）試跑：同一批資料「從試算表讀」和「從 Supabase 讀」各讀一次，比快慢、逐格比內容 ----
// 只量、只比，網站還是照樣讀試算表，老師感覺不到。每小時同步完跑一次（在排程裡，不占老師的時間），結果存最近 48 次。
const MIRROR_TRIAL_GROUPS_ = [
  ['訂單彙整（7 張）', ['訂單總表', '叫貨紀錄', '列印紀錄', '銷貨單明細', '食材總表', '訂單異常', '驗收扣除']],
  ['登入基本資料', ['單位', '科別替換', '廠商聯絡', '放假日', '班級人數', '單位換算']],
  ['課表、驗收', ['課表', '驗收紀錄', '驗收明細', '銷貨單紀錄']]
];
function mirrorDecode_(v) { return v && typeof v === 'object' && v.$d !== undefined ? new Date(v.$d) : v; }
/** 從 Supabase 一次讀好幾張分頁，回傳 {分頁: {values: 二維陣列（跟 getValues 一樣，第一列是標題）, hash, at}}；失敗回 null */
function mirrorRead_(names) {
  const w = supaW_(); if (!w) return null;
  const r = supaRpc_('read_sheets', { s: w, names: names });
  if (!r || typeof r !== 'object') return null;
  const out = {};
  Object.keys(r).forEach(function (n) {
    const m = r[n], header = (m.header || []).map(mirrorDecode_);
    out[n] = { values: [header].concat((m.rows || []).map(function (row) { return row.map(mirrorDecode_); })), hash: m.hash, at: m.at, n: Number(m.n) };
  });
  return out;
}
// ---- 📖 第二階段：只用來「看」的頁面改從 Supabase 讀（訂單彙整、我的課、登入基本資料）----
// 只有「Supabase 那份是在最後一次寫入之後才讀的」分頁才從 Supabase 讀；剛改過還沒同步、或暫存不見了，都照舊讀試算表。
// 連不上、出錯都自動改讀試算表。試跑發現內容不一致會自動關掉（指令碼屬性 MIRROR_READ_OFF），寫錯誤紀錄。
var TABLE_SUPA_ = {};
// 驗收網也會寫這幾張，但驗收網是另一個程式，改了不會通知這邊，所以先一律讀試算表（之後驗收網也接上寫入口再打開）
const MIRROR_EXT_ = ['登入資訊', '銷貨單紀錄', '銷貨單明細', '驗收紀錄', '驗收明細', '驗收扣除', '單價表', '食材總表', '經費編號',
  '核銷類別', '核銷發票', '核銷分配', '核銷另外叫料', '核銷發票明細', '核銷預算', '月結對帳'];
function mirrorFresh_(names) {
  names = names.filter(function (n) { return MIRROR_EXT_.indexOf(n) < 0; });
  const keys = []; names.forEach(function (n) { keys.push('mirok:' + n, 'mirw:' + n); });
  const c = CacheService.getScriptCache().getAll(keys);
  return names.filter(function (n) { const ok = Number(c['mirok:' + n] || 0), w = Number(c['mirw:' + n] || 0); return ok > 0 && ok > w; });
}
function mirrorPrefetch_(names) {
  try {
    if (!TABLE_MEMO_ON_) return;
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('MIRROR_READ_OFF') || !props.getProperty('MIRROR_AUTO')) return;
    const want = names.filter(function (n) { return MIRROR_SKIP_.indexOf(n) < 0 && !TABLE_RAW_[n] && !tblCacheOk_(n); });
    if (!want.length) return;
    const t0 = Date.now(), fresh = mirrorFresh_(want);
    if (!fresh.length) { profStep_('📖 Supabase：' + want.length + ' 張都剛改過，照舊讀試算表', Date.now() - t0); return; }
    const got = mirrorRead_(fresh);
    if (!got) { profStep_('📖 Supabase 連不上，改讀試算表', Date.now() - t0); return; }
    let n = 0;
    fresh.forEach(function (k) {
      const m = got[k];
      if (!m || !m.values.length || m.values.length - 1 !== m.n) return;   // 列數不對就不用
      TABLE_RAW_[k] = m.values; TABLE_SUPA_[k] = true; n++;
    });
    profStep_('📖 從 Supabase 讀 ' + n + ' 張' + (want.length > n ? '（' + (want.length - n) + ' 張剛改過，讀試算表）' : ''), Date.now() - t0);
  } catch (e) { console.error('mirrorPrefetch_ ' + e.message); }
}
/** 跑一次試跑；回傳 {at, groups:[{g, sheetMs, supaMs, sheets, same, stale, bad:[]}]} */
function mirrorTrial_() {
  const res = { at: Date.now(), groups: [] };
  MIRROR_TRIAL_GROUPS_.forEach(function (G) {
    const names = G[1].filter(function (n) { return ss_().getSheetByName(n); });
    if (!names.length) return;
    const g = { g: G[0], sheets: names.length, same: 0, stale: [], bad: [] };
    let t = Date.now(); const cur = {};
    names.forEach(function (n) { cur[n] = retry_(function () { return ss_().getSheetByName(n).getDataRange().getValues(); }); });
    g.sheetMs = Date.now() - t;
    t = Date.now(); const sb = mirrorRead_(names); g.supaMs = Date.now() - t;
    if (!sb) { g.bad.push('連不上 Supabase'); res.groups.push(g); return; }
    names.forEach(function (n) {
      const a = cur[n], m = sb[n];
      if (!m) { g.bad.push(n + '：Supabase 沒有這張'); return; }
      const enc = function (vals) { return supaHash_(JSON.stringify([(vals[0] || []).map(mirrorVal_), vals.slice(1).map(function (r) { return r.map(mirrorVal_); })])); };
      const hSheet = enc(a), hSupa = enc(m.values);
      if (hSupa !== m.hash) {   // Supabase 存的跟它當初收到的不一樣：真的有問題，找出第一格
        let where = '';
        for (let i = 0; i < Math.max(a.length, m.values.length) && !where; i++) {
          const x = a[i] || [], y = m.values[i] || [];
          for (let j = 0; j < Math.max(x.length, y.length); j++) if (JSON.stringify(mirrorVal_(x[j])) !== JSON.stringify(mirrorVal_(y[j]))) { where = '第 ' + (i + 1) + ' 列第 ' + (j + 1) + ' 欄'; break; }
        }
        g.bad.push(n + '：內容不一致' + (where ? '（' + where + '）' : ''));
      } else if (hSheet !== hSupa) g.stale.push(n);   // 同步之後試算表又改了，等下一次同步，不算錯
      else g.same++;
    });
    res.groups.push(g);
  });
  const props = PropertiesService.getScriptProperties();
  let hist = []; try { hist = JSON.parse(props.getProperty('MIRROR_TRIAL') || '[]'); } catch (e) {}
  hist.push(res); while (JSON.stringify(hist).length > 8000 && hist.length > 1) hist.shift();
  props.setProperty('MIRROR_TRIAL', JSON.stringify(hist.slice(-48)));
  const bad = []; res.groups.forEach(function (g) { g.bad.forEach(function (b) { bad.push(b); }); });
  if (bad.length) {
    const real = bad.filter(function (b) { return b.indexOf('連不上') < 0; });
    if (real.length) props.setProperty('MIRROR_READ_OFF', real.join('；').slice(0, 300));   // 內容不一致：網頁先停用 Supabase，全部回到試算表
    logError_('（排程）', 'Supabase 試跑', '系統錯誤', (real.length ? '讀回來的資料不一致，網頁已自動改回讀試算表：' : '') + bad.join('；').slice(0, 250), '');
  }
  return res;
}
/** 管理者：🧪 試跑報告（按下去先馬上跑一次，再列最近的平均） */
function adminMirrorTrial(token) {
  auth_(token, true);
  if (!supaW_()) return { text: '⚠ Supabase 還沒連上。', error: true };
  const now = mirrorTrial_();
  let hist = []; try { hist = JSON.parse(PropertiesService.getScriptProperties().getProperty('MIRROR_TRIAL') || '[]'); } catch (e) {}
  const sec = function (ms) { return (ms / 1000).toFixed(1) + ' 秒'; };
  const lines = ['🧪 這次試跑：'];
  now.groups.forEach(function (g) {
    lines.push('・' + g.g + '：試算表 ' + sec(g.sheetMs) + '、Supabase ' + sec(g.supaMs) + (g.supaMs < g.sheetMs ? '（快 ' + Math.round((1 - g.supaMs / g.sheetMs) * 100) + '%）' : '（慢一點）'));
    lines.push('　內容：' + g.same + '/' + g.sheets + ' 張完全一樣' + (g.stale.length ? '，' + g.stale.length + ' 張剛改過、等下次同步（' + g.stale.join('、') + '）' : '') + (g.bad.length ? '\n　⚠ ' + g.bad.join('\n　⚠ ') : ''));
  });
  if (hist.length > 1) {
    lines.push('', '📊 最近 ' + hist.length + ' 次平均：');
    now.groups.forEach(function (g0) {
      const L = hist.map(function (h) { return (h.groups || []).filter(function (g) { return g.g === g0.g && !g.bad.length; })[0]; }).filter(Boolean);
      if (!L.length) return;
      const avg = function (k) { return L.reduce(function (a, g) { return a + g[k]; }, 0) / L.length; };
      lines.push('・' + g0.g + '：試算表 ' + sec(avg('sheetMs')) + '、Supabase ' + sec(avg('supaMs')));
    });
    const badN = hist.filter(function (h) { return (h.groups || []).some(function (g) { return g.bad.length; }); }).length;
    lines.push(badN ? '⚠ 有 ' + badN + ' 次內容不一致（錯誤紀錄有寫在哪一格）' : '✅ 每一次讀回來的內容都跟試算表一樣');
  }
  try {
    const P = PropertiesService.getScriptProperties();
    let dl = null, dh = []; try { dl = JSON.parse(P.getProperty('DW_LAST') || 'null'); dh = JSON.parse(P.getProperty('DW_STAT') || '[]'); } catch (e) {}
    lines.push('', '🔁 雙寫試跑（每小時比一次）：');
    if (!dl) lines.push('・還沒比過（下一個整點會先複製一份副本，再下一個整點開始比）');
    else {
      lines.push('・上次 ' + Utilities.formatDate(new Date(dl.at), tz_(), 'MM/dd HH:mm') + '：' + dl.same.length + ' 張一樣' + (dl.diff.length ? '、⚠ ' + dl.diff.length + ' 張不一樣' : '') + (dl.recent.length ? '、' + dl.recent.length + ' 張剛好有人在改（下次再比）' : '') + (dl.seeded.length ? '、第一次複製 ' + dl.seeded.length + ' 張' : '') + '，送出 ' + dl.flushed + ' 個動作');
      if (dl.diff.length) lines.push('　⚠ ' + dl.diff.slice(0, 8).join('\n　⚠ '));
      if (dl.fail.length) lines.push('　⚠ ' + dl.fail.slice(0, 4).join('；'));
      const cmp = dh.filter(function (h) { return h.same + h.diff > 0; });
      if (cmp.length > 1) { const s1 = cmp.reduce(function (a, h) { return a + h.same; }, 0), d1 = cmp.reduce(function (a, h) { return a + h.diff; }, 0); lines.push('・最近 ' + cmp.length + ' 次：比了 ' + (s1 + d1) + ' 張次，一樣 ' + s1 + '、不一樣 ' + d1); }
    }
  } catch (e) {}
  const off = PropertiesService.getScriptProperties().getProperty('MIRROR_READ_OFF');
  lines.push('', off ? '⏸ 網頁目前讀試算表（之前比對不一致，已自動停用：' + off.slice(0, 120) + '）' : '📖 網頁：訂單彙整、我的課、登入基本資料已經改從 Supabase 讀（剛改過的分頁照舊讀試算表）');
  const bad = now.groups.some(function (g) { return g.bad.length; });
  return { text: lines.join('\n'), error: bad };
}
function profRead_(name, src, ms, rows) { if (PROF_) PROF_.steps.push({ n: name, src: src, ms: ms, r: rows }); }
function profStep_(label, ms) { if (PROF_) PROF_.steps.push({ n: label, src: 'step', ms: ms }); }
/** 管理者：看最近的主機明細（新的在前） */
/** 📡 每台裝置回報自己等了幾秒（網頁一分鐘送一次），存 Google 暫存最近 400 筆、6 小時 */
function reportSpeed(token, list, dev) {
  let account = ''; try { account = auth_(token, false, true, true); } catch (e) { return 0; }
  if (!Array.isArray(list) || !list.length) return 0;
  const lock = LockService.getScriptLock(); if (!lock.tryLock(3000)) return 0;
  try {
    const c = CacheService.getScriptCache();
    let q = []; try { q = JSON.parse(c.get('devspd') || '[]'); } catch (e) {}
    const d = String(dev || '').slice(0, 12);
    list.slice(-40).forEach(function (x) {
      const ms = Math.max(0, Math.min(Number(x && x.ms) || 0, 3600000)), t = Number(x && x.t) || Date.now();
      q.push({ a: account, d: d, f: String(x && x.f || '').slice(0, 30), ms: ms, ok: x && x.ok ? 1 : 0, t: t });
    });
    const cut = Date.now() - 6 * 3600000;
    q = q.filter(function (x) { return x.t >= cut; }).slice(-400);
    let s = JSON.stringify(q);
    while (s.length > 95000 && q.length > 50) { q = q.slice(Math.floor(q.length / 4)); s = JSON.stringify(q); }
    c.put('devspd', s, 21600);
  } finally { lock.releaseLock(); }
  return 1;
}
function adminGetDevSpeed(token) {
  auth_(token, true);
  let q = []; try { q = JSON.parse(CacheService.getScriptCache().get('devspd') || '[]'); } catch (e) {}
  return q.map(function (x) { return Object.assign({ at: Utilities.formatDate(new Date(x.t), tz_(), 'MM/dd HH:mm') }, x); }).reverse();
}
function adminGetProf(token) {
  auth_(token, true);
  let q = []; try { q = JSON.parse(CacheService.getScriptCache().get('profq') || '[]'); } catch (e) {}
  return q.reverse();
}

/** 讀整張表，回傳 { sheet, cols: {標題: 欄號(1起)}, rows: [{標題: 值, _row: 列號}] } */
function readTable_(name, required) {
  const sh = sheet_(name);
  // 一次讀完（以前是先問最後一列、最後一欄再讀，要連 Google 三次）
  const pt = Date.now(); let src = 'memo';
  let values = TABLE_MEMO_ON_ && TABLE_RAW_[name];
  if (values && TABLE_BATCH_[name]) { src = 'batch'; delete TABLE_BATCH_[name]; }
  else if (values && TABLE_SUPA_[name]) { src = 'supa'; delete TABLE_SUPA_[name]; }
  if (!values) { src = 'cache'; values = tblCacheGet_(name); }
  if (!values) { src = 'sheet'; values = retry_(function () { return sh.getDataRange().getValues(); }); tblCachePut_(name, values); }
  profRead_(name, src, Date.now() - pt, values.length);
  if (TABLE_MEMO_ON_) TABLE_RAW_[name] = values;
  const cols = {};
  values[0].forEach(function (h, i) {
    const k = String(h).trim();
    if (k && cols[k] === undefined) cols[k] = i + 1;
  });
  Object.keys(HEADER_ALIASES).forEach(function (k) {
    if (cols[k] === undefined && cols[HEADER_ALIASES[k]] !== undefined) cols[k] = cols[HEADER_ALIASES[k]];
  });
  (required || []).forEach(function (k) {
    if (cols[k] === undefined) throw new Error('分頁「' + name + '」缺少「' + k + '」欄位。');
  });
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i].every(function (v) { return v === '' || v === null; })) continue;
    const o = { _row: i + 1 };
    Object.keys(cols).forEach(function (k) { o[k] = values[i][cols[k] - 1]; });
    rows.push(o);
  }
  return { sheet: sh, cols: cols, rows: rows };
}

/** 依標題名稱新增多列；formats 指定某些欄位的數字格式。 */
function appendRows_(name, objs, formats) {
  if (!objs.length) return;
  memoClear_();
  const sh = sheet_(name);
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  const start = sh.getLastRow() + 1;
  const needRows = start + objs.length - 1 - sh.getMaxRows();
  if (needRows > 0) sh.insertRowsAfter(sh.getMaxRows(), needRows);
  const val = function (o, h) {
    const v = o[h] !== undefined ? o[h] : o[HEADER_ALIASES[h]];
    return v === undefined || v === null ? '' : v;
  };
  const data = objs.map(function (o) {
    return headers.map(function (h) { return val(o, h); });
  });
  // 文字欄位設成純文字格式，避免「0912」「1/2」被轉成數字或日期
  headers.forEach(function (h, i) {
    const fmt = formats && (formats[h] || formats[HEADER_ALIASES[h]]);
    const isText = objs.some(function (o) { const v = val(o, h); return typeof v === 'string' && v !== ''; });
    if (fmt) sh.getRange(start, i + 1, objs.length, 1).setNumberFormat(fmt);
    else if (isText) sh.getRange(start, i + 1, objs.length, 1).setNumberFormat('@');
  });
  const dst = sh.getRange(start, 1, objs.length, headers.length);
  retry_(function () { wrSet_(dst, data); });
}

/** 同一列改好幾格：相鄰的欄一次寫（少連幾次 Google） */
function setCells_(table, row, values) {
  const list = Object.keys(values).map(function (h) {
    const c = table.cols[h];
    if (c === undefined) throw new Error('分頁缺少「' + h + '」欄位。');
    return { c: c, v: values[h] };
  }).sort(function (a, b) { return a.c - b.c; });
  for (let i = 0; i < list.length;) {
    let j = i;
    while (j + 1 < list.length && list[j + 1].c === list[j].c + 1) j++;
    wrSet_(table.sheet.getRange(row, list[i].c, 1, j - i + 1), [list.slice(i, j + 1).map(function (x) { return x.v; })]);
    i = j + 1;
  }
}

function setCell_(table, row, header, value) {
  const c = table.cols[header];
  if (c === undefined) throw new Error('分頁缺少「' + header + '」欄位。');
  wrSet_(table.sheet.getRange(row, c), [[value]]);
}

// =====================================================================
// 小工具
// =====================================================================

function tz_() { return Session.getScriptTimeZone() || 'Asia/Taipei'; }

function clean_(v, maxLen) {
  // 去掉開頭的 = + - @，避免被試算表當成公式
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().replace(/^[=+\-@]+/, '').trim().slice(0, maxLen);
}

function isTrue_(v) {
  return v === true || String(v).trim().toUpperCase() === 'TRUE' || String(v).trim() === '是';
}

function today_(now) {
  const s = Utilities.formatDate(now || new Date(), tz_(), 'yyyy-MM-dd').split('-');
  return new Date(Number(s[0]), Number(s[1]) - 1, Number(s[2]));
}

function addDays_(d, n) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
}

function parseDate_(s) {
  const m = String(s || '').trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return d.getMonth() === Number(m[2]) - 1 ? d : null;
}

function toDate_(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  return parseDate_(v);
}

function dateStr_(d) {
  if (!d) return '';
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}

function fmtDateTime_(v) {
  return v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy/MM/dd HH:mm') : String(v || '');
}

// ---- 鎖單 ----

/** 本週（星期一開始）的訂貨截止時間，例如本週一 12:00（系統設定可以改）。 */
function currentDeadline_(now) {
  const today = today_(now);
  const monday = addDays_(today, -((today.getDay() + 6) % 7));
  const r = lockRule_();
  const d = addDays_(monday, r.wd - 1);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), r.h, r.m, 0);
}

/** 下一個訂貨截止：{ at: 毫秒, label: '10/19（一）12:00', from, to: 這次截止的是哪一週的課 } */
function nextDeadline_(now) {
  const r = lockRule_();
  let d = currentDeadline_(now);
  if (now >= d) d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 7, r.h, r.m, 0);
  const monday = addDays_(new Date(d.getFullYear(), d.getMonth(), d.getDate()), 8 - r.wd);
  return {
    at: d.getTime(), label: shortDateTw_(d) + ' ' + lockTime_(),
    from: dateStr_(monday), to: dateStr_(addDays_(monday, 4)),
  };
}

/** 老師目前最早可以訂的上課日期：截止前是下週一，截止後是下下週一。 */
function earliestClassDate_(now) {
  const today = today_(now);
  const nextMonday = addDays_(today, 7 - ((today.getDay() + 6) % 7));
  return now < currentDeadline_(now) ? nextMonday : addDays_(nextMonday, 7);
}

/** 這個上課日期的訂單是否已鎖住（已過截止，老師不能再取消）。 */
function isLocked_(classDate, account) {   // 有給老師：那位老師被「臨時開放」的那天不算截止
  return !classDate || (classDate < earliestClassDate_(new Date()) && !openFor_(account, classDate));
}

// =====================================================================
// 🔓 臨時開放（管理者）：過了截止，只讓某一位老師打某幾天的料單，時間到自動關
//   指令碼屬性 OPEN_ONCE：[{ id, t: 老師, f: 從, e: 到（yyyy-MM-dd）, u: 開放到（毫秒）, a: 幾時開的（毫秒） }]
// =====================================================================
const OPEN_KEY_ = 'OPEN_ONCE';
function openRead_() {
  return memo_('openOnce', function () {
    let a; try { a = JSON.parse(PropertiesService.getScriptProperties().getProperty(OPEN_KEY_) || '[]'); } catch (e) { a = []; }
    return Array.isArray(a) ? a : [];
  }).filter(function (x) { return x && x.u > Date.now(); });
}
/** 這位老師這天有沒有被臨時開放（過去的日子不算） */
function openFor_(account, d) {
  if (!account || !d || d < today_()) return null;
  const ds = dateStr_(d);
  return openRead_().find(function (x) { return x.t === account && ds >= x.f && ds <= x.e; }) || null;
}
function openUntilTw_(ms) { const d = new Date(ms); return shortDateTw_(d) + ' ' + Utilities.formatDate(d, tz_(), 'HH:mm'); }
/** 老師的網頁用：[{ from, to, until（文字）, ms }] */
function myOpens_(account) {
  const td = dateStr_(today_());
  return openRead_().filter(function (x) { return x.t === account && x.e >= td; }).map(function (x) { return { from: x.f > td ? x.f : td, to: x.e, until: openUntilTw_(x.u), ms: x.u }; });
}
function myOpens(token) { return myOpens_(auth_(token)); }
/** 管理者：正在開放的，各附上開放後送了幾張 */
function adminOpens(token) { auth_(token, true); return openList_(); }
function openList_() {
  const L = openRead_(); if (!L.length) return [];
  const n = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    const d = toDate_(r['使用日期']), at = r['送出時間'] instanceof Date ? r['送出時間'].getTime() : 0; if (!d || !at || String(r['狀態']).trim() === '已取消') return;
    const ds = dateStr_(d), who = String(r['操作老師'] || '').trim();
    L.forEach(function (x) { if (x.t === who && at >= x.a - 1000 && ds >= x.f && ds <= x.e) (n[x.id] = n[x.id] || {})[String(r['訂單編號']).trim()] = 1; });
  });
  return L.slice().sort(function (a, b) { return a.u - b.u; }).map(function (x) { return { id: x.id, teacher: x.t, from: x.f, to: x.e, until: openUntilTw_(x.u), ms: x.u, sent: Object.keys(n[x.id] || {}).length }; });
}
function openWrite_(fn) {
  const lock = scriptLock_(); lock.waitLock(20000);
  try {
    memoClear_();
    PropertiesService.getScriptProperties().setProperty(OPEN_KEY_, JSON.stringify(fn(openRead_())));
    memoClear_(); dataBump_();
  } finally { lock.releaseLock(); }
  return openList_();
}
/** 管理者：開放 teacher 打 from～to（同一週）上課的料單，到 until（yyyy-MM-ddTHH:mm）為止。同一位老師同一段日期再按一次＝改時間 */
function adminAddOpen(token, teacher, from, to, until) {
  auth_(token, true);
  const t = clean_(teacher, 30), a0 = parseDate_(from), b = parseDate_(to) || a0, m = String(until || '').match(/^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)/);
  if (!t || bootStatic_().teachers.indexOf(t) < 0) throw new Error('請選老師。');
  if (!a0 || !b || b < a0) throw new Error('請選上課日期。');
  const a = a0 < today_() ? today_() : a0;
  if (b < a) throw new Error('上課日期已經過了。');
  if ((b - a) / 864e5 > 6) throw new Error('一次最多開放一週。');
  if (a.getTime() === b.getTime() && (a.getDay() === 0 || a.getDay() === 6)) throw new Error('這天是週末，廠商不送貨，請選平日。');
  if (a >= earliestClassDate_(new Date())) throw new Error('這天還沒過訂貨截止，老師本來就可以訂，不用開放。');
  if (!m) throw new Error('請選開放到什麼時候。');
  const u = new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]).getTime(), now = Date.now();
  if (u <= now) throw new Error('「開放到」的時間已經過了，請選晚一點。');
  if (u > now + 7 * 864e5) throw new Error('最多開放 7 天。');
  const f = dateStr_(a), e = dateStr_(b);
  return openWrite_(function (L) {
    const L2 = L.filter(function (x) { return !(x.t === t && x.f === f && x.e === e); });
    if (L2.length >= 30) throw new Error('同時開放太多了，請先關掉幾個。');
    const old = L.filter(function (x) { return L2.indexOf(x) < 0; })[0];
    return L2.concat([{ id: Utilities.getUuid().replace(/-/g, '').slice(0, 8), t: t, f: f, e: e, u: u, a: old ? old.a : now }]);
  });
}
/** 管理者：提早關閉 */
function adminDelOpen(token, id) {
  auth_(token, true);
  return openWrite_(function (L) { return L.filter(function (x) { return x.id !== String(id); }); });
}

/** 管理者：🔎 查單價（成本頁） */
function adminPriceSearch(token, q, vendor) {
  auth_(token, true);
  return priceSearch_(q, vendor);
}
/** 📈 單價漲跌一覽：銷貨單上每一樣（同一家）的全部單價紀錄（每週），畫面照月份排 */
function adminPriceTrend(token) {
  auth_(token, true);
  return priceSearch_('', '', true);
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
function priceSearch_(q, vendor, all) {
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
    if (!words.length && !vendor && !all) return;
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
      weeks: all ? weeks : (recent.length ? recent : weeks.slice(-6))
    };
  });
  out.sort(function (a, b) { return a.last.date < b.last.date ? 1 : a.last.date > b.last.date ? -1 : a.name.localeCompare(b.name, 'zh-Hant'); });
  const vendors = Object.keys(vens).sort(function (a, b) { return a.localeCompare(b, 'zh-Hant'); });
  if (all) return { groups: out, vendors: vendors };
  if (!words.length && !vendor) return { groups: [], vendors: vendors };
  const lim = vendor ? 400 : 40;   // 選廠商＝看這家全部品項的時價
  return { groups: out.slice(0, lim), more: Math.max(0, out.length - lim), vendors: vendors, vendor: vendor };
}


// ---- 🔄 自動同步：訂單有新增或修改，記一個「資料版本」；別台開著的訂單彙整、審核每 20 秒問一次，變了就自動更新 ----
const DATA_VER_SHEETS_ = ['訂單總表', '待審核食材', '歷史訂單'];
var DATA_BUMPED_ = false;   // 同一次執行只記一次（寫很多格時不要每格都記）
function dataBump_() {
  if (DATA_BUMPED_) return;
  DATA_BUMPED_ = true;
  try { CacheService.getScriptCache().put('ordDataVer', String(Date.now()), 21600); } catch (e) {}
}
function getDataVer(token) {
  return CacheService.getScriptCache().get('ordDataVer') || '';
}

// ---- 📡 即時狀態＋💬 客服專員（聊聊） ----
// 老師的網頁每 20 秒回報「在哪一頁、做到哪一步」（只有頁名、樣數，不含打了什麼字），放 Google 暫存 2 小時、不寫試算表。
// 對話放在「許願箱」分頁：老師的話類型＝聊聊、管理者的話類型＝客服回覆；內容第一行【料單編號｜日期班級｜實作項目｜材料】是在問哪一張料單
// 附的照片存在雲端硬碟「聊聊照片」資料夾（不公開），內容最後一行記〔照片:檔案編號〕，要看時由主機讀給本人或管理者
const CHAT_Q_ = '聊聊', CHAT_A_ = '客服回覆', CHAT_DAYS_ = 30, CHAT_PHOTO_ = '聊聊照片';
function chatAll_() {
  if (!ss_().getSheetByName(WISH_SHEET_)) return [];
  const since = Date.now() - CHAT_DAYS_ * 86400000;
  return readTable_(WISH_SHEET_, ['ID', '老師']).rows.filter(function (r) { const t = String(r['類型'] || ''); return (t === CHAT_Q_ || t === CHAT_A_) && r['ID']; }).map(function (r) {
    const d = errTime_(r['時間']), all = String(r['內容'] || ''), ph = all.match(/\n?〔照片:([\w-]+)〕$/), raw = ph ? all.slice(0, ph.index) : all, m = raw.match(/^【([^】]*)】\n?/), f = m ? m[1].split('｜') : null;
    return { id: String(r['ID']), ms: d ? d.getTime() : 0, d: d ? shortDateTw_(d) : '', t: d ? Utilities.formatDate(d, tz_(), 'HH:mm') : '', who: String(r['老師'] || '').trim(), me: String(r['類型']) === CHAT_Q_,
      text: m ? raw.slice(m[0].length) : raw, ph: ph ? ph[1] : '', ref: f ? { no: f[0] || '', when: f[1] || '', proj: f[2] || '', item: f[3] || '' } : null, wait: String(r['類型']) === CHAT_Q_ && String(r['狀態']) === '待處理' };
  }).filter(function (x) { return x.ms >= since; });
}
function chatOf_(account, all) { return (all || chatAll_()).filter(function (x) { return x.who === account; }).slice(-60).map(function (x) { return { id: x.id, d: x.d, t: x.t, me: x.me, text: x.text, ref: x.ref, ph: x.ph }; }); }
/** 還沒回的有幾則（留 10 分鐘，有人問、有人回就重算） */
function chatOpen_() {
  const c = CacheService.getScriptCache(), h = c.get('chatOpen');
  if (h !== null && h !== undefined) return Number(h) || 0;
  const n = chatAll_().filter(function (x) { return x.wait; }).length;
  c.put('chatOpen', String(n), 600);
  return n;
}
function chatText_(v) { return String(v == null ? '' : v).replace(/\r/g, '').trim().replace(/^[=+@【]+/, '').trim().slice(0, 300); }
function chatAdd_(o, teacher, admin) {   // admin 有值＝管理者回的：順便把這位老師還沒回的標成已完成
  const lock = scriptLock_(); lock.waitLock(20000);
  const id = 'C' + Date.now() + Math.random().toString(36).slice(2, 5);
  try {
    ensureSheet_(WISH_SHEET_, WISH_HEADERS_);
    if (admin) {
      const t = readTable_(WISH_SHEET_, ['ID', '老師']);
      t.rows.forEach(function (r) { if (String(r['類型']) === CHAT_Q_ && String(r['狀態']) === '待處理' && String(r['老師']).trim() === teacher) setCell_(t, r._row, '狀態', '已完成'); });
    }
    appendRows_(WISH_SHEET_, [{ 'ID': id, '時間': new Date(), '老師': teacher, '類型': admin ? CHAT_A_ : CHAT_Q_, '內容': o, '狀態': admin ? '已完成' : '待處理', '回覆人': admin || '' }], { '時間': 'yyyy/mm/dd hh:mm:ss' });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  const c = CacheService.getScriptCache(); c.remove('chatOpen');
  if (admin) c.put('chatv:' + teacher, id, 21600);
  return id;
}
/** 老師：看對話 */
function getMyChat(token) { return chatOf_(auth_(token, false, false, true)); }
/** 照片只給本人（管理者用鑰匙看）：回傳圖檔內容 */
function chatPhoto_(id, ok) {
  const x = chatAll_().filter(function (m) { return m.id === String(id || '') && m.ph && ok(m); })[0];
  if (!x) return '';
  const b = DriveApp.getFileById(x.ph).getBlob();
  return 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
}
function getChatPhoto(token, id) { const a = auth_(token, false, false, true); return chatPhoto_(id, function (m) { return m.who === a; }); }
function getLivePhoto(k, id) { if (!liveOk_(k)) throw new Error('這個網址不能用了'); return chatPhoto_(id, function () { return true; }); }
/** 老師：送一句（可以附一張照片）。ref＝在問哪一張料單、哪一樣材料；pos＝現在在哪一頁 */
function chatSend(token, text, ref, pos, photo) {
  const account = auth_(token, false, false, true), c = CacheService.getScriptCache();
  text = chatText_(text); if (!text && !photo) throw new Error('請打你的問題，或附一張照片。');
  const nk = 'chatn:' + account, n = Number(c.get(nk)) || 0;
  if (n >= 30) throw new Error('傳太多了，休息 10 分鐘再傳。');
  c.put(nk, String(n + 1), 600);
  const f = function (v, m) { return clean_(v, m).replace(/[【】｜]/g, ' '); };
  const head = ref && (ref.no || ref.item) ? '【' + [f(ref.no, 30), f(ref.when, 40), f(ref.proj, 40), f(ref.item, 40)].join('｜') + '】\n' : '';
  let tail = '';
  if (photo) {
    const m = String(photo).match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+\/=]+)$/);
    if (!m || m[2].length > 5600000) throw new Error('照片不能用或太大，請換一張。');
    tail = '\n〔照片:' + folderNamed_(CHAT_PHOTO_).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], '聊聊-' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd-HHmmss') + '.jpg')).getId() + '〕';
  }
  chatAdd_(head + text + tail, account, '');
  pos = clean_(pos, 80); if (pos) c.put('chatpos:' + account, pos, 21600);
  if (pushOn_() && !c.get('chatnt:' + account)) {   // 同一位老師連續傳：30 秒內只響一次。通知不寫老師名字
    c.put('chatnt:' + account, '1', 30);
    const u = liveUrl_();
    try { ntfySend_('💬 老師傳聊聊給你', (head ? '📋 ' + [ref.when, ref.proj, ref.item].filter(Boolean).join(' ') + '\n' : '') + text + (photo ? (text ? '\n' : '') + '📷 附了一張照片' : '') + (pos ? '\n📍 ' + pos : ''), 4, ['inbox_tray'], u ? [{ action: 'view', label: '回覆', url: u }] : [], true); } catch (e) { console.error('聊聊通知：' + e.message); }
  }
  return chatOf_(account);
}
/** 管理者現在算不算在線上：自己選的（只到當天）優先；自動＝有打開訂貨網（或即時狀態頁），而且 30 分鐘內有在動 */
function admMode_() { let o = {}; try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('ADM_CHAT') || '{}') || {}; } catch (e) {} return o.d === dateStr_(today_()) && (o.m === 'on' || o.m === 'off') ? o.m : 'auto'; }
function admOnline_(at) { const m = admMode_(); return m === 'on' ? true : m === 'off' ? false : Date.now() - (Number(at) || 0) < 100000; }
function liveUrl_() { const u = webAppUrl_(); return u ? u.split('?')[0] + '?live=1&k=' + ntfyKey_() : ''; }
/**
 * 網頁每 20 秒叫一次（代替 getDataVer）：回傳訂單資料版本、管理者在不在、有沒有新回覆
 * st：{ v 在哪一頁做到哪一步, f 送出失敗幾次, w 為什麼失敗, i 幾分鐘沒動, d 手機／電腦, first 剛登入, on 管理者在用 }
 */
function livePing(token, st) {
  const c = CacheService.getScriptCache(), account = token ? c.get('session:' + token) : null;
  st = st || {};
  if (!account) return { v: c.get('ordDataVer') || '' };
  const pk = 'pres:' + account, vk = 'chatv:' + account, h = c.getAll(['ordDataVer', 'admOn', 'presIdx', pk, vk]) || {}, out = { v: h.ordDataVer || '' };
  if (isAdmin_(account)) {
    if (st.on) c.put('admOn', String(Date.now()), 600);
    out.on = admOnline_(st.on ? Date.now() : h.admOn); out.n = chatOpen_(); out.u = liveUrl_();
    return out;
  }
  out.on = admOnline_(h.admOn);
  if (h[vk]) out.c = h[vk];
  else if (st.first) {   // 暫存過期了：剛登入時看一次試算表，老師離開後的回覆才看得到
    const L = chatAll_().filter(function (x) { return x.who === account && !x.me; }); out.c = L.length ? L[L.length - 1].id : '0'; c.put(vk, out.c, 21600);
  }
  if (st.v) {
    let p = {}; try { p = JSON.parse(h[pk] || '{}') || {}; } catch (e) {}
    const now = Date.now();
    c.put(pk, JSON.stringify({ t: now, s: p.t && now - p.t < 600000 ? p.s || now : now, v: clean_(st.v, 80), f: Math.min(Number(st.f) || 0, 99), w: clean_(st.w, 80), i: Math.min(Number(st.i) || 0, 999), d: clean_(st.d, 6) }), 7200);
    let ix = {}; try { ix = JSON.parse(h.presIdx || '{}') || {}; } catch (e) {}
    if (!ix[account] || now - ix[account] > 3600000) { ix[account] = now; Object.keys(ix).forEach(function (k) { if (now - ix[k] > 10800000) delete ix[k]; }); c.put('presIdx', JSON.stringify(ix), 21600); }
  }
  return out;
}
/** 誰在線上：紅＝送不出去、黃＝10 分鐘沒動、綠＝正常、灰＝離開了 */
function livePeople_() {
  const c = CacheService.getScriptCache(), now = Date.now(), hm = function (ms) { return Utilities.formatDate(new Date(ms), tz_(), 'HH:mm'); };
  let ix = {}; try { ix = JSON.parse(c.get('presIdx') || '{}') || {}; } catch (e) {}
  const ks = Object.keys(ix); if (!ks.length) return [];
  const h = c.getAll(ks.map(function (k) { return 'pres:' + k; })) || {}, ord = { r: 0, y: 1, g: 2, o: 3 };
  return ks.map(function (k) {
    let p = null; try { p = JSON.parse(h['pres:' + k] || 'null'); } catch (e) {}
    if (!p) return null;
    const on = now - p.t < 75000;
    return { n: k, lv: !on ? 'o' : p.f ? 'r' : p.i >= 10 ? 'y' : 'g', v: p.v, f: p.f, w: p.f ? p.w : '', i: p.i, d: p.d, s: hm(p.s), e: hm(p.t), t: p.t };
  }).filter(Boolean).sort(function (a, b) { return ord[a.lv] - ord[b.lv] || b.t - a.t; });
}
/** 程式狀態（2 分鐘內共用） */
function liveStatHit_() { try { return JSON.parse(CacheService.getScriptCache().get('liveStat') || 'null'); } catch (e) { return null; } }
function liveStat_() {
  const c = CacheService.getScriptCache(), h = liveStatHit_(); if (h) return h;
  const td = today_(), tds = dateStr_(td), o = { sent: 0, wait: 0, err: 0, r: [], y: [], rcv: '', list: [] }, S = {}, W = {};
  try { readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    const no = String(r['訂單編號']).trim(), s = errTime_(r['送出時間']), u = toDate_(r['使用日期']), st = String(r['狀態']).trim();
    if (!no) return;
    if (s && dateStr_(s) === tds) {
      if (!S[no]) S[no] = { ms: s.getTime(), t: Utilities.formatDate(s, tz_(), 'HH:mm'), who: String(r['代訂對象老師'] || r['操作老師'] || '').trim(), txt: [(u ? shortDateTw_(u) : '') + ' ' + String(r['上課時間'] || ''), String(r['上課班級'] || ''), String(r['實作項目'] || '')].join(' ').trim().slice(0, 40), st: st };
      else if (S[no].st === '已取消' || st === '待處理') S[no].st = st;   // 有一樣還沒審就算待審核；全部取消才算取消
    }
    if (st === '待處理' && u && u >= td) W[no] = 1;
  }); } catch (e) {}
  o.list = Object.keys(S).map(function (k) { return S[k]; }).sort(function (a, b) { return b.ms - a.ms; }).slice(0, 6);
  o.sent = Object.keys(S).length; o.wait = Object.keys(W).length;
  try { o.err = recentSystemErrors_(td).length; } catch (e) {}
  try { (alertStatus_(true).items || []).filter(function (x) { return !x.soft; }).forEach(function (x) { (x.lv === 'r' ? o.r : o.y).push(String(x.text || '').slice(0, 120)); }); } catch (e) {}
  o.rcv = liveRcv_();
  c.put('liveStat', JSON.stringify(o), 120);
  return o;
}
/** 驗收核銷網打不打得開（10 分鐘看一次） */
function liveRcv_() {
  const c = CacheService.getScriptCache(), h = c.get('liveRcv'); if (h) return h;
  const u = PropertiesService.getScriptProperties().getProperty('RECEIVE_URL'); if (!u) return '';
  let v = 'bad'; const t = Date.now();
  try { const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true }); if (r.getResponseCode() === 200 && !/errorMessage/.test(r.getContentText())) v = String(Math.round((Date.now() - t) / 100) / 10); } catch (e) {}
  c.put('liveRcv', v, v === 'bad' ? 120 : 600);
  return v;
}
function liveOk_(k) { const s = PropertiesService.getScriptProperties().getProperty('NTFY_KEY'); return !!s && String(k || '') === s; }
function livePage_(k) {
  return HtmlService.createHtmlOutput(liveOk_(k) ? LIVE_HTML_.replace('__LK__', function () { return String(k); }).replace('__LU__', function () { return String(webAppUrl_() || '').split('?')[0]; }) : '<meta charset="utf-8"><p style="font:20px sans-serif;padding:30px">這個網址不能用了。請從訂貨網左下角的「📡 即時狀態」打開。</p>')
    .setTitle('📡 即時狀態').addMetaTag('viewport', 'width=device-width, initial-scale=1').addMetaTag('mobile-web-app-capable', 'yes').addMetaTag('apple-mobile-web-app-capable', 'yes');
}
/** 即時狀態頁：每 15 秒拿一次（用鑰匙，不用登入）。lite＝回訊息、剛打開時用：程式狀態要讀整張訂單總表，很慢，暫存沒有就先給 null，下一次再算 */
function getLiveData(k, on, lite) {
  if (!liveOk_(k)) throw new Error('這個網址不能用了');
  const c = CacheService.getScriptCache();
  if (on) c.put('admOn', String(Date.now()), 600);
  const all = chatAll_(), M = {}, who = [];
  all.forEach(function (x) { if (!M[x.who]) { M[x.who] = { n: x.who, wait: 0, ms: 0 }; who.push(M[x.who]); } M[x.who].ms = x.ms; if (x.wait) M[x.who].wait++; });
  c.put('chatOpen', String(who.reduce(function (s, x) { return s + x.wait; }, 0)), 600);
  who.sort(function (a, b) { return (b.wait ? 1 : 0) - (a.wait ? 1 : 0) || b.ms - a.ms; });
  return { at: Utilities.formatDate(new Date(), tz_(), 'HH:mm:ss'), mode: admMode_(), on: admOnline_(on ? Date.now() : c.get('admOn')), people: livePeople_(), stat: lite ? liveStatHit_() : liveStat_(),
    chats: who.slice(0, 30).map(function (x) { x.pos = x.wait ? c.get('chatpos:' + x.n) || '' : ''; x.msgs = chatOf_(x.n, all).slice(-30); return x; }) };
}
/** 📺 電視輪播第二頁「即時狀態」四格：只看不回，所以不算管理者在線上 */
function getLiveBoard(k) {
  if (!liveOk_(k) && !screenCan_(k, 'live')) throw new Error('這個網址不能用了');
  const M = {}, L = [], now = Date.now(); let wait = 0;
  chatAll_().forEach(function (x) {
    const o = M[x.who] = M[x.who] || {}; if (!o.n) { o.n = x.who; L.push(o); }
    if (x.wait) { wait++; if (!o.wait) o.first = x.ms; o.wait = (o.wait || 0) + 1; }
    if (x.me) { o.id = x.id; o.text = x.text || (x.ph ? '（傳了一張照片）' : ''); o.ref = x.ref ? [x.ref.when, x.ref.proj, x.ref.item].filter(Boolean).join('　') : ''; }
    o.ms = x.ms;
  });
  L.sort(function (a, b) { return (b.wait ? 1 : 0) - (a.wait ? 1 : 0) || (a.wait ? a.first - b.first : b.ms - a.ms); });
  return { people: livePeople_().slice(0, 20), stat: liveStat_(), wait: wait, chats: L.filter(function (o) { return o.id; }).slice(0, 8).map(function (o) {
    const mi = o.wait ? Math.max(0, Math.round((now - o.first) / 60000)) : 0;
    return { n: o.n, id: o.id, text: String(o.text).slice(0, 80), ref: o.ref, wait: o.wait || 0, ago: mi < 1 ? '剛剛傳的' : '等了 ' + (mi < 60 ? mi + ' 分鐘' : mi < 1440 ? Math.floor(mi / 60) + ' 小時' : Math.floor(mi / 1440) + ' 天') };
  }) };
}
function liveReply(k, teacher, text) {
  if (!liveOk_(k)) throw new Error('這個網址不能用了');
  teacher = clean_(teacher, 30); text = chatText_(text);
  if (!teacher || !text) throw new Error('請打回覆的內容。');
  chatAdd_(text, teacher, todoOwners_()[0] || '管理者');
  try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {}
  return getLiveData(k, true, true);
}
function liveMode(k, m) {
  if (!liveOk_(k)) throw new Error('這個網址不能用了');
  PropertiesService.getScriptProperties().setProperty('ADM_CHAT', JSON.stringify({ m: m === 'on' || m === 'off' ? m : 'auto', d: dateStr_(today_()) }));
  return getLiveData(k, true, true);
}
/** 聊聊「✏️ 改這張」：用訂單編號找上課日期，訂單彙整才知道要讀哪一天 */
function adminGetOrderDate(token, no) {
  auth_(token, true);
  no = String(no || '').trim();
  const r = readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.find(function (x) { return String(x['訂單編號']).trim() === no; });
  const d = r && toDate_(r['使用日期']);
  return d ? dateStr_(d) : '';
}
/** 聊聊裡按「看整張料單」 */
function getLiveOrder(k, no) {
  if (!liveOk_(k)) throw new Error('這個網址不能用了');
  no = String(no || '').trim();
  const o = groupOrders_(readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.filter(function (r) { return String(r['訂單編號']).trim() === no; }), null)[0];
  if (!o) return null;
  return { status: o.status, groups: o.groups, room: o.room, items: o.items.filter(function (x) { return x.status !== '已取消' || o.status === '已取消'; }).map(function (x) { return [x.name, x.qty + x.unit, x.vendor, x.note]; }) };
}
/** LINE 打「現在」 */
function liveLine_(qr) {
  const P = livePeople_().filter(function (x) { return x.lv !== 'o'; }), s = liveStat_(), n = chatOpen_(), u = liveUrl_(), ic = { r: '🔴', y: '🟡', g: '🟢' };
  const rows = [fxT_('👩‍🍳 ' + (P.length ? P.length + ' 位在線上' : '現在沒有老師在線上'), { weight: 'bold' })].concat(P.slice(0, 12).map(function (x) { return fxT_(ic[x.lv] + ' ' + x.n + '：' + x.v + (x.f ? '（送出失敗 ' + x.f + ' 次）' : x.lv === 'y' ? '（' + x.i + ' 分鐘沒動）' : ''), { size: 'sm' }); }));
  rows.push({ type: 'separator' }, fxT_('💬 聊聊：' + (n ? n + ' 則還沒回' : '都回了'), n ? { color: '#b91c1c', weight: 'bold' } : {}),
    fxT_('⚙️ 程式：' + (s.err ? '今天 ' + s.err + ' 筆錯誤' : '正常') + (s.rcv === 'bad' ? '，驗收網打不開' : '')), fxT_('📋 今天送出 ' + s.sent + ' 張，待審核 ' + s.wait + ' 張'), fxT_('🚦 紅燈 ' + s.r.length + '、黃燈 ' + s.y.length));
  const m = fxFlexMsg_('📡 現在：' + P.length + ' 位在線上' + (n ? '，聊聊 ' + n + ' 則還沒回' : ''), [fxB_('📡 現在 ' + Utilities.formatDate(new Date(), tz_(), 'HH:mm'), '', rows, u ? [{ type: 'button', style: 'primary', color: FX_BRAND, height: 'sm', action: { type: 'uri', label: '打開即時狀態', uri: u } }] : [])]);
  m.quickReply = lxQuick_(qr);
  return [m];
}



// ---- LINE「我的訂單」：最近送出的訂單一張一張卡片，列出全部材料（回覆不算則數；網站送出後馬上查得到） ----
function lineSyncInfo_(account) {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('LINE_TOKEN')) return { enabled: false };
  let oa = props.getProperty('LINE_BASIC_ID') || '';
  if (!oa) { try { lineFriendUrl_(); oa = props.getProperty('LINE_BASIC_ID') || ''; } catch (e) {} }
  return { enabled: true, bound: !!lineUserOf_(account), oa: oa };
}
function lineMyOrdersMsgs_(text, userId) {
  const t = String(text || '').trim();
  const todayOnly = /今天|今日/.test(t) && /料單|訂單|材料/.test(t) && t.length <= 12;
  if (!todayOnly && !(/我的訂單|訂單狀態|最近訂單|我的料單/.test(t) && t.length <= 12)) return null;
  const account = lineAccountOf_(userId);
  if (!account) return todayOnly ? [{ type: 'text', text: '還沒綁定帳號，請先登入訂貨網站 →「我的課」→「綁定我的 LINE」。' }] : null;
  const since = addDays_(today_(), -7), td = dateStr_(today_());
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    const d = toDate_(r['使用日期']);
    return (String(r['操作老師']).trim() === account || String(r['代訂對象老師'] || '').trim() === account) && d && (todayOnly ? dateStr_(d) === td : d >= since);
  });
  const hidden = hiddenOrders_();   // 老師自己從「我的訂單」刪掉的不列
  const orders = groupOrders_(rows, account).filter(function (o) { return !hidden[o.orderNo] && (!todayOnly || o.status !== '已取消'); })
    .sort(function (a, b) { return String(b.submitted).localeCompare(String(a.submitted)); });   // 最新送出的排第一張
  const url = lineUrl_('mine');
  if (!orders.length) return [{ type: 'text', text: account + ' 老師，' + (todayOnly ? '今天沒有料單。' : '最近（上課日在 7 天前以後）沒有訂單。') + (url ? '\n' + url : '') }];
  if (todayOnly) { const places = placesFor_(orders.map(function (o) { return o.orderNo; })); orders.forEach(function (o) { o.place = places[o.orderNo] || null; }); }
  const fmtQ = function (q) { return String(Math.round(Number(q) * 100) / 100); };
  const bubbles = orders.slice(0, 10).map(function (o) {
    const live = o.items.filter(function (i) { return i.status !== '已取消'; });
    const food = live.filter(function (i) { return i.id !== TOOL_ID; }), tools = live.filter(function (i) { return i.id === TOOL_ID; });
    const line = function (i) {
      return { type: 'box', layout: 'horizontal', contents: [fxT_(i.name + (i.noOrder ? '（有貨）' : ''), { size: 'sm', flex: 6, color: i.noOrder ? FX_MUTED : '#111111' }),
        fxT_(fmtQ(i.qty) + ' ' + i.unit, { size: 'sm', flex: 3, align: 'end', color: '#111111' })] };
    };
    const rowsOut = [];
    food.slice(0, 35).forEach(function (i) { rowsOut.push(line(i)); });
    if (food.length > 35) rowsOut.push(fxT_('…還有 ' + (food.length - 35) + ' 樣，請到網站看。', { size: 'xs', color: FX_MUTED }));
    if (o.place) rowsOut.unshift(fxT_('📍 冷藏食材放在：' + o.place.place, { size: 'sm', color: FX_OK, weight: 'bold' }));
    if (tools.length) {
      rowsOut.push({ type: 'separator', margin: 'md' });
      rowsOut.push(fxT_('🍳 器具', { size: 'xs', color: FX_MUTED, weight: 'bold' }));
      tools.slice(0, 15).forEach(function (i) { rowsOut.push(line(i)); });
    }
    const st = o.status === '已取消' ? '❌ 已取消' : o.status === '待處理' ? '⏳ 待處理' : '✅ ' + o.status;
    const sub = st + '・' + food.length + ' 樣' + (tools.length ? '＋器具 ' + tools.length : '') + '\n' + o.orderNo + '・送出 ' + String(o.submitted).replace(/^\d{4}\//, '').replace(/(\d{1,2}:\d{2}):\d{2}$/, '$1');
    return fxB_(shortDateTw_(parseDate_(o.useDate)) + ' ' + (o.className || '') + '「' + (o.project || '') + '」', sub, rowsOut,
      url ? [{ type: 'button', style: 'link', height: 'sm', action: { type: 'uri', label: '打開我的訂單', uri: url } }] : null);
  });
  return [{ type: 'text', text: todayOnly ? account + ' 老師今天的料單（' + orders.length + ' 堂' + (orders.length > 1 ? '，左右滑動' : '') + '）：' : account + ' 老師最近送出的訂單（最新的在第一張' + (orders.length > 1 ? '，左右滑動看其他張' : '') + '）：' },
    fxFlexMsg_(account + ' 老師的訂單', bubbles)];
}

/**
 * 老師：今天（或指定日期）上課的料單，打開網站時跳出來看。
 * 自己訂的、別人代訂給自己的都算；取消的、老師自己刪掉的不算。放置登記有開放就附上位置。
 */
function getTodayOrders(token, dateStr) { const r = getTodayOrders0_(token, dateStr); supaSnap_(token, 'T', String(dateStr || ''), r); return r; }
function getTodayOrders0_(token, dateStr) {
  const account = auth_(token);
  const day = parseDate_(dateStr) || today_(), ds = dateStr_(day);
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    if (String(r['操作老師']).trim() !== account && String(r['代訂對象老師'] || '').trim() !== account) return false;
    const d = toDate_(r['使用日期']);
    return d && dateStr_(d) === ds;
  });
  const hidden = hiddenOrders_();
  const order = { '上午': 1, '下午': 2, '晚上': 3 };
  const list = groupOrders_(rows, account).filter(function (o) { return o.status !== '已取消' && !hidden[o.orderNo]; })
    .sort(function (a, b) { return (order[String(a.classTime).slice(0, 2)] || 9) - (order[String(b.classTime).slice(0, 2)] || 9) || String(a.classTime).localeCompare(String(b.classTime)); });
  const places = placesFor_(list.map(function (o) { return o.orderNo; })), ded = deductNotes_(list);
  list.forEach(function (o) { o.place = places[o.orderNo] || null; o.items.forEach(function (i) { i.ded = ded[o.orderNo + '|' + i.name] || ''; }); });
  return { date: ds, orders: list };
}


// ---- 🔑 忘記密碼：綁定 LINE 的老師在官方帳號傳「忘記密碼」，回一個一次性的連結（10 分鐘、用一次），打開就設定新密碼 ----
// LINE 帳號只有老師本人拿得到，所以用它來確認身分；回覆不算則數。沒綁定的請管理者「重設密碼」改回 0000。
const PW_RESET_MINUTES = 10;
function lineForgotPw_(text, userId) {
  const t = String(text || '').replace(/\s/g, '');
  if (!(/忘記密碼|忘了密碼|密碼忘了|密碼忘記|重設密碼|找回密碼/.test(t) && t.length <= 12)) return null;
  const account = lineAccountOf_(userId);
  if (!account) return [{ type: 'text', text: '這個 LINE 還沒綁定訂貨系統的帳號，沒辦法用 LINE 重設密碼。\n請找管理者在「系統設定 → 👤 老師帳號」按「重設密碼」（改回 0000），登入後再自己改。' }];
  const r = readTable_(SHEET.accounts, ['帳號', '啟用']).rows.find(function (x) { return String(x['帳號']).trim() === account; });
  if (!r || !isTrue_(r['啟用'])) return [{ type: 'text', text: '「' + account + '」這個帳號已經停用，請找管理者。' }];
  const code = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  CacheService.getScriptCache().put('pwreset:' + code, account, PW_RESET_MINUTES * 60);
  const u = lineUrl_('');
  if (!u) return [{ type: 'text', text: '訂貨網站還沒部署，請找管理者。' }];
  try { logLogin_(account, 'LINE 忘記密碼：已傳重設連結'); } catch (e) {}
  return [fxFlexMsg_('重設訂貨系統密碼', [fxB_('🔑 重設密碼', account + '（訂貨系統）', [
    fxT_('按下面的按鈕，會打開訂貨網站，直接請你設定新密碼（不用舊密碼）。', { size: 'sm' }),
    fxT_('⏱ ' + PW_RESET_MINUTES + ' 分鐘內有效、只能用一次。不是你本人要求的話，不用理它，原本的密碼不會變。', { size: 'xs', color: FX_MUTED })
  ], [{ type: 'button', style: 'primary', color: FX_BRAND, action: { type: 'uri', label: '設定新密碼', uri: u + '&rp=' + code } }])])];
}
/** 打開忘記密碼的連結：登入，但只能先設定新密碼 */
function loginByResetLink(code) {
  code = String(code || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 64);
  const cache = CacheService.getScriptCache(), account = code ? cache.get('pwreset:' + code) : null;
  if (!account) throw new Error('這個重設密碼連結已經過期或用過了。請在 LINE 再傳一次「忘記密碼」。');
  cache.remove('pwreset:' + code);
  const r = readTable_(SHEET.accounts, ['帳號', '啟用']).rows.find(function (x) { return String(x['帳號']).trim() === account; });
  if (!r || !isTrue_(r['啟用'])) throw new Error('這個帳號已經停用，請找管理者。');
  const token = Utilities.getUuid();
  cache.put('session:' + token, account, SESSION_HOURS * 3600);
  cache.put('mustchange:' + token, '1', SESSION_HOURS * 3600);   // 設定好新密碼之前，什麼都不能做
  cache.put('pwresettok:' + token, '1', 30 * 60);
  try { logLogin_(account, '成功（LINE 忘記密碼連結）'); } catch (e) {}
  return { token: token, account: account, mustChange: true, reset: true };
}


// ---- LINE「今天的課」：老師今天每一堂課（課表＋自訂＋國技）一張卡片，附上那堂的料單材料、放哪裡；沒訂、不用訂也寫出來（回覆不算則數） ----
function lineTodayLessonsMsgs_(text, userId) {
  const t = String(text || '').replace(/\s/g, '');
  const tmr = /明天的?課|明日課|明天上什麼|明天有什麼課/.test(t) && t.length <= 10;   // 明天的課：一樣列課＋料單，前一天先備料
  if (!tmr && !(/今天的?課|今日課|今天上什麼|今天有什麼課/.test(t) && t.length <= 10)) return null;
  const account = lineAccountOf_(userId);
  if (!account) return [{ type: 'text', text: '還沒綁定帳號，請先登入訂貨網站 →「我的課」→「綁定我的 LINE」，再把綁定碼傳給我。' }];
  const day = tmr ? addDays_(today_(), 1) : today_(), ds = dateStr_(day), url = lineUrl_('lessons'), dw = tmr ? '明天' : '今天';
  const wd = day.getDay();
  const lessons = (wd === 0 || wd === 6) ? [] : lessonsWithStatus_(day, day, account);
  // 今天的訂單（含別人代訂給我的）
  const rows = readTable_(SHEET.orders, ['訂單編號', '操作老師']).rows.filter(function (r) {
    if (String(r['操作老師']).trim() !== account && String(r['代訂對象老師'] || '').trim() !== account) return false;
    const d = toDate_(r['使用日期']); return d && dateStr_(d) === ds;
  });
  const hidden = hiddenOrders_();
  const orders = groupOrders_(rows, account).filter(function (o) { return o.status !== '已取消' && !hidden[o.orderNo]; });
  const places = placesFor_(orders.map(function (o) { return o.orderNo; }));
  const byNo = {}; orders.forEach(function (o) { o.place = places[o.orderNo] || null; byNo[o.orderNo] = o; });
  const used = {};
  const fmtQ = function (q) { return String(Math.round(Number(q) * 100) / 100); };
  const itemRows = function (o) {
    const live = o.items.filter(function (i) { return i.status !== '已取消'; });
    const food = live.filter(function (i) { return i.id !== TOOL_ID; }), tools = live.filter(function (i) { return i.id === TOOL_ID; });
    const dd = deductNotes_([o]);
    const line = function (i) { const dn = dd[o.orderNo + '|' + i.name]; return { type: 'box', layout: 'horizontal', contents: [fxT_(i.name + (i.noOrder ? '（有貨）' : dn ? '（' + dn + '）' : ''), { size: 'sm', flex: 6, color: i.noOrder ? FX_MUTED : '#111111' }), fxT_(fmtQ(i.qty) + ' ' + i.unit, { size: 'sm', flex: 3, align: 'end', color: '#111111' })] }; };
    const out = [fxT_('📄 「' + (o.project || '') + '」' + o.status, { size: 'sm', weight: 'bold', color: FX_BRAND })];
    if (o.place) out.push(fxT_('📍 冷藏食材放在：' + o.place.place, { size: 'sm', color: FX_OK, weight: 'bold' }));
    food.slice(0, 30).forEach(function (i) { out.push(line(i)); });
    if (food.length > 30) out.push(fxT_('…還有 ' + (food.length - 30) + ' 樣，請到網站看。', { size: 'xs', color: FX_MUTED }));
    if (tools.length) { out.push(fxT_('🍳 器具', { size: 'xs', color: FX_MUTED, weight: 'bold' })); tools.slice(0, 12).forEach(function (i) { out.push(line(i)); }); }
    return out;
  };
  const SO = { '上午': 1, '下午': 2, '晚上': 3 };
  const bubbles = lessons.slice().sort(function (a, b) { return (SO[a.session] || 9) - (SO[b.session] || 9); }).map(function (x) {
    let body = [];
    if (x.status === 'holiday') body.push(fxT_('📅 放假' + (x.holiday ? '：' + x.holiday : ''), { color: FX_MUTED }));
    else if (x.status === 'skipped') body.push(fxT_('✔ 不用訂貨' + (x.skipNote ? '（' + x.skipNote + '）' : ''), { color: FX_MUTED }));
    else if (x.status === 'todo') body.push(fxT_('⚠ 這堂課沒有訂貨', { color: FX_BAD, weight: 'bold' }));
    (x.orders || []).forEach(function (oo) { const o = byNo[oo.orderNo]; if (!o) return; used[o.orderNo] = true; if (body.length) body.push({ type: 'separator', margin: 'md' }); body = body.concat(itemRows(o)); });
    if (x.status === 'ordered' && !(x.orders || []).length) body.push(fxT_('✔ 已標記叫料', { color: FX_MUTED }));
    return fxB_(x.session + '　' + (x.course || ''), [x.className, x.room].filter(Boolean).join('・'), body);
  });
  // 今天的訂單對不到課表的（代課、補課）也列出來
  orders.filter(function (o) { return !used[o.orderNo]; }).forEach(function (o) {
    bubbles.push(fxB_((o.classTime || '') + '　' + (o.className || ''), '另外訂的料單', itemRows(o)));
  });
  if (!bubbles.length) return [{ type: 'text', text: account + ' 老師，' + dw + '（' + shortDateTw_(day) + '）沒有課。' }];
  const foot = url ? [{ type: 'button', style: 'link', height: 'sm', action: { type: 'uri', label: '打開我的課', uri: url } }] : null;
  if (foot) bubbles.forEach(function (b) { b.footer = { type: 'box', layout: 'horizontal', paddingAll: '8px', contents: foot }; });
  return [{ type: 'text', text: account + ' 老師，' + dw + ' ' + shortDateTw_(day) + ' 有 ' + bubbles.length + ' 堂' + (bubbles.length > 1 ? '（左右滑動）' : '') + '：' }, fxFlexMsg_(account + ' 老師' + dw + '的課', bubbles)];
}
/** 老師：下週的課（週一～五每堂課、訂好了沒） */
function lineNextWeekMsgs_(text, userId) {
  const t = String(text || '').replace(/\s/g, '');
  if (!(/^下(週|周|星期)的?課(表)?$/.test(t))) return null;
  const account = lineAccountOf_(userId);
  if (!account) return [{ type: 'text', text: '還沒綁定帳號，請先登入訂貨網站 →「我的課」→「綁定我的 LINE」，再把綁定碼傳給我。' }];
  const d0 = today_(), mon = addDays_(d0, ((8 - d0.getDay()) % 7) || 7), fri = addDays_(mon, 4), url = lineUrl_('lessons');
  const SO = { '上午': 1, '下午': 2, '晚上': 3 };
  const list = lessonsWithStatus_(mon, fri, account).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (SO[a.session] || 9) - (SO[b.session] || 9); });
  const range = shortDateTw_(mon) + '～' + shortDateTw_(fri);
  if (!list.length) return [{ type: 'text', text: account + ' 老師，下週（' + range + '）沒有課。' }];
  const ST = { ordered: '✅ 已訂', manual: '✅ 已訂', skipped: '➖ 不用訂', holiday: '📅 放假', todo: '⚠ 還沒訂' };
  const todo = list.filter(function (x) { return x.status === 'todo'; }).length;
  const rows = list.map(function (x) {
    return { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
      fxT_(shortDateTw_(parseDate_(x.date)) + x.session, { size: 'sm', flex: 5, color: '#111111' }),
      fxT_([x.course, x.className].filter(Boolean).join(' '), { size: 'sm', flex: 6, color: '#111111' }),
      fxT_(ST[x.status] || x.status, { size: 'sm', flex: 4, align: 'end', color: x.status === 'todo' ? FX_BAD : x.status === 'ordered' || x.status === 'manual' ? FX_OK : FX_MUTED, weight: x.status === 'todo' ? 'bold' : 'regular' })] };
  });
  const b = fxB_('🗓 下週的課', range + '　共 ' + list.length + ' 堂' + (todo ? '，' + todo + ' 堂還沒訂' : '，都處理好了'), rows.slice(0, 40),
    url ? [{ type: 'button', style: todo ? 'primary' : 'link', color: todo ? FX_BRAND : undefined, height: 'sm', action: { type: 'uri', label: todo ? '去訂貨' : '打開我的課', uri: url } }] : null);
  return [fxFlexMsg_(account + ' 老師下週的課', [b])];
}


/**
 * 扣貨扣掉的品項：照「叫貨紀錄」（② 訂貨單填的實際叫貨），每一班每一樣比老師訂的少就標出來。
 * 回傳 { '訂單編號|食材名稱': '扣貨已扣掉' | '扣貨扣掉 2 斤，只叫 1 斤' }
 */
function deductNotes_(orders) {
  const out = {}, want = {};
  (orders || []).forEach(function (o) { want[o.orderNo] = true; });
  const sh = ss_().getSheetByName(SHEET.purchase);
  if (!sh || sh.getLastRow() < 2 || !Object.keys(want).length) return out;
  const sum = {};
  purWithHist_(readTable_(SHEET.purchase, ['訂單編號', '食材名稱', '叫貨量']).rows, ordersPurSince_(orders)).forEach(function (r) {
    const no = String(r['訂單編號'] || '').trim();
    if (!want[no] || String(r['類型'] || '訂單').trim() !== '訂單') return;
    const k = no + '|' + String(r['食材名稱'] || '').trim();   // 單位不比（乾貨的需求會換成克）
    const x = sum[k] = sum[k] || { need: 0, qty: 0, unit: String(r['叫貨單位'] || '').trim(), nu: String(r['需求單位'] || '').trim(), mixed: false };
    x.need += Number(r['需求量']) || 0; x.qty += Number(r['叫貨量']) || 0;
    if (String(r['叫貨單位'] || '').trim() !== x.unit || String(r['需求單位'] || '').trim() !== x.nu) x.mixed = true;
  });
  const f = function (n) { return String(Math.round(n * 100) / 100); };
  Object.keys(sum).forEach(function (k) {
    const x = sum[k];
    if (!(x.need > 0)) return;
    if (x.qty <= 0) out[k] = '扣貨已扣掉';
    else if (!x.mixed && x.unit === x.nu && x.qty < x.need) out[k] = '扣貨扣掉 ' + f(x.need - x.qty) + ' ' + x.nu + '，只叫 ' + f(x.qty) + ' ' + x.unit;
  });
  return out;
}


/** 老師料單：扣貨單扣掉（全部或一部分）的品項，item.ded = true，畫面在品名旁標「（已扣貨）」 */
function attachDeducted_(list) {
  const ded = deductNotes_(list);
  if (!Object.keys(ded).length) return;
  (list || []).forEach(function (o) {
    (o.items || []).forEach(function (it) { if (ded[o.orderNo + '|' + String(it.name || '').trim()]) it.ded = true; });
  });
}

/**
 * 廠商少送／沒送／缺貨：驗收網記在「驗收扣除」分頁。這裡照「叫貨紀錄」找到每張訂單每項食材的送貨日期、廠商，
 * 對到的品項標 it.cut（扣除比例 0～1，空白＝比例算不出來）、it.cutSt（少送／沒送／缺貨）。畫面標示、成本照實到的量算。
 * A／B／D 照班級點貨，要班級一樣才算；其他廠商是點品項總量，整段期間同一樣食材都照同比例扣。補送不加回。
 */
function attachShort_(list) {
  if (!list || !list.length || !ss_().getSheetByName('驗收扣除')) return;
  const cuts = readTable_('驗收扣除', ['驗收編號']).rows.filter(function (r) { return String(r['食材名稱'] || '').trim(); });
  if (!cuts.length) return;
  const fd = function (v) { const d = toDate_(v); return d ? dateStr_(d) : ''; };
  const want = {}; list.forEach(function (o) { want[o.orderNo] = true; });
  const pur = {};
  purWithHist_(readTable_(SHEET.purchase, ['訂單編號', '食材名稱']).rows, ordersPurSince_(list)).forEach(function (r) {
    const no = String(r['訂單編號'] || '').trim();
    if (!want[no] || String(r['類型'] || '訂單').trim() !== '訂單') return;
    pur[no + '|' + String(r['食材名稱'] || '').trim()] = { date: fd(r['送貨日期']), vendor: String(r['廠商'] || '').trim() };
  });
  list.forEach(function (o) {
    (o.items || []).forEach(function (it) {
      const p = pur[o.orderNo + '|' + String(it.name || '').trim()];
      if (!p || !p.date) return;
      const code = p.vendor.charAt(0), perClass = /^[ABD]/.test(code);
      for (let i = 0; i < cuts.length; i++) {
        const c = cuts[i];
        if (String(c['食材名稱']).trim() !== String(it.name).trim() || String(c['廠商'] || '').trim().charAt(0) !== code) continue;
        if (p.date < fd(c['送貨日期（起）']) || p.date > (fd(c['送貨日期（迄）']) || fd(c['送貨日期（起）']))) continue;
        if (perClass && String(c['班級'] || '').trim() !== String(o.className || '').trim()) continue;
        const ratio = c['扣除比例'] === '' ? null : Number(c['扣除比例']);
        it.cutSt = String(c['狀態'] || '少送').trim();
        it.cut = ratio !== null && isFinite(ratio) ? ratio : null;
        return;
      }
    });
  });
}

// ---- ⚡ 少讀試算表：很少改的分頁（課表、單位換算…）讀過就放在 Google 暫存 5 分鐘，下一次直接拿（快 0.2～1 秒／分頁） ----
// 系統自己寫這些分頁時馬上丟掉暫存（bootDirty_）；這次執行有拿鎖（要存東西）就一律直接讀試算表，免得照舊的列號寫錯列。
// 直接在試算表手動改的，最慢 5 分鐘後生效；急的話系統設定按「🔄 重新讀取試算表」。
const TBL_CACHE_SHEETS_ = ['課表', '停課換教室', '老師課表', '國技排班', '放假日', '不用訂貨', '單位換算', '成本對應', '科別替換', '班級人數', '廠商設定', '廠商聯絡', '單位', '範本', '丙級題庫', '修改紀錄', '老師刪除', '放置位置'];
const TBL_CACHE_SEC_ = 300, TBL_CHUNK_ = 90000;
var TBL_NO_CACHE_ = false;
function scriptLock_() { TBL_NO_CACHE_ = true; return LockService.getScriptLock(); }
function tblCacheOk_(name) { return !TBL_NO_CACHE_ && TBL_CACHE_SHEETS_.indexOf(String(name)) >= 0; }
function tblCacheGet_(name) {
  if (!tblCacheOk_(name)) return null;
  try {
    const c = CacheService.getScriptCache(), n = Number(c.get('tbl:' + name + ':n'));
    if (!(n > 0)) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push('tbl:' + name + ':' + i);
    const got = c.getAll(keys); let s = '';
    for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return null; s += got[keys[i]]; }
    return JSON.parse(s, function (k, v) { return v && typeof v === 'object' && v.__d !== undefined && Object.keys(v).length === 1 ? new Date(v.__d) : v; });
  } catch (e) { return null; }
}
function tblCachePut_(name, values) {
  if (!tblCacheOk_(name)) return;
  try {
    const s = JSON.stringify(values, function (k, v) { const raw = this[k]; return raw instanceof Date ? { __d: raw.getTime() } : v; });
    if (s.length > TBL_CHUNK_ * 40) return;   // 太大就不放
    const parts = {}; let n = 0;
    for (let i = 0; i < s.length; i += TBL_CHUNK_) parts['tbl:' + name + ':' + (n++)] = s.slice(i, i + TBL_CHUNK_);
    const c = CacheService.getScriptCache();
    c.putAll(parts, TBL_CACHE_SEC_);
    c.put('tbl:' + name + ':n', String(n), TBL_CACHE_SEC_);
  } catch (e) {}
}
function tblCacheDrop_(name) {
  if (TBL_CACHE_SHEETS_.indexOf(String(name)) < 0) return;
  try { CacheService.getScriptCache().remove('tbl:' + name + ':n'); } catch (e) {}
}
/** 管理者：直接在試算表改了課表、單位換算…，按這個讓網站馬上讀新的 */
function adminClearSheetCache(token) {
  auth_(token, true);
  const c = CacheService.getScriptCache();
  // 連食材總表、自備食材、管理者名單、教學影片清單一起清（登入狀態不動，不會把大家登出）
  c.removeAll(TBL_CACHE_SHEETS_.map(function (n) { return 'tbl:' + n + ':n'; }).concat([BOOT_CACHE_KEY, 'unitHist:v1', 'items:n', 'selfIds', 'extraAdmins', 'helpVideos']));
  // 訂單、叫貨紀錄…平常從 Supabase 那份讀，直接在試算表改的它不知道：標成「剛改過」，馬上改讀試算表、等下一次同步
  BOOT_SHEETS.concat(['訂單總表', '叫貨紀錄', '列印紀錄', '訂單異常', '課表', '老師課表', '不用訂貨']).forEach(function (n, i, all) { if (all.indexOf(n) === i) mirrorDirty_(n); });
  dataBump_();
  return TBL_CACHE_SHEETS_.length;
}


// ---- 管理者 LINE：❗ 還沒叫料的老師、📊 下週訂貨進度（「下週」＝老師現在正在訂的那一週；回覆不算則數） ----
function adminOrderWeek_(later) {
  const first = earliestClassDate_(new Date());
  const mon = addDays_(first, -((first.getDay() + 6) % 7) + (later ? 7 : 0));
  return { mon: mon, fri: addDays_(mon, 4), from: later ? addDays_(first, -((first.getDay() + 6) % 7) + 7) : first };
}
function lineTodoTeachersMsgs_(later) {
  const w = adminOrderWeek_(later);
  const ls = lessonsWithStatus_(w.from, w.fri, null).filter(function (x) { return x.status === 'todo'; });
  const title = (later ? '下下週' : '下週') + ' ' + shortDateTw_(w.from) + '～' + shortDateTw_(w.fri);
  const dl = currentDeadline_(new Date()), dlText = '截止：' + shortDateTw_(dl > new Date() ? dl : addDays_(dl, 7)) + ' ' + lockTime_();
  const qr = { items: [['📋 文字版（貼群組）', '還沒叫料文字' + (later ? ' 下下週' : '')], ['📋 只列名字', '還沒叫料文字' + (later ? ' 下下週' : '') + ' 簡短'], ['📋 本週（已過截止）', '還沒叫料文字 本週'], ['下下週', '還沒叫料 下下週'], ['下週', '還沒叫料'], ['📊 訂貨進度', '訂貨進度']].map(function (a) { return { type: 'action', action: { type: 'message', label: a[0], text: a[1] } }; }) };
  if (!ls.length) return [Object.assign({ type: 'text', text: '👍 ' + title + ' 的課都叫料了（或標了不用訂貨）。\n' + dlText }, { quickReply: qr })];
  const by = {};
  ls.forEach(function (x) { (by[x.teacher] = by[x.teacher] || []).push(x); });
  const SO = { '上午': 1, '下午': 2, '晚上': 3 };
  const names = Object.keys(by).sort(function (a, b) { return by[b].length - by[a].length || a.localeCompare(b, 'zh-Hant'); });
  const rows = [];
  names.forEach(function (n, i) {
    if (i) rows.push({ type: 'separator' });
    rows.push(fxT_(n + '（' + by[n].length + ' 堂）', { size: 'sm', weight: 'bold', color: FX_BAD }));
    by[n].sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (SO[a.session] || 9) - (SO[b.session] || 9); }).slice(0, 8).forEach(function (x) {
      rows.push(fxT_('・' + shortDateTw_(parseDate_(x.date)) + x.session + ' ' + (x.course || '') + (x.className ? ' ' + x.className : ''), { size: 'xs', color: '#333333' }));
    });
    if (by[n].length > 8) rows.push(fxT_('…還有 ' + (by[n].length - 8) + ' 堂', { size: 'xs', color: FX_MUTED }));
  });
  if (rows.length > 70) { rows.length = 70; rows.push(fxT_('…太多了，其他請到網站「總課表」看。', { size: 'xs', color: FX_MUTED })); }
  return [Object.assign(fxFlexMsg_('還沒叫料：' + names.length + ' 位老師、' + ls.length + ' 堂', [fxB_('❗ 還沒叫料的老師', title + '・' + names.length + ' 位、' + ls.length + ' 堂\n' + dlText, rows)]), { quickReply: qr })];
}
/** 📋 還沒叫料的名單（純文字，貼到 LINE 群組用）。later＝下下週；brief＝只列老師、不列每一堂 */
function todoTeachersText_(later, brief) {
  // later：0／false＝下週（現在正在訂的那週）、true＝下下週、'this'＝本週（今天起到「下週」前一天，已經過了訂貨截止）
  const isThis = later === 'this', w0 = adminOrderWeek_(false);
  const w = isThis ? { from: today_(), fri: addDays_(w0.from, -3) } : adminOrderWeek_(!!later);   // 到「下週」前的星期五
  const ls = w.fri < w.from ? [] : lessonsWithStatus_(w.from, w.fri, null).filter(function (x) { return x.status === 'todo'; });
  const dl = currentDeadline_(new Date()), dd = addDays_(dl > new Date() ? dl : addDays_(dl, 7), later === true ? 7 : 0);
  const head = '📣 ' + (isThis ? (dateStr_(addDays_(w0.from, -7)) > dateStr_(today_()) ? '本週＋下週（已過截止）' : '本週') : later ? '下下週' : '下週') + '（' + shortDateTw_(w.from) + '～' + shortDateTw_(w.fri) + '）料單提醒\n' +
    (isThis ? '⚠ 已經過了訂貨截止，還沒叫的請盡快送出，並跟管理者說一聲，才來得及跟廠商補叫' : '⏰ 截止：' + shortDateTw_(dd) + ' ' + lockTime_());
  if (!ls.length) return { text: head + '\n\n👍 大家的課都叫好料了，謝謝各位老師！', n: 0, lessons: 0 };
  const by = {}, SO = { '上午': 1, '下午': 2, '晚上': 3 };
  ls.forEach(function (x) { (by[x.teacher] = by[x.teacher] || []).push(x); });
  const names = Object.keys(by).sort(function (a, b) { return a.localeCompare(b, 'zh-Hant'); });
  const lines = names.map(function (n) {
    if (brief) return '・' + n + '老師（' + by[n].length + ' 堂）';
    const ps = by[n].sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (SO[a.session] || 9) - (SO[b.session] || 9); })
      .map(function (x) { return shortDateTw_(parseDate_(x.date)) + x.session + ' ' + (x.course || '') + (x.className ? ' ' + x.className : ''); });
    return '・' + n + '老師：\n　' + ps.join('\n　');
  });
  return { n: names.length, lessons: ls.length, text: head + '\n\n還沒叫料的課（' + names.length + ' 位老師、' + ls.length + ' 堂）：\n' + lines.join('\n') +
    '\n\n請到訂貨網送出料單 🙏\n這週不用上課、不用叫料的，請在「我的課」按「不用訂貨」。\n已經送出的老師請忽略，謝謝大家！' };
}
/** 管理者網頁：還沒叫料名單文字 */
function adminTodoText(token, later, brief) { auth_(token, true); return todoTeachersText_(later === 'this' ? 'this' : !!later, !!brief); }
function lineWeekProgressMsgs_(later) {
  const w = adminOrderWeek_(later);
  const ls = lessonsWithStatus_(w.from, w.fri, null);
  const cnt = { ordered: 0, skipped: 0, todo: 0, holiday: 0 };
  ls.forEach(function (x) { cnt[x.status] = (cnt[x.status] || 0) + 1; });
  const need = ls.length - cnt.holiday, done = cnt.ordered + cnt.skipped, pct = need ? Math.round(done / need * 100) : 100;
  // 那週的訂單：待處理（還沒審核）幾張
  const orders = ordersBetween_(w.mon, w.fri).filter(function (o) { return o.status !== '已取消'; });
  const waiting = orders.filter(function (o) { return o.status === '待處理'; }).length;
  let pend = 0;
  try { readTable_(SHEET.pending, ['食材名稱']).rows.forEach(function (r) { const st = String(r['審核狀態'] || '').trim(); if (!st || st === '待審核') pend++; }); } catch (e) {}
  // 叫貨：哪幾家確定了、哪幾家還是草稿
  const vs = {};
  try {
    const sh = ss_().getSheetByName(SHEET.purchase);
    if (sh && sh.getLastRow() > 1) purWithHist_(readTable_(SHEET.purchase, ['送貨日期', '廠商']).rows, dateStr_(addDays_(w.mon, -4))).forEach(function (r) {
      const d = toDate_(r['送貨日期']); if (!d || d < addDays_(w.mon, -4) || d > w.fri) return;
      const v = String(r['廠商'] || '').trim(); if (!v) return;
      if (String(r['狀態'] || '').trim() === '草稿') vs[v] = vs[v] || '草稿'; else vs[v] = '確定';
    });
  } catch (e) {}
  const conf = Object.keys(vs).filter(function (v) { return vs[v] === '確定'; }), draft = Object.keys(vs).filter(function (v) { return vs[v] === '草稿'; });
  const dl = currentDeadline_(new Date()), dlDate = dl > new Date() ? dl : addDays_(dl, 7);
  const bar = function (p) { const n = Math.round(p / 10); return '▓'.repeat(n) + '░'.repeat(10 - n); };
  const line = function (a, b, color) { return { type: 'box', layout: 'horizontal', contents: [fxT_(a, { size: 'sm', flex: 6 }), fxT_(b, { size: 'sm', flex: 4, align: 'end', weight: 'bold', color: color || '#111111' })] }; };
  const rows = [
    fxT_(bar(pct) + '  ' + pct + '%', { size: 'md', weight: 'bold', color: pct >= 100 ? FX_OK : FX_BRAND }),
    line('要上課', need + ' 堂'),
    line('✅ 已叫料', cnt.ordered + ' 堂', FX_OK),
    line('➖ 不用訂貨', cnt.skipped + ' 堂', FX_MUTED),
    line('❗ 還沒叫料', cnt.todo + ' 堂', cnt.todo ? FX_BAD : FX_OK),
  ].concat(cnt.holiday ? [line('📅 放假', cnt.holiday + ' 堂', FX_MUTED)] : []).concat([
    { type: 'separator' },
    line('⏳ 待處理訂單（還沒審核）', waiting + ' 張', waiting ? '#b54708' : FX_OK),
    line('🆕 待審核食材', pend + ' 樣', pend ? '#b54708' : FX_OK),
    { type: 'separator' },
    fxT_('🚚 叫貨：' + (conf.length ? '已確定 ' + conf.join('、') : '還沒確定任何一家') + (draft.length ? '\n📝 草稿：' + draft.join('、') : ''), { size: 'xs', color: '#333333' }),
    fxT_('截止：' + shortDateTw_(dlDate) + ' ' + lockTime_(), { size: 'xs', color: FX_MUTED }),
  ]);
  const qr = { items: [['❗ 還沒叫料', later ? '還沒叫料 下下週' : '還沒叫料'], [later ? '下週' : '下下週', later ? '訂貨進度' : '訂貨進度 下下週']].map(function (a) { return { type: 'action', action: { type: 'message', label: a[0], text: a[1] } }; }) };
  return [Object.assign(fxFlexMsg_('訂貨進度 ' + pct + '%', [fxB_('📊 ' + (later ? '下下週' : '下週') + '訂貨進度', shortDateTw_(w.from) + '～' + shortDateTw_(w.fri), rows)]), { quickReply: qr })];
}


/** Apps Script 每個專案最多 200 個版本：滿了就告訴管理者怎麼刪舊版本（Google 沒有開放用程式刪） */
function versionLimitError_(e, which) {
  const m = String(e && e.message || e);
  if (!/200 versions|limit of \d+ versions|maximum number of versions|版本/i.test(m)) return e;
  return new Error('「' + which + '」的 Apps Script 版本已經滿 200 個（Google 的上限），這次沒有更新，網站維持原本的版本。\n' +
    '請用電腦刪掉舊版本：打開 script.google.com →「' + which + '」專案 → 左邊時鐘圖示「專案記錄」→ 右上「大量刪除版本」→ 勾選舊的版本（留最新的 10 個就好；正在使用的版本不能刪）→ 刪除，再回來按一次更新。');
}

// =====================================================================
// 🏫 即時教室看板（?board=1，不用登入）：現在每間專業教室在上什麼課、哪幾間空著
// 教室：課表寫的；同一位老師、同一個星期幾＋時段，過去訂單大部分（6 成以上、至少 2 張）填另一間 → 用訂單的
// 教室寫成班級的（212教室、308教室、只寫「教室」）不列
// =====================================================================
// 每一節的上下課時間（夜間部「晚上」整段算）
const BOARD_PERIODS = { 1: ['08:10', '09:00'], 2: ['09:10', '10:00'], 3: ['10:10', '11:00'], 4: ['11:10', '12:00'], 5: ['13:10', '14:00'], 6: ['14:10', '15:00'], 7: ['15:10', '16:00'], 8: ['16:10', '17:00'] };
const BOARD_SESSION_TIME = { '上午': ['08:10', '12:00'], '下午': ['13:10', '16:00'], '晚上': ['18:00', '21:30'] };
const BOARD_ROOM_ORDER = ['中一', '中二', '中三', '廚一', '廚二', '廚三', '烘一', '烘二', '西餐', '調一', '調二', '餐服二', '餐服三', '餐服四', '迦咖啡', '丹日料'];
const BOARD_ROOM_ALIAS = { '中餐一': '中一', '中ㄧ': '中一', '中一教室': '中一', '中餐二': '中二', '中餐三': '中三', '中餐(三)': '中三', '中餐（三）': '中三', '中餐3': '中三', '中餐教室三': '中三', '中餐三教室': '中三',
  '廚藝教室一': '廚一', '廚藝一': '廚一', '廚ㄧ': '廚一', '廚藝教室二': '廚二', '廚藝二': '廚二', '廚藝教室(三)': '廚三', '廚藝教室三': '廚三', '廚藝三': '廚三', '廚藝3': '廚三', '廚3': '廚三',
  '烘焙教室一': '烘一', '烘焙教室(一)': '烘一', '烘焙教室二': '烘二', '烘焙教室(二)': '烘二', '調1': '調一', '調ㄧ': '調一', '飲調1': '調一', '飲一': '調一', '調2': '調二', '調酒教室二': '調二', '西餐教室': '西餐', '日料教室': '丹日料',
  '飲調教室': '調一', '餐4': '餐服四', '餐四': '餐服四', '餐四教室': '餐服四', '中餐四': '餐服四',
  '調一二教室': '調一+調二', '調一二': '調一+調二', '調一、二': '調一+調二', '調一調二': '調一+調二', '調一、調二': '調一+調二', '調12': '調一+調二' };   // 兩間一起用：用「+」連起來，兩間都亮
/** 是不是看板上的專業教室（「調一+調二」這種兩間一起用的，每一間都要是） */
function boardOk_(room) { return !!room && String(room).split('+').every(function (x) { return BOARD_ROOM_ORDER.indexOf(x) >= 0; }); }
function boardRoom_(r) {
  r = String(r || '').trim().replace(/\s/g, '');
  if (BOARD_ROOM_ALIAS[r]) return BOARD_ROOM_ALIAS[r];
  if (!r || /^夜?\d*教室$|^夜?\d+$/.test(r)) return '';   // 寫班級號碼、編號教室的不算
  return boardRoomNorm_(r) || r;
}
/** 各種寫法統一成看板上的名字：中餐一／中餐教室(一)／中1 → 中一，飲調教室二／調酒二 → 調二，廚藝3 → 廚三… */
function boardRoomNorm_(r) {
  const n = String(r).replace(/[()（）\[\]【】「」、,，]/g, '').replace(/專業|教室/g, '')
    .replace(/ㄧ|1|１/g, '一').replace(/2|２/g, '二').replace(/3|３/g, '三').replace(/4|４/g, '四');
  let m;
  if ((m = n.match(/^(?:中餐|中)([一二三])$/))) return '中' + m[1];
  if ((m = n.match(/^餐([二三四])$/))) return '餐服' + m[1];   // 餐二、餐三、餐四＝餐服（不是中餐）
  if (/^(?:中餐|中)四$/.test(n)) return '餐服四';
  if ((m = n.match(/^(?:餐服|餐飲服務|餐旅服務|餐廳服務)([二三四])$/))) return '餐服' + m[1];
  if ((m = n.match(/^(?:廚藝|廚)([一二三])$/))) return '廚' + m[1];
  if ((m = n.match(/^(?:烘焙|烘)([一二])$/))) return '烘' + m[1];
  if (/^(?:飲調|調酒|飲料|調)(?:一二|一調二|一及二|一和二)$/.test(n)) return '調一+調二';
  if ((m = n.match(/^(?:飲調|調酒|飲料|調)([一二])$/))) return '調' + m[1];
  if (/^(?:飲調|調酒|飲料)$/.test(n)) return '調一';
  if (/^西餐$/.test(n)) return '西餐';
  if (/^(?:丹)?日料$|^日本料理$/.test(n)) return '丹日料';
  if (/^(?:迦)?咖啡$/.test(n)) return '迦咖啡';
  return '';
}

/** 過去訂單：老師｜星期｜時段 → 大部分填哪間教室（快取 6 小時） */
function boardRoomGuess_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('boardRoomGuess3');
  if (hit) return JSON.parse(hit);
  const cnt = {}, seen = {};
  const sh = ss_().getSheetByName(SHEET.orders);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (r) {
      const no = String(r[0] || '').trim(); if (!no || seen[no]) return; seen[no] = 1;
      const teacher = String(r[5] || r[4] || '').trim(), wd = String(r[3] || '').replace(/星期|週/g, '').trim();
      const ses = SESSIONS.find(function (x) { return String(r[7] || '').indexOf(x) >= 0; }), room = boardOk_(boardRoom_(r[8])) ? boardRoom_(r[8]) : '';
      if (!teacher || ADMIN_ACCOUNTS.indexOf(teacher) >= 0 || !wd || !ses || !room) return;
      const k = teacher + '|' + wd + '|' + ses; (cnt[k] = cnt[k] || {})[room] = (cnt[k][room] || 0) + 1;
    });
  }
  const out = {};
  Object.keys(cnt).forEach(function (k) {
    const c = cnt[k], n = Object.keys(c).reduce(function (a, x) { return a + c[x]; }, 0);
    const top = Object.keys(c).sort(function (a, b) { return c[b] - c[a]; })[0];
    if (n >= 2 && c[top] / n >= 0.6) out[k] = top;
  });
  try { cache.put('boardRoomGuess3', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}

/** 看板資料：這週（週末看下週）每間教室的課（不用登入，只有課程、班級、老師、節次、教室）
 *  教室：有訂單的照訂單填的上課教室；沒有訂單的照課表（過去訂單大部分填另一間的改用那間） */
function getBoardData(view, sid) {
  const sc = view === 'scr' ? screenOf_(sid) : null;
  if (view === 'scr') view = 'rotate';   // 📺 我的螢幕：資料跟輪播一樣，多帶這台要播哪幾頁
  const wk = view === 'week' || view === 'rotate';   // 📅 總課表看板（第二台電視）：多帶下週的課
  const now = new Date(), d = today_(now), wd = d.getDay();
  const mon = addDays_(d, wd === 0 ? 1 : wd === 6 ? 2 : 1 - wd), fri = addDays_(mon, 4);
  const out = { today: dateStr_(d), now: Utilities.formatDate(now, tz_(), 'HH:mm:ss'), dates: [], holidays: {}, rooms: [], lessons: [],
    periods: Object.keys(BOARD_PERIODS).slice(0, 7).map(function (k) { return BOARD_PERIODS[k]; }), night: BOARD_SESSION_TIME['晚上'], pall: BOARD_PERIODS, ver: boardVer_() };
  for (let i = 0; i < 5; i++) out.dates.push(dateStr_(addDays_(mon, i)));
  // 🌙 下一個上課日（放學後、週末看板顯示「明天課表」）：明天起找最近的週一～週五、不放假的那天
  let nd = null;
  for (let k = 1; k <= 14 && !nd; k++) { const x = addDays_(d, k), w = x.getDay(); if (w > 0 && w < 6 && !holidayOf_(dateStr_(x))) nd = x; }
  out.next = nd ? { date: dateStr_(nd), lessons: [] } : null;
  try { out.alert = alertStatus_(false); } catch (e) {}   // 🚦 警示燈（電視版：不帶名字、錯誤內容）
  out.notice = boardNoticeToday_(out.today);   // 📢 跑馬燈：今天要顯示的公告（日期早的在前面）
  if (view === 'rotate') { out.pages = boardPages_(); out.rot = boardRot_(); }
  if (sc) { const sp = screenPub_(sc); out.scr = sp.scr; out.pages = sp.x; }   // 🌐 輪播加別的網頁（課表系統…）
  const ann = boardAnn_(out.today);
  if (view === 'rotate') out.ann = ann;   // 📢 輪播第四頁：老師用手機發的公告（大字）
  else if (ann.length) out.notice = out.notice.concat(ann.map(function (x) { return '📢 ' + x.text; }));   // 沒有輪播的看板：公告接在跑馬燈後面
  if (wk) out.todoOwners = todoOwners_();
  if (wk) out.todo = boardTodo_().filter(function (x) { return !x.done; }).sort(function (a, b) { return (b.urgent ? 1 : 0) - (a.urgent ? 1 : 0) || ((a.due || '9999') < (b.due || '9999') ? -1 : (a.due || '9999') > (b.due || '9999') ? 1 : 0); });   // 📝 輪播第三頁：還沒做完的待（急件排最前面）辦
  let end = nd && nd > fri ? nd : fri;
  if (wk) { end = addDays_(fri, 7); out.nw = { dates: [], lessons: [] }; for (let i = 0; i < 5; i++) out.nw.dates.push(dateStr_(addDays_(mon, 7 + i))); }
  out.closed = boardClosed_(dateStr_(mon), dateStr_(end));   // 🔧 這週有教室維修／停用的日子
  const B = boardLessons_(mon, end), rooms = {};
  out.holidays = B.holidays;
  BOARD_ROOM_ORDER.forEach(function (r) { rooms[r] = 1; });
  B.lessons.forEach(function (x) {
    if (out.next && x.date === out.next.date) out.next.lessons.push({ room: x.room, session: x.session, periods: x.periods, course: x.course, project: x.project, className: x.className, teacher: x.teacher, from: x.from, to: x.to });
    if (out.nw) { const nd2 = out.nw.dates.indexOf(x.date) + 1; if (nd2) { rooms[x.room] = 1; out.nw.lessons.push({ room: x.room, day: nd2, session: x.session, className: x.className, course: x.course, project: x.project, teacher: x.teacher, src: x.src, st: x.st }); } }
    const day = out.dates.indexOf(x.date) + 1;
    if (day < 1) return;
    rooms[x.room] = 1;
    out.lessons.push({ room: x.room, day: day, session: x.session, periods: x.periods, course: x.course, project: x.project, className: x.className, teacher: x.teacher, period: x.period, from: x.from, to: x.to, src: x.src, st: x.st });
  });
  out.rooms = Object.keys(rooms).sort(function (a, b) {
    const ia = BOARD_ROOM_ORDER.indexOf(a), ib = BOARD_ROOM_ORDER.indexOf(b);
    return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || (a < b ? -1 : 1);
  });
  return out;
}

/** 📢 看板跑馬燈公告：管理者在系統設定填，存在專案屬性 BOARD_NOTICE
 *  一則一筆 {text, from, until, pre, rooms, word}
 *  from～until＝這件事的日期（空白＝不限）；pre＝提前幾天開始在跑馬燈預告；
 *  rooms＝受影響的教室（那幾天看板上這些教室顯示 word，例如「維修」「評鑑」，不顯示課）；periods＝只有哪幾節（例如 3-4，空白＝整天）。日期越早的排越前面 */
const BOARD_ROOM_GROUP = { '中餐': ['中一', '中二', '中三'], '中餐教室': ['中一', '中二', '中三'], '廚房': ['廚一', '廚二', '廚三'], '烘焙': ['烘一', '烘二'], '烘焙教室': ['烘一', '烘二'],
  '調飲': ['調一', '調二'], '飲調': ['調一', '調二'], '調酒': ['調一', '調二'], '餐服': ['餐服二', '餐服三', '餐服四'], '全部': BOARD_ROOM_ORDER };
function boardNotice_() {
  let o = [];
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('BOARD_NOTICE') || '[]') || []; } catch (e) {}
  if (!Array.isArray(o)) o = o.text ? [o] : [];   // 舊格式（只有一則）
  return o.map(function (x) {
    return { text: String(x.text || ''), from: String(x.from || ''), until: String(x.until || ''), pre: Math.max(0, Math.min(60, Number(x.pre) || 0)),
      rooms: Array.isArray(x.rooms) ? x.rooms.map(String) : [], word: String(x.word || ''), periods: String(x.periods || '') };
  }).filter(function (x) { return x.text || x.rooms.length; })
    .sort(function (a, b) { const ka = (a.from || a.until || '9999') + (a.until || '9999'), kb = (b.from || b.until || '9999') + (b.until || '9999'); return ka < kb ? -1 : ka > kb ? 1 : 0; });
}
/** 今天要捲動的公告（照日期早到晚）：從「開始日期－預告天數」到「結束日期」 */
function boardNoticeToday_(today) {
  return boardNotice_().filter(function (x) {
    const st = x.from ? dateStr_(addDays_(parseDate_(x.from), -x.pre)) : '';
    return x.text && (!st || st <= today) && (!x.until || x.until >= today);
  }).map(function (x) { return x.text; });
}
/** 這段日期內有教室停用（維修…）的公告：看板用來把那幾天的教室改成顯示維修 */
function boardClosed_(from, to) {
  return boardNotice_().filter(function (x) { return x.rooms.length && (!x.from || x.from <= to) && (!x.until || x.until >= from); })
    .map(function (x) {
      const p = boardNoticePeriods_(x.periods);
      return { rooms: x.rooms, from: x.from, until: x.until, word: x.word || '維修', text: x.text, periods: x.periods,
        pa: p ? p[0] : 0, pb: p ? p[1] : 0, t0: p ? BOARD_PERIODS[p[0]][0] : '', t1: p ? BOARD_PERIODS[p[1]][1] : '' };
    }).concat(classMoveClosed_(from, to));
}
/** 這堂課（課表／我的課）是不是被看板公告停課（教室、日期、節次有對到）→ 停課那筆或 null。我的課、叫料提醒用：停課的課不用叫料 */
function boardClosedLesson_(x, cls) {
  if (!cls || !cls.length) return null;
  const rooms = String(boardRoom_(x.room) || '').split('+').filter(Boolean);
  if (!rooms.length) return null;
  const m = String(x.period || '').match(/(\d+)\s*[-~～－]\s*(\d+)/), one = String(x.period || '').match(/^\D*(\d+)\D*$/);
  let a = m ? Number(m[1]) : one ? Number(one[1]) : 0, b = m ? Number(m[2]) : a;
  if (!(BOARD_PERIODS[a] && BOARD_PERIODS[b])) { a = x.session === '上午' ? 1 : x.session === '下午' ? 5 : 0; b = x.session === '上午' ? 4 : x.session === '下午' ? 7 : 0; }
  return cls.filter(function (c) {
    if (c.mv) return false;   // 🔀 停課／換教室已經一堂一堂算好了
    if ((c.from && x.date < c.from) || (c.until && x.date > c.until)) return false;
    if (!rooms.some(function (r) { return c.rooms.indexOf(r) >= 0; })) return false;
    if (!c.pa) return true;   // 整天
    if (x.session === '晚上' || !a) return false;
    return a <= c.pb && b >= c.pa;   // 節次有重疊
  })[0] || null;
}
/** 節次欄：「3-4」「3」「第3～4節」→ [3, 4]；空白＝整天 */
function boardNoticePeriods_(s) {
  const m = String(s || '').replace(/[第節\s]/g, '').match(/(\d)(?:[-~～－到至、,，](\d))?/);
  if (!m) return null;
  const a = Number(m[1]), b = Number(m[2] || m[1]);
  return BOARD_PERIODS[a] && BOARD_PERIODS[b] && a <= b ? [a, b] : null;
}
/** 公告選的教室、日期、節次會停到哪些課（給管理者看，好通知老師） */
function boardNoticeAffected_(list) {
  const out = [];
  list.forEach(function (x) {
    if (!x.rooms.length || !x.from) return;
    const from = parseDate_(x.from), to = parseDate_(x.until || x.from);
    if (!from || !to || (to - from) / 864e5 > 62) return;
    const p = boardNoticePeriods_(x.periods);
    boardLessons_(from, to).lessons.forEach(function (l) {
      if (x.rooms.indexOf(l.room) < 0) return;
      if (p && !(l.periods || []).some(function (k) { return k >= p[0] && k <= p[1]; })) return;
      if (p && l.session === '晚上') return;
      out.push({ word: x.word, date: l.date, session: l.session, room: l.room, className: l.className, teacher: l.teacher, course: l.course || l.project, period: l.periods && l.periods.length ? l.periods[0] + (l.periods.length > 1 ? '-' + l.periods[l.periods.length - 1] : '') : l.session });
    });
  });
  return out.sort(function (a, b) { return (a.date + a.session + a.room < b.date + b.session + b.room) ? -1 : 1; });
}
/** 教室欄打的字 → 看板教室名稱（可以打「中餐」代表中一～中三） */
function boardNoticeRooms_(s) {
  const out = [], bad = [];
  String(s || '').split(/[\s,，、/／;；]+/).filter(Boolean).forEach(function (w) {
    const g = BOARD_ROOM_GROUP[w] || (boardOk_(boardRoom_(w)) ? boardRoom_(w).split('+') : null);
    if (!g) { bad.push(w); return; }
    g.forEach(function (r) { if (out.indexOf(r) < 0) out.push(r); });
  });
  if (bad.length) throw new Error('看不懂這些教室：' + bad.join('、') + '。請打 ' + BOARD_ROOM_ORDER.join('、') + '，或「中餐」「烘焙」「調飲」「餐服」「全部」。');
  return out.sort(function (a, b) { return BOARD_ROOM_ORDER.indexOf(a) - BOARD_ROOM_ORDER.indexOf(b); });
}
/** 🌐 輪播加別的網頁（例如課表系統）：管理者在系統設定貼網址，存在專案屬性 BOARD_PAGES
 *  一筆 {title, url（https）, sec（停幾秒）}；最多 3 個，接在「待辦」後面 */
const OWN_PAGE_RE_ = /^https:\/\/script\.google\.com\/.*[?&](lights|board|live)=1(&|#|$)/;   // 訂貨網自己的看板／警示燈網址：嵌進輪播會變白畫面，不能當「別的網頁」
function boardPages_() {
  let o = [];
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('BOARD_PAGES') || '[]') || []; } catch (e) {}
  return (Array.isArray(o) ? o : []).filter(function (x) { return x && /^https:\/\//.test(String(x.url || '')) && !OWN_PAGE_RE_.test(String(x.url)); })
    .map(function (x) { return { title: String(x.title || ''), url: String(x.url), sec: Math.max(10, Math.min(300, Math.round(Number(x.sec) || 30))) }; });
}
/** 🔁 輪播內建四頁停幾秒：[使用狀態, 總課表, 待辦, 公告]，0＝不放這頁。存在專案屬性 BOARD_ROT；電視網址有 &rot=… 時以網址為準 */
const BOARD_ROT_DEF = [30, 30, 20, 15];
function boardRot_() {
  let o = null;
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('BOARD_ROT') || 'null'); } catch (e) {}
  return BOARD_ROT_DEF.map(function (d, i) { const v = o && o[i] != null ? Math.round(Number(o[i])) : d; return !(v > 0) ? 0 : Math.max(5, Math.min(300, v)); });
}
function adminBoardPages(token, list, rot) {
  auth_(token, true);
  if (rot !== undefined && rot !== null) {
    const r = BOARD_ROT_DEF.map(function (d, i) { const v = Math.round(Number((rot || [])[i])); return !(v > 0) ? 0 : Math.max(5, Math.min(300, v)); });
    const hasX = (Array.isArray(list) ? list : boardPages_()).some(function (x) { return x && String(x.url || '').trim(); });
    if (!r.some(function (v) { return v > 0; }) && !hasX) throw new Error('輪播至少要留一頁（秒數不要全部填 0）。');
    PropertiesService.getScriptProperties().setProperty('BOARD_ROT', JSON.stringify(r));
  }
  if (list !== undefined && list !== null) {
    const out = (Array.isArray(list) ? list : []).map(function (x) {
      x = x || {};
      const url = String(x.url || '').trim();
      if (url && !/^https:\/\/[^\s"'<>]+$/.test(url)) throw new Error('網址要用 https:// 開頭，而且不能有空白：' + url.slice(0, 60));
      if (OWN_PAGE_RE_.test(url)) throw new Error('這是訂貨網自己的畫面，放在這裡會變成白畫面。請把這一筆刪掉，改到「系統設定 → 電視和看板 → 🖥 我的螢幕」打勾就好（警示燈、四格、待辦…都有）。');
      return { title: String(x.title || '').trim().slice(0, 20), url: url.slice(0, 1000), sec: Math.max(10, Math.min(300, Math.round(Number(x.sec) || 30))) };
    }).filter(function (x) { return x.url; }).slice(0, 3);
    PropertiesService.getScriptProperties().setProperty('BOARD_PAGES', JSON.stringify(out));
  }
  return { list: boardPages_(), rot: boardRot_() };
}
/** 📺 我的螢幕：每一台螢幕自己選播哪幾頁、停幾秒。存在專案屬性 SCREENS
 *  一筆 {id（32 碼亂數，同時就是網址的鑰匙）, name, pop（老師送料單時跳出大字）, pages: [[頁, 秒], …]}
 *  頁：st 使用狀態、week 總課表、todo 待辦、ann 公告、live 四格、lights 警示燈、'x:網址'＝「電視輪播」加的別的網頁
 *  四格、警示燈有老師名字：只有勾了那一頁（或 pop）的螢幕，代號才拿得到那些資料；刪掉螢幕，網址就不能用 */
const SCREEN_PAGES_ = { st: 30, week: 30, todo: 20, ann: 15, live: 30, lights: 30 };
const SCREEN_GONE_HTML_ = '<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"></head><body style="margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#0b0d10;color:#e6edf3;font:700 28px/1.7 sans-serif;text-align:center">這個螢幕網址不能用了<br>請到訂貨網「系統設定 → 電視和看板 → 我的螢幕」重新複製</body></html>';
function screens_() {
  let o = null;
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('SCREENS') || 'null'); } catch (e) {}
  if (!Array.isArray(o)) return null;
  o.forEach(function (s) {   // 把警示燈、四格…的網址當「別的網頁」放進來的：換成內建的那一頁
    const seen = {};
    s.pages = (s.pages || []).map(function (p) {
      const u = String(p[0]).slice(2); if (String(p[0]).indexOf('x:') !== 0 || !OWN_PAGE_RE_.test(u)) return p;
      return [/[?&]lights=1/.test(u) ? 'lights' : (u.match(/[?&]view=(live|week|todo|ann)(&|#|$)/) || [])[1] || (/[?&]live=1/.test(u) ? 'live' : 'st'), p[1]];
    }).filter(function (p) { if (seen[p[0]]) return false; seen[p[0]] = 1; return true; });
  });
  return o;
}
function screenOf_(id) { return !id ? null : (screens_() || []).filter(function (s) { return s.id === String(id); })[0] || null; }
function screenCan_(id, page) { const s = /^[0-9a-f]{32}$/.test(String(id || '')) ? screenOf_(id) : null; return !!s && (s.pages.some(function (p) { return p[0] === page; }) || (page === 'lights' && !!s.pop)); }
function screenPub_(s) {   // 給螢幕看的：別的網頁換成 x0、x1…（跟輪播一樣）；已經從「電視輪播」拿掉的網頁跳過
  const all = boardPages_(), x = [], pages = [];
  s.pages.forEach(function (p) {
    if (String(p[0]).indexOf('x:') !== 0) { pages.push([p[0] === 'st' ? '' : p[0], p[1]]); return; }
    const w = all.filter(function (a) { return 'x:' + a.url === p[0]; })[0]; if (!w) return;
    pages.push(['x' + x.length, p[1]]); x.push({ title: w.title, url: w.url, sec: p[1] });
  });
  if (!pages.length) pages.push(['', 30]);
  const o = { name: s.name, pop: !!s.pop, pages: pages };
  o.sig = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([o, x]), Utilities.Charset.UTF_8)).slice(0, 12);
  return { scr: o, x: x };
}
/** 螢幕每分鐘問一次：版本、內容有沒有改；順便記「播放中」 */
function getScreenPing(id) {
  const s = screenOf_(id);
  if (s) CacheService.getScriptCache().put('scrOn:' + s.id, '1', 180);
  return { ver: boardVer_(), sig: s ? screenPub_(s).scr.sig : '' };
}
function newScreenId_() { return Utilities.getUuid().replace(/-/g, ''); }
function saveScreens_(L) { PropertiesService.getScriptProperties().setProperty('SCREENS', JSON.stringify(L)); }
function adminScreens(token) {
  auth_(token, true);
  let L = screens_();
  if (!L) {   // 第一次打開：先放兩台
    L = [{ id: newScreenId_(), name: '大家看的螢幕', pop: 0, pages: [['st', 30], ['week', 30], ['ann', 15]] },
      { id: newScreenId_(), name: '自己看的螢幕', pop: 1, pages: [['lights', 30], ['live', 30], ['todo', 20], ['week', 30]] }];
    saveScreens_(L);
  }
  const on = CacheService.getScriptCache().getAll(L.map(function (s) { return 'scrOn:' + s.id; })) || {};
  return { list: L.map(function (s) { return { id: s.id, name: s.name, pop: !!s.pop, pages: s.pages, on: !!on['scrOn:' + s.id] }; }), extra: boardPages_() };
}
function adminScreenSave(token, x) {
  auth_(token, true); x = x || {};
  const L = screens_() || [], name = String(x.name || '').replace(/\s+/g, ' ').trim().slice(0, 20), extra = boardPages_(), seen = {}, pages = [];
  if (!name) throw new Error('請幫這台螢幕取個名字，例如「走廊電視」。');
  (Array.isArray(x.pages) ? x.pages : []).forEach(function (p) {
    const k = String(p && p[0] || ''), ex = extra.some(function (a) { return 'x:' + a.url === k; });
    if (seen[k] || !(SCREEN_PAGES_.hasOwnProperty(k) || ex)) return; seen[k] = 1;
    pages.push([k, Math.max(ex ? 10 : 5, Math.min(600, Math.round(Number(p[1]) || SCREEN_PAGES_[k] || 30)))]);
  });
  if (!pages.length) throw new Error('至少要勾一頁。');
  let s = x.id ? L.filter(function (a) { return a.id === x.id; })[0] : null;
  if (x.id && !s) throw new Error('這台螢幕已經被刪掉了，請重新整理。');
  if (!s) { if (L.length >= 10) throw new Error('最多 10 台螢幕，請先刪掉不用的。'); s = { id: newScreenId_() }; L.push(s); }
  s.name = name; s.pop = x.pop ? 1 : 0; s.pages = pages;
  saveScreens_(L);
  return adminScreens(token);
}
function adminScreenDel(token, id) { auth_(token, true); saveScreens_((screens_() || []).filter(function (s) { return s.id !== id; })); return adminScreens(token); }
/** 📝 看板待辦事項（輪播第三頁）：存在專案屬性 BOARD_TODO
 *  一筆 {id, text, due（到期日，可空白）, done, by（誰加的）, at（加的時間）, doneBy, doneAt}
 *  管理者在系統設定改；老師用「📝 待辦網址」（?todo=1&k=…，不用登入）新增、打勾。看板只顯示還沒做完的，到期日早的排前面 */
function boardTodo_() {
  let o = [];
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('BOARD_TODO') || '[]') || []; } catch (e) {}
  return (Array.isArray(o) ? o : []).map(function (x, i) {
    return { id: String(x.id || ('t' + i)), src: String(x.src || ''), text: String(x.text || ''), due: String(x.due || ''), urgent: !!x.urgent, done: !!x.done, by: String(x.by || ''), at: String(x.at || ''), doneBy: String(x.doneBy || ''), doneAt: String(x.doneAt || ''), who: String(x.who || '') };
  }).filter(function (x) { return x.text; });
}
// 👥 待辦分「誰要做」：管理者在系統設定填（存在專案屬性 TODO_OWNERS，例如「王（貨物）/陳（主任）」），第一個＝管理者自己（警示燈只算他的）
function todoOwners_() { try { const o = JSON.parse(PropertiesService.getScriptProperties().getProperty('TODO_OWNERS') || '[]'); return Array.isArray(o) ? o.map(String).filter(String) : []; } catch (e) { return []; } }
function adminTodoOwners(token, list) {
  auth_(token, true);
  const out = []; String(list || '').split(/[\/、,，\n]+/).forEach(function (x) { x = x.replace(/\s+/g, '').slice(0, 12); if (x && out.indexOf(x) < 0) out.push(x); });
  PropertiesService.getScriptProperties().setProperty('TODO_OWNERS', JSON.stringify(out.slice(0, 6)));
  try { CacheService.getScriptCache().remove('alertStatus'); } catch (e) {}
  return out.slice(0, 6);
}
/** 一個人的叫法：「藍（主任）」→ 藍（主任）、藍、主任 */
function ownerToks_(o) { const m = String(o).match(/^(.*?)[（(](.*?)[）)]$/); return [o].concat(m ? [m[1], m[2]] : []).filter(String); }
/** 這個名字（加的人、LINE 打的字）是哪一位；管理者＝第一位；認不出來＝'' */
function ownerOf_(name, owners) {
  owners = owners || todoOwners_(); name = String(name || '').replace(/\s+/g, '');
  if (!name || !owners.length) return '';
  if (name === '管理者' || isAdmin_(name)) return owners[0];
  return owners.filter(function (o) { return ownerToks_(o).some(function (t) { return t === name || name.indexOf(t) >= 0 && t.length >= 2; }); })[0] || '';
}
/** 字的開頭是不是某一位（「藍 簽採購單」「主任：簽採購單」）→ { who, rest } */
function ownerPrefix_(text, owners) {
  owners = owners || todoOwners_(); text = String(text || '');
  for (let i = 0; i < owners.length; i++) {
    const tk = ownerToks_(owners[i]).sort(function (a, b) { return b.length - a.length; });
    for (let j = 0; j < tk.length; j++) {
      const t = tk[j];
      if (text.indexOf(t) === 0 && text.length > t.length && (t.length >= 2 || /^[\s:：的]/.test(text.slice(t.length)))) return { who: owners[i], rest: text.slice(t.length).replace(/^[\s:：的]+/, '') };
    }
  }
  return { who: '', rest: text };
}
/** 📢 電視公告：老師用手機待辦網址發的，存在專案屬性 BOARD_ANN
 *  一則 {id, text, until（顯示到哪天，空白＝發布後 3 天）, by, at}。輪播的電視多一頁大字公告；其他看板接在跑馬燈後面。過期的自動清掉 */
function boardAnn_(today) {
  let o = [];
  try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('BOARD_ANN') || '[]') || []; } catch (e) {}
  today = today || dateStr_(today_());
  return (Array.isArray(o) ? o : []).map(function (x) {
    return { id: String(x.id || ''), text: String(x.text || ''), until: String(x.until || ''), by: String(x.by || ''), at: String(x.at || '') };
  }).filter(function (x) { return x.text && x.id && (!x.until || x.until >= today); })
    .sort(function (a, b) { return a.at < b.at ? 1 : a.at > b.at ? -1 : 0; });   // 新的在前面
}
function annSave_(list) { PropertiesService.getScriptProperties().setProperty('BOARD_ANN', JSON.stringify(list.slice(0, 10))); }
/** 管理者：刪掉一則電視公告（誰發的都可以刪） */
function adminBoardAnn(token, delId) {
  auth_(token, true);
  if (delId) {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { annSave_(boardAnn_().filter(function (x) { return x.id !== String(delId); })); } finally { lock.releaseLock(); }
  }
  return boardAnn_();
}
function todoSave_(list) {
  // 做完超過 3 天的自動清掉（不然清單越來越長）
  const old = dateStr_(addDays_(today_(), -3));
  list = list.filter(function (x) { return !x.done || !x.doneAt || x.doneAt.slice(0, 10) >= old; }).slice(0, 60);
  PropertiesService.getScriptProperties().setProperty('BOARD_TODO', JSON.stringify(list));
  return list;
}
function todoId_() { return 't' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36); }
function todoNow_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }
function todoDue_(d) { return /^\d{4}-\d{2}-\d{2}$/.test(String(d || '')) ? String(d) : ''; }
/** 管理者：讀（list 不傳）／存待辦事項（照 id 保留是誰加的） */
function adminBoardTodo(token, list) {
  auth_(token, true);
  if (list !== undefined) {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const was = {}, owners = todoOwners_(); boardTodo_().forEach(function (x) { was[x.id] = x; });
      const out = (Array.isArray(list) ? list : []).map(function (x) {
        x = x || {};
        const o = was[x.id] || { id: todoId_(), by: '管理者', at: todoNow_(), doneBy: '', doneAt: '' };
        const done = !!x.done;
        return { id: o.id, src: o.src || '', who: owners.indexOf(String(x.who || '')) >= 0 ? String(x.who) : '', text: String(x.text || '').replace(/\s+/g, ' ').trim().slice(0, 120), due: todoDue_(x.due), urgent: !!x.urgent, done: done, by: o.by, at: o.at,
          doneBy: done ? (o.done ? o.doneBy : '管理者') : '', doneAt: done ? (o.done ? o.doneAt : todoNow_()) : '' };
      }).filter(function (x) { return x.text; });
      todoSave_(out);
    } finally { lock.releaseLock(); }
  }
  return { list: boardTodo_(), key: todoKey_(false), people: todoPeople_(), ann: boardAnn_(), owners: todoOwners_() };
}
/** 📝 待辦網址的鑰匙：管理者在系統設定可以「換新網址」（舊的就不能用） */
function todoKey_(renew) {
  const P = PropertiesService.getScriptProperties();
  let k = P.getProperty('TODO_KEY');
  if (!k || renew) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 16); P.setProperty('TODO_KEY', k); }
  return k;
}
/** 可以用待辦網址的人（系統設定填，存在專案屬性 TODO_PEOPLE）；空白＝所有老師 */
function todoPeople_() { try { const o = JSON.parse(PropertiesService.getScriptProperties().getProperty('TODO_PEOPLE') || '[]'); return Array.isArray(o) ? o.map(String).filter(String) : []; } catch (e) { return []; } }
function adminTodoPeople(token, list) {
  auth_(token, true);
  if (list !== undefined) {
    const out = []; String(Array.isArray(list) ? list.join('/') : list || '').split(/[\/／,，、\s]+/).forEach(function (n) { n = n.trim().slice(0, 12); if (n && n !== '管理者' && out.indexOf(n) < 0) out.push(n); });
    PropertiesService.getScriptProperties().setProperty('TODO_PEOPLE', JSON.stringify(out.slice(0, 30)));
  }
  return todoPeople_();
}
function adminTodoKey(token, renew) { auth_(token, true); return todoKey_(!!renew); }
function todoAuth_(k) { if (!k || String(k) !== todoKey_(false)) throw new Error('這個待辦網址已經換新了，請跟管理者要新的網址。'); }
/** 老師的待辦頁：?todo=1&k=…（&t=內容&d=到期日&u=1 急件：別的系統用連結帶過來，打開就填好） */
function todoPage_(k, p) {
  p = p || {};
  const pre = { t: String(p.t || '').slice(0, 120), d: todoDue_(p.d), u: p.u === '1' };
  let ok = false; try { todoAuth_(k); ok = true; } catch (e) {}
  return HtmlService.createHtmlOutput(TODO_HTML_.replace('__K__', ok ? String(k).replace(/[^0-9a-f]/g, '') : '').replace('"__PRE__"', JSON.stringify(pre).replace(/</g, '\\u003c')))
    .setTitle('📝 待辦事項').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag('mobile-web-app-capable', 'yes').addMetaTag('apple-mobile-web-app-capable', 'yes');
}
/** 老師的待辦頁用：op＝list／add／done／undo／del。del 只能刪自己加的；urgent＝切換急件／普通 */
function todoPublic(k, op, a) {
  todoAuth_(k); a = a || {};
  const names = function () {
    const only = todoPeople_(); if (only.length) return only;
    try { return readTable_(SHEET.accounts, ['帳號', '啟用']).rows.filter(function (r) { return isTrue_(r['啟用']); }).map(function (r) { return String(r['帳號']).trim(); })
      .filter(function (n) { return n && ADMIN_ACCOUNTS.indexOf(n) < 0 && crewAccounts_().indexOf(n) < 0; }); } catch (e) { return []; }
  };
  if (op !== 'list') {
    const by = String(a.by || '').replace(/\s+/g, '').slice(0, 12);
    if (!by) throw new Error('請先選你的名字。');
    const only = todoPeople_();
    if (only.length && only.indexOf(by) < 0) throw new Error('「' + by + '」不在可以用待辦網址的名單裡，請跟管理者說。');
    if (by === '管理者') throw new Error('管理者請到訂貨網「系統設定 → 📝 看板待辦事項」修改。');
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      if (op === 'annAdd' || op === 'annDel') {   // 📢 電視公告
        let A = boardAnn_();
        if (op === 'annAdd') {
          const text = String(a.text || '').replace(/[ \t]+/g, ' ').replace(/\n{2,}/g, '\n').trim().slice(0, 100);
          if (!text) throw new Error('請打公告內容。');
          const td = dateStr_(today_());
          let until = todoDue_(a.until) || dateStr_(addDays_(today_(), 3));
          if (until < td) throw new Error('「顯示到哪天」不能比今天早。');
          if (until > dateStr_(addDays_(today_(), 60))) throw new Error('公告最多顯示 60 天。');
          if (A.length >= 10) throw new Error('公告已經 10 則了，先刪掉舊的再發。');
          A.unshift({ id: todoId_(), text: text, until: until, by: by, at: todoNow_() });
        } else {
          const an = A.filter(function (x) { return x.id === a.id; })[0];
          if (!an) throw new Error('找不到這則公告（可能已經刪掉），請重新整理。');
          if (an.by !== by) throw new Error('只能刪自己發的公告。');
          A = A.filter(function (x) { return x !== an; });
        }
        annSave_(A);
        return { list: boardTodo_(), ann: boardAnn_(), names: null, today: dateStr_(today_()) };
      }
      let L = boardTodo_();
      const it = L.filter(function (x) { return x.id === a.id; })[0];
      if (op === 'add') {
        const text = String(a.text || '').replace(/\s+/g, ' ').trim().slice(0, 120);
        if (!text) throw new Error('請打待辦內容。');
        if (L.filter(function (x) { return !x.done; }).length >= 40) throw new Error('待辦已經 40 件了，先把做完的打勾再加。');
        const ow = todoOwners_(), who = ow.indexOf(String(a.who || '')) >= 0 ? String(a.who) : ownerOf_(by, ow);
        L.push({ id: todoId_(), who: who, text: text, due: todoDue_(a.due), urgent: !!a.urgent, done: false, by: by, at: todoNow_(), doneBy: '', doneAt: '' });
      } else if (!it) throw new Error('找不到這件待辦（可能別人剛刪掉），請重新整理。');
      else if (op === 'done') { it.done = true; it.doneBy = by; it.doneAt = todoNow_(); }
      else if (op === 'urgent') it.urgent = !it.urgent;
      else if (op === 'who') { const ow = todoOwners_(); it.who = ow.indexOf(String(a.who || '')) >= 0 ? String(a.who) : ''; }
      else if (op === 'undo') { it.done = false; it.doneBy = ''; it.doneAt = ''; }
      else if (op === 'del') { if (it.by !== by) throw new Error('只能刪自己加的；別人加的做完請打勾。'); L = L.filter(function (x) { return x !== it; }); }
      else throw new Error('不支援的動作');
      todoSave_(L);
    } finally { lock.releaseLock(); }
  }
  return { list: boardTodo_(), ann: boardAnn_(), names: op === 'list' ? names() : null, today: dateStr_(today_()), owners: todoOwners_() };
}
/** 管理者：讀（只給 token）或存看板跑馬燈公告（list＝[{text, from, until, pre, rooms（字串或陣列）, word}]） */
function adminBoardNotice(token, list) {
  auth_(token, true);
  if (list === undefined) { const n = boardNotice_(); return { list: n, affected: boardNoticeAffected_(n) }; }
  const d = function (s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) ? String(s) : ''; };
  const out = (Array.isArray(list) ? list : []).map(function (x) {
    x = x || {};
    const rooms = Array.isArray(x.rooms) ? boardNoticeRooms_(x.rooms.join(' ')) : boardNoticeRooms_(x.rooms);
    return { text: String(x.text || '').replace(/\s+/g, ' ').trim().slice(0, 300), from: d(x.from), until: d(x.until), pre: Math.max(0, Math.min(60, Math.round(Number(x.pre) || 0))),
      rooms: rooms, word: rooms.length ? String(x.word || '維修').trim().slice(0, 4) || '維修' : '', periods: rooms.length ? String(x.periods || '').trim().slice(0, 10) : '' };
  }).filter(function (x) { return x.text || x.rooms.length; }).slice(0, 20);
  out.forEach(function (x) {
    const nm = '「' + (x.text || x.rooms.join('、')).slice(0, 15) + '」';
    if (x.from && x.until && x.from > x.until) throw new Error(nm + '的開始日期比結束日期晚，請改一下。');
    if (x.periods && !boardNoticePeriods_(x.periods)) throw new Error(nm + '的節次看不懂：請打 3-4（第 3～4 節）或 3（只有第 3 節），整天就空白。');
    if (x.periods) { const p = boardNoticePeriods_(x.periods); x.periods = p[0] === p[1] ? String(p[0]) : p[0] + '-' + p[1]; }
    if (x.rooms.length && !x.from && !x.until) throw new Error(nm + '有選教室，請填日期（哪幾天' + x.word + '），不然那幾間會一直顯示' + x.word + '。');
  });
  PropertiesService.getScriptProperties().setProperty('BOARD_NOTICE', JSON.stringify(out));
  const n = boardNotice_();
  return { list: n, affected: boardNoticeAffected_(n) };
}

/** 一段日期（週一～週五）每間專業教室的課：看板、使用率報表共用
 *  回傳 lessons（一間一筆，兩間一起用的拆開）、holidays（放假日）、days（有上課的日子：不放假、而且課表那天有課） */
function boardLessons_(from, to) {
  const out = { lessons: [], holidays: {}, days: [] };
  for (let d = new Date(from); d <= to; d = addDays_(d, 1)) {
    if (d.getDay() === 0 || d.getDay() === 6) continue;
    const ds = dateStr_(d), h = holidayOf_(ds); if (h) out.holidays[ds] = h;
  }
  const guess = boardRoomGuess_();
  // 這段期間的訂單（沒取消的）：老師｜日期｜時段 → 訂單填的上課教室。有訂單的課一律照訂單的教室
  const ord = {};
  readTable_(SHEET.orders, ['訂單編號', '使用日期']).rows.forEach(function (r) {
    if (String(r['狀態']).trim() === '已取消' || isReturn_(String(r['實作項目'] || ''))) return;   // 取消的、還料單不算
    const dt = toDate_(r['使用日期']); if (!dt || dt < from || dt > to) return;
    const teacher = String(r['代訂對象老師'] || '').trim() || String(r['操作老師'] || '').trim(), ses = sessionOf_(r['上課時間']), room = boardRoom_(r['上課教室']);
    if (!teacher || !boardOk_(room) || SESSIONS.indexOf(ses) < 0 || ADMIN_ACCOUNTS.indexOf(teacher) >= 0) return;   // 看不出是哪間專業教室的不算
    const k = teacher + '|' + dateStr_(dt) + '|' + ses;
    if (!ord[k]) ord[k] = { teacher: teacher, date: dateStr_(dt), session: ses, room: room, className: String(r['上課班級'] || '').trim(), course: '', projects: [] };
    const pj = String(r['實作項目'] || '').trim();
    if (pj && ord[k].projects.indexOf(pj) < 0) ord[k].projects.push(pj);   // 同一堂課分好幾張單：實作項目都列出來
  });
  const lessons = lessonsBetween_(from, to, null).filter(function (x) {   // 只有某些班別放假（寒假…）：放假的班不顯示；有料單的照樣顯示
    return ord[x.teacher + '|' + x.date + '|' + x.session] || !holidayFor_(x.date, x.className, x.course);
  }), used = {}, days = {};
  // 跟「我的課／總課表」同一套判斷：不用訂貨（餐服、停課、老師勾不用訂）、合併在別張單 → 看板不要顯示「未訂」
  const stOf = {};
  try { lessonsWithStatus_(from, to, null).forEach(function (x) { const k = x.teacher + '|' + x.date + '|' + x.session; if (x.status === 'ordered' || !stOf[k]) stOf[k] = x.status; }); } catch (e) {}
  lessons.forEach(function (x) {
    days[x.date] = 1;
    const k = x.teacher + '|' + x.date + '|' + x.session;
    if (ord[k]) { x.room = ord[k].room; x.project = ord[k].projects.join('、'); x.src = '訂單'; used[k] = 1; }
  });
  Object.keys(ord).forEach(function (k) {   // 課表上沒有、但有訂單的課（臨時加課、代課）
    if (used[k]) return;
    const o = ord[k];
    days[o.date] = 1;
    lessons.push({ teacher: o.teacher, date: o.date, session: o.session, course: '', project: o.projects.join('、'), className: o.className, room: o.room, period: '', src: '訂單' });
  });
  out.days = Object.keys(days).filter(function (ds) { const w = parseDate_(ds).getDay(); return !out.holidays[ds] && w > 0 && w < 6; }).sort();
  lessons.forEach(function (x) {
    if (out.holidays[x.date]) return;
    const dt = parseDate_(x.date), w = dt.getDay();
    if (w === 0 || w === 6) return;
    let room = boardRoom_(x.room);
    if (x.stopped && x.src !== '訂單') return;   // 🔀 停課
    if (x.src !== '訂單' && !x.moved) {
      const g = guess[x.teacher + '|' + '一二三四五'.charAt(w - 1) + '|' + x.session];
      if (g && g !== room) room = g;
    }
    if (!room || !boardOk_(room)) return;
    const m = String(x.period || '').match(/(\d+)\s*[-~～－]\s*(\d+)/), one = String(x.period || '').match(/^\D*(\d+)\D*$/);
    let a = m ? Number(m[1]) : one ? Number(one[1]) : 0, b = m ? Number(m[2]) : a;
    if (x.session !== '晚上' && !(BOARD_PERIODS[a] && BOARD_PERIODS[b])) { a = x.session === '上午' ? 1 : 5; b = x.session === '上午' ? 4 : 7; }   // 沒寫節次：整個上午／下午
    const periods = [];
    if (x.session !== '晚上') for (let p = a; p <= b; p++) periods.push(p);
    const t = x.session === '晚上' ? BOARD_SESSION_TIME['晚上'] : [BOARD_PERIODS[a][0], BOARD_PERIODS[b][1]];
    room.split('+').forEach(function (rm) { out.lessons.push({ room: rm, date: x.date, session: x.session, periods: periods, course: x.course, project: x.project || '', className: x.className, teacher: x.teacher, period: x.period || '', from: t[0], to: t[1], src: x.src || '課表', st: x.src === '訂單' ? 'ordered' : stOf[x.teacher + '|' + x.date + '|' + x.session] || '' }); });
  });
  return out;
}

/** 管理者：專業教室使用率（自己選日期）。使用率＝有課的節數 ÷（上課日數 × 7 節）；第 8 節有上也算進去，晚上另外算次數 */
function adminRoomUsage(token, fromStr, toStr) {
  auth_(token, true);
  const from = parseDate_(fromStr), to = parseDate_(toStr);
  if (!from || !to || isNaN(from) || isNaN(to)) throw new Error('請選開始和結束日期。');
  if (to < from) throw new Error('結束日期要在開始日期之後。');
  if ((to - from) / 86400000 > 200) throw new Error('一次最多算 200 天（大約一個學期）。');
  const B = boardLessons_(from, to), R = {};
  const wdays = {}; B.days.forEach(function (ds) { const w = parseDate_(ds).getDay(); wdays[w] = (wdays[w] || 0) + 1; });
  BOARD_ROOM_ORDER.forEach(function (r) { R[r] = { room: r, occ: {}, night: {}, lessons: 0, byOrder: 0, courses: {} }; });
  const dayOk = {}; B.days.forEach(function (ds) { dayOk[ds] = 1; });
  B.lessons.forEach(function (x) {
    const o = R[x.room]; if (!o || !dayOk[x.date]) return;
    o.lessons++; if (x.src === '訂單') o.byOrder++;
    const c = x.course || x.project || ''; if (c) o.courses[c] = (o.courses[c] || 0) + 1;
    if (x.session === '晚上') { o.night[x.date] = 1; return; }
    x.periods.forEach(function (p) { o.occ[x.date + '|' + p] = 1; });   // 同一節兩堂課重疊只算一次
  });
  const rooms = BOARD_ROOM_ORDER.map(function (r) {
    const o = R[r], grid = [];
    let used = 0, am = 0, pm = 0, p8 = 0;
    for (let w = 1; w <= 5; w++) grid.push([0, (wdays[w] || 0) * 4], [0, (wdays[w] || 0) * 3]);
    Object.keys(o.occ).forEach(function (k) {
      const ds = k.split('|')[0], p = Number(k.split('|')[1]), w = parseDate_(ds).getDay();
      if (p === 8) { p8++; used++; return; }
      used++; if (p <= 4) { am++; grid[(w - 1) * 2][0]++; } else { pm++; grid[(w - 1) * 2 + 1][0]++; }
    });
    const avail = B.days.length * 7;
    const top = Object.keys(o.courses).sort(function (a, b) { return o.courses[b] - o.courses[a]; }).slice(0, 3);
    return { room: r, used: used, avail: avail, rate: avail ? Math.round(used / avail * 1000) / 10 : 0, am: am, amAvail: B.days.length * 4, pm: pm, pmAvail: B.days.length * 3,
      p8: p8, night: Object.keys(o.night).length, lessons: o.lessons, byOrder: o.byOrder, top: top, grid: grid };
  });
  return { from: dateStr_(from), to: dateStr_(to), days: B.days.length, holidays: Object.keys(B.holidays).length, rooms: rooms };
}

/** ?board=1&room=中一：只看這一間（貼在教室門口的平板）；&big=1 大字模式；&tv=1 電視模式（沒有按鈕、固定大字）；&led=1 車站 LED 風格；&style=hsr 高鐵風格（電視 &tv=1 預設就是）；&style=light 淺色 */
function boardPage_(room, big, tv, led, style, view, lk, sid) {
  room = boardRoom_(room);
  const sc = view === 'scr' ? screenOf_(sid) : null;
  if (view === 'scr') { room = ''; tv = true; if (!sc) return HtmlService.createHtmlOutput(SCREEN_GONE_HTML_).setTitle('我的螢幕'); }
  const html = BOARD_HTML_.replace('"__SCR__"', sc ? JSON.stringify(sc.id) : '""').replace('"__LIVE__"', /^(rotate|live)$/.test(String(view || '')) && !room && liveOk_(lk) ? JSON.stringify(String(lk)).replace(/</g, '\\u003c') : '""')   // 📡 鑰匙對才有即時狀態那一頁
    .replace('"__ONE__"', JSON.stringify(room || '').replace(/</g, '\\u003c')).replace('"__BIG__"', big ? '"1"' : '""').replace('"__TV__"', tv ? '"1"' : '""').replace(/"__LED__"/g, led ? '"1"' : '""').replace('"__STYLE__"', JSON.stringify(/^(hsr|led|light)$/.test(String(style || '')) ? String(style) : ''))
    .replace('"__VIEW__"', /^(week|rotate|live|todo|ann)$/.test(String(view || '')) ? '"' + view + '"' : '""').replace('"__VER__"', JSON.stringify(boardVer_())).replace('"__URL__"', JSON.stringify(String(webAppUrl_() || '').replace(/\/macros\/u\/\d+\//, '/macros/').replace(/\/a\/macros\/[^\/]+\//, '/macros/').replace(/[?#].*$/, '')).replace(/</g, '\\u003c'));
  return HtmlService.createHtmlOutput(html).setTitle(view === 'week' ? '專業教室總課表' : '專業教室使用狀態').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 看板版本：看板畫面（BOARD_HTML_）的指紋。畫面改了才會變，電視上的看板發現不一樣就自己換成新版
 *  （以前混了 UPDATE_SHA：更新到一半時新舊程式算出來不一樣，電視會換成舊畫面，所以只看畫面本身） */
let boardVerMemo_ = '';
function boardVer_() {
  if (!boardVerMemo_) boardVerMemo_ = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, BOARD_HTML_, Utilities.Charset.UTF_8)).slice(0, 10) + ':' + BOARD_HTML_.length;
  return boardVerMemo_;
}
/** 電視、平板上的看板：看現在是不是新版（每分鐘問一次，很輕） */
function getBoardVer() { return boardVer_(); }
function getBoardAlert() { return alertStatus_(false); }   // 🚦 看板每分鐘問一次警示燈
/** 電視、平板上的看板：拿新版畫面，直接在原本的畫面換掉（不用拿遙控器重新整理） */
function getBoardPage(room, big, tv, led, style, view, lk, sid) { return boardPage_(room, !!big, !!tv, !!led, style, view, lk, sid).getContent(); }

/** 🔗 別的系統（例如主任的自動排課）自動送待辦進來：POST 到網站網址，內容是 JSON
 *  { todoSync: 1, k: 待辦網址的鑰匙, source: '排課', by: '送的人', items: [{ id, text, due: 'yyyy-mm-dd', urgent: true/false }] }
 *  每次送「整份」：同一個 source 的，id 一樣的更新內容（做完的狀態保留），新的加上，這次沒送的（還沒做完的）拿掉 */
function todoSync_(b) {
  todoAuth_(b.k);
  const src = String(b.source || '外部').replace(/\s+/g, '').slice(0, 10) || '外部', by = String(b.by || src).replace(/\s+/g, '').slice(0, 12);
  const items = (Array.isArray(b.items) ? b.items : []).slice(0, 40).map(function (x) {
    x = x || {}; return { eid: String(x.id || x.text || '').slice(0, 60), text: String(x.text || '').replace(/\s+/g, ' ').trim().slice(0, 120), due: todoDue_(x.due), urgent: !!x.urgent };
  }).filter(function (x) { return x.text && x.eid; });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const L = boardTodo_(), mine = {}, seen = {};
    L.forEach(function (x) { if (x.src && x.src.indexOf(src + ':') === 0) mine[x.src] = x; });
    let add = 0, upd = 0;
    items.forEach(function (x) {
      const key = src + ':' + x.eid; seen[key] = 1;
      const o = mine[key];
      if (o) { if (o.text !== x.text || o.due !== x.due || o.urgent !== x.urgent) upd++; o.text = x.text; o.due = x.due; o.urgent = x.urgent; }
      else { L.push({ id: todoId_(), src: key, who: ownerOf_(by), text: x.text, due: x.due, urgent: x.urgent, done: false, by: by, at: todoNow_(), doneBy: '', doneAt: '' }); add++; }
    });
    const out = L.filter(function (x) { return !(x.src && x.src.indexOf(src + ':') === 0 && !seen[x.src] && !x.done); });
    const del = L.length - out.length;
    todoSave_(out);
    return { ok: true, added: add, updated: upd, removed: del };
  } finally { lock.releaseLock(); }
}
// 看板畫面（原始檔：一整頁 HTML，存成一行字串）
const BOARD_HTML_ = "<!doctype html>\n<html lang=\"zh-Hant\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">\n<title>專業教室使用狀態<\/title>\n<link rel=\"preconnect\" href=\"https://fonts.googleapis.com\"><link rel=\"preconnect\" href=\"https://fonts.gstatic.com\" crossorigin>\n<link href=\"https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700;900&family=VT323&display=swap\" rel=\"stylesheet\">\n<style>\n  :root{--ink:#0f172a;--ink2:#475569;--mute:#94a3b8;--line:#e5e7eb;--brand:#7a2e1e;--on:#15803d;--soon:#b45309}\n  *{box-sizing:border-box}\n  html,body{height:100%}\n  body{margin:0;background:#f8fafc;color:var(--ink);font-family:\"Noto Sans TC\",\"Microsoft JhengHei\",sans-serif;display:flex;flex-direction:column;overflow:hidden}\n  .top{display:grid;grid-template-columns:minmax(0,1fr) auto minmax(0,1fr);align-items:center;gap:2.4vmin;padding:2vmin 3vmin 1.6vmin;border-bottom:.5vmin solid var(--brand);background:#fff}\n  .tt{min-width:0}\n  .tt b{display:block;font-size:3.4vmin;font-weight:900;color:var(--brand);letter-spacing:.08em;white-space:nowrap}\n  .tt span{font-size:1.7vmin;color:var(--ink2);letter-spacing:.12em;white-space:nowrap}\n  .rt{display:flex;align-items:flex-end;justify-content:flex-end;gap:2.4vmin;min-width:0}\n  /* 標題列中間的圓形指針時鐘 */\n  #ana{width:9vmin;height:9vmin;display:block}\n  #ana .face{fill:#fff;stroke:var(--brand);stroke-width:3}\n  #ana .tk{stroke:#94a3b8;stroke-width:1.5;stroke-linecap:round}\n  #ana .tk3{stroke:var(--ink);stroke-width:3;stroke-linecap:round}\n  #ana .hh{stroke:var(--ink);stroke-width:5;stroke-linecap:round}\n  #ana .hm{stroke:var(--ink);stroke-width:3.2;stroke-linecap:round}\n  #ana .hs{stroke:#dc2626;stroke-width:1.4;stroke-linecap:round}\n  #ana .ctr{fill:#dc2626}\n  body.tv #ana{width:11vmin;height:11vmin}\n  .clock{white-space:nowrap}\n  @media (orientation:portrait){.top{display:flex}.tt{flex:1}#ana{width:8vmin;height:8vmin;flex:none}.tt span{display:none}.tt b{font-size:3vmin}}\n  .per{text-align:right;font-size:1.8vmin;color:var(--ink2);white-space:nowrap}\n  .per b{display:block;font-size:3vmin;color:var(--ink)}\n  .clock{font-size:6vmin;font-weight:700;font-variant-numeric:tabular-nums;line-height:1;padding-left:2.4vmin;border-left:1px solid var(--line)}\n  .sum{display:flex;align-items:center;gap:3vmin;padding:1vmin 3vmin;font-size:1.9vmin;color:var(--ink2);background:#fff;border-bottom:1px solid var(--line);white-space:nowrap}\n  .sum b{color:var(--ink);font-size:2.4vmin;margin:0 .4vmin}\n  .sum .g b{color:var(--on)}\n  .sum .y b{color:var(--soon)}\n  .sum .note{margin-left:auto;overflow:hidden;text-overflow:ellipsis;min-width:0}\n  @media (orientation:portrait){.sum .note{display:none}.sum button{margin-left:auto}}\n  .sum button{font:inherit;font-size:1.8vmin;color:var(--ink);background:#fff;border:1px solid #cbd5e1;border-radius:.8vmin;padding:.6vmin 1.4vmin;cursor:pointer}\n  #board{flex:1;min-height:0;padding:1.2vmin 3vmin 1.6vmin;display:grid;gap:3vmin}\n  .col{display:flex;flex-direction:column;min-height:0;min-width:0}\n  .hd,.r{display:grid;grid-template-columns:16% 19.5% 38.5% 26%;align-items:center}\n  .hd{font-size:1.5vmin;font-weight:700;color:var(--mute);letter-spacing:.15em;padding:.6vmin 0;border-bottom:2px solid var(--ink)}\n  .hd>*,.r>*{padding:0 1vmin;min-width:0}\n  .hd>*{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}\n  .r{flex:1 1 0;min-height:0;border-bottom:1px solid var(--line);cursor:pointer;font-size:var(--f2)}\n  .r:hover{background:#f1f5f9}\n  .r .rm{font-size:var(--f1);font-weight:700;white-space:nowrap;letter-spacing:-.04em}\n  .r .t{font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}\n  .r .s{display:block;font-size:var(--f3);color:var(--ink2);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}\n  .r .t+.s{white-space:normal;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;line-height:1.3}\n  .r .tm{font-variant-numeric:tabular-nums;white-space:nowrap}\n  .st{display:inline-flex;align-items:center;gap:.5em;font-weight:700;font-size:var(--f3);padding:.25em .7em;border-radius:.4em;white-space:nowrap}\n  .st i{width:.65em;height:.65em;border-radius:50%}\n  .st.on{background:#dcfce7;color:var(--on)}\n  .st.on i{background:var(--on);box-shadow:0 0 0 .25em rgba(21,128,61,.2);animation:p 1.6s infinite}\n  .st.soon{background:#fef3c7;color:var(--soon)}\n  .st.soon i{background:#f59e0b}\n  .st.off{background:#f1f5f9;color:#64748b}\n  .st.off i{background:#cbd5e1}\n  @keyframes p{50%{opacity:.35}}\n  .colon{display:inline-block;animation:blink 1s steps(1) infinite;margin:0 .02em;position:relative;top:-.06em}\n  @keyframes blink{50%{opacity:0}}\n  .bar{height:.35em;margin-top:.35em;display:flex;gap:.3em}\n  .bar s{flex:1;display:block;background:#e5e7eb;border-radius:99px;overflow:hidden}\n  .bar b{display:block;height:100%;background:var(--on);border-radius:99px}\n  .r.on{background:#f0fdf4}\n  .r.off{color:#64748b}\n  /* 最後一節：紅色 */\n  .r.on.last{background:#fef2f2}\n  .st.last{background:#fee2e2;color:#dc2626}\n  .st.last i{background:#dc2626;box-shadow:0 0 0 .25em rgba(220,38,38,.2);animation:p 1.6s infinite}\n  .r.last .bar b{background:#dc2626}\n  .r.last .tm .s,body.big .r.on.last .bt{color:#dc2626;font-weight:700}\n  .sum .rd b{color:#dc2626}\n  .per b.brk{color:#dc2626}\n  .st.brk{background:#fee2e2;color:#dc2626}\n  .st.brk i{background:#dc2626;box-shadow:none;animation:none}\n  .bt{display:none}\n  #bigBtn{font-weight:700}\n  .back{font-size:1.8vmin;color:#fff;background:var(--brand);border-radius:.8vmin;padding:.6vmin 1.4vmin;text-decoration:none;white-space:nowrap;cursor:pointer}\n  #tvBack{display:none;position:fixed;right:2vmin;bottom:2vmin;font-size:2.6vmin;padding:1.2vmin 2.4vmin;box-shadow:0 .5vmin 2vmin rgba(0,0,0,.3);z-index:9}\n  body.tv.mv #tvBack{display:block}\n  body.tv.mv{cursor:default}\n  body.tv #backBtn,body.tv #urlBtn{display:none}\n  #pop .u{margin:1.6vmin 0}\n  #pop .u input{width:100%;font:inherit;font-size:1.8vmin;padding:.8vmin;border:1px solid #cbd5e1;border-radius:.6vmin;margin:.6vmin 0}\n  #pop .u button{font:inherit;font-size:1.9vmin;padding:.6vmin 1.6vmin;margin-right:1vmin;border:1px solid #cbd5e1;border-radius:.6vmin;background:#fff;cursor:pointer}\n  /* 電視模式（Google TV 等，用遙控器不好點）：沒有按鈕、不能點、固定大字、四周留一點邊避免被電視切掉 */\n  body.tv{cursor:none;padding:1.5vmin 2vmin}\n  body.tv .sum button,body.tv .sum .note{display:none}\n  body.tv{background:#fff}\n  body.tv .sum{font-size:2.8vmin;padding:1.2vmin 3vmin}\n  body.tv .sum b{font-size:3.6vmin}\n  body.tv .tt b{font-size:4.2vmin}\n  body.tv .tt span{font-size:2.2vmin}\n  body.tv .per{font-size:2.4vmin}\n  body.tv .hd{font-size:2vmin}\n  body.tv .r{cursor:default}\n  body.tv .r:hover{background:inherit}\n  body.tv .r.on:hover{background:#f0fdf4}\n  /* 大字模式（螢幕離得遠）：只留教室、狀態、老師，字放大 */\n  body.big .hd,body.big .r{grid-template-columns:19% 27% 54%}\n  body.big .hd>:nth-child(4),body.big .r>:nth-child(4),body.big .r .s{display:none}\n  body.big .r .t+.s{display:-webkit-box;-webkit-line-clamp:1;margin-top:.15em;color:var(--ink2)}\n  body.big .bt{display:block;white-space:nowrap;font-size:var(--f3);font-weight:700;margin-top:.2em;color:var(--ink2)}\n  body.big .r.on .bt{color:var(--on)}\n  .bb{display:none}\n  body.big .bb{display:flex;width:85%;height:.45em;margin-top:.3em}\n  body.big .st.brk~.bb b{background:#dc2626}\n  body.big .sum .note{display:none}\n  body.big .sum button{margin-left:auto}\n  body.big .sum button+button{margin-left:0}\n  body.big .clock{font-size:8vmin}\n  body.big .per b{font-size:4vmin}\n  .r.off .rm{color:#94a3b8}\n  .msg{flex:1;display:flex;align-items:center;justify-content:center;font-size:4vmin;color:var(--mute);grid-column:1/-1}\n  /* 🚦 警示燈：右下角一顆燈＋一句話；紅燈＝整個畫面外框閃紅色、燈閃「紅燈幾件就閃幾下」 */\n  #alt{position:fixed;right:1.4vmin;bottom:1.4vmin;z-index:60;display:none;align-items:center;gap:1.2vmin;background:rgba(15,23,42,.88);color:#fff;border-radius:999px;padding:.7vmin 2vmin .7vmin .8vmin;font-size:2vmin;font-weight:700;max-width:62vw;box-shadow:0 .4vmin 1.6vmin rgba(0,0,0,.3)}\n  #alt.on{display:flex}\n  #alt i{width:3.4vmin;height:3.4vmin;border-radius:50%;flex:none;background:#22c55e;box-shadow:0 0 1.4vmin #22c55e;font-style:normal;font-size:1.9vmin;display:flex;align-items:center;justify-content:center;color:#fff}\n  #alt.g{background:rgba(15,23,42,.55);font-size:1.5vmin;padding-right:1.4vmin}#alt.g i{width:2.2vmin;height:2.2vmin}\n  #alt.y i{background:#facc15;box-shadow:0 0 1.8vmin #facc15;color:#422006;animation:altB 1.8s infinite}\n  #alt.r{background:rgba(127,29,29,.95)}#alt.r i{background:#ef4444;box-shadow:0 0 2.4vmin #ff4d4d}\n  #alt.r i.off{opacity:.15;box-shadow:none}\n  #alt span{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}\n  #alt small{opacity:.7;font-weight:400;margin-left:.6vmin}\n  #altF{position:fixed;inset:0;pointer-events:none;z-index:59;box-shadow:inset 0 0 0 1vmin #ef4444,inset 0 0 6vmin rgba(239,68,68,.55);animation:altB 1.1s infinite;display:none}\n  /* 電視保持乾淨：不閃紅框、右下角也不顯示提示（警示燈看平板、手機） */\n  #alt{display:none!important}\n  @keyframes altB{50%{opacity:.2}}\n  @media (prefers-reduced-motion:reduce){#altF,#alt.y i{animation:none}}\n  #err{color:#b91c1c;font-size:1.6vmin;padding:0 3vmin}\n  /* 🚉 車站 LED 風格（&led=1 或按「🚉 車站風格」）：深色底、紅色 LED 時間、橘色老師、綠色課程 */\n  body.led{--led-o:#ff8a1f;--led-r:#ff2a2a;--led-g:#7dff6a;--led-y:#ffd23f;background:#0b0f14;color:#e8eef5}\n  body.led .top{background:linear-gradient(#1b2430,#121922);border-bottom:.5vmin solid #2c3a4b}\n  body.led .tt b{color:#fff;letter-spacing:.25em}\n  body.led .tt span{color:#8fa3b8}\n  body.led #ana{filter:invert(.92) hue-rotate(180deg)}\n  body.led .per,body.led .per b{color:#cfe0f0}\n  body.led .per b.brk{color:var(--led-r);text-shadow:0 0 .4em rgba(255,40,40,.8)}\n  body.led .clock{color:var(--led-r);font-family:\"VT323\",monospace;font-size:9vmin;text-shadow:0 0 .25em rgba(255,40,40,.9);border-left-color:#2c3a4b}\n  body.led .sum{background:#121922;color:#8fa3b8;border-bottom:1px solid #2c3a4b}\n  body.led .sum b{color:#fff}body.led .sum .g b{color:var(--led-g)}body.led .sum .rd b{color:var(--led-r)}body.led .sum .y b{color:var(--led-y)}\n  body.led .sum button{background:#1b2430;color:#e8eef5;border-color:#3a4b5f}\n  body.led .hd{color:#8fa3b8;border-bottom:2px solid #3a4b5f;background:#16202b}\n  body.led .r,body.led .r.on,body.led .r.on.last{border-bottom:1px solid #1f2a36;background:radial-gradient(circle,rgba(255,255,255,.035) 35%,transparent 40%) 0 0/.55vmin .55vmin,#06090d}\n  body.led .r:hover{background-color:#0f1620}\n  body.led .r .rm{color:#fff}\n  body.led .r.off .rm{color:#4d5d6f}\n  body.led .r .t,body.led .r .bt,body.led .r .tm{font-family:\"VT323\",\"Noto Sans TC\",monospace}\n  body.led .r .tm{font-size:1.15em;line-height:1.1}\n  body.led .r.on .t{color:var(--led-o);text-shadow:0 0 .3em rgba(255,138,31,.7)}\n  body.led .r.on .s{color:var(--led-g);text-shadow:0 0 .3em rgba(125,255,106,.55)}\n  body.led .r.on .bt,body.led .r.on .tm{color:var(--led-r);text-shadow:0 0 .3em rgba(255,40,40,.8)}\n  body.led .r.on .bt{font-size:1.12em;line-height:.95;letter-spacing:.05em}\n  body.led .r.on .tm .s{font-family:\"Noto Sans TC\",sans-serif;color:#cfe0f0;text-shadow:none}\n  body.led .r.on.last .tm .s{color:var(--led-r)}\n  body.led .r.off,body.led .r.off .t,body.led .r.off .s{color:#56687b}\n  body.led .st{border-radius:.2em;background:#0b0f14;box-shadow:inset 0 0 0 1px currentColor}\n  body.led .st.on{color:var(--led-g)}body.led .st.on i{background:var(--led-g);box-shadow:0 0 .5em var(--led-g)}\n  body.led .st.last,body.led .st.brk{color:var(--led-r);background:#0b0f14}body.led .st.last i,body.led .st.brk i{background:var(--led-r);box-shadow:0 0 .5em var(--led-r)}\n  body.led .st.soon{color:var(--led-y);background:#0b0f14}body.led .st.soon i{background:var(--led-y)}\n  body.led .st.off{color:#56687b;background:#0b0f14}\n  body.led .bar s{background:#1c2632;border-radius:1px}\n  body.led .bar b{background:var(--led-o);box-shadow:0 0 .4em rgba(255,138,31,.8);border-radius:1px}\n  body.led .r.last .bar b,body.led .st.brk~.bb b{background:var(--led-r);box-shadow:0 0 .4em rgba(255,40,40,.8)}\n  body.led .r.last .t{color:var(--led-r);text-shadow:0 0 .3em rgba(255,40,40,.8)}\n  body.led .msg{color:#8fa3b8}\n  /* 🚄 高鐵風格（&style=hsr 或按「🎨 風格」切換）：橘色教室／班級、紅色七段數字時間、綠色上課資訊、灰色沒亮的燈；最後一節紅字＋倒數 */\n  @font-face{font-family:\"DSEG7\";src:url(\"https://cdn.jsdelivr.net/npm/dseg@0.46.0/fonts/DSEG7-Classic/DSEG7Classic-Bold.woff2\") format(\"woff2\");font-weight:700;font-display:swap}\n  body.hsr{--ho:#ff8c1a;--hr:#ff2a1f;--hg:#8cff3f;--hoff:#15181c;background:#0d1014;color:#eee}\n  body.hsr .top{background:linear-gradient(#2b3440,#1b222b);border-bottom:.4vmin solid #0a0c0f}\n  body.hsr .tt b{color:#fff;letter-spacing:.2em}body.hsr .tt span{color:#aeb8c4}\n  body.hsr #ana{filter:invert(.9) hue-rotate(180deg)}\n  body.hsr .per,body.hsr .per b{color:#e6edf3}body.hsr .per b.brk{color:var(--hr)}\n  body.hsr .clock{position:relative;font-family:\"DSEG7\",monospace;color:var(--hr);text-shadow:0 0 .2em rgba(255,42,31,.75);background:#06080a;border:.3vmin solid #2b3440;border-radius:.6vmin;padding:.7vmin 1vmin;line-height:1;font-size:5.4vmin}\n  body.hsr .clock::before{content:\"88:88\";position:absolute;left:1vmin;top:.7vmin;color:var(--hoff);text-shadow:none}\n  body.hsr .clock span{position:relative}\n  body.hsr .sum{background:#1b222b;color:#aeb8c4;border-bottom:1px solid #0a0c0f}\n  body.hsr .sum b{color:#fff}body.hsr .sum .g b{color:var(--hg)}body.hsr .sum .rd b{color:var(--hr)}body.hsr .sum .y b{color:var(--ho)}\n  body.hsr .sum button{background:#2b3440;color:#e6edf3;border-color:#3a4552}\n  .hh,.hr .ln{display:grid;grid-template-columns:17% 19% 34% 1fr;align-items:center;column-gap:.6em}\n  .hh{background:#1b222b;color:#e6edf3;font-size:var(--hf3);font-weight:700;letter-spacing:.15em;padding:.5em 1em;line-height:1.25;border-radius:.3em .3em 0 0}\n  .hh small{display:block;font-size:.65em;color:#8d99a6;letter-spacing:.2em}\n  .hr{flex:1 1 0;min-height:0;margin-top:.5vmin;padding:.35em .9em .45em;border-radius:.3em;background:#06080a;box-shadow:inset 0 0 0 1px #161b21;display:flex;flex-direction:column;justify-content:center;gap:.25em;font-size:var(--hf);cursor:pointer}\n  body.tv .hr{cursor:default}\n  .hled{font-weight:900;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;-webkit-mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin;mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin}\n  .ho{color:var(--ho);text-shadow:0 0 .2em rgba(255,140,26,.6)}.hg{color:var(--hg);text-shadow:0 0 .2em rgba(140,255,63,.5)}.hrr{color:var(--hr);text-shadow:0 0 .2em rgba(255,42,31,.6)}.hgy{color:#56606b}\n  .hr .rm{font-size:1.45em;grid-row:span 2;overflow:visible;text-overflow:clip;letter-spacing:-.04em}\n  .hr.off .rm{color:#56606b;text-shadow:none}\n  .hseg{position:relative;display:inline-block;line-height:1;font-family:\"DSEG7\",monospace;font-weight:700;color:var(--hr);text-shadow:0 0 .25em rgba(255,42,31,.75);white-space:nowrap}\n  .hseg::before{content:attr(data-off);position:absolute;left:0;top:0;color:var(--hoff);text-shadow:none}\n  .hseg i{position:relative;font-style:normal}\n  .hr .info{grid-column:2 / 4;font-size:.85em}\n  .hr .cd{font-size:.85em}\n  .hblink{animation:hb 1.2s steps(1) infinite}@keyframes hb{50%{opacity:.25}}\n  /* 上課中／使用中：慢慢閃（比「最後一節」慢，分得出來） */\n  .hblink2{animation:hb 2s steps(1) infinite}\n  body.led .st.on{animation:hb 2s steps(1) infinite}\n  .wk{justify-self:start;display:inline-flex;gap:.35em;font-size:.68em;line-height:1}\n  .wk b{display:grid;grid-template-columns:1fr 1fr;gap:.1em;padding:.08em .12em;border:.1em solid transparent;border-radius:.2em;font-weight:700}\n  .wk b u{grid-column:1 / 3;text-align:center;text-decoration:none;color:#7d8894}\n  .wk i{width:.9em;height:.45em;border-radius:.1em;background:#1d242c}\n  .wk i.y{background:var(--ho);box-shadow:0 0 .3em rgba(255,140,26,.6)}\n  .wk b.td{border-color:#cfd8e2}.wk b.td u{color:#fff}\n  .wk b.cl i{background:#5a1a17}.wk b.hol{opacity:.35}\n  /* 最後一節：倒數放在上課時間下面靠右（老師名字後面的空白） */\n  .hinf{grid-column:2 / 4;display:flex;align-items:center;gap:.6em;min-width:0}.hinf .info{flex:1 1 auto;min-width:0}.hinf .cd{flex:none;font-size:.85em}\n  .hst{justify-self:start;display:inline-flex;align-items:center;gap:.45em;max-width:100%;padding:.12em .6em;border:.12em solid currentColor;border-radius:.2em;background:#0b0f14;box-shadow:0 0 .35em -.1em currentColor;overflow:hidden}\n  .hst i{flex:none;width:.6em;height:.6em;border-radius:50%;background:currentColor;box-shadow:0 0 .45em currentColor}\n  .hst.bl i{animation:hb 1s steps(1) infinite}\n  .hst.hgy{border-color:#3a434d;box-shadow:none}.hst.hgy i{background:#c8d0d8;box-shadow:none}\n  .hbar{display:flex;flex:none;gap:.25em;height:.36em}\n  .hr .ln{flex:none}\n  .hbar s{flex:1;background:#1a1f25;border-radius:.06em;overflow:hidden;box-shadow:inset 0 0 0 1px #232a32}\n  .hbar b{display:block;height:100%;background:var(--hg);box-shadow:0 0 .3em rgba(140,255,63,.7)}\n  .hr.last .hbar b,.hr.brk .hbar b{background:var(--hr);box-shadow:0 0 .3em rgba(255,42,31,.8)}\n  .hr.off .hbar s{background:#14181d}\n  /* 📢 跑馬燈：管理者在系統設定填的公告，放在「空閒」右邊一直捲動 */\n  .sum .mq{flex:1;min-width:0;overflow:hidden;white-space:nowrap;display:none;font-weight:700;color:#b45309}\n  .sum .mq.show{display:block}\n  .sum .mq.show ~ .note{display:none}\n  #mqT{display:inline-block;padding-left:100%;animation:mqa var(--mqd,20s) linear infinite}\n  @keyframes mqa{to{transform:translateX(-100%)}}\n  @media (orientation:portrait){.sum{flex-wrap:wrap;row-gap:1vmin}.sum .mq{flex-basis:100%;order:9}}   /* 直的螢幕：按鈕太多會超出去 → 換行，跑馬燈自己一整行 */\n  body.led .sum .mq{color:var(--led-y)}\n  body.hsr .sum .mq{color:var(--ho);text-shadow:0 0 .2em rgba(255,140,26,.6)}\n  /* 車站、高鐵風格：跑馬燈、使用中／空閒（字和數字）都做成一顆一顆的 LED 點 */\n  body.hsr #sum>span,body.led #sum>span{font-weight:900;-webkit-mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin;mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin}\n  body.hsr #sum>span{color:#cfd8e2}\n  body.hsr #mqT,body.led #mqT{font-weight:900;letter-spacing:.06em;-webkit-mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin;mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin}\n  body.hsr .sum .mq,body.led .sum .mq{font-size:1.15em}\n  /* 🔧 教室維修／停用（系統設定的跑馬燈公告有選教室）：那幾天不顯示課，顯示維修 */\n  .st.cl{background:#ffedd5;color:#c2410c}.st.cl i{background:#f97316}\n  .r.cl{background:#fff7ed}.r.cl .t{color:#c2410c}\n  .sum .cl b{color:#ea580c}\n  body.led .st.cl{color:var(--led-y);background:#0b0f14}body.led .st.cl i{background:var(--led-y)}body.led .r.cl{background:transparent}\n  .hr.cl .rm{color:#56606b;text-shadow:none}\n  /* 🌙 放學後、週末：顯示下一個上課日的課表；深夜畫面變暗（保護電視） */\n  .st.nx{background:#e0e7ff;color:#4338ca}.st.nx i{background:#6366f1}\n  body.led .st.nx{color:#9db4ff;background:#0b0f14}body.led .st.nx i{background:#9db4ff}\n  .hnx{color:#8fb3ff;text-shadow:0 0 .2em rgba(143,179,255,.5)}\n  body.dim .top,body.dim .sum,body.dim #board{opacity:.3;transition:opacity 2s}\n  #pop{position:fixed;inset:3vmin;background:#fff;border-radius:1.6vmin;padding:2.4vmin;overflow:auto;display:none;box-shadow:0 0 0 100vmax rgba(15,23,42,.45)}\n  #pop h2{margin:0 0 1.4vmin;font-size:3vmin;color:var(--brand)}\n  #pop .x{float:right;font:inherit;font-size:2.2vmin;padding:.8vmin 2vmin;border-radius:.8vmin;border:1px solid #cbd5e1;background:#fff;cursor:pointer}\n  #pop table{border-collapse:collapse;width:100%;table-layout:fixed}\n  #pop th,#pop td{border:1px solid var(--line);padding:.8vmin;text-align:center;font-size:1.9vmin;vertical-align:middle}\n  #pop th{background:#f8fafc;color:var(--ink2)}\n  #pop td.les{background:#f8fafc}\n  #pop td.les.on{background:#dcfce7;color:#14532d;font-weight:700;box-shadow:inset 0 0 0 .3vmin var(--on)}\n  #pop td.les.done{color:#9ca3af}\n  #pop td.now,#pop th.now{box-shadow:inset 0 0 0 .3vmin var(--brand)}\n  #pop td.offday{background:#f8fafc;color:#9ca3af}\n  /* 只看一間（貼在教室門口的平板） */\n  body.one .sum,body.one .hd{display:none}\n  body.one .r{flex:none;display:block;border:0;padding:4vmin;cursor:default;font-size:5vmin}\n  body.one .r>*{padding:0}\n  body.one .r .rm{font-size:14vmin;line-height:1.1}\n  body.one .st{font-size:5vmin;margin:2vmin 0 3vmin}\n  body.one .r .s{font-size:3.6vmin}\n  body.one .r .tm{margin-top:3vmin;font-size:4vmin}\n\n  /* 📅 這週總課表（第二台電視：&view=week）：左邊這週一～五 × 每間教室，右邊公告＋下週 */\n  body.wkv{--ho:#ff8c1a;background:#0d1014;color:#eee}\n  body.wkv .sum{display:none}\n  body.wkv:not(.tv) .sum{display:flex}body.wkv:not(.tv) .sum>#sum,body.wkv:not(.tv) .sum>.mq,body.wkv:not(.tv) .sum>.note,body.wkv:not(.tv) #allBtn{display:none}\n  body.wkv #board{display:block;padding:1vmin 1.6vmin 1.2vmin}\n  .wv{display:flex;gap:1.4vmin;height:100%}\n  .wvm{flex:1 1 0;min-width:0;position:relative}\n  .wvs{flex:0 0 28%;min-width:0;display:flex;flex-direction:column;gap:1.2vmin}\n  .wt{width:100%;height:100%;border-collapse:separate;border-spacing:.25em;table-layout:fixed;margin:-.25em 0}\n  .wt th,.wt td{padding:0;overflow:hidden}\n  .wt thead th:first-child{width:3.6em;background:none}.wt thead th{font-weight:700;color:#cfd8e2;background:#1b222b;border-radius:.3em;line-height:1.15;padding:.15em 0}\n  .wt thead th small{display:block;font-size:.7em;font-weight:400;color:#8fa3b8}\n  .wt thead th.td{background:#ff8c1a;color:#111}.wt thead th.td small{color:#3a2408}\n  .wt thead th.hol{opacity:.45}\n  .wt tbody th{width:3.6em;text-align:center;color:#ff8c1a;font-weight:900;background:#151b22;border-radius:.3em;font-size:1.05em}\n  .wt td{background:#151b22;border-radius:.3em;vertical-align:top}\n  .wt td.td{box-shadow:inset 0 0 0 .12em #ff8c1a}\n  .wt td.hol{opacity:.35}\n  .wt td.cl{background:#3a1512}\n  .wt td .cw{display:flex;height:100%;align-items:center;justify-content:center;color:#ff5a4f;font-weight:700;letter-spacing:.2em}\n  .wt .s{display:flex;align-items:center;gap:.3em;padding:0 .3em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#5d6b7a}\n  .wt .s b{flex:none;font-size:.72em;font-weight:400;color:#56616d;width:1em}\n  .wt .s span{overflow:hidden;text-overflow:ellipsis}\n  .wt .s.y{color:#ffd9ad}.wt .s.y b{color:#ff8c1a}\n  .wt .s.y span{color:#fff}\n  .wt .s.now{background:rgba(255,140,26,.22)}\n  .wt .s.now b{animation:hb 2s steps(1) infinite}\n  .bx{background:#151b22;border-radius:.6vmin;padding:1vmin 1.4vmin;min-height:0;overflow:hidden}\n  .bx h3{margin:0 0 .6vmin;font-size:2.6vmin;color:#ff8c1a;letter-spacing:.1em}\n  .bx ul{margin:0;padding:0;list-style:none;font-size:2.3vmin;line-height:1.4}\n  .bx li{padding:.4vmin 0;border-bottom:1px solid #26303b}.bx li:last-child{border:0}\n  .bx .no{color:#5d6b7a;font-size:2.2vmin}\n  .bx.nw{flex:1}\n  .nt{width:100%;border-collapse:separate;border-spacing:.4vmin .15em;table-layout:fixed}\n  .nt th{font-weight:400;color:#8fa3b8;font-size:.8em;padding:0}\n  .nt thead th.hol{opacity:.4}\n  .nt tbody th{text-align:left;color:#cfd8e2;width:3.4em;font-weight:700}\n  .nt td{padding:0}\n  .nt td i{display:inline-block;width:45%;height:.75em;margin-right:5%;background:#232b34;border-radius:.12em;vertical-align:middle}\n  .nt td i.y{background:#ff8c1a;box-shadow:0 0 .3em rgba(255,140,26,.5)}\n  .nt td.cl i{background:#5a1a17}.nt td.hol i{opacity:.3}\n\n  .wt .s span{flex:1 1 auto;min-width:0}\n  .wt .s em{flex:none;font-style:normal;font-size:.78em;font-weight:700;padding:0 .3em;border-radius:.2em}\n  .wt .s.ok span{color:#d9f7c8}.wt .s.ok em{color:#8cff3f}\n  .wt .s.no{background:rgba(255,42,31,.2)}.wt .s.no span{color:#fff}.wt .s.no em{background:#ff2a1f;color:#fff}\n  .wt .s.ps span{color:#7d8894}\n  .tdn{color:#ff5a4f;font-weight:700}\n  .bx h3 span{font-size:.7em;color:#ff5a4f;letter-spacing:0;margin-left:.4em}\n  .bx.td2{flex:1 1 0;font-size:2.3vmin}\n  .bx.td2 ul{font-size:1em}\n  .bx.td2 li{display:flex;gap:.6em;align-items:baseline;white-space:nowrap}.bx.td2 li b{color:#ffd9ad;flex:none;min-width:3.6em}.bx.td2 li span{flex:1;overflow:hidden;text-overflow:ellipsis}.bx.td2 li em{flex:none;font-style:normal;color:#ff8a80;font-size:.85em}.bx.td2 li.more{color:#8fa3b8;display:block}\n  .bx.nb{flex:0 1 auto;max-height:22%;font-size:2.1vmin}.bx.nb ul{font-size:1em}\n  .bx.nw{flex:1 1 0}\n  .nt td,.nt td i,.nt tbody th{font-size:1em!important;line-height:1.2}.nt thead th{font-size:.8em!important}.nt td i.ok{background:#4fbf2a;box-shadow:none}.nt td i.no{background:#ff2a1f;box-shadow:0 0 .3em rgba(255,42,31,.5)}\n  .lg{font-size:1.6vmin;color:#8fa3b8;margin-top:.5vmin}.lg i{display:inline-block;width:1.4em;height:.7em;border-radius:.12em;margin-right:.3em;vertical-align:middle}.lg i.ok{background:#4fbf2a}.lg i.no{background:#ff2a1f}\n  /* 🔁 輪播：最下面一條細線，跑完就換頁 */\n  .tdv{height:100%;display:flex;flex-direction:column;font-size:4.2vmin}\n  .tdv h2{margin:0 0 .4em;font-size:1.25em;color:#ff8c1a;letter-spacing:.1em}.tdv h2 small{font-size:.55em;color:#8fa3b8;font-weight:400;letter-spacing:0;margin-left:.6em}\n  .tdv ol{list-style:none;margin:0;padding:0;flex:1 1 0;min-height:0;overflow:hidden;display:flex;flex-direction:column;gap:.35em}\n  .tdv li{display:flex;align-items:center;gap:.6em;background:#151b22;border-radius:.35em;padding:.35em .6em;line-height:1.25}\n  .tdv li i{flex:none;font-style:normal;width:1.4em;height:1.4em;border:.12em solid #56616d;border-radius:.25em}\n  .tdv li span{flex:1 1 auto;min-width:0;color:#fff}\n  .tdv li em{flex:none;font-style:normal;font-size:.78em;padding:.1em .5em;border-radius:1em;background:#1f2a35;color:#9fb3c8}\n  .tdv li.late em{background:#ff5a4f;color:#111;font-weight:700}.tdv li.late i{border-color:#ff5a4f}\n  .tdv li b.ug{flex:none;font-size:.78em;padding:.1em .5em;border-radius:.3em;background:#ff2d2d;color:#fff;font-weight:900;letter-spacing:.1em}\n  .tdv li.grp{background:none;padding:.3em 0 0;color:#ff8c1a;font-weight:900;font-size:.8em;letter-spacing:.1em;border-bottom:.08em solid #2b3440;border-radius:0}\n  .tdv li.grp small{color:#8fa3b8;font-weight:400;margin-left:.6em;letter-spacing:0}\n  .tdv li.ugi{background:#3a1512;box-shadow:inset .3em 0 0 #ff2d2d}\n  .anv{height:100%;display:flex;flex-direction:column;font-size:6.4vmin}\n  .anv h2{margin:0 0 .3em;font-size:.8em;color:#ffd23f;letter-spacing:.12em}\n  .anl{flex:1 1 0;min-height:0;overflow:hidden;display:flex;flex-direction:column;justify-content:center;gap:.45em}\n  .ani{background:#151b22;border-radius:.25em;padding:.4em .6em;box-shadow:inset .18em 0 0 #ffd23f}\n  .ant{color:#fff;font-weight:900;line-height:1.3;word-break:break-word;white-space:pre-wrap}\n  .anm{margin-top:.35em;font-size:.42em;color:#9fb3c8}\n  .anv .none{font-size:.6em;color:#8fa3b8;text-align:center}\n  .tdv li.soon em{background:#ff8c1a;color:#111;font-weight:700}.tdv li.soon i{border-color:#ff8c1a}\n  .tdv li.more{background:none;justify-content:center;color:#8fa3b8}.tdv li.more span{flex:none;color:#8fa3b8}\n  .tdv .none{flex:1;display:flex;align-items:center;justify-content:center;color:#5d6b7a;font-size:1.2em}\n  /* 📡 即時狀態（輪播第二頁，網址有鑰匙才有）：一頁四格 */\n  .lv4{height:100%;display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-rows:minmax(0,1fr) minmax(0,1fr);gap:1.4vmin;font-size:2.7vmin}\n  .lv4 section{background:#11161c;border-radius:.4em;display:flex;flex-direction:column;min-height:0;min-width:0;overflow:hidden}\n  .lv4 h3{margin:0;display:flex;align-items:center;gap:.6em;background:linear-gradient(#2b3440,#1b222b);padding:.4em .8em;font-size:1.15em;letter-spacing:.1em;color:#fff}.lv4 h3 em{margin-left:auto;font-style:normal;font-size:.88em;letter-spacing:.03em;white-space:nowrap}\n  .lv4 .G{color:#8cff3f}.lv4 .R{color:#ff5a4f}.lv4 .Y{color:#ffb020}.lv4 .D{color:#77818e}\n  .lv4 .bd{flex:1 1 0;min-height:0;overflow:hidden}\n  .lv4 .ln{display:grid;align-items:center;gap:.6em;padding:.36em .8em;border-bottom:1px solid #232b35;line-height:1.3;color:#e6edf3}.lv4 .ln>*{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}\n  .lv4 .p{grid-template-columns:.7em 5em 1fr 6.6em}.lv4 .o4{grid-template-columns:3em 5em 1fr 5em}\n  .lv4 .ln i{width:.7em;height:.7em;border-radius:50%;background:currentColor;box-shadow:0 0 .5em currentColor}.lv4 .ln b{color:#fff}.lv4 .ln.off,.lv4 .ln.off b{color:#77818e}\n  .lv4 .ln small{display:block;font-size:.78em;overflow:hidden;text-overflow:ellipsis}\n  .lv4 .tg{font-size:.82em;text-align:center;border:.1em solid currentColor;border-radius:.3em;padding:.08em .2em;font-weight:700}\n  .lv4 .c{margin:.35em .5em 0;padding:.32em .7em;background:#07090c;border-left:.25em solid #ff8c1a;line-height:1.35;color:#fff}.lv4 .c.ok{border-color:#3b4653;color:#8b95a2}.lv4 .c>div{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.lv4 .c u{float:right;text-decoration:none;font-size:.85em;margin-left:.6em}.lv4 .c small{color:#a9b4c2;font-size:.78em}\n  .lv4 .kv{display:grid;grid-template-columns:1fr 1fr;gap:.4em;padding:.45em .5em 0}.lv4 .kv div{background:#07090c;padding:.28em .7em;color:#a9b4c2;font-size:.85em;white-space:nowrap;overflow:hidden}.lv4 .kv b{display:block;font-size:1.35em;line-height:1.25}\n  .lv4 .al{padding:.4em .8em 0;line-height:1.55;color:#e6edf3}.lv4 .al div{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}\n  .lv4 .n3{display:grid;grid-template-columns:repeat(3,1fr);gap:.4em;padding:.45em .5em .3em}.lv4 .n3 div{background:#07090c;text-align:center;color:#a9b4c2;font-size:.85em;padding:.15em 0}.lv4 .n3 b{font-size:1.9em;line-height:1.15;margin:0 .15em}\n  .lv4 .none{height:100%;display:flex;align-items:center;justify-content:center;color:#77818e}.lv4 .mo{text-align:center;color:#77818e;font-size:.82em;padding:.2em}\n  @media (orientation:portrait){.lv4{grid-template-columns:minmax(0,1fr);grid-template-rows:repeat(4,minmax(0,1fr))}}\n  .xf{position:fixed;left:0;width:100%;bottom:0;border:0;background:#fff;z-index:4;visibility:hidden}\n  body.xv .xf.on{visibility:visible}\n  body.xv #board,body.xv .sum{visibility:hidden}\n  .lgf{position:fixed;inset:0;width:100%;height:100%;border:0;background:#0d1014;z-index:4;visibility:hidden}\n  body.lgv .lgf{visibility:visible} body.lgp .lgf{visibility:visible;z-index:70} body.lgv #alt,body.lgv #altF,body.lgp #scrSnd{display:none!important}\n  #scrSnd{position:fixed;left:2vmin;bottom:2vmin;z-index:61;border:0;border-radius:99px;background:#ff8c1a;color:#111;font:inherit;font-weight:800;font-size:2.4vmin;padding:1.2vmin 2.4vmin;box-shadow:0 .5vmin 2vmin rgba(0,0,0,.4);cursor:pointer;opacity:0;pointer-events:none;transition:opacity .3s}\n  #scrSnd.st,body.mv #scrSnd{opacity:1;pointer-events:auto}\n  body.lgv #scrSnd{bottom:.3vmin;left:.5vmin;padding:.7vmin 2vmin}\n  #rotBar{position:fixed;left:0;bottom:0;height:.45vmin;width:100%;transform:scaleX(0);transform-origin:0 50%;will-change:transform;background:#ff8c1a;opacity:.7;z-index:5}\n  @keyframes rotb{from{transform:scaleX(0)}to{transform:scaleX(1)}}\n  /* 沒亮的「88:88」底：網址 &ghost=0 整個不顯示（有些螢幕對比太高，暗灰也很亮） */\n  body.noghost .clock::before,body.noghost .hseg::before{display:none}\n  /* 進度條：寬度固定 100%，用 transform 縮放（電視盒顯示卡比較不吃力），每 5 秒慢慢長過去 */\n  #board b[data-a]{width:100%!important;transform-origin:0 50%;transform:scaleX(0);transition:transform 5s linear;will-change:transform}\n<\/style>\n<\/head>\n<body>\n<div class=\"top\"><div class=\"tt\"><b>專業教室使用狀態<\/b><span>三信家商 餐飲管理科 ・ CLASSROOM STATUS<\/span><\/div><svg id=\"ana\" viewBox=\"-50 -50 100 100\" aria-hidden=\"true\"><circle r=\"47\" class=\"face\"/><line x1=\"0\" y1=\"-34\" x2=\"0\" y2=\"-42\" transform=\"rotate(0)\" class=\"tk3\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(30)\" class=\"tk\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(60)\" class=\"tk\"/><line x1=\"0\" y1=\"-34\" x2=\"0\" y2=\"-42\" transform=\"rotate(90)\" class=\"tk3\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(120)\" class=\"tk\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(150)\" class=\"tk\"/><line x1=\"0\" y1=\"-34\" x2=\"0\" y2=\"-42\" transform=\"rotate(180)\" class=\"tk3\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(210)\" class=\"tk\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(240)\" class=\"tk\"/><line x1=\"0\" y1=\"-34\" x2=\"0\" y2=\"-42\" transform=\"rotate(270)\" class=\"tk3\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(300)\" class=\"tk\"/><line x1=\"0\" y1=\"-38\" x2=\"0\" y2=\"-42\" transform=\"rotate(330)\" class=\"tk\"/><line id=\"hH\" x1=\"0\" y1=\"6\" x2=\"0\" y2=\"-24\" class=\"hh\"/><line id=\"hM\" x1=\"0\" y1=\"8\" x2=\"0\" y2=\"-36\" class=\"hm\"/><line id=\"hS\" x1=\"0\" y1=\"12\" x2=\"0\" y2=\"-40\" class=\"hs\"/><circle r=\"3.5\" class=\"ctr\"/><\/svg><div class=\"rt\"><div class=\"per\" id=\"per\"><\/div><div class=\"clock\" id=\"clock\"><span id=\"hh\"><\/span><span class=\"colon\">:<\/span><span id=\"mm\"><\/span><\/div><\/div><\/div>\n<div class=\"sum\"><span id=\"sum\"><\/span><div class=\"mq\" id=\"mq\"><span id=\"mqT\"><\/span><\/div><span class=\"note\">依今日訂單的上課教室，沒有訂單的依課表　點教室看這週課表<\/span><button id=\"bigBtn\">🔍 大字模式<\/button><button id=\"ledBtn\">🎨 風格：淺色<\/button><button id=\"allBtn\">今日總課表<\/button><button id=\"urlBtn\">🔗 網址<\/button><a id=\"backBtn\" class=\"back\" target=\"_top\">← 回訂貨網<\/a><\/div>\n<a id=\"tvBack\" class=\"back\" target=\"_top\">← 回訂貨網<\/a>\n<div id=\"err\"><\/div><div id=\"alt\" aria-live=\"polite\"><i id=\"altL\"><\/i><span id=\"altT\"><\/span><\/div><div id=\"altF\"><\/div>\n<div id=\"board\"><div class=\"msg\">載入中…<\/div><\/div>\n<div id=\"pop\"><\/div>\n<script>\nvar ONE = \"__ONE__\";\nvar $ = function (id) { return document.getElementById(id); };\nvar DAYS = \"日一二三四五六\";\nvar D = null, off = 0, pop = \"\";\nfunction mins(t) { return +String(t).slice(0, 2) * 60 + +String(t).slice(3, 5); }\nfunction esc(s) { return String(s == null ? \"\" : s).replace(/[&<>\"]/g, function (c) { return { \"&\": \"&amp;\", \"<\": \"&lt;\", \">\": \"&gt;\", '\"': \"&quot;\" }[c]; }); }\nfunction slots() { var s = D.periods.map(function (p, i) { return { key: i + 1, label: \"第\" + (i + 1) + \"節\", from: p[0], to: p[1] }; }); s.push({ key: \"夜\", label: \"夜間\", from: D.night[0], to: D.night[1] }); return s; }\nfunction covers(x, k) { return k === \"夜\" ? x.session === \"晚上\" : x.periods.indexOf(k) >= 0; }\nfunction nowM() { var n = new Date(Date.now() + off); return n.getHours() * 60 + n.getMinutes() + n.getSeconds() / 60; }\nfunction todayIdx() { return D.holidays[D.today] ? 0 : D.dates.indexOf(D.today) + 1; }\nfunction todays() { var t = todayIdx(); return t ? D.lessons.filter(function (x) { return x.day === t; }) : []; }\nfunction sub(x) { return x.course ? x.course + (x.project ? \"（\" + x.project + \"）\" : \"\") : x.project; }   // 課程名稱（實作項目）\nfunction what(x) { return sub(x); }\nfunction pad(n) { return (\"0\" + n).slice(-2); }\n\n// 進度條：上幾節就分幾段（1～4 節 → 4 段），一節一節填滿；沒有節次的（晚上、沒寫節次）只有一段\nfunction segs(x, m, cls) {\n  var P = (x.periods || []).map(function (p) { return (D.pall || {})[p] || D.periods[p - 1]; });\n  if (!P.length || P.some(function (t) { return !t; })) P = [[x.from, x.to]];\n  return '<div class=\"' + cls + '\">' + P.map(function (t) {\n    var a = mins(t[0]), b = mins(t[1]);\n    return '<s><b data-a=\"' + a + '\" data-b=\"' + b + '\"><\/b><\/s>';\n  }).join(\"\") + \"<\/div>\";\n}\n// 🚄 高鐵風格的一格：教室｜班級｜上課時間（紅色七段數字）｜狀態；第二行老師、課程；最下面分段進度條\nfunction hsrRow(r, L, m, brk) {\n  var mine = L.filter(function (x) { return x.room === r; }).sort(function (a, b) { return mins(a.from) - mins(b.from); });\n  var c = mine.filter(function (x) { return m >= mins(x.from) && m < mins(x.to); })[0], nx = mine.filter(function (x) { return mins(x.from) > m; })[0];\n  var x = c || nx, st, stc, cls = \"off\", last = false, cd = \"\";\n  if (c) {\n    var lp = c.periods || [], ls = lp.length > 1 && D.periods[lp[lp.length - 1] - 1] ? mins(D.periods[lp[lp.length - 1] - 1][0]) : c.session === \"晚上\" ? mins(c.to) - 50 : 1e9;\n    last = !brk && m >= ls;\n    if (brk) { st = \"下課中\"; stc = \"hrr\"; cls = \"on brk\"; }\n    else if (last) { st = \"最後一節\"; stc = \"hrr hblink\"; cls = \"on last\"; cd = \"還有 \" + Math.ceil(mins(c.to) - m) + \" 分\"; }\n    else { st = \"上課中\"; stc = \"hg\"; cls = \"on\"; }\n  } else if (nx) { var w = mins(nx.from) - m; st = w <= 10 ? \"即將上課\" : \"空閒\"; stc = w <= 10 ? \"ho hblink\" : \"hgy\"; }\n  else { st = \"空閒\"; stc = \"hgy\"; }\n  // 老師後面輪播：課程 → 實作項目一道一道（例如 中餐丙級 → 竹筍炒肉絲 → 糖醋排骨），每 5 秒換一個\n  var items = x ? [x.course].concat(String(x.project || \"\").split(/[、，,；;／\\/]+/)).map(function (s) { return String(s || \"\").trim(); }).filter(function (s, i, a) { return s && a.indexOf(s) === i; }) : [];\n  var info = x ? (c ? \"\" : \"下一堂　\") + x.teacher + (items.length ? \"　\" + items[Math.floor(Date.now() / 5000) % items.length] : \"\") : todayIdx() ? \"今日已無課程\" : \"\";\n  var P = x && x.periods && x.periods.length ? x.periods.map(function (p) { return (D.pall || {})[p] || D.periods[p - 1]; }) : x ? [[x.from, x.to]] : [[\"00:00\", \"00:01\"]];\n  if (P.some(function (t) { return !t; })) P = [[x.from, x.to]];\n  var bar = '<div class=\"hbar\">' + P.map(function (t) { var a = mins(t[0]), b = mins(t[1]); return c ? '<s><b data-a=\"' + a + '\" data-b=\"' + b + '\"><\/b><\/s>' : '<s><b data-a=\"1\" data-b=\"1\" data-z=\"1\"><\/b><\/s>'; }).join(\"\") + \"<\/div>\";\n  var p2 = function (t) { return String(t).length < 5 ? \"0\" + t : t; };\n  return { html: '<div class=\"hr ' + cls + '\" data-room=\"' + esc(r) + '\"><div class=\"ln\"><span class=\"hled rm ho\">' + esc(r) + '<\/span><span class=\"hled ' + (c ? \"ho\" : \"hgy\") + '\">' + esc(x ? x.className : \"\") + \"<\/span>\" +\n    '<span class=\"hseg\" data-off=\"88:88-88:88\"><i' + (c ? \"\" : ' style=\"opacity:.5\"') + \">\" + (x ? p2(x.from) + \"-\" + p2(x.to) : \"&nbsp;\") + \"<\/i><\/span>\" +\n    hbox(stc, st, !!c || /hblink/.test(stc)) + (cd ? '<span class=\"hinf\"><span class=\"hled info ' + (c ? \"hg\" : \"hgy\") + '\">' + esc(info) + '<\/span><span class=\"hled cd hrr\">' + cd + \"<\/span><\/span>\" : '<span class=\"hled info ' + (c ? \"hg\" : \"hgy\") + '\">' + esc(info) + \"<\/span>\") +\n    wkGrid(r) + \"<\/div>\" + bar + \"<\/div>\", on: !!c, last: last, soon: !c && nx && mins(nx.from) - m <= 10 };\n}\n// 🔧 這間教室這天是不是維修／停用（系統設定的公告有選教室、日期包含這天）\nfunction closedOn(r, ds) {   // 這天這間的停用（不管幾點）\n  return (D.closed || []).filter(function (c) { return c.rooms.indexOf(r) >= 0 && (!c.from || ds >= c.from) && (!c.until || ds <= c.until); });\n}\nfunction closedOf(r, ds, m) {   // 現在這間是不是停用：整天的，或現在在停用的節次裡\n  return closedOn(r, ds).filter(function (c) { return !c.pa || (m >= mins(c.t0) && m < mins(c.t1)); })[0];\n}\nfunction cutClosed(L, ds) {   // 停用那幾節的課拿掉（評鑑、維修那幾節不上課）；1～4 節的課遇到 3～4 節評鑑 → 只剩 1～2 節\n  var out = [];\n  L.forEach(function (x) {\n    var cs = closedOn(x.room, ds); if (!cs.length) { out.push(x); return; }\n    if (cs.some(function (c) { return !c.pa; })) return;   // 整天停用\n    if (x.session === \"晚上\" || !(x.periods || []).length) { out.push(x); return; }\n    var left = x.periods.filter(function (k) { return !cs.some(function (c) { return k >= c.pa && k <= c.pb; }); });\n    if (!left.length) return;\n    if (left.length === x.periods.length) { out.push(x); return; }\n    var y = {}; for (var k in x) y[k] = x[k];\n    y.periods = left; y.from = D.pall[left[0]][0]; y.to = D.pall[left[left.length - 1]][1];\n    out.push(y);\n  });\n  return out;\n}\nfunction mdOf(s) { return s ? +s.slice(5, 7) + \"/\" + +s.slice(8, 10) : \"\"; }\nfunction closedRow(r, c, hs) {\n  var when = (c.from && c.until && c.from !== c.until ? mdOf(c.from) + \"～\" + mdOf(c.until) : mdOf(c.from || c.until)) + (c.pa ? \" 第\" + c.pa + (c.pb > c.pa ? \"-\" + c.pb : \"\") + \"節\" : \"\");\n  if (hs) return { html: '<div class=\"hr off cl\" data-room=\"' + esc(r) + '\"><div class=\"ln\"><span class=\"hled rm\">' + esc(r) + '<\/span><span class=\"hled hgy\">' + esc(when) + '<\/span>' +\n    '<span class=\"hseg\" data-off=\"88:88-88:88\"><i>&nbsp;<\/i><\/span><span class=\"hled ho\">' + esc(c.word) + '<\/span><span class=\"hled info ho\">' + esc(c.text || \"教室\" + c.word + \"中\") + '<\/span>' + wkGrid(r) + '<\/div><div class=\"hbar\"><s><\/s><\/div><\/div>', closed: true };\n  return { html: '<div class=\"r off cl\" data-room=\"' + esc(r) + '\"><div class=\"rm\">' + esc(r) + '<\/div><div><span class=\"st cl\"><i><\/i>' + esc(c.word) + '<\/span><\/div>' +\n    '<div><div class=\"t\">' + esc(c.text || \"教室\" + c.word + \"中\") + '<\/div><\/div><div class=\"tm\">' + esc(when) + '<\/div><\/div>', closed: true };\n}\n// 🌙 明天（下一個上課日）的一格：這間教室那天的課，有好幾堂就每 5 秒輪流\n// 📅 這週一～五使用格：每天一格，左半上午、右半下午／晚上；有課亮橘色、停用紅色、今天框起來\nfunction wkGrid(r) {\n  var L = D.lessons.filter(function (x) { return x.room === r; }), h = \"\";\n  for (var d = 1; d <= 5; d++) {\n    var ds = D.dates[d - 1], hol = D.holidays[ds], cl = closedOn(r, ds).some(function (c) { return !c.pa; });\n    var am = L.some(function (x) { return x.day === d && x.session === \"上午\"; }), pm = L.some(function (x) { return x.day === d && x.session !== \"上午\"; });\n    h += '<b class=\"' + (ds === D.today ? \"td\" : \"\") + (hol ? \" hol\" : cl ? \" cl\" : \"\") + '\"><u>' + DAYS[d] + \"<\/u><i\" + (am ? ' class=\"y\"' : \"\") + \"><\/i><i\" + (pm ? ' class=\"y\"' : \"\") + \"><\/i><\/b>\";\n  }\n  return '<span class=\"wk\">' + h + \"<\/span>\";\n}\n// 高鐵風格的狀態：外面一個方框、裡面一顆圓點（上課中／最後一節／即將上課的點會閃）\nfunction hbox(c, t, blink) {\n  var cc = c.replace(/\\s*hblink\\S*/g, \"\"), tb = /hblink/.test(c) ? \" hblink\" : \"\";\n  return '<span class=\"hst ' + cc + (blink ? \" bl\" : \"\") + '\"><i><\/i><span class=\"hled' + tb + '\">' + t + \"<\/span><\/span>\";\n}\nfunction nextRow(r, L, hs, lab) {\n  var mine = L.filter(function (x) { return x.room === r; }).sort(function (a, b) { return mins(a.from) - mins(b.from); });\n  var x = mine.length ? mine[Math.floor(Date.now() / 5000) % mine.length] : null;\n  var p2 = function (t) { return String(t).length < 5 ? \"0\" + t : t; };\n  var st = x ? lab + x.session + (mine.length > 1 ? \"（\" + mine.length + \"堂）\" : \"\") : lab + \"沒課\";\n  if (hs) return { html: '<div class=\"hr ' + (x ? \"nxr\" : \"off\") + '\" data-room=\"' + esc(r) + '\"><div class=\"ln\"><span class=\"hled rm ' + (x ? \"ho\" : \"\") + '\">' + esc(r) + '<\/span><span class=\"hled ' + (x ? \"ho\" : \"hgy\") + '\">' + esc(x ? x.className : \"\") + \"<\/span>\" +\n    '<span class=\"hseg\" data-off=\"88:88-88:88\"><i' + (x ? \"\" : ' style=\"opacity:.5\"') + \">\" + (x ? p2(x.from) + \"-\" + p2(x.to) : \"&nbsp;\") + \"<\/i><\/span>\" +\n    hbox(x ? \"hnx\" : \"hgy\", esc(st), false) + '<span class=\"hled info ' + (x ? \"hg\" : \"hgy\") + '\">' + esc(x ? x.teacher + \"　\" + (x.course || x.project || \"\") : \"\") + \"<\/span>\" + wkGrid(r) + \"<\/div>\" +\n    '<div class=\"hbar\">' + (x && x.periods && x.periods.length ? x.periods : [0]).map(function () { return \"<s><\/s>\"; }).join(\"\") + \"<\/div><\/div>\", on: !!x };\n  return { html: '<div class=\"r off\" data-room=\"' + esc(r) + '\"><div class=\"rm\">' + esc(r) + '<\/div><div><span class=\"st ' + (x ? \"nx\" : \"off\") + '\"><i><\/i>' + esc(st) + \"<\/span>\" + (x ? '<span class=\"bt\">' + x.from + \"–\" + x.to + \"<\/span>\" : \"\") + \"<\/div>\" +\n    \"<div>\" + (x ? '<div class=\"t\">' + esc(x.className) + \"　\" + esc(x.teacher) + '<\/div><span class=\"s\">' + esc(sub(x)) + \"<\/span>\" : lab + \"沒課\") + \"<\/div>\" +\n    '<div class=\"tm\">' + (x ? x.from + \" – \" + x.to : \"—\") + \"<\/div><\/div>\", on: !!x };\n}\nfunction row(r, L, m, brk) {\n  var mine = L.filter(function (x) { return x.room === r; }).sort(function (a, b) { return mins(a.from) - mins(b.from); });\n  var c = mine.filter(function (x) { return m >= mins(x.from) && m < mins(x.to); });\n  var nx = mine.filter(function (x) { return mins(x.from) > m; })[0];\n  var soon = !c.length && nx && mins(nx.from) - m <= 10;\n  // 最後一節（例如 1～4 節的第 4 節、3～4 節的第 4 節）：轉紅色，提醒快下課了\n  var last = false;\n  if (c.length && !brk) {\n    var lx = c[0], lp = lx.periods || [], ls = lp.length > 1 && D.periods[lp[lp.length - 1] - 1] ? mins(D.periods[lp[lp.length - 1] - 1][0]) : lx.session === \"晚上\" ? mins(lx.to) - 50 : 1e9;\n    last = m >= ls;\n  }\n  var h = '<div class=\"r' + (c.length ? \" on\" : \" off\") + (last ? \" last\" : \"\") + '\" data-room=\"' + esc(r) + '\"><div class=\"rm\">' + esc(r) + \"<\/div>\";\n  if (c.length) {\n    var x = c[0], a = mins(x.from), b = mins(x.to);\n    h += '<div><span class=\"st ' + (brk ? 'brk\"><i><\/i>下課中' : last ? 'last\"><i><\/i>最後一節' : 'on\"><i><\/i>使用中') + '<\/span><span class=\"bt\">' + x.from + '–' + x.to + '<\/span>' + segs(x, m, \"bar bb\") + '<\/div>' +\n      '<div><div class=\"t\">' + esc(x.className) + \"　\" + esc(x.teacher) + (c.length > 1 ? \"　＋\" + (c.length - 1) + \" 堂\" : \"\") + '<\/div><span class=\"s\">' + esc(sub(x)) + \"<\/span><\/div>\" +\n      '<div class=\"tm\">' + x.from + \" – \" + x.to + '<span class=\"s\">還有 ' + Math.ceil(b - m) + ' 分鐘下課<\/span>' + segs(x, m, \"bar\") + '<\/div>';\n  } else {\n    h += '<div><span class=\"st ' + (soon ? \"soon\" : \"off\") + '\"><i><\/i>' + (soon ? \"即將上課\" : \"空閒\") + \"<\/span>\" + (nx ? '<span class=\"bt\">' + nx.from + \" 上課<\/span>\" : \"\") + \"<\/div>\" +\n      \"<div>\" + (nx ? '<div class=\"t\">下一堂　' + esc(nx.teacher) + '<\/div><span class=\"s\">' + esc([nx.className, sub(nx)].filter(Boolean).join(\"｜\")) + \"<\/span>\" : todayIdx() ? \"今日已無課程\" : \"\") + \"<\/div>\" +\n      '<div class=\"tm\">' + (nx ? nx.from + \" 開始\" + (soon ? '<span class=\"s\">' + Math.ceil(mins(nx.from) - m) + \" 分鐘後<\/span>\" : \"\") : \"—\") + \"<\/div>\";\n  }\n  return { html: h + \"<\/div>\", on: !!c.length, soon: !!soon, last: last };\n}\n\n// 📅 這週總課表（&view=week）：第二台電視，主要用來看哪些老師還沒訂貨\nvar VIEW = \"__VIEW__\"; if (VIEW.indexOf(\"__\") === 0) VIEW = (location.search.match(/[?&]view=(week|rotate|live|todo|ann)/) || [])[1] || \"\";\n// 🔁 輪播（&view=rotate，只有一台電視時）：專業教室使用狀態 ↔ 這週總課表，各停 30 秒（網址 &rot=40,20 可以改秒數）\nvar SCR = \"__SCR__\"; if (SCR.indexOf(\"__\") === 0) SCR = \"\";   // 📺 我的螢幕（&view=scr&s=代號）：播哪幾頁、停幾秒在訂貨網改，這裡 1 分鐘內自己換\nvar ONLY = /^(live|todo|ann)$/.test(VIEW) ? VIEW : \"\";   // 一頁一個網址：&view=live／todo／ann 一直停在那一頁（live 鑰匙不對就當一般輪播）\nvar ROT = VIEW === \"rotate\" || !!SCR || !!ONLY; if (ROT) VIEW = \"\";\nvar ROTU = (location.search.match(/[?&]rot=(\\d+),(\\d+)(?:,(\\d+))?(?:,(\\d+))?/) || []).slice(1).map(Number); if (ROTU.length) { if (!(ROTU[0] >= 5 && ROTU[1] >= 5)) ROTU = [30, 30]; if (!(ROTU[2] >= 5)) ROTU[2] = 20; if (!(ROTU[3] >= 5)) ROTU[3] = 15; } else ROTU = null;   // 網址有 &rot=… 就照網址；沒有就照訂貨網「系統設定 → 🔁 電視輪播設定」\nfunction rotS(i) { if (ROTU) return ROTU[i]; var r = D && D.rot; return r && r[i] != null ? r[i] : [30, 30, 20, 15][i]; }   // 0＝不放這頁\nvar ROTV = [\"\", \"week\", \"todo\", \"ann\"];\nvar LIVE = \"__LIVE__\"; if (LIVE.indexOf(\"__\") === 0) LIVE = \"\"; if (SCR) LIVE = SCR; if (ONLY === \"live\" && !LIVE) ONLY = \"\";   // 📡 即時狀態的鑰匙（網址 &k=…，伺服器檢查過才會填）：有的話第二頁多「即時狀態」四格\nvar LV = null, lvMs = 0, lvK = null, rotT = 0;\n// 📺 我的螢幕：[[頁, 秒], …]\nvar scrLast = \"\", GONE = false, RED = null, LGF = null, lgBusy = false, popT = 0;\nfunction scrP() { return (D && D.scr && D.scr.pages) || []; }\nfunction scrHas(v) { return scrP().some(function (p) { return p[0] === v; }); }\nfunction scrPop() { return !!(D && D.scr && D.scr.pop); }\n// 🚦 警示燈那一頁（也負責「老師送料單」的大字和語音）：放在背後，輪到、有新料單才顯示\nfunction lgFrame() {\n  var need = scrHas(\"lights\") || scrPop();\n  if (!need) { if (LGF) { LGF.remove(); LGF = null; } RED = null; return; }\n  if (LGF || lgBusy) return;\n  lgBusy = true;\n  google.script.run.withSuccessHandler(function (h) {\n    lgBusy = false; if (!h || h.indexOf(\"<\/html>\") < 0 || LGF) return;\n    var f = document.createElement(\"iframe\"); f.className = \"lgf\"; f.id = \"lgf\"; f.allow = \"autoplay; screen-wake-lock\";\n    f.srcdoc = h.replace(\"<head>\", \"<head><script>var google = parent.google, SCRF = 1;<\\/script>\");\n    LGF = f; document.body.appendChild(f); if (VIEW === \"lights\") render();\n  }).withFailureHandler(function () { lgBusy = false; }).getLightsPage(SCR);\n}\n// 警示燈頁每分鐘讀到新的燈號就告訴這裡：有哪一項的紅燈變多了 → 馬上跳到警示燈，至少停 60 秒\nfunction scrRed(cats) {\n  var K = {}; (cats || []).forEach(function (c) { if (c.lv === \"r\") K[c.k] = c.red || 1; });\n  var nw = RED && Object.keys(K).some(function (k) { return K[k] > (RED[k] || 0); }); RED = K;\n  if (nw && scrHas(\"lights\")) rotGo(\"lights\", 60);\n}\nfunction scrSub(on) {   // 新料單的大字：蓋在最上面，關掉就回到原本那一頁\n  clearTimeout(popT);\n  if (on) document.body.classList.add(\"lgp\"); else popT = setTimeout(function () { document.body.classList.remove(\"lgp\"); }, 900);\n}\nfunction scrVoice() { try { LGF.contentDocument.getElementById(\"snd\").click(); } catch (e) {} setTimeout(scrVoiceShow, 500); }\nfunction scrVoiceShow() { var b = $(\"scrSnd\"), on = false; if (!b) return; try { on = !LGF.contentDocument.getElementById(\"snd\").classList.contains(\"off\"); } catch (e) {} b.textContent = on ? \"🔊 語音開著\" : \"🔇 點一下開語音\"; b.style.display = scrPop() ? \"\" : \"none\"; }\nfunction scrPing() {   // 每分鐘：我還開著（訂貨網顯示「播放中」）＋內容有沒有改\n  google.script.run.withSuccessHandler(function (r) { checkVer(r.ver); if (r.sig !== scrLast) load(); }).withFailureHandler(function () {}).getScreenPing(SCR);\n}\nfunction scrGone() { GONE = true; clearTimeout(rotT); document.body.classList.remove(\"lgv\", \"lgp\", \"xv\"); if (LGF) { LGF.remove(); LGF = null; } var b = $(\"rotBar\"); if (b) b.style.display = \"none\"; $(\"board\").innerHTML = '<div class=\"msg\">這台螢幕在訂貨網被刪掉了<br>請到「系統設定 → 電視和看板 → 我的螢幕」重新複製網址<\/div>'; }\nfunction rotSec(v) { if (ONLY) return 60000; if (SCR && v !== null) { var sp = scrP().filter(function (p) { return p[0] === v; })[0]; if (sp) return sp[1] * 1000; } if (v === \"live\" || v === \"lights\") return 30000; var x = xPage(v); return x ? x.sec * 1000 : rotS(Math.max(0, ROTV.indexOf(v))) * 1000; }\n// 🌐 別的網頁（系統設定「🌐 輪播加別的網頁」）：v＝\"x0\"、\"x1\"…；網頁先在背後載好，輪到才顯示\nfunction xPage(v) { return /^x\\d$/.test(v || \"\") && D && D.pages ? D.pages[+v.slice(1)] : null; }\nfunction xFrames() {\n  var P = (D && D.pages) || [], top = document.querySelector(\".top\").getBoundingClientRect().bottom;\n  [].slice.call(document.querySelectorAll(\".xf\")).forEach(function (f) { if (!P.some(function (p) { return p.url === f.dataset.u; })) f.remove(); });\n  P.forEach(function (p, i) {\n    var f = document.querySelector('.xf[data-i=\"' + i + '\"]');\n    if (f && f.dataset.u !== p.url) { f.remove(); f = null; }\n    if (!f) { f = document.createElement(\"iframe\"); f.className = \"xf\"; f.dataset.i = i; f.dataset.u = p.url; f.src = p.url; f._t = Date.now(); document.body.appendChild(f); }\n    else if (Date.now() - f._t > 30 * 60000 && VIEW !== \"x\" + i) { f.src = p.url; f._t = Date.now(); }   // 30 分鐘重新載入一次（課表有改才看得到）\n    f.style.top = top + \"px\"; f.style.height = Math.max(100, innerHeight - top) + \"px\";\n  });\n}\nfunction setView(v, sec) {\n  VIEW = v; var xp = xPage(v); document.body.classList.toggle(\"wkv\", v === \"week\" || v === \"todo\" || v === \"ann\" || v === \"live\" || v === \"lights\" || !!xp); document.body.classList.toggle(\"xv\", !!xp); document.body.classList.toggle(\"lgv\", v === \"lights\");\n  [].slice.call(document.querySelectorAll(\".xf\")).forEach(function (f) { f.classList.toggle(\"on\", v === \"x\" + f.dataset.i); });\n  var t = xp ? (xp.title || \"課表\") : v === \"week\" ? \"專業教室總課表\" : v === \"live\" ? \"即時狀態\" : v === \"lights\" ? \"警示燈\" : v === \"todo\" ? \"待辦事項\" : v === \"ann\" ? \"公告\" : \"專業教室使用狀態\";\n  document.querySelector(\".tt b\").textContent = t; document.title = t;\n  var b = $(\"rotBar\"); if (b) { b.style.animation = \"none\"; void b.offsetWidth; b.style.animation = \"rotb \" + (sec || rotSec(v) / 1000) + \"s linear forwards\"; b.style.visibility = SCR && scrP().length < 2 ? \"hidden\" : \"\"; }\n  render();\n}\n// 輪播順序：使用狀態 → 總課表 → 📝 待辦（沒有待辦就跳過）\nfunction rotNext() {\n  if (!ROT) return;\n  if (ONLY) return rotGo(ONLY);\n  if (SCR) {\n    var Q = scrP().map(function (p) { return p[0]; }), q = Q.indexOf(VIEW), n = 0; if (!Q.length || GONE) return;\n    do { q = (q + 1) % Q.length; n++; } while (n < Q.length && ((Q[q] === \"todo\" && !(D.todo && D.todo.length)) || (Q[q] === \"ann\" && !(D.ann && D.ann.length))));   // 沒有待辦／公告就跳過\n    return rotGo(Q[q]);\n  }\n  var L = (LIVE ? [\"\", \"live\", \"week\", \"todo\", \"ann\"] : ROTV).concat(((D && D.pages) || []).map(function (p, i) { return \"x\" + i; }));\n  var v = L[(L.indexOf(VIEW) + 1) % L.length];\n  for (var k = 0; k < L.length && ((ROTV.indexOf(v) >= 0 && !rotS(ROTV.indexOf(v))) || (v === \"todo\" && !(D && D.todo && D.todo.length)) || (v === \"ann\" && !(D && D.ann && D.ann.length))); k++) v = L[(L.indexOf(v) + 1) % L.length];   // 沒有待辦／公告就跳過\n  rotGo(v);\n}\nfunction rotGo(v, min) { var sec = Math.max(rotSec(v) / 1000, min || 3); setView(v, sec); clearTimeout(rotT); rotT = setTimeout(rotNext, sec * 1000); }\n// 📡 每 20 秒拿一次；有老師送不出去、或有新的聊聊，馬上跳到這一頁\nfunction lvLoad() {\n  if (SCR && !scrHas(\"live\")) { lvK = null; return; }\n  var t = Date.now();\n  google.script.run.withSuccessHandler(function (r) {\n    lvMs = Date.now() - t; LV = r;\n    var K = {}; r.people.forEach(function (x) { if (x.lv === \"r\") K[\"r\" + x.n] = 1; }); r.chats.forEach(function (x) { if (x.wait) K[\"c\" + x.n + x.id] = 1; });\n    var nw = lvK && Object.keys(K).some(function (k) { return !lvK[k]; }); lvK = K;\n    if (nw && VIEW !== \"live\") rotGo(\"live\"); else if (VIEW === \"live\") render();\n  }).withFailureHandler(function () { lvMs = -1; if (VIEW === \"live\") render(); }).getLiveBoard(LIVE);\n}\n// 還沒訂的課（這週還沒上的＋下週）：跟總課表那一頁算法一樣\nfunction noOrd() {\n  var K = {}, m = nowM(), no = function (x) { return !(x.src === \"訂單\" || x.st === \"ordered\" || x.st === \"skipped\" || x.st === \"holiday\" || !x.teacher); };\n  [[D.dates, D.lessons], D.nw ? [D.nw.dates, D.nw.lessons] : [[], []]].forEach(function (w) { w[1].forEach(function (x) {\n    var ds = w[0][x.day - 1]; if (!ds || D.holidays[ds] || !no(x) || closedOn(x.room, ds).some(function (c) { return !c.pa; })) return;\n    if (ds < D.today || (ds === D.today && SESK[x.session] < SESK[wkSes(m)])) return;\n    K[[x.teacher, ds, x.session, x.room].join(\"|\")] = 1;\n  }); });\n  return Object.keys(K).length;\n}\nfunction renderLive() {\n  var now = new Date(Date.now() + off), m = nowM(), r = LV, t = function (c, s) { return '<em class=\"' + c + '\">' + s + \"<\/em>\"; };\n  $(\"hh\").textContent = pad(now.getHours()); $(\"mm\").textContent = pad(now.getMinutes());\n  document.body.classList.toggle(\"dim\", m >= 22 * 60 || m < 6 * 60 + 30);\n  setHTML(\"per\", \"<b>\" + (now.getMonth() + 1) + \"/\" + now.getDate() + \"（\" + DAYS[now.getDay()] + \"）<\/b>\");\n  var h = '<div class=\"lv4\">';\n  if (!r) h += '<section style=\"grid-column:1/-1;grid-row:1/-1\"><div class=\"none\">' + (lvMs < 0 ? \"即時狀態讀取失敗，等一下會再試\" : \"載入中…\") + \"<\/div><\/section>\";\n  else {\n    var P = r.people, on = P.filter(function (x) { return x.lv !== \"o\"; }), bad = on.filter(function (x) { return x.lv === \"r\"; }).length, s = r.stat, w = r.wait;\n    var more = function (n, u) { return n > 0 ? '<div class=\"mo\">…還有 ' + n + \" \" + u + \"<\/div>\" : \"\"; };\n    h += \"<section><h3>誰在線上\" + (bad ? t(\"R\", bad + \" 位卡住了\") : t(on.length ? \"G\" : \"D\", on.length + \" 位在線上\")) + '<\/h3><div class=\"bd\">' + (P.length ? P.slice(0, 5).map(function (x) {\n      return '<div class=\"ln p' + (x.lv === \"o\" ? \" off\" : \"\") + '\"><i class=\"' + { r: \"R\", y: \"Y\", g: \"G\", o: \"D\" }[x.lv] + '\"><\/i><b>' + esc(x.n) + \"<\/b><span>\" + (x.lv === \"o\" ? \"最後在：\" : \"\") + esc(x.v) + (x.f ? '<small class=\"R\">送出失敗 ' + x.f + \" 次\" + (x.w ? \"：\" + esc(x.w) : \"\") + \"<\/small>\" : \"\") + '<\/span><span class=\"tg ' + (x.lv === \"r\" ? 'R\">卡住了' : x.lv === \"y\" ? 'Y\">' + x.i + \" 分沒動\" : x.lv === \"g\" ? 'G\">操作中' : 'D\">' + esc(x.e) + \" 離開\") + \"<\/span><\/div>\";\n    }).join(\"\") + more(P.length - 5, \"位\") : '<div class=\"none\">現在沒有老師在線上<\/div>') + \"<\/div><\/section>\";\n    h += \"<section><h3>老師傳的聊聊\" + (w ? t(\"Y\", w + \" 則還沒回\") : t(\"G\", \"都回了\")) + '<\/h3><div class=\"bd\">' + (r.chats.length ? r.chats.slice(0, 3).map(function (x) {\n      return '<div class=\"c' + (x.wait ? \"\" : \" ok\") + '\"><div><u class=\"' + (x.wait ? 'Y\">' + esc(x.ago) : 'D\">✓ 回了') + \"<\/u><b>\" + esc(x.n) + \"<\/b><\/div><div>\" + esc(x.text) + \"<\/div>\" + (x.ref ? \"<div><small>📋 \" + esc(x.ref) + \"<\/small><\/div>\" : \"\") + \"<\/div>\";\n    }).join(\"\") + more(r.chats.length - 3, \"位\") : '<div class=\"none\">最近沒有老師傳訊息<\/div>') + \"<\/div><\/section>\";\n    var ok = lvMs >= 0 && s.rcv !== \"bad\" && !s.err, AL = s.r.map(function (x) { return [\"R\", x]; }).concat(s.y.map(function (x) { return [\"Y\", x]; }));\n    h += \"<section><h3>程式狀態\" + (ok ? t(\"G\", \"運作正常\") : t(\"R\", \"有問題\")) + '<\/h3><div class=\"bd\"><div class=\"kv\"><div>訂貨網<b class=\"' + (lvMs < 0 ? 'R\">連不上' : 'G\">● 正常 ' + (lvMs / 1000).toFixed(1) + \" 秒\") + \"<\/b><\/div><div>驗收核銷網<b class=\\\"\" + (s.rcv === \"bad\" ? 'R\">打不開' : s.rcv ? 'G\">● 正常 ' + s.rcv + \" 秒\" : 'D\">沒有設定') + '<\/b><\/div><div>今天程式錯誤<b class=\"' + (s.err ? \"R\" : \"G\") + '\">' + s.err + ' 筆<\/b><\/div><div>警示燈<b><span class=\"' + (s.r.length ? \"R\" : \"D\") + '\">● ' + s.r.length + '<\/span>　<span class=\"' + (s.y.length ? \"Y\" : \"D\") + '\">● ' + s.y.length + '<\/span><\/b><\/div><\/div><div class=\"al\">' + (AL.length ? AL.slice(0, 3).map(function (x) { return '<div><span class=\"' + x[0] + '\">●<\/span> ' + esc(x[1]) + \"<\/div>\"; }).join(\"\") + more(AL.length - 3, \"件\") : '<div class=\"D\">沒有要處理的事<\/div>') + \"<\/div><\/div><\/section>\";\n    var no = noOrd();\n    h += \"<section><h3>今天訂貨\" + (s.wait ? t(\"Y\", s.wait + \" 張待審核\") : t(\"G\", \"都審核了\")) + '<\/h3><div class=\"bd\"><div class=\"n3\"><div>今天送出<b class=\"G\">' + s.sent + '<\/b>張<\/div><div>待審核<b class=\"' + (s.wait ? \"Y\" : \"G\") + '\">' + s.wait + '<\/b>張<\/div><div>還沒訂的課<b class=\"' + (no ? \"R\" : \"G\") + '\">' + no + \"<\/b>堂<\/div><\/div>\" + (s.list && s.list.length ? s.list.slice(0, 4).map(function (x) {\n      return '<div class=\"ln o4\"><span class=\"Y\">' + esc(x.t) + \"<\/span><b>\" + esc(x.who) + \"<\/b><span>\" + esc(x.txt) + '<\/span><span class=\"tg ' + (x.st === \"待處理\" ? 'Y\">待審核' : x.st === \"已取消\" ? 'D\">已取消' : 'G\">' + esc(x.st)) + \"<\/span><\/div>\";\n    }).join(\"\") + more(s.sent - 4, \"張\") : '<div class=\"ln D\" style=\"text-align:center\">今天還沒有老師送料單<\/div>') + \"<\/div><\/section>\";\n  }\n  h += \"<\/div>\";\n  var bd = $(\"board\"), sz = innerWidth + \"x\" + innerHeight;\n  if (bd._h === h && bd._sz === sz) return;\n  bd.innerHTML = h; bd._h = h; bd._sz = sz;\n  var els = [].slice.call(bd.querySelectorAll(\".lv4 section\"));   // 放不下的那一格自己縮小字\n  els.forEach(function (e) { var i = e.querySelector(\".bd\"); if (!i) return; var f = parseFloat(getComputedStyle(i).fontSize), mn = f * 0.66; for (var k = 0; k < 12 && i.scrollHeight > i.clientHeight + 1 && f > mn; k++) { f *= 0.95; i.style.fontSize = f + \"px\"; } });\n}\nfunction todoDays(due) { return Math.round((new Date(due.replace(/-/g, \"/\")) - new Date(D.today.replace(/-/g, \"/\"))) / 864e5); }\nfunction L0() { var a = 0, b = 0; (D.todo || []).forEach(function (x) { if (!x.due) return; var n = todoDays(x.due); if (n <= 0) a++; else if (n <= 3) b++; }); return [a, b]; }\n// 📝 待辦事項（輪播第三頁）：管理者在訂貨網「系統設定 → 📝 看板待辦事項」打的，還沒做完的；到期日早的在前面\nfunction renderTodo() {\n  var now = new Date(Date.now() + off), m = nowM();\n  $(\"hh\").textContent = pad(now.getHours()); $(\"mm\").textContent = pad(now.getMinutes());\n  document.body.classList.toggle(\"dim\", m >= 22 * 60 || m < 6 * 60 + 30);\n  var lt = L0(), late = lt[0], soon = lt[1];\n  var ugN = (D.todo || []).filter(function (x) { return x.urgent; }).length;\n  setHTML(\"per\", \"<b>待辦 \" + (D.todo || []).length + \" 件<\/b>\" + (ugN ? '<span class=\"tdn\">急件 ' + ugN + \" 件<\/span>\" : late ? '<span class=\"tdn\">過期／今天 ' + late + \" 件<\/span>\" : soon ? \"3 天內到期 \" + soon + \" 件\" : (now.getMonth() + 1) + \"/\" + now.getDate() + \"（\" + DAYS[now.getDay()] + \"）\"));\n  var L = D.todo || [], td = new Date(D.today.replace(/-/g, \"/\")), h = '<div class=\"tdv\" id=\"tdv\"><h2>📝 待辦事項<small>' + L.length + ' 件還沒做完<\/small><\/h2>';\n  if (!L.length) h += '<div class=\"none\">目前沒有待辦事項 🎉<\/div>';\n  // 👥 有分「誰要做」：照人分組，每組前面一行名字\n  var OW = D.todoOwners || [], oi = function (x) { var i = OW.indexOf(x.who); return i < 0 ? 99 : i; }, lastW = null;\n  if (OW.length) L = L.slice().sort(function (a, b) { return oi(a) - oi(b); });\n  if (L.length) h += '<ol>' + L.map(function (x) {\n    var gh = \"\";\n    if (OW.length && x.who !== lastW) { lastW = x.who; var n0 = L.filter(function (y) { return y.who === x.who; }).length; gh = '<li class=\"grp\">👤 ' + esc(x.who || \"其他\") + '<small>' + n0 + ' 件<\/small><\/li>'; }\n    var c = \"\", tag = \"\";\n    if (x.due) {\n      var n = todoDays(x.due), md = mdOf(x.due) + \"（\" + DAYS[new Date(x.due.replace(/-/g, \"/\")).getDay()] + \"）\";\n      if (n < 0) { c = \"late\"; tag = md + \" 已過 \" + (-n) + \" 天\"; } else if (n === 0) { c = \"late\"; tag = \"今天到期\"; } else if (n <= 3) { c = \"soon\"; tag = md + \" 還有 \" + n + \" 天\"; } else tag = md + \" 前\";\n    }\n    return gh + '<li class=\"' + c + (x.urgent ? \" ugi\" : \"\") + '\"><i><\/i>' + (x.urgent ? '<b class=\"ug\">急件<\/b>' : '') + '<span>' + esc(x.text) + '<\/span>' + (tag ? '<em>' + tag + '<\/em>' : '') + '<\/li>';\n  }).join(\"\") + '<\/ol>';\n  h += '<\/div>';\n  var bd = $(\"board\"), sz = innerWidth + \"x\" + innerHeight;\n  if (bd._h === h && bd._sz === sz) return;\n  bd.innerHTML = h; bd._h = h; bd._sz = sz;\n  var ol = bd.querySelector(\"#tdv ol\"); if (ol) { var f = parseFloat(getComputedStyle($(\"tdv\")).fontSize); var mn = Math.max(14, innerHeight * 0.026);\n    for (var k = 0; k < 30 && ol.scrollHeight > ol.clientHeight + 1 && f > mn; k++) { f = Math.max(mn, f * 0.93); $(\"tdv\").style.fontSize = f + \"px\"; }\n    // 字縮到最小還是放不下：後面的收起來，最後一行寫「…還有 N 件」\n    if (ol.scrollHeight > ol.clientHeight + 1) { var more = document.createElement(\"li\"); more.className = \"more\"; ol.appendChild(more); var hid = 0;\n      while (ol.children.length > 2 && ol.scrollHeight > ol.clientHeight + 1) { ol.removeChild(more.previousSibling); hid++; more.innerHTML = \"<span>…還有 \" + hid + \" 件<\/span>\"; } } }\n}\n// 📢 公告（輪播第四頁）：老師用手機待辦網址發的，大字顯示；好幾則就排在一起，新的在前面\nfunction renderAnn() {\n  var now = new Date(Date.now() + off), m = nowM();\n  $(\"hh\").textContent = pad(now.getHours()); $(\"mm\").textContent = pad(now.getMinutes());\n  document.body.classList.toggle(\"dim\", m >= 22 * 60 || m < 6 * 60 + 30);\n  var L = D.ann || [];\n  setHTML(\"per\", \"<b>公告 \" + L.length + \" 則<\/b>\" + (now.getMonth() + 1) + \"/\" + now.getDate() + \"（\" + DAYS[now.getDay()] + \"）\");\n  var h = '<div class=\"anv\" id=\"anv\"><h2>📢 公告<\/h2><div class=\"anl\">' + (L.length ? L.map(function (x) {\n    return '<div class=\"ani\"><div class=\"ant\">' + esc(x.text) + '<\/div><div class=\"anm\">' + esc(x.by) + '・' + esc(mdOf(x.at.slice(0, 10))) + ' 發布' + (x.until ? '・顯示到 ' + esc(mdOf(x.until)) : '') + '<\/div><\/div>';\n  }).join(\"\") : '<div class=\"none\">目前沒有公告<\/div>') + '<\/div><\/div>';\n  var bd = $(\"board\"), sz = innerWidth + \"x\" + innerHeight;\n  if (bd._h === h && bd._sz === sz) return;\n  bd.innerHTML = h; bd._h = h; bd._sz = sz;\n  var l = bd.querySelector(\"#anv .anl\"); if (l) { var f = parseFloat(getComputedStyle($(\"anv\")).fontSize), mn = Math.max(14, innerHeight * 0.024);\n    for (var k = 0; k < 40 && l.scrollHeight > l.clientHeight + 1 && f > mn; k++) { f = Math.max(mn, f * 0.93); $(\"anv\").style.fontSize = f + \"px\"; } }\n}\nfunction wkSes(m) { return m < mins(D.periods[4][0]) - 5 ? \"上午\" : m < mins(D.night[0]) - 5 ? \"下午\" : \"晚上\"; }\nvar SESK = { \"上午\": 0, \"下午\": 1, \"晚上\": 2 }, SESL = { \"上午\": \"上\", \"下午\": \"下\", \"晚上\": \"夜\" };\n// 這堂課的訂貨狀態：ok＝有訂單；no＝還沒訂（還沒上）；ps＝已經上完、沒有訂單（不用催了）\nfunction wkSt(X, ds, ses, m) {\n  if (!X.length) return \"\";\n  if (X.every(function (x) { return x.st === \"skipped\" || x.st === \"holiday\"; })) return \"nr\";   // 不用訂貨的課\n  if (X.every(function (x) { return x.src === \"訂單\" || x.st === \"ordered\" || x.st === \"skipped\" || x.st === \"holiday\"; })) return \"ok\";\n  return ds < D.today || (ds === D.today && SESK[ses] < SESK[wkSes(m)]) ? \"ps\" : \"no\";\n}\nfunction fitBox(el, min) { var f = parseFloat(getComputedStyle(el).fontSize); for (var k = 0; k < 30 && el.scrollHeight > el.clientHeight + 1 && f > min; k++) { f *= 0.94; el.style.fontSize = f + \"px\"; } }\nfunction renderWeek() {\n  var now = new Date(Date.now() + off), m = nowM(), t = todayIdx(), cs = wkSes(m);\n  $(\"hh\").textContent = pad(now.getHours()); $(\"mm\").textContent = pad(now.getMinutes());\n  document.body.classList.toggle(\"dim\", m >= 22 * 60 || m < 6 * 60 + 30);\n  var rooms = D.rooms, SES = [[\"上午\", \"上\"], [\"下午\", \"下\"], [\"晚上\", \"夜\"]], h = '<div class=\"wv\"><div class=\"wvm\" id=\"wvm\"><table class=\"wt\" id=\"wt\"><thead><tr><th><\/th>';\n  var todo = {}, nTodo = 0;   // 還沒訂貨：老師 → 哪幾堂\n  var addTodo = function (X, ds, ses, r) {\n    X.forEach(function (x) {\n      if (x.src === \"訂單\" || x.st === \"ordered\" || x.st === \"skipped\" || x.st === \"holiday\" || !x.teacher) return;\n      var k = x.teacher; if (!todo[k]) todo[k] = { first: ds + SESK[ses], items: [] };\n      var it = mdOf(ds) + DAYS[new Date(ds.replace(/-/g, \"/\")).getDay()] + SESL[ses] + \" \" + r;\n      if (todo[k].items.indexOf(it) < 0) { todo[k].items.push(it); nTodo++; if (ds + SESK[ses] < todo[k].first) { todo[k].first = ds + SESK[ses]; todo[k].items.unshift(todo[k].items.pop()); } }\n    });\n  };\n  D.dates.forEach(function (ds, i) {\n    var hol = D.holidays[ds];\n    h += '<th class=\"' + (ds === D.today ? \"td\" : \"\") + (hol ? \" hol\" : \"\") + '\">週' + DAYS[i + 1] + \"<small>\" + mdOf(ds) + (ds === D.today ? \" 今天\" : hol ? \" \" + esc(hol) : \"\") + \"<\/small><\/th>\";\n  });\n  h += \"<\/tr><\/thead><tbody>\";\n  var lines = 0;\n  rooms.forEach(function (r) {\n    var RL = D.lessons.filter(function (x) { return x.room === r; }), ss = SES.filter(function (s, k) { return k < 2 || RL.some(function (x) { return x.session === \"晚上\"; }); });\n    lines += ss.length;\n    h += '<tr data-n=\"' + ss.length + '\"><th>' + esc(r) + \"<\/th>\";\n    D.dates.forEach(function (ds, i) {\n      var hol = D.holidays[ds], cl = closedOn(r, ds).filter(function (c) { return !c.pa; })[0], td = ds === D.today;\n      h += '<td class=\"' + (td ? \"td\" : \"\") + (hol ? \" hol\" : cl ? \" cl\" : \"\") + '\">';\n      if (cl && !hol) h += '<div class=\"cw\">' + esc(cl.word || \"停用\") + \"<\/div>\";\n      else ss.forEach(function (s) {\n        var X = hol ? [] : RL.filter(function (x) { return x.day === i + 1 && x.session === s[0]; }), tx = [], st = wkSt(X, ds, s[0], m);\n        X.forEach(function (x) { var k = [x.teacher, x.className].filter(Boolean).join(\" \"); if (k && tx.indexOf(k) < 0) tx.push(k); });\n        if (st === \"no\") addTodo(X, ds, s[0], r);\n        h += '<div class=\"s' + (X.length ? \" y \" + st : \"\") + '\"><b>' + s[1] + \"<\/b><span>\" + esc(tx.join(\"／\")) + \"<\/span>\" + (st === \"ok\" ? \"<em>✓<\/em>\" : st === \"no\" ? \"<em>未訂<\/em>\" : \"\") + \"<\/div>\";\n      });\n      h += \"<\/td>\";\n    });\n    h += \"<\/tr>\";\n  });\n  h += '<\/tbody><\/table><\/div><div class=\"wvs\">';\n  // 下週的課也算進「還沒訂貨」\n  var W = D.nw, nh = \"\";\n  if (W) {\n    nh += '<div class=\"bx nw\" id=\"nwb\"><h3>下週 ' + mdOf(W.dates[0]) + \" – \" + mdOf(W.dates[4]) + '<\/h3><table class=\"nt\" id=\"nt\"><thead><tr><th><\/th>';\n    W.dates.forEach(function (ds, i) { nh += '<th class=\"' + (D.holidays[ds] ? \"hol\" : \"\") + '\">' + DAYS[i + 1] + \"<\/th>\"; });\n    nh += \"<\/tr><\/thead><tbody>\";\n    rooms.forEach(function (r) {\n      nh += \"<tr><th>\" + esc(r) + \"<\/th>\";\n      W.dates.forEach(function (ds, i) {\n        var hol = D.holidays[ds], cl = closedOn(r, ds).some(function (c) { return !c.pa; });\n        var X = hol || cl ? [] : W.lessons.filter(function (x) { return x.room === r && x.day === i + 1; });\n        var am = X.filter(function (x) { return x.session === \"上午\"; }), pm = X.filter(function (x) { return x.session !== \"上午\"; });\n        addTodo(am, ds, \"上午\", r); addTodo(pm.filter(function (x) { return x.session === \"下午\"; }), ds, \"下午\", r); addTodo(pm.filter(function (x) { return x.session === \"晚上\"; }), ds, \"晚上\", r);\n        var c = function (Y) { return !Y.length ? \"\" : Y.every(function (x) { return x.st === \"skipped\" || x.st === \"holiday\"; }) ? \"\" : Y.every(function (x) { return x.src === \"訂單\" || x.st === \"ordered\" || x.st === \"skipped\" || x.st === \"holiday\"; }) ? \"ok\" : \"no\"; };\n        nh += '<td class=\"' + (hol ? \"hol\" : cl ? \"cl\" : \"\") + '\"><i class=\"' + c(am) + '\"><\/i><i class=\"' + c(pm) + '\"><\/i><\/td>';\n      });\n      nh += \"<\/tr>\";\n    });\n    nh += '<\/tbody><\/table><div class=\"lg\"><i class=\"ok\"><\/i>已訂　<i class=\"no\"><\/i>還沒訂<\/div><\/div>';\n  }\n  var T = Object.keys(todo).sort(function (a, b) { return todo[a].first < todo[b].first ? -1 : todo[a].first > todo[b].first ? 1 : 0; });\n  h += '<div class=\"bx td2\" id=\"tdb\"><h3>🔔 還沒訂貨 <span>' + T.length + \" 位老師・\" + nTodo + \" 堂<\/span><\/h3>\";\n  // 一位老師一行：最近一堂（日期、上下午、教室）＋總共幾堂；放不下的寫「還有 N 位」\n  h += T.length ? '<ul id=\"tdl\">' + T.map(function (k) { var n = todo[k].items.length; return \"<li><b>\" + esc(k) + \"<\/b><span>\" + esc(todo[k].items[0]) + \"<\/span>\" + (n > 1 ? \"<em>共 \" + n + \" 堂<\/em>\" : \"\") + \"<\/li>\"; }).join(\"\") + \"<\/ul>\" : '<div class=\"no\">這週、下週的課都訂好了 👍<\/div>';\n  h += \"<\/div>\";\n  h += nh + \"<\/div><\/div>\";\n  if ($(\"board\")._h !== h || $(\"board\")._sz !== innerWidth + \"x\" + innerHeight) { $(\"board\").innerHTML = h; $(\"board\")._h = h; $(\"board\")._sz = innerWidth + \"x\" + innerHeight; } else return;   // 沒變就不重畫、不重算字大小\n  setHTML(\"per\", \"<b>這週課表<\/b>\" + mdOf(D.dates[0]) + \" – \" + mdOf(D.dates[4]) + (nTodo ? '　<span class=\"tdn\">未訂 ' + nTodo + \" 堂<\/span>\" : \"\"));\n  // 字跟著格子大小縮放：表格高度分給每一行（有夜間課的教室多一行）\n  var box = $(\"wvm\"), wt = $(\"wt\"), H = box.clientHeight, Wd = box.clientWidth, lh = H / (lines + 1.9), rs = wt.tBodies[0].rows;\n  var fit = function () {\n    var fs = Math.max(8, Math.min(lh * 0.74, (Wd / 5.7) / 8));\n    wt.style.fontSize = fs + \"px\";\n    [].forEach.call(rs, function (tr) { tr.style.height = (+tr.dataset.n * lh) + \"px\"; [].forEach.call(tr.querySelectorAll(\".s\"), function (d) { d.style.height = (lh * 0.92) + \"px\"; }); });\n  };\n  fit();\n  for (var k = 0; k < 20 && wt.offsetHeight > H; k++) { lh *= 0.96; fit(); }\n  var nb = $(\"nwb\"), nt = $(\"nt\");\n  if (nb && nt) {\n    var av = nb.getBoundingClientRect().bottom - nt.getBoundingClientRect().top - parseFloat(getComputedStyle(nb).paddingBottom) - nb.querySelector(\".lg\").offsetHeight - 6, nf = Math.min(av / (rooms.length + 1.6) / 1.2, nb.clientWidth / 14);\n    nt.style.fontSize = nf + \"px\";\n    for (var j = 0; j < 20 && nt.offsetHeight > av; j++) { nf *= 0.95; nt.style.fontSize = nf + \"px\"; }\n  }\n  var tb = $(\"tdb\"), ul = $(\"tdl\");\n  if (ul) {   // 字最小縮到 1.9vmin，還放不下就把後面的老師收成「還有 N 位」\n    fitBox(tb, Math.max(10, innerHeight * 0.019));\n    var hid = 0, mo = null;\n    while (tb.scrollHeight > tb.clientHeight + 1 && ul.children.length > 2) {\n      if (!mo) { mo = document.createElement(\"li\"); mo.className = \"more\"; ul.appendChild(mo); }\n      ul.removeChild(mo.previousSibling); hid++; mo.textContent = \"…還有 \" + hid + \" 位老師\";\n    }\n  }\n}\n// 🐢 電視盒比較慢：進度條用 transform 慢慢長（不用重畫整個看板），CSS 變數沒變就不設（避免整頁重新排版，時鐘、跑馬燈才不會卡）\n// 只換有變的地方（例如每 5 秒輪流顯示的課名），不整個重畫：電視盒重畫整頁會讓時鐘、跑馬燈卡一下\nfunction patchEl(o, n) {\n  if (o.nodeType !== n.nodeType || o.nodeName !== n.nodeName) { o.parentNode.replaceChild(n, o); return; }\n  if (o.nodeType === 3) { if (o.data !== n.data) o.data = n.data; return; }\n  if (o.nodeType !== 1) return;\n  var keep = o.hasAttribute(\"data-a\");   // 進度條的 transform 是 bars() 設的，保留\n  [].slice.call(n.attributes).forEach(function (a) { if (o.getAttribute(a.name) !== a.value) o.setAttribute(a.name, a.value); });\n  [].slice.call(o.attributes).forEach(function (a) { if (!n.hasAttribute(a.name) && !(keep && a.name === \"style\")) o.removeAttribute(a.name); });\n  var oc = o.childNodes, nc = n.childNodes;\n  if (oc.length !== nc.length) { o.innerHTML = n.innerHTML; return; }\n  for (var i = nc.length - 1; i >= 0; i--) patchEl(oc[i], nc[i]);\n}\nfunction patchHTML(el, h) {\n  if (!el.firstChild) { el.innerHTML = h; return; }\n  var t = document.createElement(el.tagName); t.innerHTML = h;\n  if (t.childNodes.length !== el.childNodes.length) { el.innerHTML = h; return; }\n  for (var i = t.childNodes.length - 1; i >= 0; i--) patchEl(el.childNodes[i], t.childNodes[i]);\n}\nfunction bars(m) {\n  [].forEach.call(document.querySelectorAll(\"#board b[data-a]\"), function (e) {\n    var a = +e.dataset.a, b = +e.dataset.b, p = e.dataset.z ? 0 : Math.max(0, Math.min(1, (m - a) / (b - a))), v = \"scaleX(\" + p.toFixed(3) + \")\";\n    if (e._v !== v) { e.style.transform = v; e._v = v; }\n  });\n}\nfunction setVar(k, v) { var b = $(\"board\"); b._vars = b._vars || {}; if (b._vars[k] !== v) { b._vars[k] = v; b.style.setProperty(k, v); } }\nfunction setHTML(id, h) { var e = $(id); if (e._h !== h) { e.innerHTML = h; e._h = h; } }\nfunction render() {\n  if (!D || GONE) return;\n  if (VIEW === \"lights\") { if (!LGF) $(\"board\").innerHTML = '<div class=\"msg\">警示燈載入中…<\/div>', $(\"board\")._h = \"\"; return; }\n  if (VIEW === \"week\") return renderWeek();\n  if (VIEW === \"todo\") return renderTodo();\n  if (VIEW === \"ann\") return renderAnn();\n  if (VIEW === \"live\") return renderLive();\n  if (xPage(VIEW)) { var nx = new Date(Date.now() + off); $(\"hh\").textContent = pad(nx.getHours()); $(\"mm\").textContent = pad(nx.getMinutes()); setHTML(\"per\", \"<b>\" + esc(xPage(VIEW).title || \"課表\") + \"<\/b>\" + (nx.getMonth() + 1) + \"/\" + nx.getDate() + \"（\" + DAYS[nx.getDay()] + \"）\"); return; }\n  var now = new Date(Date.now() + off), m = nowM(), t = todayIdx(), hol = D.holidays[D.today];\n  var S = slots(), cur = S.filter(function (s) { return m >= mins(s.from) && m < mins(s.to); })[0];\n  $(\"hh\").textContent = pad(now.getHours()); $(\"mm\").textContent = pad(now.getMinutes());   // 只換數字，中間的「:」一直閃\n  // 兩節之間（含午休）＝紅字「下課中」；第一節前、最後一節後＝非上課時間\n  var first = mins(S[0].from), last = todays().some(function (x) { return x.session === \"晚上\"; }) ? mins(D.night[1]) : mins(S[S.length - 2].to);\n  var nextS = S.filter(function (s) { return mins(s.from) > m; })[0];\n  var brk = t && !cur && m >= first && m < last;\n  setHTML(\"per\", \"<b\" + (brk ? ' class=\"brk\"' : \"\") + \">\" + (hol ? \"放假\" : !t ? \"週末\" : cur ? cur.label.replace(\"第\", \"第 \").replace(\"節\", \" 節\") : brk ? \"下課中\" : \"非上課時間\") + \"<\/b>\" +\n    (cur && t ? cur.from + \" – \" + cur.to + \"　\" : brk && nextS ? nextS.label + \" \" + nextS.from + \" 上課　\" : hol ? esc(hol) + \"　\" : \"\") + (now.getMonth() + 1) + \"/\" + now.getDate() + \"（\" + DAYS[now.getDay()] + \"）\");\n  var L = cutClosed(todays(), D.today), rooms = ONE ? [ONE] : D.rooms, on = 0, soon = 0, lastN = 0;\n  var HS = document.body.classList.contains(\"hsr\");\n  var clN = 0;\n  // 🌙 放學後（今天最後一堂課下課、而且過了 16:00）、週末、放假：改顯示下一個上課日的課表\n  var endToday = Math.max(mins(S[S.length - 2].to), Math.max.apply(null, [0].concat(todays().map(function (x) { return mins(x.to); }))));\n  var NX = D.next && (!t || m >= endToday) ? D.next : null;\n  document.body.classList.toggle(\"dim\", m >= 22 * 60 || m < 6 * 60 + 30);   // 深夜變暗\n  if (NX) {\n    var nd = new Date(NX.date.replace(/-/g, \"/\")), tmr = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);\n    var lab = nd.getTime() === tmr.getTime() ? \"明天\" : \"週\" + DAYS[nd.getDay()];\n    var NL = cutClosed(NX.lessons, NX.date);\n    setHTML(\"per\", '<b>' + lab + '課表<\/b>' + (nd.getMonth() + 1) + \"/\" + nd.getDate() + \"（\" + DAYS[nd.getDay()] + \"）\");\n    var rows = rooms.map(function (r) { var cl = closedOn(r, NX.date).filter(function (c) { return !c.pa; })[0], x = cl ? closedRow(r, cl, HS) : nextRow(r, NL, HS, lab); if (x.closed) clN++; if (x.on) on++; return x.html; });\n    $(\"sum\").innerHTML = '<span class=\"g\">' + lab + '有課<b>' + on + '<\/b>間<\/span>　<span>空閒<b>' + (rooms.length - on - clN) + \"<\/b>間<\/span>\" + (clN ? '　<span class=\"cl\">維修／停用<b>' + clN + \"<\/b>間<\/span>\" : \"\");\n  } else {\n  var rows = rooms.map(function (r) { var cl = t ? closedOf(r, D.today, m) : null, x = cl ? closedRow(r, cl, HS) : (HS ? hsrRow : row)(r, L, m, brk); if (x.closed) clN++; if (x.on) on++; if (x.last) lastN++; if (x.soon) soon++; return x.html; });\n  $(\"sum\").innerHTML = '<span class=\"g\">使用中<b>' + on + '<\/b>間<\/span>　<span>空閒<b>' + (rooms.length - on - clN) + \"<\/b>間<\/span>\" + (clN ? '　<span class=\"cl\">維修／停用<b>' + clN + \"<\/b>間<\/span>\" : \"\") + (lastN ? '　<span class=\"rd\">最後一節<b>' + lastN + \"<\/b>間<\/span>\" : \"\") + (soon ? '　<span class=\"y\">即將上課<b>' + soon + \"<\/b>間<\/span>\" : \"\");\n  }\n  // 橫的螢幕排兩欄，直的排一欄\n  var W = $(\"board\").clientWidth, H = $(\"board\").clientHeight, cols = ONE ? 1 : (W / H > 1.05 ? 2 : 1), per = Math.ceil(rooms.length / cols);\n  var head = HS ? '<div class=\"hh\"><span>教室<small>ROOM<\/small><\/span><span>班級<small>CLASS<\/small><\/span><span>上課時間<small>TIME<\/small><\/span><span>狀態<small>STATUS<\/small><\/span><\/div>' : '<div class=\"hd\"><span>教室<\/span><span>狀態<\/span><span>班級／老師' + '／課程' + '<\/span><span>時間<\/span><\/div>', html = \"\";\n  for (var i = 0; i < cols; i++) html += '<div class=\"col\">' + head + rows.slice(i * per, (i + 1) * per).join(\"\") +\n    (i > 0 ? new Array(per - rows.slice(i * per).length + 1).join(HS ? '<div class=\"hr off\" style=\"visibility:hidden\"><\/div>' : '<div class=\"r\" style=\"cursor:default\"><\/div>') : \"\") + \"<\/div>\";\n  $(\"board\").style.gridTemplateColumns = \"repeat(\" + cols + \",minmax(0,1fr))\";\n  if ($(\"board\")._h !== html) { patchHTML($(\"board\"), html); $(\"board\")._h = html; }   // 沒變就不重畫（電視比較不吃力）\n  bars(m);\n  if (!ONE) {   // 字跟著每一列的高度、寬度縮放\n    var big = document.body.classList.contains(\"big\"), rh = (H - 40) / per, cw = W / cols, f = big ? Math.min(rh * 0.32, cw / 18) : Math.min(rh * 0.34, cw / 26);\n    setVar(\"--f1\", Math.min(rh * 0.4, cw / 21.5) + \"px\");\n    setVar(\"--f2\", f * 0.78 + \"px\");\n    setVar(\"--f3\", f * 0.62 + \"px\");\n  }\n  // 高鐵風格：字跟著每一格的高度、寬度縮放（一間教室的門口平板也一樣）\n  var hrh = (H - 40) / per - 4, hcw = W / cols;\n  setVar(\"--hf\", Math.min(hrh * 0.25, hcw / 30) + \"px\");\n  setVar(\"--hf3\", Math.min(hrh * 0.2, hcw / 40, 18) + \"px\");\n  if (pop && pop !== \"url\" && pop !== \"back\") showPop(pop);\n}\n\nfunction dayTable() {\n  var m = nowM(), L = todays(), S = slots().filter(function (s) { return s.key !== \"夜\" || L.some(function (x) { return x.session === \"晚上\"; }); });\n  var cur = S.filter(function (s) { return m >= mins(s.from) && m < mins(s.to); })[0];\n  var h = \"<table><tr><th style='width:9%'>教室<\/th>\" + S.map(function (s) { return \"<th class='\" + (cur && cur.key === s.key ? \"now\" : \"\") + \"'>\" + s.label + \"<br>\" + s.from + \"<\/th>\"; }).join(\"\") + \"<\/tr>\";\n  D.rooms.forEach(function (r) {\n    h += \"<tr><th>\" + esc(r) + \"<\/th>\";\n    for (var i = 0; i < S.length; i++) {\n      var xs = L.filter(function (x) { return x.room === r && covers(x, S[i].key); });\n      if (!xs.length) { h += \"<td class='\" + (cur && cur.key === S[i].key ? \"now\" : \"\") + \"'><\/td>\"; continue; }\n      var span = 1;\n      while (i + span < S.length && L.filter(function (x) { return x.room === r && covers(x, S[i + span].key); }).length === xs.length && xs.every(function (x) { return covers(x, S[i + span].key); })) span++;\n      var on = xs.some(function (x) { return m >= mins(x.from) && m < mins(x.to); }), done = xs.every(function (x) { return m >= mins(x.to); });\n      h += \"<td colspan='\" + span + \"' class='les\" + (on ? \" on\" : done ? \" done\" : \"\") + \"'>\" + xs.map(function (x) { return \"<b>\" + esc(x.className) + \"<\/b> \" + esc(x.teacher) + \"<br>\" + esc(what(x)); }).join(\"<hr>\") + \"<\/td>\";\n      i += span - 1;\n    }\n    h += \"<\/tr>\";\n  });\n  return h + \"<\/table>\";\n}\nfunction weekTable(room) {\n  var m = nowM(), today = todayIdx();\n  var S = slots().filter(function (s) { return s.key !== \"夜\" || D.lessons.some(function (x) { return x.room === room && x.session === \"晚上\"; }); });\n  return \"<table><tr><th style='width:12%'>節次<\/th>\" + [1, 2, 3, 4, 5].map(function (i) { var hd = D.holidays[D.dates[i - 1]]; return \"<th class='\" + (i === today ? \"now\" : \"\") + \"'>週\" + DAYS[i] + \"<br>\" + D.dates[i - 1].slice(5).replace(\"-\", \"/\") + (hd ? \"<br>\" + esc(hd) : \"\") + \"<\/th>\"; }).join(\"\") + \"<\/tr>\" +\n    S.map(function (s) {\n      return \"<tr><th>\" + s.label + \"<br>\" + s.from + \"–\" + s.to + \"<\/th>\" + [1, 2, 3, 4, 5].map(function (day) {\n        if (D.holidays[D.dates[day - 1]]) return \"<td class='offday'>放假<\/td>\";\n        var xs = D.lessons.filter(function (x) { return x.room === room && x.day === day && covers(x, s.key); });\n        var isNow = day === today && m >= mins(s.from) && m < mins(s.to);\n        return \"<td class='\" + (xs.length ? \"les\" : \"\") + (isNow ? (xs.length ? \" on\" : \" now\") : \"\") + \"'>\" + xs.map(function (x) { return esc(x.className) + \"<br>\" + esc(what(x)) + \"<br>\" + esc(x.teacher); }).join(\"<hr>\") + \"<\/td>\";\n      }).join(\"\") + \"<\/tr>\";\n    }).join(\"\") + \"<\/table>\";\n}\nvar BASE = \"__URL__\";   // 網站網址（伺服器填，已拿掉 /u/1/、學校網域）\nfunction urls() { var b = BASE + \"?board=1\" + (ONE ? \"&room=\" + encodeURIComponent(ONE) : \"\"); return [[\"🖥 一般（電腦、平板）\", b], [\"🔍 大字（螢幕離得遠）\", b + \"&big=1\"], [\"📺 電視（Google TV，沒有按鈕）\", b + \"&tv=1\"], [\"🚉 電視・車站風格\", b + \"&tv=1&led=1\"], [\"🚄 電視・高鐵風格\", b + \"&tv=1&style=hsr\"]].concat(ONE ? [] : [[\"📅 電視・這週總課表（第二台）\", b + \"&tv=1&view=week\"], [\"🔁 電視・輪播（使用狀態↔總課表，各 30 秒）\", b + \"&tv=1&view=rotate\"]]); }\nfunction urlBox() {\n  if (!BASE) return \"<h2>看板網址<\/h2><p>還不知道網站網址：請管理者到訂貨網「⚙️ 系統設定」貼上網頁應用程式網址並儲存。<\/p>\";\n  return \"<h2>看板網址<\/h2><p>按「📋 複製」，貼到 LINE 傳到手機，再用 Google TV App 的鍵盤貼到電視的 TV Bro 網址列。<\/p>\" +\n    urls().map(function (u, k) { return '<div class=\"u\"><b>' + u[0] + '<\/b><br><input readonly value=\"' + esc(u[1]) + '\" onclick=\"this.select()\"><br><button onclick=\"copyUrl(' + k + ',this)\">📋 複製<\/button><a class=\"back\" style=\"background:#fff;color:var(--ink);border:1px solid #cbd5e1\" target=\"_top\" href=\"' + esc(u[1]) + '\">打開<\/a><\/div>'; }).join(\"\");\n}\nfunction copyUrl(k, b) {\n  var t = urls()[k][1], ok = function () { b.textContent = \"✔ 已複製\"; setTimeout(function () { b.textContent = \"📋 複製\"; }, 2000); };\n  var fb = function () { var i = b.parentNode.querySelector(\"input\"); i.select(); try { document.execCommand(\"copy\"); ok(); } catch (e) { window.prompt(\"複製下面的網址：\", t); } };\n  try { navigator.clipboard.writeText(t).then(ok, fb); } catch (e) { fb(); }\n}\nfunction showPop(what) {\n  pop = what;\n  var y = $(\"pop\").scrollTop;\n  $(\"pop\").innerHTML = '<button class=\"x\" onclick=\"closePop()\">關閉 ✕<\/button>' + (what === \"url\" ? urlBox() : what === \"*\"\n    ? \"<h2>今日總課表　\" + D.today.slice(5).replace(\"-\", \"/\") + \"<\/h2>\" + (todayIdx() ? dayTable() : \"<p>今天沒有課<\/p>\")\n    : \"<h2>\" + esc(what) + \"　這週課表（\" + D.dates[0].slice(5).replace(\"-\", \"/\") + \"～\" + D.dates[4].slice(5).replace(\"-\", \"/\") + \"）<\/h2>\" + weekTable(what));\n  $(\"pop\").style.display = \"block\"; $(\"pop\").scrollTop = y;\n}\nfunction closePop() { pop = \"\"; $(\"pop\").style.display = \"none\"; }\n\n// 自動換新版：網站更新後（手機按「⟳ 更新程式」也算），1 分鐘內電視上的看板自己換成新版，不用拿遙控器重新整理\nvar VER = \"__VER__\", upd = false;\n// 記錄看板什麼時候重新開、什麼時候換新版（存在這台裝置），電視一直重新載入時查得出原因\nfunction bst() { try { return JSON.parse(localStorage.getItem(\"boardSt\" + SCR) || \"{}\"); } catch (e) { return {}; } }\nfunction bstSet(o) { try { localStorage.setItem(\"boardSt\" + SCR, JSON.stringify(o)); } catch (e) {} }\nfunction blog(msg) { try { google.script.run.withFailureHandler(function () {}).logClientError(\"\", \"看板\", msg + \"（\" + (ONE || (ROT ? \"輪播\" : VIEW ? \"總課表\" : \"全部\")) + (TV ? \"・電視\" : \"\") + \"・\" + STY + \"）\", navigator.userAgent.slice(0, 90)); } catch (e) {} }\nsetTimeout(function () {\n  var o = bst(), now = Date.now(), swap = o.sw && now - o.sw < 120000;\n  if (!swap && o.st && now - o.st < 600000) blog(\"看板被重新載入（不是換新版），距離上次開啟 \" + Math.round((now - o.st) / 1000) + \" 秒\");\n  o.st = now; o.sw = 0; bstSet(o);\n}, 0);\nfunction checkVer(v) {\n  if (!v || !VER || VER.indexOf(\"__\") === 0 || v === VER || upd) return;\n  var o = bst();\n  if (o.last && Date.now() - o.last < 180000) {   // 3 分鐘內已經換過一次：版本還是對不上，就先不要一直換（記下來給管理者查）\n    if (!o.warn || Date.now() - o.warn > 3600000) { o.warn = Date.now(); bstSet(o); blog(\"看板版本一直對不上：畫面 \" + VER + \"，伺服器 \" + v); }\n    return;\n  }\n  o.last = o.sw = Date.now(); bstSet(o);\n  upd = true;\n  google.script.run.withSuccessHandler(function (h) {\n    if (!h || h.indexOf(\"<\/html>\") < 0) { upd = false; return; }\n    // 先把舊畫面的計時器全部停掉，再整頁換成新版\n    var hi = setTimeout(function () {}, 0);\n    for (var i = 0; i <= hi; i++) { clearTimeout(i); clearInterval(i); }\n    document.open(); document.write(h); document.close();\n  }).withFailureHandler(function () { upd = false; }).getBoardPage(ONE, \"__BIG__\" === \"1\", TV, \"__LED__\" === \"1\", STY, SCR ? \"scr\" : ONLY ? ONLY : ROT ? \"rotate\" : VIEW, LIVE, SCR);\n}\nfunction setNotice(t) {   // 公告有變才換（不然捲到一半會重來）；好幾則就接在一起，日期早的在前面\n  if (Array.isArray(t)) t = t.join(\"　　◆　　\");\n  var m = $(\"mq\"); if (m._t === t) return; m._t = t;\n  m.classList.toggle(\"show\", !!t); $(\"mqT\").textContent = t;\n  m.style.setProperty(\"--mqd\", Math.max(15, t.length * 0.5 + 12) + \"s\");\n}\nfunction load() {\n  google.script.run.withSuccessHandler(function (r) {\n    D = r; $(\"err\").textContent = \"\"; checkVer(r.ver); altShow(r.alert);\n    setNotice(r.notice || \"\");\n    var p = r.now.split(\":\"), t = new Date();\n    off = ((+p[0] * 3600 + +p[1] * 60 + +p[2]) - (t.getHours() * 3600 + t.getMinutes() * 60 + t.getSeconds())) * 1000;\n    if (Math.abs(off) < 60000) off = 0;\n    if (SCR) {\n      if (!r.scr) return scrGone();\n      var ch = scrLast && scrLast !== r.scr.sig; GONE = false; scrLast = r.scr.sig; lgFrame(); scrVoiceShow();\n      if (ch) { $(\"rotBar\").style.display = \"\"; xFrames(); if (!scrHas(VIEW)) VIEW = null; rotNext(); return; }   // 內容改了：從下一頁開始播\n    }\n    if (ROT) xFrames();\n    render();\n  }).withFailureHandler(function (e) { $(\"err\").textContent = \"讀取失敗，5 分鐘後會再試：\" + (e && e.message || e); }).getBoardData(SCR ? \"scr\" : ROT ? \"rotate\" : VIEW, SCR);\n}\nif (ROT) addEventListener(\"resize\", function () { if (D) xFrames(); });\nif (ROT && !ONE) { var rb = document.createElement(\"div\"); rb.id = \"rotBar\"; if (!ONLY) document.body.appendChild(rb); setTimeout(function () { setView(\"\"); (function go() { if (!D) { setTimeout(go, 300); return; } if (SCR) VIEW = null; if (SCR || !rotS(0) || ONLY) rotNext(); else rotGo(\"\"); })(); }, 0); if (LIVE) { lvLoad(); setInterval(lvLoad, 20000); } }\nif (SCR) {\n  var sb = document.createElement(\"button\"); sb.id = \"scrSnd\"; sb.type = \"button\"; sb.className = \"st\"; sb.style.display = \"none\"; sb.onclick = scrVoice; document.body.appendChild(sb);\n  setTimeout(function () { sb.className = \"\"; }, 40000);   // 剛打開 40 秒一直看得到，之後動滑鼠才出現\n  setInterval(scrVoiceShow, 5000); scrPing(); setInterval(scrPing, 60000);\n}\nif (VIEW === \"week\" && !ONE) { document.body.classList.add(\"wkv\"); document.querySelector(\".tt b\").textContent = \"專業教室總課表\"; document.title = \"專業教室總課表\"; }\nif (ONE) { document.body.className = \"one\"; document.querySelector(\".tt b\").textContent = ONE + \" 教室使用狀態\"; }\n$(\"board\").onclick = function (e) { if (TV) return; var c = e.target.closest(\".r[data-room],.hr[data-room]\"); if (c) showPop(c.dataset.room); };\n$(\"allBtn\").onclick = function () { showPop(\"*\"); };\n$(\"urlBtn\").onclick = function () { showPop(\"url\"); };\n// 回訂貨網：同一個分頁直接回到訂貨網首頁（不用整個關掉重開）\n// 回訂貨網：關掉看板這個分頁，回到原本已經登入的訂貨網分頁（直接連回網址會變成新開一個訂貨網，要重新登入）\nfunction goBack(e) {\n  e.preventDefault();\n  try { window.top.close(); } catch (x) {}\n  setTimeout(function () {\n    var closed = false; try { closed = window.top.closed; } catch (x) {}\n    if (closed) return;\n    // 關不掉（看板是自己打網址或書籤開的）：請他直接關分頁，或點連結重新打開訂貨網\n    $(\"pop\").innerHTML = '<button class=\"x\" onclick=\"closePop()\">關閉 ✕<\/button><h2>回訂貨網<\/h2><p>這個看板分頁沒辦法自己關掉。<\/p>' +\n      '<p>✔ 如果訂貨網還開在別的分頁：直接把<b>這個分頁關掉<\/b>（按分頁上的 ✕），就會回到原本已經登入的訂貨網。<\/p>' +\n      (BASE ? '<p>✔ 如果訂貨網已經關了：<a target=\"_top\" href=\"' + esc(BASE) + '\">點這裡重新打開訂貨網<\/a>（要重新登入）<\/p>' : \"\");\n    pop = \"back\"; $(\"pop\").style.display = \"block\";\n  }, 400);\n}\n$(\"backBtn\").onclick = goBack; $(\"tvBack\").onclick = goBack;\nif (BASE) { $(\"backBtn\").href = BASE; $(\"tvBack\").href = BASE; }\n// 大字模式：這台裝置記住（螢幕離得遠的平板、電腦打開一次就好）；網址加 &big=1 也可以\nfunction setBig(on) { document.body.classList.toggle(\"big\", on); $(\"bigBtn\").textContent = on ? \"↩ 一般模式\" : \"🔍 大字模式\"; try { localStorage.setItem(\"boardBig\", on ? \"1\" : \"\"); } catch (e) {} render(); }\n$(\"bigBtn\").onclick = function () { setBig(!document.body.classList.contains(\"big\")); };\nvar TV = \"__TV__\" === \"1\" || /[?&]tv=1/.test(location.search);\n// 電視（&tv=1）預設不顯示沒亮的 88（VGA、對比高的螢幕上暗灰也很亮，會跟真的數字混在一起）；&ghost=1 一定顯示、&ghost=0 一定不顯示\nif (/[?&]ghost=0/.test(location.search) || (TV && !/[?&]ghost=1/.test(location.search))) document.body.classList.add(\"noghost\");\nif (TV) {\n  document.body.classList.add(\"tv\", \"big\");\n  // 電視沒有滑鼠：只有在電腦上動到滑鼠時，右下角才出現「回訂貨網」，5 秒沒動就藏起來\n  var mvT = 0; document.addEventListener(\"mousemove\", function () { document.body.classList.add(\"mv\"); clearTimeout(mvT); mvT = setTimeout(function () { document.body.classList.remove(\"mv\"); }, 5000); });\n  // 盡量讓螢幕不要自己變暗（瀏覽器不支援就算了，請在電視設定把螢幕保護關掉）\n  var wake = function () { try { if (navigator.wakeLock) navigator.wakeLock.request(\"screen\").catch(function () {}); } catch (e) {} };\n  wake(); document.addEventListener(\"visibilitychange\", function () { if (!document.hidden) wake(); });\n}\nif (!TV) (function () { var on = false; try { on = localStorage.getItem(\"boardBig\") === \"1\"; } catch (e) {} if (/[?&]big=1/.test(location.search) || \"__BIG__\" === \"1\") on = true; if (on) { document.body.classList.add(\"big\"); $(\"bigBtn\").textContent = \"↩ 一般模式\"; } })();\n// 🚉 車站風格：網址 &led=1 一定開；不然這台裝置記住上次選的\n// 🎨 風格：淺色 → 🚉 車站 → 🚄 高鐵，按一下換下一種；網址 &style=hsr／&style=light／&led=1 一定用那種；電視（&tv=1）預設高鐵；不然這台裝置記住上次選的\nvar STYLES = [[\"\", \"淺色\"], [\"led\", \"車站\"], [\"hsr\", \"高鐵\"]], STY = \"\";\nfunction setStyle(s) {\n  STY = s || \"\"; document.body.classList.toggle(\"led\", STY === \"led\"); document.body.classList.toggle(\"hsr\", STY === \"hsr\");\n  var k = 0; STYLES.forEach(function (x, i) { if (x[0] === STY) k = i; });\n  $(\"ledBtn\").textContent = \"🎨 風格：\" + STYLES[k][1];\n  try { localStorage.setItem(\"boardStyle\", STY); } catch (e) {}\n  render();\n}\n$(\"ledBtn\").onclick = function () { var k = 0; STYLES.forEach(function (x, i) { if (x[0] === STY) k = i; }); setStyle(STYLES[(k + 1) % STYLES.length][0]); };\n(function () {\n  var s = \"\";\n  try { s = localStorage.getItem(\"boardStyle\") || (localStorage.getItem(\"boardLed\") === \"1\" ? \"led\" : \"\"); } catch (e) {}\n  var u = \"__STYLE__\"; if (u.indexOf(\"__\") === 0) u = \"\";\n  if (TV && !u) s = \"hsr\";   // 電視（&tv=1）沒指定風格 → 預設高鐵風格\n  if (\"__LED__\" === \"1\" || /[?&]led=1/.test(location.search)) s = \"led\";\n  if (u === \"hsr\" || u === \"led\") s = u;\n  if (u === \"light\") s = \"\";\n  if (s) setStyle(s);\n})();\ndocument.addEventListener(\"keydown\", function (e) { if (e.key === \"Escape\") closePop(); });\nwindow.addEventListener(\"resize\", render);\nload();\nsetInterval(render, 5000);\n// 指針時鐘：每秒轉一次（跟伺服器時間對齊）\nfunction tick() {\n  var n = new Date(Date.now() + off), s = n.getSeconds(), m = n.getMinutes() + s / 60, h = n.getHours() % 12 + m / 60;\n  $(\"hS\").setAttribute(\"transform\", \"rotate(\" + s * 6 + \")\");\n  $(\"hM\").setAttribute(\"transform\", \"rotate(\" + m * 6 + \")\");\n  $(\"hH\").setAttribute(\"transform\", \"rotate(\" + h * 30 + \")\");\n}\ntick(); setInterval(tick, 1000);\nsetInterval(load, 300000);\n// 🚦 警示燈：每分鐘問一次（主機那邊 2 分鐘算一次，很多台一起問也不會慢）\nvar ALT = null, altI = 0, altK = 0;\nfunction altShow(a) {\n  ALT = a && a.lv ? a : null; altI = 0;\n  var el = $(\"alt\"); if (!el) return;\n  if (!ALT || ONE) { el.className = \"\"; document.body.classList.remove(\"altR\"); return; }\n  el.className = \"on \" + ALT.lv;\n  document.body.classList.toggle(\"altR\", ALT.lv === \"r\");\n  $(\"altL\").textContent = ALT.red > 1 ? ALT.red : ALT.lv === \"y\" ? \"!\" : \"\";\n  altText();\n}\nfunction altText() {\n  if (!ALT) return;\n  var L = ALT.items || [];\n  if (!L.length) { $(\"altT\").innerHTML = \"一切正常<small>\" + esc(ALT.at || \"\") + \"<\/small>\"; return; }\n  var x = L[altI % L.length];\n  $(\"altT\").innerHTML = esc(x.icon + \" \" + x.text.replace(/^\\S+\\s/, \"\")) + (L.length > 1 ? \"<small>（\" + (altI % L.length + 1) + \"／\" + L.length + \"）<\/small>\" : \"\");\n}\nsetInterval(function () { if (ALT && ALT.items && ALT.items.length > 1) { altI++; altText(); } }, 6000);\n// 紅燈：有幾件就閃幾下，停一下再閃\nsetInterval(function () {\n  var l = $(\"altL\"); if (!l) return;\n  if (!ALT || ALT.lv !== \"r\") { l.classList.remove(\"off\"); altK = 0; return; }\n  var n = Math.max(1, Math.min(ALT.red, 5)), cyc = n * 2 + 3;\n  altK = (altK + 1) % cyc;\n  l.classList.toggle(\"off\", altK < n * 2 && altK % 2 === 1);\n}, 350);\nfunction altLoad() { google.script.run.withSuccessHandler(altShow).withFailureHandler(function () {}).getBoardAlert(); }\nsetInterval(altLoad, 60000);\n\nif (!SCR) setInterval(function () { google.script.run.withSuccessHandler(checkVer).withFailureHandler(function () {}).getBoardVer(); }, 60000);\n<\/script>\n<\/body>\n<\/html>\n";
// 📡 即時狀態頁（?live=1，原始檔：一整頁 HTML）
const LIVE_HTML_ = "<!doctype html>\n<html lang=\"zh-Hant\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>📡 即時狀態<\/title>\n<style>\n*{box-sizing:border-box}body{margin:0;background:#f2f1ec;color:#1f2a44;font:16px/1.5 -apple-system,\"PingFang TC\",\"Noto Sans TC\",\"WenQuanYi Zen Hei\",sans-serif}\nheader{background:#14213d;color:#fff;padding:14px 16px 12px;position:sticky;top:0;z-index:5}header{display:flex;align-items:center;gap:10px}header .h{flex:1;min-width:0}header b{font-size:21px}#bk{flex:none;background:#fff;color:#14213d;border-radius:999px;padding:9px 15px;font-size:16px;font-weight:700;text-decoration:none;white-space:nowrap}#at{font-size:13px;color:#c9d1e3}\nmain{max-width:720px;margin:0 auto;padding:12px 12px 40px}.sec{background:#fff;border-radius:16px;padding:14px;margin:0 0 12px}h3{margin:0 0 8px;font-size:17px}\n.md{display:flex;gap:8px;flex-wrap:wrap}.md button{flex:1;min-width:92px;border:1px solid #c9ced9;background:#fff;color:#1f2a44;border-radius:999px;padding:9px 6px;font-size:15px}.md button.on{background:#1f9d55;border-color:#1f9d55;color:#fff;font-weight:700}.md button.on.off{background:#6b7280;border-color:#6b7280}\n.sm{font-size:13px;color:#70788c}.sum{display:flex;gap:8px;margin:0 0 12px}.sum div{flex:1;background:#fff;border-radius:14px;text-align:center;padding:9px 4px;font-size:13px;color:#667}.sum b{display:block;font-size:25px;line-height:1.2;color:#14213d}\n.p{display:flex;gap:10px;padding:9px 0;border-top:1px solid #eee;align-items:flex-start}.p:first-of-type{border-top:0}.p .x{flex:1;min-width:0}.d{width:12px;height:12px;border-radius:6px;margin-top:7px;flex:none}.g{background:#22a559}.y{background:#e8a800}.r{background:#e03b3b}.o{background:#b8bcc6}\n.p button,.ln{border:1px solid #c9ced9;background:#fff;color:#1f2a44;border-radius:999px;padding:5px 11px;font-size:14px;flex:none}\n.c{background:#fff;border-radius:16px;margin:0 0 12px;overflow:hidden;border:2px solid transparent}.c.w{border-color:#f0a51c}.c>summary{list-style:none;padding:12px 14px;display:flex;gap:8px;align-items:center;cursor:pointer}.c>summary::-webkit-details-marker{display:none}.c>summary .l{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#70788c;font-size:14px}\n.bd{background:#e03b3b;color:#fff;border-radius:999px;padding:1px 8px;font-size:13px;font-weight:700}.ms{background:#eef0f4;padding:12px;max-height:52vh;overflow:auto}.dy{text-align:center;font-size:12.5px;color:#70788c;margin:6px 0}\n.b{max-width:82%;width:max-content;border-radius:14px;padding:8px 12px;white-space:pre-wrap;word-break:break-word;background:#fff}.b.a{margin-left:auto;background:#ffe9a8}.t{font-size:11.5px;color:#8a91a2;margin:2px 4px 9px}.t.a{text-align:right}\n.b.pd{opacity:.6}.t .rs{border:1px solid #b91c1c;background:#fff;color:#b91c1c;border-radius:999px;padding:3px 10px;font-size:13px}\n.rf{max-width:82%;background:#fff;border-radius:12px;padding:9px 12px;margin:0 0 4px;border-left:4px solid #b8860b;font-size:14.5px}.rf .it{color:#b1420d;font-weight:700}.rf table{width:100%;border-collapse:collapse;margin-top:6px;font-size:14px}.rf td{border-top:1px solid #eee;padding:3px 4px 3px 0}\n.rp{display:flex;gap:8px;padding:10px 12px;align-items:flex-end}.rp textarea{flex:1;border:1px solid #c9ced9;border-radius:12px;padding:9px 11px;font:16px/1.4 inherit;font-family:inherit;resize:none;height:44px}.rp button{border:0;border-radius:12px;background:#14213d;color:#fff;font-size:16px;font-weight:700;padding:10px 18px}\n.q{display:flex;gap:6px;flex-wrap:wrap;padding:10px 12px 0}.q button{border:1px solid #c9ced9;background:#fff;color:#1f2a44;border-radius:999px;padding:4px 11px;font-size:14px}.kv{display:flex;justify-content:space-between;gap:10px;padding:7px 0;border-top:1px solid #eee}.kv:first-of-type{border-top:0}.ok{color:#14803c}.bad{color:#b91c1c}.im{display:block;max-width:100%;max-height:260px;border-radius:10px;cursor:zoom-in}.zm{position:fixed;inset:0;background:rgba(0,0,0,.88);z-index:20;display:flex;align-items:center;justify-content:center}.zm img{max-width:100%;max-height:100%}ul{margin:4px 0 6px;padding-left:20px;font-size:14px}#er{color:#b91c1c;padding:0 4px 8px}\n<\/style><\/head><body>\n<header><div class=\"h\"><b>📡 即時狀態<\/b><div id=\"at\">讀取中…<\/div><\/div><a id=\"bk\" target=\"_top\">← 回訂貨網<\/a><\/header>\n<main><div id=\"er\"><\/div>\n<div class=\"sec\"><h3>我現在<\/h3><div class=\"md\" id=\"md\"><button data-m=\"on\">🟢 可以回答<\/button><button data-m=\"off\">⚪ 不在<\/button><button data-m=\"auto\">自動<\/button><\/div><div class=\"sm\" id=\"mt\" style=\"margin-top:8px\"><\/div><\/div>\n<div id=\"cs\"><\/div>\n<div class=\"sum\" id=\"sum\"><\/div>\n<div class=\"sec\"><h3>👩‍🍳 誰在線上<\/h3><div id=\"pp\" class=\"sm\">讀取中…<\/div><\/div>\n<div class=\"sec\"><h3>⚙️ 程式狀態<\/h3><div id=\"st\" class=\"sm\">讀取中…<\/div><\/div>\n<\/main>\n<script>\nvar K='__LK__',LU='__LU__',D=null,busy=false,act=Date.now(),MS=0,OPEN={},ORD={},PD={},SQ=0,SH=0;\nvar $=function(i){return document.getElementById(i)},E=function(s){return String(s==null?'':s).replace(/[&<>\"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c]})};\n['pointerdown','keydown','scroll'].forEach(function(e){document.addEventListener(e,function(){act=Date.now()},true)});\nfunction run(fn,args,ok,no){var r=google.script.run.withSuccessHandler(ok).withFailureHandler(function(e){no&&no(e);$('er').textContent='❌ '+(e&&e.message||e)});r[fn].apply(r,args)}\nif(LU)$('bk').href=LU;else $('bk').remove();\nfunction load(lite){if(busy&&Date.now()-busy<45000)return;var t=busy=Date.now();var q=++SQ;run('getLiveData',[K,Date.now()-act<1800000,!!lite],function(d){if(busy!==t)return;busy=false;if(!lite)MS=Date.now()-t;$('er').textContent='';show(d,q);if(lite&&!d.stat)load()},function(){if(busy===t)busy=false})}\nfunction rfHtml(r){return '<div class=\"rf\">📋 <b>'+E(r.when)+'<\/b> '+E(r.proj)+(r.item?'<div class=\"it\">🥕 '+E(r.item)+'<\/div>':'')+(r.no&&/\\d/.test(r.no)?'<div style=\"margin-top:5px\"><button class=\"ln\" data-o=\"'+E(r.no)+'\">'+(ORD[r.no]?'收起料單':'看整張料單')+'<\/button> '+(LU?'<button class=\"ln\" data-fix=\"'+E(r.no)+'\" style=\"background:#1f2a44;color:#fff;border-color:#1f2a44\">✏️ 改這張<\/button>':'')+'<\/div>'+ordHtml(r.no,r.item):'')+'<\/div>'}\nfunction ordHtml(no,it){var o=ORD[no];if(!o)return '';if(o==='…')return '<div class=\"sm\">讀取中…<\/div>';if(o==='x')return '<div class=\"sm\">找不到這張（可能取消或刪掉了）<\/div>';\n return '<div class=\"sm\" style=\"margin-top:5px\">'+E(o.status)+(o.groups?'・'+E(o.groups)+' 組':'')+(o.room?'・'+E(o.room):'')+'<\/div><table>'+o.items.map(function(x){return '<tr'+(it&&it.indexOf(x[0])===0?' style=\"background:#fff3cd\"':'')+'><td>'+E(x[0])+(x[3]?'<div class=\"sm\">'+E(x[3])+'<\/div>':'')+'<\/td><td style=\"white-space:nowrap\">'+E(x[1])+'<\/td><td class=\"sm\">'+E(x[2])+'<\/td><\/tr>'}).join('')+'<\/table>'}\nfunction pdHtml(n){return (PD[n]||[]).map(function(x){return '<div class=\"b a pd\">'+E(x.t)+'<\/div><div class=\"t a\">'+(x.bad?'❌ 沒有送出　<button class=\"rs\" data-rs=\"'+x.id+'\">再傳一次<\/button>':'傳送中…')+'<\/div>'}).join('')}\nfunction pdSend(n,x){x.bad=0;x.at=Date.now();x.old={};var c=chatOf(n);(c?c.msgs:[]).forEach(function(m){x.old[m.id]=1});if(c)paint(c);var q=++SQ;\n run('liveReply',[K,n,x.t],function(d){pdDrop(n,x);busy=false;$('er').textContent='';show(d,q)},function(){if((PD[n]||[]).indexOf(x)>=0)x.bad=1;var c=chatOf(n);if(c)paint(c)})}\nfunction pdDrop(n,x){PD[n]=(PD[n]||[]).filter(function(y){return y!==x})}\nfunction chatOf(n){var c=D&&D.chats.filter(function(x){return x.n===n})[0];if(!c&&D){c={n:n,wait:0,pos:'',msgs:[]};D.chats.push(c)}return c}\nfunction pdCheck(c){(PD[c.n]||[]).slice().forEach(function(x){var tx=x.t.replace(/^[=+@【]+/,'').trim();if(c.msgs.some(function(m){return !m.me&&m.text===tx&&!x.old[m.id]}))pdDrop(c.n,x);else if(Date.now()-x.at>60000)x.bad=1})}\nfunction msHtml(c){var day='',rf='',h='';c.msgs.forEach(function(m){if(m.d!==day){h+='<div class=\"dy\">'+E(m.d)+'<\/div>';day=m.d}var k=m.ref?JSON.stringify(m.ref):'';if(m.ref&&k!==rf)h+=rfHtml(m.ref);if(m.me)rf=k;h+='<div class=\"b'+(m.me?'':' a')+'\">'+phHtml(m)+E(m.text)+'<\/div><div class=\"t'+(m.me?'':' a')+'\">'+E(m.t)+'<\/div>'});h+=pdHtml(c.n);return h||'<div class=\"dy\">還沒有對話<\/div>'}\nvar PH={};function phHtml(m){return m.ph?(PH[m.id]&&PH[m.id]!=='…'?'<img class=\"im\" data-z src=\"'+PH[m.id]+'\">':'<button class=\"ln\" data-p=\"'+E(m.id)+'\">'+(PH[m.id]?'讀取中…':'📷 看照片')+'<\/button>')+(m.text?'<br>':''):''}\nfunction phLoad(id){if(PH[id])return;PH[id]='…';D.chats.forEach(paint);run('getLivePhoto',[K,id],function(u){if(u)PH[id]=u;else delete PH[id];D.chats.forEach(paint)},function(){delete PH[id];D.chats.forEach(paint)})}\nfunction card(n){return Array.prototype.filter.call($('cs').children,function(x){return x.getAttribute('data-n')===n})[0]}\nfunction paint(c){pdCheck(c);var el=card(c.n);\n if(!el){el=document.createElement('details');el.className='c';el.setAttribute('data-n',c.n);el.innerHTML='<summary><b><\/b><span class=\"l\"><\/span><i class=\"bd\" style=\"font-style:normal\"><\/i><\/summary><div class=\"sm ps\" style=\"padding:0 14px 8px\"><\/div><div class=\"ms\"><\/div><div class=\"q\"><button data-q=\"好，沒問題\">好，沒問題<\/button><button data-q=\"我幫你改好了\">我幫你改好了<\/button><button data-q=\"我看一下，等我\">我看一下，等我<\/button><\/div><div class=\"rp\"><textarea placeholder=\"打字回覆…\" maxlength=\"300\"><\/textarea><button data-s>送出<\/button><\/div>';\n  el.querySelector('b').textContent='💬 '+c.n;$('cs').appendChild(el);if(c.wait||OPEN[c.n])el.open=true}\n var last=c.msgs[c.msgs.length-1];el.classList.toggle('w',!!c.wait);if(c.wait&&el._w!==c.wait&&(el._w||0)<c.wait)el.open=true;el._w=c.wait;\n el.querySelector('.l').textContent=last?(last.me?'':'你：')+(last.ph?'📷 ':'')+last.text:'';var bd=el.querySelector('.bd');bd.textContent=c.wait;bd.style.display=c.wait?'':'none';\n var ps=el.querySelector('.ps');ps.textContent=c.pos?'📍 問的時候在：'+c.pos:'';ps.style.display=c.pos?'':'none';\n var ms=el.querySelector('.ms'),h=msHtml(c);if(ms._h!==h){ms._h=h;ms.innerHTML=h;ms.scrollTop=ms.scrollHeight}}\nfunction show(d,q){if(q&&q<SH)return;SH=q||SH;if(!d.stat)d.stat=D&&D.stat;Object.keys(PD).forEach(function(n){if(PD[n].length&&!d.chats.some(function(c){return c.n===n}))d.chats.push({n:n,wait:0,pos:'',msgs:[]})});D=d;$('at').textContent=d.at+' 更新・每 15 秒自動更新';\n Array.prototype.forEach.call($('md').children,function(b){var m=b.getAttribute('data-m');b.className=(m===d.mode?'on':'')+(m==='off'?' off':'')});\n $('mt').textContent='老師現在看到：'+(d.on?'🟢 管理者上線中，可以問問題':'⚪ 管理者不在，可以留言')+(d.mode==='auto'?'（有打開訂貨網或這一頁就算在線上；30 分鐘沒動就算不在）':'（到今天結束，明天變回自動）');\n var known={};d.chats.forEach(function(c){known[c.n]=1;paint(c)});Array.prototype.slice.call($('cs').children).forEach(function(x){var n=x.getAttribute('data-n');if(!known[n]&&!OPEN[n])x.remove()});\n if(!$('cs').contains(document.activeElement))d.chats.forEach(function(c){$('cs').appendChild(card(c.n))});\n var on=d.people.filter(function(x){return x.lv!=='o'}),red=on.filter(function(x){return x.lv==='r'}).length,s=d.stat||{sent:'…'};\n $('sum').innerHTML='<div><b class=\"ok\">'+on.length+'<\/b>位在線上<\/div><div><b class=\"'+(red?'bad':'')+'\">'+red+'<\/b>位卡住了<\/div><div><b>'+s.sent+'<\/b>張今天送出<\/div>';\n $('pp').className='';$('pp').innerHTML=d.people.length?d.people.map(function(p){return '<div class=\"p\"><i class=\"d '+p.lv+'\"><\/i><div class=\"x\"><b>'+E(p.n)+'<\/b><div>'+(p.lv==='o'?'<span class=\"sm\">'+E(p.e)+' 離開・最後在 '+E(p.v)+'<\/span>':E(p.v))+'<\/div>'+(p.lv!=='o'&&p.f?'<div class=\"bad\">送出失敗 '+p.f+' 次：'+E(p.w)+'<\/div>':'')+(p.lv==='o'?'':'<div class=\"sm\">'+E(p.d)+'・'+E(p.s)+' 上線'+(p.i>=10?'・'+p.i+' 分鐘沒動':'')+'<\/div>')+'<\/div><button data-c=\"'+E(p.n)+'\">💬 聊聊<\/button><\/div>'}).join(''):'<div class=\"sm\">最近 2 小時沒有老師打開訂貨網。<\/div>';\n var kv=function(a,b,c){return '<div class=\"kv\"><span>'+a+'<\/span><span class=\"'+c+'\">'+b+'<\/span><\/div>'},li=function(L,i){return L.length?'<ul>'+L.map(function(x){return '<li>'+i+' '+E(x)+'<\/li>'}).join('')+'<\/ul>':''};\n if(!d.stat)return;$('st').className='';$('st').innerHTML=kv('訂貨網','✅ 正常（'+(MS?(MS/1000).toFixed(1)+' 秒':'—')+'）','ok')+(s.rcv?kv('驗收核銷網',s.rcv==='bad'?'❌ 打不開':'✅ 正常（'+E(s.rcv)+' 秒）',s.rcv==='bad'?'bad':'ok'):'')+kv('今天程式錯誤',s.err+' 筆',s.err?'bad':'ok')+kv('待審核料單',s.wait+' 張','')+kv('警示燈',s.r.length||s.y.length?'🔴 '+s.r.length+'　🟡 '+s.y.length:'🟢 都正常','')+li(s.r,'🔴')+li(s.y,'🟡')}\ndocument.addEventListener('click',function(e){if(e.target.hasAttribute&&e.target.hasAttribute('data-z')){var z=document.createElement('div');z.className='zm';z.innerHTML='<img src=\"'+e.target.src+'\">';z.onclick=function(){z.remove()};document.body.appendChild(z);return}var b=e.target.closest('button');if(!b)return;var m=b.getAttribute('data-m'),n=b.getAttribute('data-c'),no=b.getAttribute('data-o'),fx=b.getAttribute('data-fix'),cd=b.closest('.c'),ta=cd&&cd.querySelector('textarea');\n if(fx){window.open(LU+'?page=fix-'+encodeURIComponent(fx),'_blank');return}\n if(m){b.textContent=b.textContent;var mq=++SQ;run('liveMode',[K,m],function(d){busy=false;show(d,mq)});return}\n if(n){OPEN[n]=1;if(!card(n))paint({n:n,wait:0,pos:'',msgs:[]});var x=card(n);x.open=true;x.scrollIntoView({behavior:'smooth',block:'center'});setTimeout(function(){x.querySelector('textarea').focus()},300);return}\n if(no){var rp=function(){D.chats.forEach(paint)};if(ORD[no]){delete ORD[no];rp();return}ORD[no]='…';rp();run('getLiveOrder',[K,no],function(o){ORD[no]=o||'x';rp()},function(){delete ORD[no];rp()});return}\n if(b.hasAttribute('data-p')){phLoad(b.getAttribute('data-p'));return}\n if(b.hasAttribute('data-q')){ta.value=b.getAttribute('data-q');ta.focus();return}\n if(b.hasAttribute('data-s')){var t=ta.value.trim(),who=cd.getAttribute('data-n');if(!t){ta.focus();return}var x={id:'p'+Date.now()+Math.random().toString(36).slice(2,6),t:t};(PD[who]=PD[who]||[]).push(x);OPEN[who]=1;ta.value='';pdSend(who,x);return}\n if(b.hasAttribute('data-rs')){var wn=cd.getAttribute('data-n'),y=(PD[wn]||[]).filter(function(v){return v.id===b.getAttribute('data-rs')})[0];if(y)pdSend(wn,y)}});\nload(true);setInterval(function(){if(!document.hidden)load()},15000);document.addEventListener('visibilitychange',function(){if(!document.hidden){act=Date.now();load(true)}});\n<\/script><\/body><\/html>\n";
// 📝 老師的待辦頁（原始檔：一整頁 HTML）
const TODO_HTML_ = "<!DOCTYPE html><html lang=\"zh-Hant\"><head><meta charset=\"utf-8\"><base target=\"_top\">\n<style>\n*{box-sizing:border-box}body{margin:0;font:17px/1.45 -apple-system,\"Noto Sans TC\",\"Microsoft JhengHei\",sans-serif;background:#f3f5f8;color:#1d2733}\nheader{background:#1d2733;color:#fff;padding:14px 16px 12px;position:sticky;top:0;z-index:2}header h1{margin:0;font-size:20px}header small{color:#9fb3c8;font-size:13px}\nmain{padding:12px;max-width:640px;margin:0 auto}\n.card{background:#fff;border-radius:12px;padding:12px;box-shadow:0 1px 3px #0001;margin-bottom:12px}\nlabel{font-size:13px;color:#5b6b7d;display:block;margin-bottom:2px}\ninput,select,button,textarea{font:inherit}input,select,textarea{width:100%;padding:9px 10px;border:1px solid #cfd8e2;border-radius:8px;background:#fff}\n.row{display:flex;gap:8px;align-items:flex-end}.row>*{min-width:0}\nbutton{border:0;border-radius:8px;padding:10px 14px;background:#ff8c1a;color:#111;font-weight:700}\nbutton.g{background:#e8edf3;color:#334}button:disabled{opacity:.5}\nul{list-style:none;margin:0;padding:0}li{display:flex;gap:10px;align-items:flex-start;padding:10px 4px;border-bottom:1px solid #eef1f5}li:last-child{border:0}\nli .ck{flex:none;width:28px;height:28px;border:2px solid #9aa8b6;border-radius:6px;background:#fff;padding:0;font-size:18px;line-height:24px;color:#1a7f37}\nli.late .ck{border-color:#e5484d}li.soon .ck{border-color:#ff8c1a}\nli .tx{flex:1;min-width:0;word-break:break-word}li .mt{font-size:12.5px;color:#7a8794}\nli .tg{display:inline-block;font-size:12px;padding:0 7px;border-radius:9px;background:#e8edf3;margin-right:4px}\nli.late .tg{background:#e5484d;color:#fff}li.soon .tg{background:#ff8c1a;color:#111}\nli.ug{background:#fff1f0;border-radius:8px}li .ugb{display:inline-block;font-size:12px;font-weight:800;padding:0 7px;border-radius:5px;background:#e5484d;color:#fff;margin-right:6px;vertical-align:1px}\nli .ugt{flex:none;background:none;padding:2px 4px;font-size:12px;color:#9aa5b1;border:1px solid #dfe5ec}li.ug .ugt{color:#e5484d;border-color:#e5484d}\n.pri{display:flex;gap:6px;margin-top:8px}.pri button{flex:1;background:#e8edf3;color:#334;font-weight:600}.pri button.on{background:#1d2733;color:#fff}.pri button.on.u{background:#e5484d}\nli.dn .tx{color:#9aa5b1;text-decoration:line-through}li.dn .ck{border-color:#1a7f37}\nli .del{flex:none;background:none;color:#b0b8c2;padding:2px 6px;font-size:18px}\n#msg,#msg2{min-height:1.2em;font-size:14px;margin-top:6px}#msg.e,#msg2.e{color:#c4161c}#msg.o,#msg2.o{color:#1a7f37}\nh2{font-size:15px;margin:4px 0 6px;color:#5b6b7d}.bad{padding:40px 16px;text-align:center;color:#5b6b7d}\n<\/style><\/head><body>\n<header><h1>📝 待辦事項<\/h1><small>加了會出現在教室看板（電視輪播）；做完請打勾<\/small><\/header>\n<main id=\"app\"><div class=\"card\">讀取中…<\/div><\/main>\n<script>\nvar K = \"__K__\", PRE = \"__PRE__\", L = [], AN = [], NM = [], TD = \"\", ME = \"\", UG = false;\nif (typeof PRE !== \"object\" || !PRE) PRE = {};\nUG = !!PRE.u;\ntry { ME = localStorage.getItem(\"todoMe\") || \"\"; } catch (e) {}\nfunction $(i) { return document.getElementById(i); }\nfunction esc(s) { return String(s == null ? \"\" : s).replace(/[&<>\"]/g, function (c) { return { \"&\": \"&amp;\", \"<\": \"&lt;\", \">\": \"&gt;\", '\"': \"&quot;\" }[c]; }); }\nfunction days(d) { return Math.round((new Date(d.replace(/-/g, \"/\")) - new Date(TD.replace(/-/g, \"/\"))) / 864e5); }\nfunction md(d) { var x = new Date(d.replace(/-/g, \"/\")); return (x.getMonth() + 1) + \"/\" + x.getDate() + \"（\" + \"日一二三四五六\".charAt(x.getDay()) + \"）\"; }\nfunction run(op, a, btn) {\n  if (btn) btn.disabled = true;\n  google.script.run.withSuccessHandler(function (r) { if (btn) btn.disabled = false; L = r.list; AN = r.ann || []; OW = r.owners || []; if (r.names) NM = r.names; TD = r.today; draw(); if (op === \"add\") { $(\"t\").value = \"\"; $(\"d\").value = \"\"; if ($(\"w\")) $(\"w\").value = \"\"; say(\"o\", \"已加上，看板 5 分鐘內更新。\"); } if (op === \"annAdd\") { $(\"at\").value = \"\"; $(\"au\").value = \"\"; say2(\"o\", \"已發布，電視 5 分鐘內會出現。\"); } })\n    .withFailureHandler(function (e) { if (btn) btn.disabled = false; (/^ann/.test(op) ? say2 : say)(\"e\", (e && e.message) || String(e)); }).todoPublic(K, op, a);\n}\nfunction say(c, t) { var m = $(\"msg\"); if (m) { m.className = c; m.textContent = t; } }\nfunction say2(c, t) { var m = $(\"msg2\"); if (m) { m.className = c; m.textContent = t; } }\nfunction ann(x) { return '<li><div class=\"tx\">' + esc(x.text) + '<div class=\"mt\">' + esc(x.by) + \" 發布\" + (x.until ? \"・顯示到 \" + md(x.until) : \"\") + '<\/div><\/div>' + (x.by === ME ? '<button class=\"del\" data-id=\"' + esc(x.id) + '\" data-op=\"annDel\" title=\"刪掉\">🗑<\/button>' : \"\") + \"<\/li>\"; }\nvar OW = [], FW = null;   // 👥 分誰要做（管理者在系統設定填）；FW＝只看誰（null＝全部）\nfunction owIdx(w) { var i = OW.indexOf(w); return i < 0 ? 99 : i; }\nfunction item(x) {\n  var c = x.done ? \"dn\" : \"\", tg = \"\";\n  if (!x.done && x.due) { var n = days(x.due); if (n <= 0) { c = \"late\"; tg = n < 0 ? md(x.due) + \" 已過 \" + (-n) + \" 天\" : \"今天到期\"; } else if (n <= 3) { c = \"soon\"; tg = md(x.due) + \" 還有 \" + n + \" 天\"; } else tg = md(x.due) + \" 前\"; }\n  if (x.urgent && !x.done) c += \" ug\";\n  return '<li class=\"' + c + '\"><button class=\"ck\" data-id=\"' + esc(x.id) + '\" data-op=\"' + (x.done ? \"undo\" : \"done\") + '\" title=\"' + (x.done ? \"改回沒做完\" : \"做完了\") + '\">' + (x.done ? \"✓\" : \"\") + '<\/button>' +\n    '<div class=\"tx\">' + (x.urgent && !x.done ? '<span class=\"ugb\">急件<\/span>' : '') + esc(x.text) + '<div class=\"mt\">' + (tg ? '<span class=\"tg\">' + tg + '<\/span>' : \"\") + (OW.length && x.who ? '<span class=\"tg\" style=\"background:#e8edf3;color:#334\">👤 ' + esc(x.who) + '<\/span>' : '') + esc(x.by) + ' 加的' + (x.done ? '・' + esc(x.doneBy) + ' ' + esc(x.doneAt.slice(5)) + ' 做完' : \"\") + '<\/div><\/div>' +\n    (!x.done ? '<button class=\"ugt\" data-id=\"' + esc(x.id) + '\" data-op=\"urgent\">' + (x.urgent ? '急件' : '普通') + '<\/button>' : '') +\n    (x.by === ME ? '<button class=\"del\" data-id=\"' + esc(x.id) + '\" data-op=\"del\" title=\"刪掉\">🗑<\/button>' : \"\") + '<\/li>';\n}\nfunction grouped(list) {\n  if (!OW.length) return list.map(item).join(\"\");\n  var last = null;\n  return list.slice().sort(function (a, b) { return owIdx(a.who) - owIdx(b.who); }).map(function (x) {\n    var g = x.who !== last ? '<li style=\"background:none;border:0;padding:8px 0 0;font-weight:700;color:#1d2733\">👤 ' + esc(x.who || \"其他\") + '<\/li>' : \"\"; last = x.who; return g + item(x);\n  }).join(\"\");\n}\nfunction draw() {\n  var open = L.filter(function (x) { return !x.done; }).sort(function (a, b) { return (b.urgent ? 1 : 0) - (a.urgent ? 1 : 0) || (a.due || \"9999\") < (b.due || \"9999\") ? -1 : (a.due || \"9999\") > (b.due || \"9999\") ? 1 : 0; }), done = L.filter(function (x) { return x.done; });\n  if (FW !== null) { open = open.filter(function (x) { return x.who === FW; }); done = done.filter(function (x) { return x.who === FW; }); }\n  var keep = $(\"t\") ? { t: $(\"t\").value, d: $(\"d\").value, w: $(\"w\") ? $(\"w\").value : \"\" } : { t: PRE.t || \"\", d: PRE.d || \"\" }, ak = $(\"at\") ? { t: $(\"at\").value, u: $(\"au\").value } : { t: \"\", u: \"\" };\n  if (!$(\"t\") && PRE.t) setTimeout(function () { say(\"o\", \"別的系統帶過來的內容已經填好，確認後按「＋ 加上」。\"); }, 0);\n  $(\"app\").innerHTML = '<div class=\"card\"><label>你是誰<\/label><select id=\"me\"><option value=\"\">（請選你的名字）<\/option>' + NM.concat(ME && NM.indexOf(ME) < 0 ? [ME] : []).map(function (n) { return '<option' + (n === ME ? \" selected\" : \"\") + '>' + esc(n) + '<\/option>'; }).join(\"\") + '<\/select>' +\n    '<div style=\"height:10px\"><\/div><label>待辦內容<\/label><input id=\"t\" maxlength=\"120\" placeholder=\"例如：烘二冰箱不冷、缺打蛋器 2 支\">' +\n    (OW.length ? '<div style=\"margin-top:8px\"><label>誰要做<\/label><select id=\"w\"><option value=\"\">（我自己）<\/option>' + OW.map(function (o) { return '<option>' + esc(o) + '<\/option>'; }).join(\"\") + '<\/select><\/div>' : '') +\n    '<div class=\"row\" style=\"margin-top:8px\"><div style=\"flex:1\"><label>到期日（可空白）<\/label><input id=\"d\" type=\"date\"><\/div><button id=\"add\">＋ 加上<\/button><\/div>' +\n    '<div class=\"pri\"><button type=\"button\" data-pri=\"0\" class=\"' + (UG ? '' : 'on') + '\">普通<\/button><button type=\"button\" data-pri=\"1\" class=\"u' + (UG ? ' on' : '') + '\">🔴 急件<\/button><\/div><div id=\"msg\"><\/div><\/div>' +\n    (OW.length ? '<div class=\"pri\" style=\"margin:0 0 8px\">' + [null].concat(OW).map(function (o) { return '<button type=\"button\" data-fw=\"' + (o === null ? \"*\" : esc(o)) + '\" class=\"' + (FW === o ? \"on\" : \"\") + '\">' + (o === null ? \"全部\" : \"👤 \" + esc(o)) + '<\/button>'; }).join(\"\") + '<\/div>' : '') +\n    '<div class=\"card\"><h2>還沒做完 ' + open.length + ' 件<\/h2><ul>' + (open.length ? grouped(open) : '<li><div class=\"tx mt\">目前沒有待辦 🎉<\/div><\/li>') + '<\/ul><\/div>' +\n    (done.length ? '<div class=\"card\"><h2>做完了（3 天後自動清掉）<\/h2><ul>' + done.map(item).join(\"\") + '<\/ul><\/div>' : \"\") +\n    '<div class=\"card\"><h2>📢 電視公告（大字輪播）<\/h2><label>公告內容<\/label><textarea id=\"at\" maxlength=\"100\" rows=\"2\" placeholder=\"例如：明天 10:00 全科會議，地點科辦\"><\/textarea>' +\n    '<div class=\"row\" style=\"margin-top:8px\"><div style=\"flex:1\"><label>顯示到哪天（空白＝3 天）<\/label><input id=\"au\" type=\"date\"><\/div><button id=\"aadd\">📢 發布<\/button><\/div><div id=\"msg2\"><\/div>' +\n    (AN.length ? '<ul style=\"margin-top:6px\">' + AN.map(ann).join(\"\") + '<\/ul>' : '') + '<\/div>' +\n    '<div style=\"text-align:center;margin:8px 0 20px\"><button class=\"g\" id=\"rf\">⟳ 重新整理<\/button><\/div>';\n  if ($(\"w\")) $(\"w\").value = keep.w || \"\";\n  $(\"t\").value = keep.t; $(\"d\").value = keep.d; $(\"at\").value = ak.t; $(\"au\").value = ak.u;\n}\ndocument.addEventListener(\"change\", function (e) { if (e.target.id === \"me\") { ME = e.target.value; try { localStorage.setItem(\"todoMe\", ME); } catch (x) {} draw(); } });\ndocument.addEventListener(\"click\", function (e) {\n  var b = e.target.closest(\"button\"); if (!b) return;\n  if (b.id === \"rf\") return run(\"list\", {}, b);\n  if (b.hasAttribute(\"data-fw\")) { var f = b.getAttribute(\"data-fw\"); FW = f === \"*\" ? null : f; draw(); return; }\n  if (b.hasAttribute(\"data-pri\")) { UG = b.getAttribute(\"data-pri\") === \"1\"; [].forEach.call(document.querySelectorAll(\"[data-pri]\"), function (x) { x.classList.toggle(\"on\", x === b); }); return; }\n  if (!ME) { say(\"e\", \"請先在最上面選你的名字。\"); $(\"me\").focus(); return; }\n  if (b.id === \"aadd\") { if (!$(\"at\").value.trim()) { say2(\"e\", \"請打公告內容。\"); return; } return run(\"annAdd\", { by: ME, text: $(\"at\").value, until: $(\"au\").value }, b); }\n  if (b.id === \"add\") { if (!$(\"t\").value.trim()) { say(\"e\", \"請打待辦內容。\"); return; } var u = UG; UG = false; return run(\"add\", { by: ME, who: $(\"w\") ? $(\"w\").value : \"\", text: $(\"t\").value, due: $(\"d\").value, urgent: u }, b); }\n  var op = b.getAttribute(\"data-op\"); if (!op) return;\n  if (op === \"del\" && !confirm(\"刪掉這件待辦？\")) return;\n  if (op === \"annDel\" && !confirm(\"刪掉這則公告？\")) return;\n  run(op, { by: ME, id: b.getAttribute(\"data-id\") }, b);\n});\ndocument.addEventListener(\"keydown\", function (e) { if (e.key === \"Enter\" && e.target.id === \"t\") { e.preventDefault(); $(\"add\").click(); } });\nif (!K || K.indexOf(\"__\") === 0) $(\"app\").innerHTML = '<div class=\"bad\">這個待辦網址已經失效（管理者換了新網址）。<br>請跟管理者要新的網址。<\/div>';\nelse run(\"list\", {});\n<\/script><\/body><\/html>\n";

// 📱 平板警示燈的畫面（?lights=1）
const LIGHTS_HTML_ = "<!doctype html>\n<html lang=\"zh-Hant\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">\n<title>🚦 警示燈<\/title>\n<style>\n  @font-face{font-family:\"DSEG7\";src:url(\"https://cdn.jsdelivr.net/npm/dseg@0.46.0/fonts/DSEG7-Classic/DSEG7Classic-Bold.woff2\") format(\"woff2\");font-weight:700;font-display:swap}\n  *{box-sizing:border-box}\n  html,body{margin:0;height:100%}\n  body{--ho:#ff8c1a;--hr:#ff2a1f;--hg:#8cff3f;--hoff:#15181c;background:#0d1014;color:#eee;font-family:\"Noto Sans TC\",\"PingFang TC\",\"Microsoft JhengHei\",sans-serif;display:flex;flex-direction:column}\n  header{display:flex;align-items:center;gap:2.4vmin;padding:2vmin 3vmin 1.6vmin;background:linear-gradient(#2b3440,#1b222b);border-bottom:.4vmin solid #0a0c0f}\n  .tt{flex:1;min-width:0}\n  .tt b{display:block;font-size:4.2vmin;color:#fff;letter-spacing:.2em}\n  .tt span{display:block;font-size:1.8vmin;color:#aeb8c4;letter-spacing:.15em;margin-top:.4vmin}\n  #all{width:5vmin;height:5vmin;border-radius:50%;flex:none;background:var(--hg);box-shadow:0 0 2vmin rgba(140,255,63,.7)}\n  #all.y{background:var(--ho);box-shadow:0 0 2.4vmin rgba(255,140,26,.8)}\n  #all.r{background:var(--hr);box-shadow:0 0 3vmin rgba(255,42,31,.9);animation:hb 1s steps(1) infinite}\n  #clock{position:relative;font-family:\"DSEG7\",monospace;font-weight:700;color:var(--hr);text-shadow:0 0 .2em rgba(255,42,31,.75);background:#06080a;border:.3vmin solid #2b3440;border-radius:.6vmin;padding:.7vmin 1vmin;line-height:1;font-size:5.4vmin;white-space:nowrap}\n  #clock::before{content:\"88:88\";position:absolute;left:1vmin;top:.7vmin;color:var(--hoff);text-shadow:none}\n  #clock span{position:relative}\n  /* 拿掉黑底、外框和後面淡淡的 88:88（平板上會跟數字對不齊） */\n  #clock{background:none!important;border:0!important;padding:0!important}#clock::before{display:none!important}\n  #date{font-size:2vmin;color:#aeb8c4;text-align:center;margin-top:.5vmin;letter-spacing:.1em}\n  .bar{display:flex;gap:1.2vmin;align-items:center;padding:1.2vmin 3vmin;background:#1b222b;border-bottom:1px solid #0a0c0f;flex-wrap:wrap}\n  #sum{flex:1;min-width:30vmin;font-size:2.4vmin;font-weight:900;color:#cfd8e2;letter-spacing:.05em}\n  .bar a,.bar button{font:inherit;font-size:2.1vmin;padding:1vmin 2vmin;border-radius:.6vmin;border:1px solid #3a4552;background:#2b3440;color:#e6edf3;text-decoration:none;cursor:pointer}\n  .bar a.main{background:#ff8c1a;border-color:#ff8c1a;color:#111;font-weight:700}\n  .bar button.on{color:var(--hg);border-color:#3f6b25}\n  .hh,.hr .ln{display:grid;grid-template-columns:30% 22% 1fr;align-items:center;column-gap:1.2em}\n  .hh{margin:1.2vmin 3vmin 0;background:#1b222b;color:#e6edf3;font-size:1.6vmin;font-weight:700;letter-spacing:.15em;padding:.4em 2.7vmin;column-gap:3.24vmin;line-height:1.2;border-radius:.3em .3em 0 0}\n  .hh small{display:block;font-size:.65em;color:#8d99a6;letter-spacing:.2em}\n  #rows{flex:1;display:flex;flex-direction:column;padding:0 3vmin 2.4vmin;min-height:0}\n  .hr{flex:1 1 0;min-height:0;margin-top:.5vmin;padding:.3em 1em;border-radius:.3em;background:#06080a;box-shadow:inset 0 0 0 1px #161b21;display:flex;flex-direction:column;justify-content:center;font-size:2.7vmin;cursor:pointer;overflow:hidden}\n  .hled{font-weight:900;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;-webkit-mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin;mask:radial-gradient(circle,#000 62%,transparent 74%) 0 0/.16vmin .16vmin}\n  .hr.open .hled.tx{white-space:normal}\n  .hled.tx.mqo{text-overflow:clip}.hled.tx .mq{display:inline-block;animation:mq var(--t) linear infinite}\n  @keyframes mq{0%,12%{transform:translateX(0)}88%,100%{transform:translateX(var(--d))}}\n  .nm{color:#e6edf3;font-size:1.1em;letter-spacing:.04em}\n  .ho{color:var(--ho);text-shadow:0 0 .2em rgba(255,140,26,.6)}.hg{color:var(--hg);text-shadow:0 0 .2em rgba(140,255,63,.5)}.hrr{color:var(--hr);text-shadow:0 0 .2em rgba(255,42,31,.6)}\n  .hst{justify-self:start;display:inline-flex;align-items:center;gap:.45em;max-width:100%;padding:.12em .6em;border:.12em solid currentColor;border-radius:.2em;background:#0b0f14;box-shadow:0 0 .35em -.1em currentColor;white-space:nowrap;font-weight:700}\n  .hst i{flex:none;width:.65em;height:.65em;border-radius:50%;background:currentColor;box-shadow:0 0 .45em currentColor}\n  .hst i.off{opacity:.12;box-shadow:none}\n  .hr.r{box-shadow:inset 0 0 0 .25vmin #7a1410,0 0 1.2vmin rgba(255,42,31,.35)}\n  .tx{font-size:.92em}\n  .hr.big{flex:1 1 0;max-height:16vmin}\n  #okg{flex:none;display:grid;grid-template-columns:repeat(auto-fill,minmax(26vmin,1fr));gap:.6vmin;margin-top:1.2vmin}\n  #okg div{background:#06080a;box-shadow:inset 0 0 0 1px #161b21;border-radius:.3em;padding:1vmin 1.2vmin;font-size:2.2vmin;display:flex;align-items:center;gap:.8vmin}\n  #okg div i{flex:none;width:1.4vmin;height:1.4vmin;border-radius:50%;background:var(--hg);box-shadow:0 0 .8vmin rgba(140,255,63,.7)}\n  #okg div span{color:#cfd8e2}\n  #okt{flex:none;margin-top:1.4vmin;font-size:1.9vmin;color:#8d99a6;letter-spacing:.15em}\n  #allok_x{flex:1;display:flex;align-items:center;justify-content:center;font-size:7vmin;letter-spacing:.2em}\n  .more{color:#8d99a6;font-size:.8em;font-weight:400}\n  @keyframes hb{50%{opacity:.25}}\n  #err{color:#ff8a80;font-size:2vmin;padding:.6vmin 3vmin 0}\n  @media (orientation:portrait){\n    .hh{display:none}\n    .hr .ln{grid-template-columns:1fr auto;row-gap:.3em}.hr .ln .tx{grid-column:1 / 3}\n    .hr{font-size:2.6vmin}\n    #sum{flex-basis:100%;font-size:2.2vmin}\n  }\n  @media (prefers-reduced-motion:reduce){#all.r,.hr.y .tl i{animation:none}}\n\n  /* ===== 跟電視看板同一個樣子 ===== */\n  header{display:grid;grid-template-columns:auto minmax(0,1fr) auto;align-items:center;gap:2.4vmin;padding:2.2vmin 3vmin 1.8vmin}\n  .tt b{font-size:4.6vmin;letter-spacing:.18em;display:flex;align-items:center;gap:1.6vmin;white-space:nowrap}\n  .tt span{font-size:1.8vmin}\n  #all{width:3.4vmin;height:3.4vmin}\n  #ana{width:12vmin;height:12vmin;display:block}\n  #ana .face{fill:#0b0e12;stroke:#ffb4b4;stroke-width:3}#ana .tk{stroke:#8d99a6;stroke-width:1.5;stroke-linecap:round}#ana .tk3{stroke:#e6edf3;stroke-width:3;stroke-linecap:round}\n  #ana .hh{stroke:#fff;stroke-width:5;stroke-linecap:round}#ana .hm{stroke:#fff;stroke-width:3.2;stroke-linecap:round}#ana .hs{stroke:#ff3b30;stroke-width:1.4;stroke-linecap:round}#ana .ctr{fill:#ff3b30}\n  .rt{display:flex;align-items:center;justify-content:flex-end;gap:2.4vmin;min-width:0}\n  .lab{text-align:center}.lab b{display:block;font-size:4.6vmin;color:#fff;letter-spacing:.08em;white-space:nowrap}\n  #date{font-size:2.6vmin;color:#e6edf3;margin-top:.6vmin}\n  #clock{font-size:8vmin;padding:1vmin 1.6vmin}#clock::before{left:1.6vmin;top:1vmin}\n  .bar{padding:0;background:none;border:0;gap:.8vmin;margin-top:1.4vmin;flex-wrap:nowrap;align-items:center}\n  .bar a,.bar button{white-space:nowrap}\n  #menu{position:fixed;right:3vmin;bottom:3vmin;z-index:9;display:flex;flex-direction:column;align-items:stretch;gap:1.4vmin;margin:0;padding:1.6vmin;background:rgba(20,25,32,.96);border:1px solid #3a4552;border-radius:1.2vmin;box-shadow:0 1vmin 4vmin rgba(0,0,0,.6);opacity:0;pointer-events:none;transform:translateY(2vmin);transition:opacity .2s,transform .2s}\n  #menu.show{opacity:1;pointer-events:auto;transform:none}\n  #menu a,#menu button{font-size:2.6vmin;padding:1.6vmin 3vmin;text-align:left;min-width:22vmin}\n  #chk{margin-top:1vmin}\n  .lab{display:none}.rt .dt{font-size:2.4vmin;color:#e6edf3;text-align:center;margin-top:.6vmin}\n  .mid{min-width:0;display:flex;flex-direction:column;align-items:center;padding:0 1.5vmin}\n  .cnt{display:flex;align-items:baseline;gap:2vmin;white-space:nowrap}\n  #sum{flex:none;min-width:0;font-size:2.9vmin;color:#cfd8e2;letter-spacing:.04em}\n  #sum b{font-size:1.3em;margin:0 .25em}#sum .r b{color:var(--hr)}#sum .y b{color:var(--ho)}#sum .g b{color:var(--hg)}\n  #chk{font-size:2vmin}\n  .bar a,.bar button{font-size:1.7vmin;padding:.7vmin 1.4vmin}\n  #rows{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:0 2.4vmin;padding:2vmin 3vmin 2.4vmin}\n  .col{display:flex;flex-direction:column;min-height:0;min-width:0}\n  .col .hh{margin:0}\n  .hh,.hr .ln{grid-template-columns:33% minmax(0,1fr) auto;column-gap:1em}\n  .hr .nm{font-size:1.05em;letter-spacing:.04em}\n  .hr .txw{min-width:0;display:flex;flex-direction:column;gap:.15em}.hr .txw .hled{font-size:.78em}.hr .txw .t2{color:#8d99a6}\n  .hr .hst{font-size:.8em}\n  .hr{flex:1 1 0;max-height:none;font-size:2.9vmin;padding:.2em 1em}\n  .hr .nm{color:var(--ho)}\n  .hr.g .nm{color:#8d99a6}.hr.g .tx{color:#5fae2e}\n  .hst.ok{color:var(--hg);border-color:#3f6b25;box-shadow:0 0 .35em -.1em var(--hg)}.hst.ok i{background:var(--hg);box-shadow:0 0 .45em var(--hg)}\n  .hst{justify-self:end;min-width:5.8em;justify-content:center}\n  .hst.hgy{color:#9aa4ae;border-color:#3a434d;box-shadow:none}.hst.hgy i{background:#c8d0d8;box-shadow:none}\n  .hr.ph{visibility:hidden}\n  /* 上面一條越窄越好：全部排成一行 */\n  header{padding:1vmin 3vmin;gap:2vmin}\n  .tt span{display:none}.tt b{font-size:3.6vmin}#all{width:2.6vmin;height:2.6vmin}\n  .mid{flex-direction:row;align-items:baseline;justify-content:center;gap:2.4vmin}#chk{margin:0;font-size:1.9vmin}\n  #sum{font-size:2.6vmin}\n  .lab{display:none!important}.rt>div:not(.lab){display:flex;align-items:center;gap:1.6vmin}.rt .dt{margin:0;font-size:2.2vmin;white-space:nowrap}\n  #clock{font-size:5vmin;padding:.4vmin 1.2vmin}\n  #rows{padding-top:1.2vmin}\n  @media (orientation:portrait){\n    header{display:flex}.tt{flex:1}.lab{display:none}.tt span{display:none}\n    #rows{grid-template-columns:1fr}\n    .hh,.hr .ln{grid-template-columns:minmax(0,1fr) auto}.hr .ln .txw{grid-column:1 / 3;grid-row:2}.hh div:nth-child(2){display:none}\n    #sum,#chk{font-size:2.8vmin}#sum{flex-basis:auto}\n    header{flex-wrap:wrap;row-gap:1.2vmin}.mid{order:5;flex-basis:100%;align-items:flex-start;padding:0}.cnt{flex-wrap:wrap}\n    header{row-gap:.6vmin}.mid{justify-content:flex-start}#sum,#chk{font-size:2.4vmin}\n  }\n  /* ===== 酷一點 ===== */\n  /* 🚨 旋轉警示燈：紅燈時像警車的燈在轉；正常時綠燈慢慢一明一暗 */\n  #all{position:relative;overflow:hidden}\n  #all:not(.r):not(.y){animation:brz 3.2s ease-in-out infinite}\n  @keyframes brz{50%{box-shadow:0 0 .4vmin rgba(140,255,63,.25);filter:brightness(.7)}}\n  #all.r{animation:none;background:radial-gradient(circle,#ff8a80 0 22%,#d40000 60%,#7a0000 100%);box-shadow:0 0 3vmin rgba(255,42,31,.9)}\n  #all.r::after{content:\"\";position:absolute;inset:-40%;background:conic-gradient(from 0deg,rgba(255,255,255,.95) 0 14%,transparent 30% 64%,rgba(255,255,255,.75) 72% 84%,transparent 96%);mix-blend-mode:overlay;animation:spin .9s linear infinite}\n  #all.r{animation:glw .9s linear infinite}\n  @keyframes spin{to{transform:rotate(360deg)}}\n  @keyframes glw{0%,100%{box-shadow:0 0 3.4vmin 0 rgba(255,42,31,.95)}50%{box-shadow:0 0 1vmin 0 rgba(255,42,31,.4)}}\n  .tt b{gap:2vmin}.tt #all{display:inline-block!important;width:4vmin!important;height:4vmin!important}\n  /* 🔤 機場翻牌：字換了就一格一格翻過去 */\n  .fl{display:inline-block;transform-origin:50% 50%;animation:fl .5s cubic-bezier(.3,1.4,.5,1) both;animation-delay:calc(var(--i) * 35ms);backface-visibility:hidden}\n  @keyframes fl{0%{transform:perspective(2em) rotateX(-95deg);opacity:0;filter:brightness(2)}55%{transform:perspective(2em) rotateX(18deg);opacity:1}100%{transform:none;opacity:1}}\n  .hst.flp{animation:fls .55s ease-out both}@keyframes fls{0%{transform:perspective(6em) rotateX(-90deg)}60%{transform:perspective(6em) rotateX(15deg)}100%{transform:none}}\n  /* 🆕 剛亮起來的：NEW 標籤 10 分鐘 */\n  /* 剛亮起來的（10 分鐘內）：整列外框慢慢發光，不用字 */\n  .hr.nwr{animation:nwg 1.6s ease-in-out infinite}\n  .hr.r.nwr{--nc:255,42,31}.hr.y.nwr{--nc:255,140,26}\n  @keyframes nwg{50%{box-shadow:0 0 1.4em .1em rgba(var(--nc),.75),inset 0 0 .8em rgba(var(--nc),.25)}}\n  @media (prefers-reduced-motion:reduce){#all,#all::after,.fl,.hst.flp,.hr.nwr{animation:none!important}}\n  .tl{flex:none;display:inline-flex;gap:.22em;padding:.14em .26em;border-radius:.7em;background:#05070a;border:.06em solid #2a323b;box-shadow:inset 0 0 .3em #000}\n  .tl i,.tl em{display:block;width:.62em;height:.62em;border-radius:50%}\n  .tl em{opacity:.16}.tl em.r{background:#ff2a1f}.tl em.y{background:#ff8c1a}.tl em.g{background:#8cff3f}\n  .hst .tl i.r{background:#ff2a1f;box-shadow:0 0 .5em #ff2a1f}.hst .tl i.y{background:#ff8c1a;box-shadow:0 0 .5em #ff8c1a}.hst .tl i.g{background:#8cff3f;box-shadow:0 0 .5em #8cff3f}\n  .hst .tl i.off{opacity:.16;box-shadow:none}\n  /* 排整齊：狀態欄固定寬，每個框一樣大；燈在左邊、字置中 */\n  .hh,.hr .ln{grid-template-columns:31% minmax(0,1fr) 7.6em!important}\n  .hst{justify-self:stretch!important;width:100%;min-width:0!important;box-sizing:border-box;justify-content:flex-start!important;padding:.12em .4em!important}\n  .hst .tl{margin-right:.1em}.hst{text-align:center}.hst>.tl+*{flex:1}\n  .hh div:nth-child(3){text-align:center}\n  @media (orientation:portrait){.hh,.hr .ln{grid-template-columns:minmax(0,1fr) 7.6em!important}.hr .ln .hst{grid-column:2;grid-row:1 / 3;align-self:center}}\n  /* 🚦 狀態只用紅綠燈（橫的、大顆），沒有字 */\n  .hh,.hr .ln{grid-template-columns:31% minmax(0,1fr) auto!important}\n  .hh div:nth-child(3){grid-column:auto;text-align:center;min-width:4.2em}\n  .tl{flex-direction:row;gap:.22em;padding:.16em .26em;border-radius:1em;align-self:center;justify-self:end;background:#020305;border:.08em solid #2f3842;box-shadow:inset 0 0 .4em #000,0 0 .3em rgba(0,0,0,.6)}\n  .tl i,.tl em{width:1.05em;height:1.05em}\n  .tl em{opacity:.13}\n  .tl i.r{background:radial-gradient(circle at 35% 35%,#ffb3ad,#ff2a1f 55%,#a30d06);box-shadow:0 0 .8em #ff2a1f}\n  .tl i.y{background:radial-gradient(circle at 35% 35%,#ffd9a8,#ff8c1a 55%,#a34f00);box-shadow:0 0 .8em #ff8c1a}\n  .tl i.g{background:radial-gradient(circle at 35% 35%,#e3ffc9,#8cff3f 55%,#3f8a10);box-shadow:0 0 .8em #8cff3f}\n  .tl i.off{opacity:.13;box-shadow:none}\n  .tl.flp{animation:fls .55s ease-out both}\n  @media (orientation:portrait){.hh,.hr .ln{grid-template-columns:minmax(0,1fr) auto!important}.hr .ln .tlw{grid-column:2;grid-row:1 / 3}}\n  /* 🚦 方框燈罩＋馬賽克（像點陣 LED，一格一格的） */\n  .tl{border-radius:.14em!important;padding:.14em .18em!important;gap:.18em!important;border:.1em solid #39424c!important;background:#05070a!important}\n  .tl i,.tl em{width:1.05em!important;height:1.05em!important;border-radius:50%!important}\n  .tl i{filter:drop-shadow(0 0 .25em currentColor)}\n  .tl i.r{color:#ff2a1f;background:radial-gradient(circle at 40% 40%,#ffd0cc,#ff2a1f 45%,#b3120a)!important}\n  .tl i.y{color:#ff8c1a;background:radial-gradient(circle at 40% 40%,#ffe3bf,#ff8c1a 45%,#b35e00)!important}\n  .tl i.g{color:#8cff3f;background:radial-gradient(circle at 40% 40%,#eaffd6,#8cff3f 45%,#4b9a14)!important}\n  .tl em{opacity:.14!important}\n  /* 燈旁邊直的兩個字：正常（綠）、注意（黃）、異常（紅） */\n  .tlw{display:inline-flex;align-items:center;gap:.3em;align-self:center;justify-self:end}\n  .vl{flex:none;display:flex;flex-direction:column;align-items:center;justify-content:center;font-size:.6em;line-height:1.05;font-weight:900;letter-spacing:0}\n  .vl.g{color:var(--hg);text-shadow:0 0 .4em rgba(140,255,63,.6)}.vl.y{color:var(--ho);text-shadow:0 0 .4em rgba(255,140,26,.6)}.vl.r{color:var(--hr);text-shadow:0 0 .4em rgba(255,42,31,.7)}\n  /* 📜 下方跑馬燈：每一項的詳細說明（紅、黃先跑，再跑今日動態） */\n  #tk{flex:none;display:flex;align-items:stretch;height:6vmin;background:#05070a;border-top:.3vmin solid #2a323b;font-size:3vmin;font-weight:800;overflow:hidden}\n  #tkL{flex:none;display:flex;align-items:center;padding:0 2vmin;background:#1b222b;color:#ffd23f;letter-spacing:.15em;font-size:2.6vmin;border-right:.3vmin solid #2a323b}\n  #tkW{flex:1;position:relative;overflow:hidden}\n  #tkS{position:absolute;left:0;top:0;bottom:0;display:flex;align-items:center;white-space:nowrap;will-change:transform;animation:tk var(--t,60s) linear infinite}\n  #tkS span{margin-right:4em}#tkS .r{color:var(--hr)}#tkS .y{color:var(--ho)}#tkS .g{color:var(--hg)}#tkS .a{color:#cfd6dd}\n  #tkS i{font-style:normal;color:#8d99a6;margin-right:.4em}\n  @keyframes tk{from{transform:translateX(var(--w0,100vw))}to{transform:translateX(-100%)}}\n  #rows{padding-bottom:1.4vmin!important}\n  @media (prefers-reduced-motion:reduce){#tkS{animation-duration:200s}}\n  /* 🟡 注意：黃燈慢慢一亮一暗（不會整個熄掉，拍照也看得出是黃燈） */\n  .hr.y .tl i.y{animation:ypl 1.6s ease-in-out infinite}\n  @keyframes ypl{50%{opacity:.35;box-shadow:0 0 .1em #ff8c1a}}\n  @media (prefers-reduced-motion:reduce){.hr.y .tl i.y{animation:none}}\n  /* 👉 點一項：跳出「打開那一頁」 */\n  #go{position:fixed;left:50%;bottom:9vmin;transform:translateX(-50%);z-index:10;display:none;flex-direction:column;gap:1.4vmin;min-width:52vmin;max-width:90vw;padding:2.4vmin;background:rgba(20,25,32,.98);border:.3vmin solid #3a4552;border-radius:1.6vmin;box-shadow:0 1vmin 6vmin rgba(0,0,0,.7);font-size:2.8vmin}\n  #go.show{display:flex}\n  #goT{font-size:3.6vmin;color:#fff}#goS{color:#cfd6dd;font-size:2.4vmin;line-height:1.5;max-height:24vmin;overflow:auto}\n  #go a,#go button{display:block;text-align:center;padding:1.6vmin 2vmin;border-radius:1vmin;font:inherit;font-weight:800;text-decoration:none;border:.25vmin solid #4a5563;background:#232b35;color:#fff;cursor:pointer}\n  #goA{background:#ff8c1a!important;border-color:#ff8c1a!important;color:#111!important;font-size:3.2vmin}\n  #goX{background:transparent!important;color:#8d99a6!important}\n  #goOK{background:#2ea043!important;border-color:#2ea043!important;color:#fff!important;font-size:3.2vmin;font-weight:800}\n  #sub{position:fixed;inset:0;z-index:30;display:none;flex-direction:column;background:radial-gradient(ellipse at top,#3a1d05 0%,#0b0d10 70%);color:#fff;padding:3vmin 4vmin;gap:2vmin;animation:subIn .45s ease-out}\n  #sub.show{display:flex}\n  @keyframes subIn{from{opacity:0;transform:scale(1.06)}to{opacity:1;transform:none}}\n  #sub .hd{display:flex;align-items:center;justify-content:space-between;gap:2vmin}\n  #sub .tag{background:#ff8c1a;color:#111;font-weight:900;font-size:4.4vmin;padding:1vmin 3vmin;border-radius:1.2vmin;box-shadow:0 0 5vmin rgba(255,140,26,.7);animation:tagB 1s ease-in-out 6}\n  @keyframes tagB{50%{box-shadow:0 0 1vmin rgba(255,140,26,.2)}}\n  #sub .q{color:#ffb766;font-size:2.8vmin;font-weight:800}\n  #sub .big{font-size:8.5vmin;font-weight:900;line-height:1.15;color:#ffd08a;text-shadow:0 0 3vmin rgba(255,140,26,.45)}\n  #sub .big small{display:block;font-size:4.6vmin;color:#fff;margin-top:1vmin}\n  #sub .meta{display:flex;flex-wrap:wrap;gap:1.2vmin 3vmin;font-size:3.4vmin;font-weight:800}\n  #sub .meta span{background:#1d232b;border:.2vmin solid #3a4552;border-radius:1vmin;padding:.6vmin 1.8vmin}\n  #sub .meta b{color:#ffb766;margin-right:1vmin}\n  #sub .it{flex:1;min-height:0;display:grid;grid-template-columns:repeat(auto-fill,minmax(30vmin,1fr));gap:1vmin 2vmin;align-content:start;overflow:hidden;\n    background:#11161c;border:.2vmin solid #2a333d;border-radius:1.4vmin;padding:2vmin}\n  #sub .it div{display:flex;justify-content:space-between;gap:1vmin;font-size:3vmin;border-bottom:.15vmin dashed #2a333d;padding:.5vmin 0}\n  #sub .it div b{color:#9fe870;white-space:nowrap} #sub .it div.ok b{color:#8d99a6} #sub .it div.ok i{color:#8d99a6;font-style:normal;font-size:2.2vmin}\n  #sub .warn{color:#ff6b6b;font-weight:900;font-size:3.2vmin}\n  #sub .ft{display:flex;justify-content:space-between;align-items:center;color:#8d99a6;font-size:2.4vmin}\n  #sub .bar{height:.8vmin;background:#2a333d;border-radius:1vmin;overflow:hidden;flex:1;margin:0 2vmin}#sub .bar i{display:block;height:100%;background:#ff8c1a;width:100%}\n  \n  #snd.off{background:#ff8c1a;color:#111;border-color:#ff8c1a}\n#hamb{position:relative;display:block;margin:.8vmin auto 0;background:#1d232b;color:#e6edf3;border:.2vmin solid #3a4552;border-radius:1vmin;font:inherit;font-size:3.4vmin;line-height:1;padding:.6vmin 2vmin;cursor:pointer}\n#hamb.off::after{content:\"\";position:absolute;top:-.6vmin;right:-.6vmin;width:1.8vmin;height:1.8vmin;border-radius:50%;background:#ff8c1a;animation:sndB 1.2s infinite}\n#menu{top:14vmin!important;bottom:auto!important}\n#menu .mnote{font-size:1.8vmin;color:#8b96a3;text-align:center} @keyframes sndB{50%{opacity:.45}}\n<\/style>\n<\/head>\n<body>\n<header>\n  <div class=\"tt\"><b><span id=\"all\"><\/span>警示燈狀態<\/b><span>三信家商 餐飲管理科 ・ ALERT STATUS<\/span><\/div>\n  <div class=\"mid\"><div class=\"cnt\"><span id=\"sum\" class=\"hled\">讀取中…<\/span><\/div>\n    <span id=\"chk\" class=\"hled ho\"><\/span><\/div>\n\n  <div class=\"rt\"><div class=\"lab\"><b id=\"lab\">現在狀態<\/b><span id=\"date\"><\/span><\/div><div><div id=\"clock\"><span id=\"clk\">--:--<\/span><\/div><div class=\"dt\" id=\"date2\"><\/div><button type=\"button\" id=\"hamb\" aria-label=\"選單\">☰<\/button><\/div><\/div>\n<\/header>\n<div id=\"err\"><\/div>\n<div id=\"menu\" class=\"bar\"><button type=\"button\" id=\"snd\" class=\"off\">🔇 語音播報關著<\/button><a id=\"siteA\" target=\"_blank\" rel=\"noopener\" style=\"display:none\">🛒 回訂貨系統<\/a><a id=\"rcvA\" target=\"_blank\" rel=\"noopener\" style=\"display:none\">📦 回驗收系統<\/a><a id=\"hxA\" target=\"_blank\" rel=\"noopener\" style=\"display:none\">🧾 回核銷系統<\/a><button type=\"button\" id=\"sndB\">🔕 聲音關<\/button><div class=\"mnote\">↗ 會開新的分頁，這頁留著不用重新登入<\/div><\/div>\n<div id=\"rows\"><\/div>\n<div id=\"go\"><b id=\"goT\"><\/b><div id=\"goS\"><\/div><button type=\"button\" id=\"goOK\" style=\"display:none\">✓ 我處理好了（變回綠燈）<\/button><a id=\"goA\" target=\"_blank\" rel=\"noopener\"><\/a><button type=\"button\" id=\"goM\">📖 看完整說明<\/button><button type=\"button\" id=\"goX\">✕ 關掉<\/button><\/div>\n<div id=\"sub\"><\/div>\n<div id=\"tk\"><b id=\"tkL\">詳細<\/b><div id=\"tkW\"><div id=\"tkS\"><\/div><\/div><\/div>\n<script>\nvar LK = \"__LK__\";   // 警示燈網址的鑰匙（伺服器填）\nvar $ = function (id) { return document.getElementById(id); };\nfunction lsGet(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }\nfunction lsSet(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }\nfunction esc(s) { return String(s == null ? \"\" : s).replace(/[&<>\"]/g, function (c) { return { \"&\": \"&amp;\", \"<\": \"&lt;\", \">\": \"&gt;\", '\"': \"&quot;\" }[c]; }); }\nvar D = null, off = 0, open = {}, snd = lsGet(\"lights.snd\") === \"1\", lastRed = -1, k = 0, wl = null, prevTx = {}, prevSt = {}, prevLv = null, liveN = 0, HEARD = {}, prevN = {};\nvar SEEN = {}; try { SEEN = JSON.parse(lsGet(\"lights.seen\") || \"{}\") || {}; } catch (e) {}\nvar WD = [\"日\", \"一\", \"二\", \"三\", \"四\", \"五\", \"六\"];\nfunction pad(n) { return (n < 10 ? \"0\" : \"\") + n; }\nfunction tick() {\n  var d = new Date(Date.now() + off);\n  $(\"clk\").textContent = pad(d.getHours()) + \":\" + pad(d.getMinutes());\n  var s = d.getSeconds(), mi = d.getMinutes() + s / 60, hr = d.getHours() % 12 + mi / 60;\n\n  $(\"date2\").textContent = $(\"date\").textContent = (d.getMonth() + 1) + \"/\" + d.getDate() + \"（\" + WD[d.getDay()] + \"）\";\n}\nsetInterval(tick, 1000);\nfunction render() {\n  if (!D) return;\n  var C = D.cats || [], red = 0, yel = 0, gN = 0;\n  C.forEach(function (c) {   // 🆕 剛亮起來的時間（NEW 標籤 10 分鐘）；打開時本來就亮的不算新的\n    var bad = c.lv === \"r\" || (c.lv === \"y\" && !c.soft);\n    if (!bad) delete SEEN[c.k]; else if (!SEEN[c.k]) SEEN[c.k] = prevLv ? Date.now() : 1;\n  });\n  lsSet(\"lights.seen\", JSON.stringify(SEEN));\n  C.forEach(function (c) { if (c.lv === \"r\") red += c.red || 1; else if (c.lv === \"y\" && !c.soft) yel++; else if (c.lv !== \"y\") gN++; });\n  $(\"all\").className = red ? \"r\" : yel ? \"y\" : \"\";\n  $(\"lab\").textContent = red ? \"要馬上處理\" : yel ? \"要留意\" : \"一切正常\";\n  $(\"sum\").innerHTML = '<span class=\"r\">紅燈<b>' + C.filter(function (c) { return c.lv === \"r\"; }).length + '<\/b>項<\/span>　<span class=\"y\">黃燈<b>' + C.filter(function (c) { return c.lv === \"y\"; }).length + '<\/b>項<\/span>　<span class=\"g\">正常<b>' + gN + '<\/b>項<\/span>';\n  $(\"chk\").textContent = D.at ? D.at + \" 檢查\" : \"\";\n  // 照順序：紅 → 黃 → 有空再看 → 正常；橫放分左右兩欄（先排滿左邊），直放一欄\n  var ord = function (c) { return c.lv === \"r\" ? 0 : c.lv === \"y\" && !c.soft ? 1 : c.lv === \"y\" ? 2 : 3; };\n  var L = C.map(function (c, i) { return [c, i]; }).sort(function (a, b) { return ord(a[0]) - ord(b[0]) || a[1] - b[1]; }).map(function (p) { return p[0]; });\n  // 🚦 三顆燈（紅、黃、綠）：現在是哪個狀態就亮哪一顆\n  var tl = function (c, st) {\n    var on = c.lv === \"r\" ? \"r\" : c.lv === \"y\" ? \"y\" : \"g\";\n    var vl = on === \"r\" ? \"異常\" : on === \"y\" ? \"注意\" : \"正常\";\n    return '<span class=\"tlw\"><b class=\"vl ' + on + '\"><span>' + vl.charAt(0) + \"<\/span><span>\" + vl.charAt(1) + '<\/span><\/b><span class=\"tl\" title=\"' + st + '\" data-n=\"' + (c.lv === \"r\" ? Math.max(1, c.red) : 0) + '\">' + [\"r\", \"y\", \"g\"].map(function (x) { return x === on ? '<i class=\"' + x + '\"><\/i>' : '<em class=\"' + x + '\"><\/em>'; }).join(\"\") + \"<\/span><\/span>\";\n  };\n  var row = function (c) {\n    if (!c) return '<div class=\"hr ph\"><div class=\"ln\"><span class=\"hled nm\">　<\/span><\/div><\/div>';\n    var Li = c.items || [], o = open[c.k], bad = c.lv === \"r\" || c.lv === \"y\";\n    var col = c.lv === \"r\" ? \"hrr\" : c.lv === \"y\" ? \"ho\" : \"hg\";\n    var st = c.lv === \"r\" ? \"馬上處理\" + (c.red > 1 ? \" ×\" + c.red : \"\") : c.soft ? \"有空再看\" : c.lv === \"y\" ? \"要留意\" : \"正常\";\n    var cut = function (s) { return esc(String(s).replace(/^[^\\s\\dA-Za-z\\u4e00-\\u9fff]+\\s/, \"\")); };\n    var tx = Li.length ? (o ? Li.map(cut).join(\"<br>\") : cut(Li[0])) : esc(c.ok), t2 = !o && Li.length > 1 ? (Li.length > 2 ? cut(Li[1]) + \"（還有 \" + (Li.length - 2) + \" 件）\" : cut(Li[1])) : \"\";\n    var nw = bad && SEEN[c.k] && Date.now() - SEEN[c.k] < 600000 ? \" nwr\" : \"\";\n    return '<div class=\"hr ' + (bad ? c.lv : \"g\") + (o ? \" open\" : \"\") + nw + '\" data-k=\"' + c.k + '\"><div class=\"ln\"><div class=\"hled nm\">' + c.icon + \" \" + esc(c.name) + \"<\/div>\" +\n      '<div class=\"txw\"><div class=\"hled tx ' + (bad ? col : \"\") + '\">' + tx + \"<\/div>\" + (t2 ? '<div class=\"hled tx t2\">' + t2 + \"<\/div>\" : \"\") + \"<\/div>\" +\n      tl(c, st) + \"<\/div><\/div>\";\n  };\n  var cols = matchMedia(\"(orientation:portrait)\").matches ? 1 : 2, per = Math.ceil(L.length / cols), head = '<div class=\"hh\"><div>項目<small>ITEM<\/small><\/div><div>說明<small>DETAIL<\/small><\/div><div>狀態<small>STATUS<\/small><\/div><\/div>', html = \"\";\n  for (var i = 0; i < cols; i++) { var part = L.slice(i * per, (i + 1) * per); while (part.length < per) part.push(null); html += '<div class=\"col\">' + head + part.map(row).join(\"\") + \"<\/div>\"; }\n  $(\"rows\").innerHTML = html;\n  // 🔤 翻牌：說明、狀態跟上次不一樣的，一格一格翻過去（第一次打開全部翻一次）\n  Array.prototype.forEach.call(document.querySelectorAll(\".hr[data-k]\"), function (r) {\n    var kk = r.dataset.k, tx = r.querySelector(\".txw\"), st = r.querySelector(\".tl\"), a = tx ? tx.textContent : \"\", b = st ? st.title : \"\";\n    if (prevTx[kk] !== a && tx) Array.prototype.forEach.call(tx.querySelectorAll(\".hled.tx\"), function (el) {\n      var n = 0; el.innerHTML = el.innerHTML.split(/(<[^>]+>)/).map(function (seg) { return seg.charAt(0) === \"<\" ? seg : Array.from(seg.replace(/&amp;/g, \"&\").replace(/&lt;/g, \"<\").replace(/&gt;/g, \">\").replace(/&quot;/g, '\"')).map(function (ch) { return '<span class=\"fl\" style=\"--i:' + (n++) + '\">' + (ch === \" \" ? \"&nbsp;\" : esc(ch)) + \"<\/span>\"; }).join(\"\"); }).join(\"\");\n    });\n    if (prevSt[kk] !== b && st) st.classList.add(\"flp\");\n    prevTx[kk] = a; prevSt[kk] = b;\n  });\n  if (snd && lastRed >= 0 && red > lastRed) beep(3); else if (snd && lastRed >= 0 && red === 0 && yel && $(\"all\").dataset.y !== String(yel) && $(\"all\").dataset.y) beep(1);\n  lastRed = red; $(\"all\").dataset.y = yel;\n  // 🆕 剛亮起來的時間（NEW 標籤用）；🗣️ 新的紅燈用語音念出來（打開後的第一次不念）\n  var lv = {}, said = [];\n  // 新亮的紅燈、綠燈變黃燈：都唸出來（「語音播報」或「聲音」開著；晚上 10 點到早上 6:30 不唸）\n  // 本來就亮黃燈（紅燈），後來多一件新的事：也唸新的那一件\n  var cleanT = function (s) { return String(s || \"\").replace(/^\\d{1,2}:\\d{2}\\s*/, \"\").replace(/^[^\\s\\dA-Za-z\\u4e00-\\u9fff]+\\s*/, \"\"); };\n  C.forEach(function (c) {\n    lv[c.k] = c.lv;\n    var its = (c.items || []).map(cleanT), was = prevLv && prevLv[c.k];\n    var fresh = its.filter(function (t) { return !HEARD[c.k + \"|\" + t]; });\n    var add = fresh.filter(function (t) { return !HEARD[c.k + \"#\" + t.replace(/\\d+/g, \"#\")]; });   // 只有數字變了不算新的事\n    if (!add.length && its.length > (prevN[c.k] || 0)) add = fresh;                                // 件數變多：是新的一件\n    if (prevLv && liveN > 1 && was) {\n      if ((c.lv === \"r\" && was !== \"r\") || (c.lv === \"y\" && was === \"g\")) said.push({ c: c, t: its[0] || \"\" });\n      else if ((c.lv === \"r\" || c.lv === \"y\") && was === c.lv && add.length) said.push({ c: c, t: add.slice(0, 2).join(\"，\"), more: true });\n    }\n    if (liveN > 0) { prevN[c.k] = its.length; its.forEach(function (t) { HEARD[c.k + \"|\" + t] = HEARD[c.k + \"#\" + t.replace(/\\d+/g, \"#\")] = 1; }); }\n  });\n  if (liveN > 0) prevLv = lv;\n  var voiceOn = SUBON && subAC && subAC.state === \"running\";\n  if ((snd || voiceOn) && said.length && !subQuiet()) {\n    var txt = said.map(function (x) {\n      var c = x.c;\n      return c.k === \"sos\" ? \"有老師回報臨時狀況\" : (c.lv === \"r\" ? \"紅燈，\" : \"黃燈，\") + c.name + (x.more ? \"多了一件\" : \"\") + (x.t ? \"，\" + x.t : \"\");\n    }).join(\"。\");\n    if (voiceOn) { subBeep(); setTimeout(function () { subSay(\"注意。\" + txt); }, 700); } else speak(txt);\n  }\n  // 📜 下方跑馬燈：內容有變才重新開始跑\n  var tkH = [], cutT = function (s) { return esc(String(s).replace(/^[^\\s\\dA-Za-z\\u4e00-\\u9fff]+\\s/, \"\")); };\n  L.forEach(function (c) {\n    if (c.k === \"act\") return;\n    var dt = (c.det || []).length ? c.det : c.items || [];   // 完整說明（是哪一家、哪幾樣）\n    if ((c.lv === \"r\" || c.lv === \"y\") && dt.length) tkH.push('<span class=\"' + (c.lv === \"r\" ? \"r\" : \"y\") + '\"><i>' + c.icon + \" \" + esc(c.name) + \"<\/i>\" + dt.map(cutT).join(\"　・　\") + \"<\/span>\");\n  });\n  if (!tkH.length) tkH.push('<span class=\"g\">✓ 全部 ' + C.length + ' 項都正常<\/span>');\n  var ac = C.filter(function (c) { return c.k === \"act\"; })[0];\n  if (ac && (ac.items || []).length) tkH.push('<span class=\"a\"><i>📣 今日動態<\/i>' + ac.items.slice(0, 8).map(esc).join(\"　・　\") + \"<\/span>\");\n  var tkS = tkH.join(\"\");\n  if ($(\"tkS\").dataset.h !== tkS) {\n    $(\"tkS\").dataset.h = tkS; $(\"tkS\").innerHTML = tkS;\n    var tw = $(\"tkS\").scrollWidth, ww = $(\"tkW\").clientWidth;\n    $(\"tkS\").style.setProperty(\"--w0\", ww + \"px\");\n    $(\"tkS\").style.setProperty(\"--t\", Math.max(15, (tw + ww) / (ww * 0.09)).toFixed(1) + \"s\");\n    $(\"tkS\").style.animation = \"none\"; void $(\"tkS\").offsetWidth; $(\"tkS\").style.animation = \"\";\n  }\n  // 項目很多（直放一欄 17 行）一行變很矮：字跟著縮小，框才不會被切掉\n  var HR = document.querySelectorAll(\".hr:not(.open):not(.ph)\");\n  Array.prototype.forEach.call(HR, function (r) { r.style.fontSize = \"\"; });\n  if (HR.length) {\n    var rh = HR[0].getBoundingClientRect().height, base = parseFloat(getComputedStyle(HR[0]).fontSize), fs = Math.min(base, rh / (matchMedia(\"(orientation:portrait)\").matches ? 3.2 : 1.9));\n    if (fs < base) Array.prototype.forEach.call(HR, function (r) { r.style.fontSize = Math.max(9, fs) + \"px\"; });\n  }\n  // 字太長、後面變成「…」的：改成橫的跑馬燈，慢慢跑到最後，停一下再從頭\n  Array.prototype.forEach.call(document.querySelectorAll(\".hr:not(.open) .hled.tx\"), function (el) {\n    var over = el.scrollWidth - el.clientWidth; if (over <= 2) return;\n    el.classList.add(\"mqo\"); el.innerHTML = '<span class=\"mq\">' + el.innerHTML + \"<\/span>\";\n    var sp = el.firstChild, d = over + el.clientWidth * 0.05;\n    sp.style.setProperty(\"--d\", -d + \"px\"); sp.style.setProperty(\"--t\", Math.max(6, d / (el.clientHeight * 2.2) / 0.76 + 3).toFixed(1) + \"s\");\n  });\n}\naddEventListener(\"resize\", function () { render(); });\n// 👉 點一項：跳出「打開那一頁」（訂貨網直接到那個分頁；進貨的到驗收網）\nvar GO = { print: [\"viewSummary\", \"訂單彙整\"], approve: [\"viewSummary\", \"訂單彙整\"], act: [\"viewSummary\", \"訂單彙整\"], order: [\"viewVendor\", \"廠商訂貨單\"], draft: [\"viewVendor\", \"廠商訂貨單\"], deduct: [\"viewVendor\", \"廠商訂貨單\"],\n  newitem: [\"viewPending\", \"審核食材\"], wish: [\"viewWish\", \"建議信箱\"], dl: [\"viewSchedule\", \"總課表\"], rcv: [\"R\", \"驗收網\"], arrive: [\"R\", \"驗收網\"], slip: [\"R\", \"驗收網「💰 銷貨單」\"] };\nvar goK = \"\", goT0;\nfunction goHide() { $(\"go\").classList.remove(\"show\"); clearTimeout(goT0); }\n$(\"rows\").addEventListener(\"click\", function (e) {\n  var t = e.target.closest(\".hr[data-k]\"); if (!t || !D) return;\n  var c = (D.cats || []).filter(function (x) { return x.k === t.dataset.k; })[0]; if (!c) return;\n  var g = GO[c.k] || [\"viewSettings\", \"系統設定\"], url = g[0] === \"R\" ? D.receiveUrl : D.siteUrl ? D.siteUrl + (D.siteUrl.indexOf(\"?\") < 0 ? \"?\" : \"&\") + \"page=v-\" + g[0] : \"\";\n  goK = c.k; $(\"goT\").textContent = c.icon + \" \" + c.name;\n  var dt = (c.det || []).length ? c.det : c.items || [];\n  $(\"goS\").innerHTML = dt.length ? dt.map(function (s) { return \"・\" + esc(s); }).join(\"<br>\") : esc(c.ok || \"\");\n  if (url) { $(\"goA\").href = url; $(\"goA\").textContent = \"👉 打開\" + (g[0] === \"R\" ? \"\" : \"訂貨網「\") + g[1] + (g[0] === \"R\" ? \"\" : \"」\") + \"看\"; $(\"goA\").style.display = \"\"; } else $(\"goA\").style.display = \"none\";\n  $(\"goM\").textContent = open[c.k] ? \"📕 收起說明\" : \"📖 在這裡展開說明\";\n  $(\"goOK\").style.display = c.k === \"act\" && c.lv === \"y\" ? \"\" : \"none\"; $(\"goOK\").disabled = false; $(\"goOK\").textContent = \"✓ 我處理好了（變回綠燈）\";\n  $(\"go\").classList.add(\"show\"); $(\"menu\").classList.remove(\"show\");\n  clearTimeout(goT0); goT0 = setTimeout(goHide, 15000);\n});\n$(\"goM\").addEventListener(\"click\", function () { open[goK] = !open[goK]; goHide(); render(); });\n$(\"goX\").addEventListener(\"click\", goHide);\n// 📣 今日動態：處理好了 → 現在這些不再亮黃燈（之後有新的才再亮）\n$(\"goOK\").addEventListener(\"click\", function () {\n  // 不用等伺服器：這台馬上記住、馬上變綠燈；伺服器在背景記（其他台也會跟著變）\n  var ac = ((D && D.cats) || []).filter(function (x) { return x.k === \"act\"; })[0], s0 = Number(lsGet(\"lights.actSeen\") || 0);\n  lsSet(\"lights.actSeen\", String(Math.max(s0, (ac && ac.hotMs) || 0, Date.now() + off)));\n  (D.cats || []).forEach(function (x) { if (x.k === \"act\") x.lv = \"g\"; }); render(); goHide();\n  var retry = function (n) { google.script.run.withSuccessHandler(function (t) { if (t) lsSet(\"lights.actSeen\", String(Math.max(Number(lsGet(\"lights.actSeen\") || 0), t))); })\n    .withFailureHandler(function () { if (n > 0) setTimeout(function () { retry(n - 1); }, 5000); }).actAck(LK); };\n  retry(3);\n});\n$(\"goA\").addEventListener(\"click\", function () { setTimeout(goHide, 300); });\n// 紅燈：有幾件就閃幾下，停一下再閃\nsetInterval(function () {\n  k = (k + 1) % 1000;\n  Array.prototype.forEach.call(document.querySelectorAll(\".hr.r .tl i\"), function (l) {\n    var n = Math.max(1, Math.min(Number(l.parentNode.getAttribute(\"data-n\")) || 1, 5)), cyc = n * 2 + 3, s = k % cyc;\n    l.classList.toggle(\"off\", s < n * 2 && s % 2 === 1);\n  });\n}, 350);\nvar AC = null;\nfunction beep(n) {\n  try {\n    AC = AC || new (window.AudioContext || window.webkitAudioContext)();\n    for (var i = 0; i < n; i++) [880, 660].forEach(function (f, j) {\n      var o = AC.createOscillator(), g = AC.createGain(), t = AC.currentTime + i * 0.7 + j * 0.25;\n      o.frequency.value = f; o.connect(g); g.connect(AC.destination);\n      g.gain.setValueAtTime(0.0001, t); g.gain.exponentialRampToValueAtTime(0.4, t + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t + 0.22);\n      o.start(t); o.stop(t + 0.25);\n    });\n  } catch (e) {}\n}\nfunction speak(t) {\n  try {\n    if (!window.speechSynthesis) return;\n    var u = new SpeechSynthesisUtterance(\"注意。\" + numSay(t)), v = speechSynthesis.getVoices().filter(function (x) { return /zh[-_](TW|HK)|zh-Hant/i.test(x.lang); })[0] || speechSynthesis.getVoices().filter(function (x) { return /^zh/i.test(x.lang); })[0];\n    u.lang = v ? v.lang : \"zh-TW\"; if (v) u.voice = v; u.rate = 0.95;\n    speechSynthesis.cancel(); setTimeout(function () { speechSynthesis.speak(u); }, 1600);\n  } catch (e) {}\n}\nfunction keepAwake() { try { if (navigator.wakeLock && !wl) navigator.wakeLock.request(\"screen\").then(function (x) { wl = x; x.addEventListener(\"release\", function () { wl = null; }); }); } catch (e) {} }\ndocument.addEventListener(\"visibilitychange\", function () { if (!document.hidden && (snd || document.fullscreenElement)) keepAwake(); });\nfunction sndShow() { $(\"sndB\").textContent = snd ? \"🔔 聲音開\" : \"🔕 聲音關\"; $(\"sndB\").classList.toggle(\"on\", snd); }\n$(\"sndB\").addEventListener(\"click\", function () { snd = !snd; lsSet(\"lights.snd\", snd ? \"1\" : \"\"); sndShow(); if (snd) { beep(1); keepAwake(); try { var u = new SpeechSynthesisUtterance(\"語音播報開啟\"); u.lang = \"zh-TW\"; speechSynthesis.speak(u); } catch (e) {} } });\n// 點日期旁的 ☰：跳出選單（語音、回訂貨／驗收／核銷），10 秒沒動就收起來；點別的地方就收起來\nvar mT;\nfunction menuHide() { $(\"menu\").classList.remove(\"show\"); }\ndocument.addEventListener(\"click\", function (e) {\n  clearTimeout(mT);\n  if (e.target.closest(\"#menu a\")) { menuHide(); return; }\n  if (e.target.closest(\".hr[data-k]\") || e.target.closest(\"#go\")) return;   // 點的是某一項：上面跳「打開那一頁」，不跳選單\n  goHide();\n  if (e.target.closest(\"#hamb\")) $(\"menu\").classList.toggle(\"show\");\n  else if (!e.target.closest(\"#menu\")) menuHide();\n  if ($(\"menu\").classList.contains(\"show\")) mT = setTimeout(menuHide, 10000);\n});\nsndShow();\n// 🔄 程式更新了（伺服器的版本跟這頁不一樣）：自己換成新的畫面，不用去平板上重新整理\nvar LVER = null, lup = false;\nfunction checkVer(v) {\n  if (!v) return;\n  if (!LVER) { LVER = v; return; }\n  if (v === LVER || lup) return;\n  var last = Number(lsGet(\"lights.sw\") || 0);\n  if (Date.now() - last < 180000) return;   // 3 分鐘內換過一次了：先不要一直換\n  lsSet(\"lights.sw\", String(Date.now())); lup = true;\n  google.script.run.withSuccessHandler(function (x) {\n    if (!x || x.indexOf(\"<\/html>\") < 0) { lup = false; return; }\n    var hi = setTimeout(function () {}, 0);\n    for (var i = 0; i <= hi; i++) { clearTimeout(i); clearInterval(i); }\n    try { speechSynthesis.cancel(); } catch (e) {}\n    document.open(); document.write(x); document.close();\n  }).withFailureHandler(function () { lup = false; }).getLightsPage(LK);\n}\n// 📣 今日動態按過「處理好了」：這台也記住時間，之前的不再亮（伺服器那邊也有記，兩邊都算）\nfunction actFix(r) { var s = Number(lsGet(\"lights.actSeen\") || 0); ((r && r.cats) || []).forEach(function (x) { if (x.k === \"act\" && x.lv === \"y\" && x.hotMs && x.hotMs <= s) x.lv = \"g\"; }); }\nfunction load() {\n  google.script.run.withSuccessHandler(function (r) {\n    actFix(r); D = r; liveN++; if (window.SCRF && r.ver !== \"lock\") try { parent.scrRed(r.cats); } catch (e) {} $(\"err\").textContent = \"\"; checkVer(r.ver); try { subCheck(r.subs); } catch (e) {} try { lsSet(\"lights.last\", JSON.stringify(r)); } catch (e) {}\n    var p = String(r.now || \"\").split(/[- :]/);\n    if (p.length >= 6) { var sv = new Date(+p[0], +p[1] - 1, +p[2], +p[3], +p[4], +p[5]); off = sv - new Date(); if (Math.abs(off) < 60000) off = 0; }\n    if (r.receiveUrl) { $(\"rcvA\").href = r.receiveUrl; $(\"rcvA\").style.display = \"\";  $(\"hxA\").href = r.receiveUrl + (r.receiveUrl.indexOf(\"?\") < 0 ? \"?\" : \"&\") + \"go=hx\"; $(\"hxA\").style.display = \"\"; }\n    if (r.siteUrl) { $(\"siteA\").href = r.siteUrl; $(\"siteA\").style.display = \"\"; }\n    tick(); render();\n  }).withFailureHandler(function (e) { $(\"err\").textContent = \"讀取失敗，1 分鐘後會再試：\" + (e && e.message || e); }).getLightsData(LK);\n}\n// 一打開先顯示上次的燈號（不用等），新的讀到再換掉\ntry { var L0 = JSON.parse(lsGet(\"lights.last\") || \"null\"); if (L0 && L0.cats) { actFix(L0); D = L0; if (L0.receiveUrl) { $(\"rcvA\").href = L0.receiveUrl; $(\"rcvA\").style.display = \"\";  $(\"hxA\").href = L0.receiveUrl + (L0.receiveUrl.indexOf(\"?\") < 0 ? \"?\" : \"&\") + \"go=hx\"; $(\"hxA\").style.display = \"\"; } if (L0.siteUrl) { $(\"siteA\").href = L0.siteUrl; $(\"siteA\").style.display = \"\"; } render(); $(\"err\").textContent = \"（先顯示上次的，更新中…）\"; } } catch (e) {}\nload(); tick();\n\n// 📝 老師送出新料單：上面跳橘色大字（有老師名字），語音只唸班級、實作項目、上課日期（不唸名字）\nvar SUBQ = [], subSeen = null, subBusy = false, subAC = null, SUBON = lsGet(\"lights.voice\") === \"1\";\nfunction sndShow() { var b = $(\"snd\"); var ok = SUBON && subAC && subAC.state === \"running\"; b.className = ok ? \"\" : \"off\"; b.textContent = ok ? \"🔊 語音播報開著\" : \"🔇 語音播報關著（點一下開）\"; $(\"hamb\").classList.toggle(\"off\", !ok); }\n$(\"snd\").addEventListener(\"click\", function (e) {\n  e.stopPropagation();\n  if (SUBON && subAC && subAC.state === \"running\") { SUBON = false; lsSet(\"lights.voice\", \"0\"); sndShow(); return; }\n  SUBON = true; lsSet(\"lights.voice\", \"1\");\n  try { subAC = subAC || new (window.AudioContext || window.webkitAudioContext)(); subAC.resume(); } catch (er) {}\n  setTimeout(sndShow, 200); subSay(\"語音播報開啟了\");\n});\nfunction subQuiet() { var t = String((D && D.now) || \"\").split(\" \")[1] || \"12:00\", hm = Number(t.slice(0, 2)) * 60 + Number(t.slice(3, 5)); return hm >= 1320 || hm < 390; }\nfunction subBeep() {\n  try { if (!subAC || subAC.state !== \"running\") return; var t = subAC.currentTime;\n    [880, 1175].forEach(function (f, i) { var o = subAC.createOscillator(), g = subAC.createGain(); o.frequency.value = f; o.connect(g); g.connect(subAC.destination);\n      g.gain.setValueAtTime(0.0001, t + i * 0.18); g.gain.exponentialRampToValueAtTime(0.35, t + i * 0.18 + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t + i * 0.18 + 0.3); o.start(t + i * 0.18); o.stop(t + i * 0.18 + 0.32); });\n  } catch (e) {}\n}\n// 📋 老師送料單的聲音：跟手機 Bark 的料單通知同一個（glass，Bark 內建音效，MIT 授權）。放不出來就用原本的叮咚\nvar DING = null, DING64 = \"SUQzBAAAAAAAdFRYWFgAAAAnAAADYXBwcm94aW1hdGUgZHVyYXRpb24gaW4gc2Vjb25kcwAxLjY5NQBUWFhYAAAAFgAAA3NvdXJjZSBiaXQgZGVwdGgASTE2AFRTU0UAAAAPAAADTGF2ZjYwLjE2LjEwMAAAAAAAAAAAAAAA//tQwAAAAAAAAAAAAAAAAAAAAAAASW5mbwAAAA8AAABFAAA5IwAHCg4OEhUVGR0dICQkKCsvLzM2Njo+PkFFRUlMUFBUV1dbX19iZmZqbW1xdXh4fH9/g4eHio6OkpWZmZ2goKSoqKuvr7O2trq+wcHFycnM0NDU19fb3+Li5urq7fHx9fj4/P8AAAAATGF2YzYwLjMxAAAAAAAAAAAAAAAAJARAAAAAAAAAOSNj7GJ7AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAP/7UMQAA8AAAaQAAAAgAAA0gAAABABkb//////KODBc/zhc+0pD5eGFvD4gcD5ccCE/5TrDAPhYEBjv/E79QIFDiwfeD6oUCgUCgUCgUCgUCgUCjMM8wH/gvCfxBQQUp8ZALhwuf0vGmFz4YDEHmSLfkgRcwAKGFz9SVf4j8DEADAILFAObQM4U0q0kv4e+OeGNwxmAcASgLgLxiatv/wAhg23FvCyMAE4DRwvaBnWFm6jJaJQExZL/4YkFwFQc8VuLjC0QLhBOBByl/rUl//z/+1LEXYMAAAGkAAAAIMCAWoqAIASICyyJuM2Qc3QQk4XEICrjU0uIjAAFjyoL+jWHS4SgZZZ0SR9KS0qnOYl0XKMJJaKSmorL5gpNz7mClJJILrSVUySU4XSqQEIS5KpGyzMzWiaom7poIoGqdlu71KSNKbpK9FExRRWgbUkUxcos4SkLEF8QOuVA0gMPdLJVQNy4Vkkpk+tH/9XWjrRbUl///3WpIqoaUnhzhAAAAABdkKTdkvERaNblLSIhB2oYosKW2+1qkHlJaSBt9mZ6rf/7UsSjABMFd3+4eYAaFa8re5lAAW942p7TkncK1DmJWQmpiTbSwtR+q15ZyUW4KkQWvhltacCwFKH/cl/Yy/UVir/Zy+XwbRxqZmaOmf5/5t1X9m4JoqR3rf//1rqWYDXEQBIDgLgoDdjNAxeFQRAkQ01//////////zrLHtHZZh2IAAFJpM9nZc00pEYdzxjVaeViErzUbkbMVkM4IrvsPYM2t3izQIcBhXKtt0aytkazM3dSrDKvwDEZ2nnZEGLBOGFwrWXSkb/TtWUu9YuO//tSxHIAkil5S8fquoI2ryj4/VdR9MQqIv7At2NSOiymZXKZDqrUps4jRf//6bG5BBCwfwAQSgZv0QBgWEASaLqS3/////////+YoEqPi6kS2zwAIbBKIYvD8ZE0Sx4N3RzRnCYYtuPnOiIDJ5WKn87T2aeBIKoKeZissibkWoxE4EklWKwxDMo+JQ7E5i89rrQ6IwAYeixnsGEIBZG41LHofyjsMfqZbPATSW7wA5RBTUiQ1pmgZ1skk//6kUWSMhcxHA2sAoF4DIumsDDsBUD/+1LEQIDS5Xs8hnLRimEvpxDOWjEoAwatNhmUkUkf/////////WXAuSaSgSW2gDrxFZcPomCQWUY/EJePZcfIiytmywQBRTSfoKsriEDxGI9iUrt9bm/kGy2dl8O4u1B0zTyqB6B3ZZc20qPuU34WBBi2+GXBEFAIn00OclT/dqu734nD0ca8taNWSkQIiQnonB9i3F7///WYLIYOsUIAkEYGCIJoGiYqQFiVgMABDtEFIkWkkP/////////x+CysrrGqSqqrukBIQAAgaZLeU//7UsQGgAvJe03njpLBbi9puPHSWJqn+2L53OTQzr5+xlLqX4tMuiGZypwHGY1DUeNgyLBSH/wq0FG5OAKEgdMEYEOWr+tqTr/Wj///+6BfHIC1YHxhB6g3zybf/////////84QCgoqrurQF4KM8YRh8zITAa0/IyHrDN10j1ajd+7xTis/d/ag1Enk6HITQa/GPuksyHJATHBEVIcTBq7f9L+61P///9BNAvjTA4lsMti+J0+1f/////////8lB8smNpmZmBBFABDCzRsya/PO//tSxAeADBl7RcwOsoFmryn09MzilIopIZTD0Wh6X0OEa//vDpSt38d05X2yXeBYqmRaUm23WgZkwJvAwMjwMOgEP3HCVHb///////djckAFgyACrgFAELlJoxS//////////6Q2ndu12oUSCwYN3j8upwaKgyh+FI3c4UUEEzgXJAhCGUdn9iIHCrN01bmSDuSF23+6BbC1kH3FfIapal////2dkv//RKRAwOOw4AQ8bxJFU2NX//////////WTlSeHZZpAWtAAMC7beR/GkN//+1LECAAMTXlD7I6ygW4vKLzNUgBQOvzeW5rlaNZz3cafxXkod/Y4diiC8xwESJ0VA2Zks/6tZwoihgBEMAoZhLSBk8av///////WpMmBjxlQMnA0MFjZJItOzt/////////6jc4TpzM1EyYDEg2GBCsCoXCKEiIrh8d5SX5YWn3TxiOwULbPpe1bJMikpSlKlkkX/1JmBTE2AYHcAUYEJBxG7Pf//T////9RmRQTaBo7QnQbReOtV/////////9R+S4SbT8AYBQzOBJoHZsLk//7UsQHAQwJezlmbrABbq9ndJ3WALSjlggEBccwfVMXRDnqd01d27dTPWkikph9kj/0HJwtioAZBDwB0kAcDg2YjTJf//nX////2c8S4AoEAwi6QDgqMsTpkir/////////9Y9LGYoLcmhAFAAOBTtMQ2UXFMQoZkyhqsSEJDihiPMWkkbLNUa/rXsNc9/qpLIcFtQMIr8A5Kh3BSA4TZF//+Yjf////1SkR4XAgZYMwFhELC5rR//////////OltRG0xU2l4kAGgAwQCSdJkja//tSxAcADBF7P+fusAF3rycwzdYAdK1zL8g7QlM7YnFOvrZwvksqNO8cspoJ5oyb/9h/b/rQMygH5gYATYAwzEdjIlp2//8wLf///9VRmM4RMDIIMCgAGmXS2ab/////////+ddY7nLmu8ICAZhcfR5A62jJ5uU0xspSqzi+Xpc4HMg4wWXzXUlPW3/7C7P/7JoG5OCxgYwGYDETAeDQ9EsLUv//kcf////1JlwcsNSAx4fxZYxxfUir/////////8ssYi2KJWVzhwAcAAxQLsf/+1LEBYALdXk97ZqSQXyvZ3zN1gAdVkDz3runYiffmIjcv7q938EjEyGj/2LessauLhv7D+W//qMRXgMZ8AZDCJjHk8ik3//V////9zUQFAdeE7DKkcUTIxUv/////////zp5RNihsqvAACIAogELJSFtNKpZfbZqx65cVjLNOCWIJUXn4RToK1t/9bD5JPf61LMCHhqABK4AwIAhWgtxLnn//8m2////6llITsBikehoIyRBS8apN/////////9ZaWTTohbt/gBkQ2GBcg2DL//7UsQGAAtxez2k7pABeq8msM5WAMIRakRKWbRQNoUrhEjCiyHycZl1JdMuoGyKDfrYojfb/QTNDcWYBlXADJALcCzjNS1L//yi/0P//+tApkiCKaHjHaTyP//////////PKJFgpfLABAAYc8CJ8NxQK1gdCiJpitG5cpVkUmACuD4O1i2Tjm86g3/rmIq/+yRqRYP1AxSrQCnSBQCCQEFNkUv//f5xv//6aBmOQM6BjcqCABClzX/////////+cLRwcdUEaFZnAAgAAFAkueSi//tSxAaAC6l5OefysAF7Lybw/lIITrwuI4H8k8OFt42ppT/b1FlnCcxr8gZSnSOuiij/rlgbX+pajMmA74Cy3C18Y8aJLH2f///7f//7oG4s4BxJICM8QFIu2/////////+cZZSGqk1AHghg3WFJAzFweUq+rD0zzyLt9E14hlGCDwPr5akolmuYVa003/UYpj4G+3+mgbkUFBgZ66AO7AqDEKlxNS////W3///c6KBAyDoPsMyTxqk3/////////5xcnQ267ABAAQQMoY/B67T/+1LEBoAK2Xk3hnKQAU4eJ72x0khatO+3q7XFtWnQbGAGkUqdrt84yKjqSX/rcahCt/0UjUQmAy2oEbYM7FrJ5FL///51v//9SygRIAqGIaVjV2//////////nD6RXBWd3lwAKiABAM9QWnq2aRw08s5R2KOVP/F6CtDO8q88CLQjjndmhkpqBmlN/6Y1Csj/1mBTF0EeAZGJAkzZn///+v///1GZwDDBSTJw//////IlFRL/vgAASYMnIYkjkQPA1DpavdJcSepOOesVRCBEsP/7UsQPAAqJeTmGcpABQh6n/J3SABXGf3qCDzF//3G4r/qTQL4uQDI1gGOgXwFzGaCf///zr///+YENANPFIxSX//////////z6jUVd3aIAApQTGY6QLAwAUoNMCNRHhswicfFqk4mEG4NcTuxY1RVWV2dkkv7i6NP/sbEBAwJkHQRXCURUv///8////8vAhClUrGqRn///KX/0pQ4nTgAACQSfsgHKl4sY8z3dnzZEzROEgCPYBpECEkRh5R5Nb//U4viQ/61HSUErBJUgBAEv//tSxBqACbjxNYZWUUE/HicwzlIADsJE+3///yYV///6ZOgcENo1Dn////8mUMe+3AEgYA2hBsSR/YBs8bDmw0wf5GuIFWiqHRBhAEJoeyJk+i02o1f1OShLf+yZMDNgYaaA1XDoxzTR6m///4zxU///9AzC04ln/////2lVFGNkeAAAiBBQFzDIGnimZJNn7BreZjFTlRxOVptpBLUgMVKGMMne//1OUh5/+6JFgMEOBisT2RqSOe///VWTY8v///6gtymcATmfFLf//+SSURP/+1LEKYAKHPE75/KKwTCeKHzN0gALMgALsDDgNuhiDMKhCBorYW9ezK6JJHuVJBDbBzhN2UXU6n+iiy6zBSRCP/9ZYBomE5LN31t//r+sXZr///9EXjl0raTW+4XLkjhnmJgACZAYcCrkdYB92SrmWMvkFzfs0kdHx9Xcz8GcQM4IHyQTQqN6HW9qzijpCf/UmTAD/AiIQwvPr//7Ptj5P////cc88fW7dbJqONOHV0krvES4ACaA5wGp9TtnLEm3gZ84TRS+FxaGKt2vvuq8eP/7UsQ5AAo1DUHn7nABPx4n/bDOUC+MHqEN3jNSf/yRHkJ/9nNQuDCpRnCkjnf/+cf5RJP///8aJ9n1gEFVqxiP//+hKjd4iJcAC5A88CpLngUsbnSVXWtxf7Vfcjqdtfq3MBeIH0y/bSfBRGj2XIyYQSpLf/qLIJoQ404g2df///qJf///6xjr+pazFM4oSyIYin///QCsytEAAKIDjAQVQAoKhPEEfmfauwbo4yqSJ6TAEwg30RqcTXnH/+pEbpV/+tAh4DlYFgZDy62t///+//tSxEYACi0FQe2OkoFBIWe8zdIBQweqlGhr///GuyXqRTQTdNE7Ppo8XRV3Z3kQClAQ4BCrgpGkAi1UaKjVeulauZHO9I1gJIA2AIXKWRU5gZJoqTS/sN01/+7G4eAHjGfKKuf///5Y1Jur//9Ecw+avzrUVl2wW/+x1jd1l6ggCuAR+hrRGWBsPbeksdIMK4NU6E2IzemZMXEPwMH8TZCpNP/7Cso//rMgSoHOOpvqf///nG9///vGSPB+Ve9YdHPDyxml1iK3KUp3ff9hyMr/+1LEUwAKIQU95nJwCTmd6DzNzgCloepPVGhiQKNiz1XDuhbBtpYPh89D8wrl2RWyJxlJJf6zw3Tf/9ZwGqBkDBJ8YF///+IITdDP//6BJek8+iOr3QmBsy1Qj7Cj9xCcHuW26kGRgV2C7Kou2GchMplV/CHrsUt40m4l/5VR1CRmbe36qkEG29ZoLpD//sOYUDBXV///8s1J///VRD4lr6ZPQVA0nNbnBBDvpgXqc+C5+v5Vdut+QUbD0sGVKkYq3CNdSP/6E2OFoUTCzWzCTv/7UsRhAApdDVWnzVFxSSPpdaaOe4JqQdxSou9Rqj/62H8l//6xIx5V6N//ofopoZqjHETf37fnAByVHy2pOoHFRdwhXfRP9C9DlsuxB0jF10jHo40ml3WsqiIrleiXsNBYzZhIfx+25t01VGjJqZv1sRRf//rA+m6bdTf/1jHP86TQ6i2Ww+sU0v/Uqu62ES59WtjiH/6vQpdv/0GmioWhJfH4aD0Ph5GIVHxIJZYH9KwSSVaWEoQ/B2VVr1N/9dEl//6YhUO2U0ee3/6uKU6n//tSxGwAihUDTafRUVE8Hel0/LYCDgvNmP///gunaF9Tx8ddS5sMuOabFVT9UVMI8RMRCAm0SrjHowjcgjNjktJ6Taj+yw+gac/WEuQijB0lLyofZJFFS/OrUQv2/pBqAwlr6//0dD/QoXVzKL+nf9wxJE2SY8QmSrpMV0bE+ix3bfdByQPXUfMwsbpNuaE7dIcqX00qOVp/OtRTCKMSXdXo3/1iQHf/6BkZ9f/6ShEZ5ANrqep9m1dNLc80JBdcke6GmmEVS5gTEIwsfyar23P/+1LEegAKTQtTpkzxcUKdq/z4Ki7n1Pf/foKVktsD6KdXDGK1wFgQufMJUo6Iuoyu+cN4S2Y6m5rSrra9jpuPgev/6ApIUQwS63//1II/P9Sq2sO983Wx7md2G639cLRbl3W7ur3tVi2b//9BuQqNsZcWABC4AcLjEfXk3MEQ6jn9AzCURp7odv/rcVghevb9YnsYKle//+YdmqeyPilfpqdnr+Nu+MAKWn/RfqnRHcd43XleHOIJeC6o6mu36BbYduA18PvFAr5/RS6rFYZlUv/7UsSGgApdD1On0U5RRyNqtPmuP7X1NtWeP+1pskrJh9dT2//cKhfr/1BGv0f/9FNZ6IxQxtEqxrrts6W1CUaeSQWrIXiRoS9JIj0wyuIqdu20AFJdJQ+NQLAQeJy0cy0amCQnEg8WDWyZTIOCSUHFimT7rXt/15uRj//1CkRtoo6H//+o4s6gm+bJWdu1JBd3qjXQqNwbkUIDYrgV1XV74ciYm3inRUaDmV2lzHosGoGhbgfJi170Jw/LE9/D2B9IDwUE2NBdAU2geCBnLhc3//tSxJIACkztV6ZND/k/Imn1lRp7JMeZ80L4wBLCWDAJ9T3ekSBKDzMBoN/L73dRobmBKCZj3/sykDR0BliDgG+DvBYE8YP//vYYAehKGw4ByAUMeZf/+zts1BCFgYIlY9yXEoJA6OQRj////8ZAmZfJccg9GLgwhQKZcaYVmrl4ZlM2pjBRQoOAMgcqAp16Bs8trRq5Kpda1KpcjmksTjn0Q7Q44000001v0OOOOVdqiqJxCaaa39jTTTTTjjjjv////ocEwfAVhDCscIo4C0//+1LEnoAKUPVNlMoAMluzMX8Y0gJMRdVMuZrJG2IMpi7l5eIULWpS8oaoop4xlpUS1l/kkGf5uU8puHnN3t7vXeGdUtdITQMxnSXRv2srfrp0lrUtTt///U4jaI5TEeKBuYEsvSfo////////1JpjfOqIqrmpc1sZkGHXSqLjs4yHpwyDlPV+pTlnRibkTl4G3Upt/YRHkMhkJsJNh+sRn9QsDb0V1stkDJNIxQUjUtO7spOkz///8Sk+JcGkgmyKS//////////KiEIcWV1L3P/7UsSHgAp0+4PdhQARby8vvPQ16+/e2AayBsUVCCMeiMFRqBZDIo9n5SQh6kvjsWoKPIcjeZzi6CLnWtaYM55nOPPqDBw7EHfSZkXRu7updq1/W////WaFEDLoig5JMJ1//////////z6I8tWazM/cYErQBEFSVIxKoxYywJ5FYfpaJU7E67xreHuRW/yIbBaFRcJg1jFci91bbe7CrCgQhhkj2S69FtFVen7///7oG4uYB8shouYmUkVf/////////lk2MhcbpjP/d/WBLoGh//tSxI2AC7F5eeeFstljr2x8wc5YRoDY4IksAihdhvot02r6KLaqGxucsekvG3/LDpdqAtgIwQlHKMXCJC+dBqsUVSDUVqfpoqNWW3vSqqf///yyQUDV4PELlIkapN/////////+WWjHUHmqmplxWyC0Ua5fRIwHyONjJ6Qtc7UxOFcd6glVSZnhRneD7/M9q648ZoS33BZZypF+sQUpr7f0WXWtFS0kFzD////UkGY8KQ8XNX//////////IpYPgWlDOZzd7tUFsgUFDbToSAv/+1LEkAALeXtZ546SwXSva3zxzlixdcJxBl+ZlOQpcoaqj0hrr/w1wCP/8yO017Ke02CbIaen6B8PcChMdZRV/6us3PTZui3///rQKY6gMwjEbi5DqW//////////1nnIV4maqrpyb2i0YY9yfjgCQkgSsAQI0X7Kqi3sgt1XUGt5nJcDb/iHbRqzA4nrJlNqWO/QMCb3/069Ted////mg8cAqKxCcv/////////5UUCOBJdRoiZqpcV+o3GFzRBkAWTpL2LXlyXD9bQ1Vna2O//7UsSRgAsxe2vnjbLZai9qvPHSWK7o/Xi1/Ij7gVdlAny4bHEPbb6hBigrpoP//qSfSb///+kIGwrjaUjU2Rf/////////55ALiyZXaIiZYFtgtFEwtkgHkYq2nzSQt6pbKtPwW1gOSJtOPj0I/9ia7B7IERWDIZBn75vsQxQMFaKl//5h////+tglC0OEeRYki//////////1FhwRb3bbfwKRhUQIzAaBIwZcwmjIqplP6BBYdAIGYpTCwQECjtvepGixxZmkpJSiqr/6iiCd//tSxJWACll5beeNUplML2088bZSw5pxBrf/9RHFr////1mB0DCYiApcpGZrU//////////qPLJiR3eIeFBPYJhg4KD5QBAViCiCQjBMPjT2ktOX2bHpkB8CP+s/Mql7qZtRQV/+ZgGUZZm23//nCz////8yAhUQiw4R+LpxFX/////////nGUSLPETEyoL/TeKIixcVcCjAzncStQlzSV1efrOxNS6m/yph7H3+JbaimZm+yoFBEdI3/9xtBnJ69S//+Xyz////9EQBxKTY1o//+1LEoIAKXXtf54my0VevKnT0zKr/////////nHjc9UVXd4YwO2BwUJModHDdLEwoe9VhBXyaVSySQMQG5sgQSgIdenVN3t16CJxRHks/7/OAkgSY6m9Jv/+v////9Th9y0JMTJWPOt//////////U6ypJtt+gnUHRQkSSNHF0K8myEuKWZVzGOtQlEuTYMFbhQSWCHaNt/9NkziJZPf/rKAITwnAmDZ7t//zEt/////TOA303DfCTPLU//////////1H1Fly33ZBWoOihUgEwf/7UsSqAAoVeVvhsaHRRy9sPPG2UgQmUcNgBT2v8fvO1d3ErQRXE9WkkzsV0FqWztZzFRqWW//dAMVA+EMMl1//+M4bf////ognEB8lAzOLUv/////////5+Xprtv2G+w2ICmFGX4lBxzMyaiJqIoytbnypQqDXD1JBJQKI1NNt/ryLG5SNydH9NX/1GIIZDeSwg1F//+l+v///8vBhM1HEXUkX//////////vPKjeZiXoQL0hEYBsehXkidHyCQkukiOceqPin1ZQJ+gLQDOl0//tSxLaACl15VeeabFFMryn08tHCCstkl+iutAsv/6k0B9gUjhqsmyqedv///r///+sqgHDBtC4SeR3/////////+t1G6O8TEyAAoQCLAXiQBEoAeD64+E1CechsxCUT2cuhEsUNRFPfT9//rYsn//uaE+BgiIIo4nshqtb//6/7///9ZgZgBDh4JI0u//+5vX/aJnbttiDJAGJDZUhnivElwZz1LRVKpsQHN0tp3+8Ah0IxM+OtqjZJ/660Ruipoo+r8yApQZopmb9//+/0H///+1LEwYAKGXlPplIwEUmvKjT6SgL/+ZBhFykdo/////pI+vdm///raeN3iIqSAHmABqIakR53jNjEVhIoZXbJUZML7UFQoCHYBfIbrN21P/0VGbHR7b/1GY+AQxhCQuFs+2//+r9X///5dBAMKxATYJO//1Yl//c+Kut3ADQAAgAnh2yAKpHwCj/KIH0rMBBO4N7TAAtgJQDjyorpqc460f6KCdAhW/0EzAnxcgGdqAKrAIABCYzQlh//9L7HG///6zgzQGVKiSj0VTZF///////7UsTNgApteUXnpoVBOp6ofM3SAP////55ZgLMbO8AASIAiMVYKTDcSs+9zOVzc/BUgm93pbrXL84CTUNgSFVAs9sKXD7DXqsdTIwem/6kTYc0DDvwU2iQD4LqU5///5w9///1HTABoqN8lj+t/////3/2V///aa02V78AVkBgAWJezJdd6bblIsKsTjj0Voemojj/L8UMCjgbaDfyEmekTKj/oeargYHr/rUZlAS8Ek6FjJEx4LR9jh7//O/Ubjy6aH//6zAogYFChOL///////tSxNqACjF5TafmUBE9Hmh89NCo/////9TKN/+oSZ2aYIAtQEFYgUlISzpCD9VWjdzBKelgxg/ozQKhpHsS+KFc+zqOLQTZnRU91Gw/Fb/1JlwgYGCYgSfibyAoLqPf/639Y1z1BP//+5NA0EmpeDYG///e//2KCmd9AEYAQZDcm0G0I8/T8F/BkeXQb03rQWK0FPK0wSlxuWwu7fp8uUC3U1uizrPj89/7skai5gMlABc8F6xql5FJRLf/6D+dF6bsun//basioAgoejU2CXj/+1LE6AALzXk3pnKQAXUvJ33DUkiaxm/+V/+ocd3XO37fMG6BZajFx5IYY67dkmPxxu2ryVZYCJcLV2yg1SD+7+eSdFloqSsigWx+Q3/9QYYvX62//yw1a1pjgFTRRQM///0cNywtIjN6GY1INEgHfu87nxcuXb4AKkCCsQi5CepU8oqXW2ZjeqZYW1XpPtNoMJSmAYmEl2F0lN1nG/00k1m4+ip/1JoGYswDE0gGLAdAOcb5Kmv/+cPaK0hFCXWlf//9ZwG6puXKZm3WeNmdNv/7UsToAAwZezeuHrLBaR4nvM3SAC+mVUpPa0ZsMRxx/6Sis8REOgHbSaIw2J1zGUusD/aUSc5IwQp+iDU5wBAOwQOl1GqKKK/W9BxcFotNfX+iFTCMYK53//mZ7NqgoixZrf//+sWUu1GOyj5gAhcCHAfE4vV8QJ3C6kpZdgAqgKIg+DkX2CuG3kCyeNS7VurczjUMy7V2aaSFbSbIAMDQ5iOsISv5oSjyQlB4XX1tqWcF2CHOA0NIsThVeSp///MW+OoYK1f/r/0g6M1Po7LX//tSxOiADGTzNafykEFXoWp0+ao6Ssa3GXFIkbs72//JpNomZmAAFqD18EycWAIFAlg1H8dCkelZdpOeJqqdxDIaEOWa2aV9v9LOJGRCLWv29AzApMNjJs1bWf//1v7SEd///+w8HxefihxBxqD2GV9/8nqzMv59S6ottyQANoCBoboETnolUecO3huOXqtmgxymMs60AkMBCBjSVFW6sKFkTDVdSkpDjZempm/Y2C0QKrGfKKWgf//yMP1VpDrFFYpFhEv///xymTZ0k03m9SD/+1LE6gANNRE3p/KQAWGga7zzNR6SKF3MnspjjgOg9fBibmJtt/2HLQ9NQ3wCoJ+dJxsb1ieMr+VYVjUxoVXI8JfInoIPt/0EKjovLpqXq+oPhS+cf/+oyQWfrPDOUWc0OIf//dINKNFztJdU1SW1bubBUWEDkmXRXI2qdt22IUsAjsFWKuLSOg2SxCZNNwFWwp7mcOu1+9TZJDIheHr2OJhrNry4ak8Wq2W/f6gSwyEEur//Uk1DRMbLTZP//62C2JOgip3UpBlUXSs6Ju02M//7UsTnAAxZCTeuDpKBXZ3ofM3OAYb35CZPu77/kJ6hWajGs19/XpVVZ21yktROKP1HYRLJTa/+VyScmT15nt+p5xp5QlDMNT3XOb+Nw4ico3/7GHspqsxU+dVv1079HCMsYcCfMSwOr6NUEjkhOou7hWmDu/cSU9gTZ2aIAAmgFOoxl0AoTnQmnjjJxQeyqVWiYUpuwdiDFFx+pbZJ6zVFuj0kpoPskU0WstldaiiCH4aCcMG1Hv/3ROqRZdiibpUf//+QFZYMO9joy5t2fn5u//tSxOeADLkhPa4icpFhIqq0+bXKDkxV0/XoSUm327BdgNDQQhqSiQrMSkiPTAxOFMKwhxlvq4PYQRCo2oeh/TdMxMkRdks6P0frDckTTbz3/9UyPnh6Okw2QAcDUUnaYZf/////yQWxr31ccW49V9XuhZWka2MoQyZLKlbrtiDGwa7BqVu2w+2/TTIphQOy8rsv23F9p+O/3lOMKycPh7dbJJP/0BnR//uOUM5mvrb/+ZHHOU5wTY51G9//9VQk7VVON0qksM6T6g/RQrnafaD/+1LE5oALRR1NrQ2ykXukajWVDnsTj0WtZhd6cslpAkQVcYrQw9G1Km9jbmRukuWYvenX7uTv54U4ovKedFuG/camVl9C4QmNQH2mv/9IEoJMdW+j//oqdJJVZXG96X//qRYXAbJOmmhWkyJi7pxoJOWNY/cP/a3WkobqLkt1YH0ErjH5bkk2x+VPK/z8S5/o2/LhTkohnG1KHnFA5Xpsdz/2IEZ5E2CwnHlSHNcJQ4Y23Ot/1nAhiIIPu3///WL0kf//Z/QjiaxJwMWEBLxl7P/7UsToAAvk7T3mbnAJfqQqdMmuNtz3sc6b/s77PZEu3/AGrE70G1BMIz5g8NC8hlyCI3olsez/Ki7hHfRSXmjPWYnE0HdSE9ZFEbpJ1/+maBcMDwQwyXX///9E9//70vSHSjucZFe5wzRd1r1IpG9oGxqUoWdVDC4qVy0A1sOOMb+MvhD79v4uT8JTI5e3Sgfud1+WNMKDhGFUWmQXOmDJpqT7qmLCHEiyP/0QB2GUwQ2///+XCB//7XWm7sJokQIhmbTUUHNFJ4YBhTHEuaU1//tSxOaAC3UhSa0009F+oOh1o0ZT5QVlGYPub/fsK2GVtD8ILdp+HIT0dtrVjWdiZhp2YhOY5YSpJwpFz26zdFknU9aKbJl0ojFX/9SwgzNNtv//9WRMbP9DQX2dNJFjMyigy7WQ2kWVR31xbFuCF4dc1QPPqFHRi05LdQDYxHIxUmqV9GaMlubjdp44YlrNmdN7TSD/3WIIRGyx7/0UhQniq7CgogxFNf/6YbIU5mjq///+db9SJ5SbO7Oks0QWy0Bam+jrukxi1SbFxF44RI3/+1LE5oAL0O9FrSYSmWkj53TNxgClkmkVZIc9vv/A5IJW0JIJBRbDgc1QlnjyPCY4ClWYSzXEFdBKCtovrSf7qZTpzAYTf/x0Ekvpf///HJN2M3rdKe1a75mYmuEASFEtrW+Falm95NYeJny2h7ku5CoNWW4ANkOJoVoAvOW7t5pkKnqWX2ZY/k5FZ+W46xgokjwK1UprmL4ot9OFApDV1Iwhf/WpZGBNgRxofdn///9Q3Dadeu7uuqtJTbqTqLIbDRZM2IWA6dC4sTWy8Y3mzv/7UsToAAutI0GttHPReqQqdYgOfqFvr/6RLJ3gAYgK2xDYjfA6lsT86bhOKPJzGzd5HatYiook+g0ap+GLtW/6SaRqgmbDOEuu/+yZMAJoFIHQZL1f/+63bFqKlaVkVr7qrWt2bQlybZ30U79v8rv3XV5n11sZ4P5VV3d3h0BLaZW2FymhMTqH8Yll0yK2dUNTSgVczRajpUBYFtpOzsbqX9aLVnw0EJmZ7/4EwYnpmJM16nuxy5qsGWoyr903U2e6rLz7LzTWN59OY5Y4xptK//tSxOgAC8UTQ60NspFYoqq0+CI+HkTIymwJWXUAGn9GV0TNPzWZDntHc0osKBTyrhO509XQFYoBJDGZsmm1b/oIGFFz4ukmb1etRZCQlHNc80qV/+jGzzQYlurnI73kO7XQi3AVG3tnR7YQwbUqXGMOC7ETay224wA4hEkhIoVAKMNNaL6g7PFLLg0VJJSXeLwATUgFgMbsl5WRU67TpugX0nEqNGWkpnW/qTBvUOeTaOSitX/a+l1Dr2R08uz0vVYRys6TgojDtSUumgmWKjj/+1DE64AMcO0zrg6SgX6d5rT9ygHZ1w87oDkdtABYFiRCEZFkXHTg4jdjDN9QiJRx66tdOAHw4OMJ9SO9/ukpNa1OPxU2t/mQWABwSIedSm//1AW9TkCjuGvXozqd26FIYOWZsJD0gs5qLX6MXLxtn2/+q24O3wCDkAvik+EEGYSpV5XOcY2qN1D6ZXEwK3oSOEPyk0MWqf7WcuucSF8NlVJbfqWPoJvBBJZufZ2///+tCY6loxYHZg8vOszj0LKB6fOS7VKMKCTLLDInFNEb//tSxOcAC4EdWee073FwHeZw+oooJkFppOhqsGKUGQE0CA1WJ5+Gp61yIuQp0fT1Ep2sBuIEmxL5ATaCG/5s6O6hdCYXRRb9AzJgA1YCI4M4Tyf/8qW2AJfS8WNDomUqLllvNrjxhaKuSVQh7FKNCI8RC67EseyAxSgCloJAAB8YfoEbrG6d/IPq/vDte7nZtWK9gL2YWgFPFBVhwfB6lYZ8BGZCoILb/ZydBuMK0FoKSP//i9yw6VC5EitwQAR5N4kZIvied1NJm9Sim1KUqDD/+1LE6QAL+P05p9RRUW0dpjTKiig4OBYWFFriQFEupAaAIEdYI70ikDH7eVW/S26RyXHvWrV6zPdEcgJnbTRQOp8FwKgVisB1EhmMRX/rURoFWIb6XjAz//5UvvPEMMpTxzZx1/JWvv6jbCDrhGI7lGExYaePqVrVADhsIFiAZAEAvKQLFkwWrQkPJ5ePZdOG9d3UMl7CjUjfH6j9Fi8VDKYJlxApR1iLH2/60CmA64WlkPLrv/lpSw2KvuCwdjh78kMuWqdQqgh6JNnQ98ijS//7UsTpgAwwwSsmcpABehClIM5SAMeQq3rXUEGmowMAlCSdXleYiEkF3Wz9is59HR2ysseQqQorQlegOrZ0DZFK5DN3UylD+N57f9jYPoFeHWYs/+KiyxA4LhhAdUsk020uwkJVESYIn1WHdX1CS6Yl0Mc02QBuqt/rAMbiIDAKByVQyrSprHMalrIj9GJpeXtYIEYYBaOGJ9uo3eyakUFKU2N0hFrTS/qWUgaBoOOOh//8IlxIqkL4qxxoYE998ogdS0AjE6MkksXoLrOuYxrV//tSxOeAC9CFKS4OcoFvEGVxwdJQpXJpDvpcgJW35gWEaNIQjSaBt/Ng1Pl6g+Kh0HCU+P4vqdEkoTVFu4t+aqMUzE6gpzV1OaDXLSmVU/60AawyBglsptBDWn/+7VGo5qTplUwgXcvYBacMlCv2JXUwb//9/3om225gWIRtIFMFIgnEMES4LBzLCeH1WvF+utXJQSTAKMQ8aIP01rqMXUs8yDmouzVVkq1t9hxCLFBVR3ZXdb0s1c7yvZ7Ky7wRUIFAkDyHiDapxibQ97Uo7bH/+1LE6AALtIMtpm5wAX2QZXD+SgBR9H/6/+oOSO0AVARpIYyt4GCt/Kp2ippVhW7jOZ18+a3NFi0GwylxU/gpj9Xq51xh/Tf9fzoJ4opxRlJcyOUGwQHTAjUkFAOLIefeHXGgu83O6idou6560j1pclpvf/+tH+oKVSQARkJJIYcAUEYIg9HonR3Xxu0eRPV23pCSyEzSN1kHQqN6HSorWyZoN0rbsp/VY6DSkTDzlqMRYVUhh0ZIpUJSQeKBjDh55NdOVQ0+webFWMNOIAVRLf/7UsTngAuwgSuHmqcBbJfmdM3CAPW7/6/3nfyCqkjsBAFRejHiJDQ6L7H1bQOzhfKg71BPJE8UVtOP9dO6Jiwujrq9+tkwnoEWT2xOhL7YuGxABFIMlXLJSNbokfpDqXmBZS+BHMjlx7kTt3Gptsd+xFUJtSQAQEFIkV3VgZ0Fz00ohutajFLB96vT1qfnzb6DLaCRJnRQz0YOzYt/TrQG6MN2de76OkCQIcZrrVPp3db9bLZTMtFqzLU7zZSERDtQsaIww0um2Ayl1UCVLxEy//tSxOkADADPM6ZUUUF0EGY1scJQ+7/WFTAAYOjkGASA8ykNm7Y1NUubTYWwKBV/BMstSAzWqWH/7qXKIw7fVugssA1oQQwVvPvUnddddTUrqQN3PUkE3HBrCLKxHQoky5QqyOJ2rclpgIDyxSlkPIAJ2suBeQ12CNUNRuYAVoRskZYdCwn+0HVPSFe2o8azxlpTsACTUBb6EmTrIqcwLyaKSaXrUXWMBVqvVq6qApIVAwS3ICy71uroMqP4mvmRzqhLBOg61Ky6Dz11aNsfxMv/+1LE6IELxH8xpm4wAWAQJaTNtgClXsZ///fplAHptJD6KKJELUI8kte4sPCYU+D0QCSEFTANNi+yE4m/+6KaRGDFvuv9SIe2KiYKaxQL6K7rUgmp9dS+86HbjMe4XVpQBmvWWU4ksAmTCHt2c6LSHu16fHM2aw2uAgBQHrfGExFjr/X7VXO121ZrU2VzVmvLB4JjeogdxVGlKEJjG3zvU43Bvva6tPWo6EFmKbayweW657zSyQoGxxUSLKWuMOIlSMXXi0sR0KQyqZcmmToah//7UsTrAAwcxy2uGhJBhZelIM5OAKTSWDBU+PVoDlUtAERCSRDJgTh8Bi6JoZtYbJicZ1TdDsrj0EkUbLNuWn5t6XDGV1dVqPeLCP9s+qn/kCoTfP2YLQ3MkxrZ0cxoowXFCzsMsWYPlq3nr3dsVUpTJSR0d//+5QVJAxxsFWrIz585u5Y1c2xHiXi1pmsy0wO6z9gBV1NmKSUqRR+pGpBz4Yik2g9ToK0TYG4DMdvnCy1arelrSfRYzDwuPETpNKo1rSahRKFDR7nKcKFSq25l//tSxOeCC8DDMafVEUFsFyXw81Tg49oGOWsc+jPhgmtHWWFK4CQAOBcDI8dbQo12k1RSZP3Je5SzTATAc3A9xZU9M9T3MZpBk1M3s82FOVWyqFr7GATievu5Vd9X6KV7Kes1PuDYaUVMOg6cMGj6KYhKURwCBUD90iTa79i/fP5VDijdABsNkZMBcHECYVQ9h83lbXr7a/6wEEGrFAU0pAk/U3+gtZg4ZMPDOiyNX6AnoeDiSpYHggdI0dE1zU2vVRc8CS5a5uW+PSauTnGmmpP/+1LE6QAMQIspLhZSgWoRpfTOLgC6wSi1dT/f8V3/+kjHAiBWXa8EKdu5M5442tUvbWOeqaWwE0Ug6p34Lq2M5CxZeCxh7pRjV+WzpoWQ6K1KR+jRC3hlOKasayilWjd6V2o/WoqYE1HHm3zg8osaMDlN+t3XTtldFtKU0681PAEaAOHgGw4Jhd1plqb9acWvUzCvHE7zAGxOJA1lk2cY3QON/smZmSxNgyKd1KdbfWBtHjsphnbbZfu9VSq3HEeaGhe0IhIgxwUGbq0ednaNqP/7UsTogEzQuScH8a5BeRek5J5B0Po0ds18tTqoySEMGlMVpcb9m3fv2t1LtaNrEBoFmJWTmzAXg4BFNyyRjS3QnHFt1/14W7xLQhq0v8Zz61tXWZQRk438XeHC1ert272T0+a6c6n2ZNb0/+L8v5zjRcT/6Ffqh0WxnhpCex5tpwLXwQYz5Z/ll7VRlEkgsHAcADF5NR617w9mngRIsxlWzSgDRIb+kjG6mjRD+pFlJDvClRZLdOj6iQF9bWMjpa3WiqvV7+dPKRr0ctWY4/VY//tSxOQAC2jfL6ZVEUF+lyRZxLZQt10sz8B1RwLIEAFUSRRyby0NwQ05LnZIgo3rZOsN1PJ5M4llDzM01WZzrnNdAhCV3UzpvoAME2cjnHNt+/62jrgrJugi1IBEQ5Z1y2YaDSb3kgteXWH5IA6T1pI8WAAGaYveT3x9xvbdZMOJzE9OQYw3RzDlQDxzgTwM5kVK2AQ+V3OghSibaKRDwntDp/z2BiBsH7HYe79Bi8dv/mfC9syDq31R1eUAJGZ3/thMGc1UeYmILssybuDUDiz/+1LE5IAK1LsjJnGuQb8XosHXrmGLHvnwOjZKimabpjiAQBjrdNuGZpTl/YqprXO0y6eM8gr+FDKpinCLgzSI+Tojc9jdyXMyMpvCMYmlkNq5Q+2ms/hfSQhiI88s8ekZuoAFUnHmEvOm9HKJRYAAB201IW2YRfCLT1cMLhiwxCja9dolD4cWWogl/56xAstz8kzYKrDCNtvbtcMXpyO9/USUb1U5ZfnH/eI9Q7rdA7PWZdX2XlTJNk9lgOgJDg2c6dQ3TksIl4Ung4tGlEkZtP/7UsTfAQmkuxxkca6BVxciWD2d0JtHlBEjPeKC+MPlVuG8XUJ4+Y0cdTSSTGNEW9mnIqtQhX/+kjjqdBmSUcRwvKlHf220Q+Oa3/ehxJpdtkw1vxYsWROeqkQWKgxv7q/v3PPtrc6wxLWqktf944mVELDQKhOLOKp4mkamJRSsVONpnoxMkURptQQAB6aagatAf/imhMvRCJz3cKy4ufMIQrxP+EOf4heJ8UJohC5zCi5070nGxODBuoCQl/o//zjtW6tNOPGo0AwPb+uhZBQU//tSxOuATVVXBqeM1Uk0LCGgMI8ZE5f8JAACKeMTYiRIihIyYhPIsK6NseaHBGTvfpQ2nLOP/VXU12RcyWdWtBzNjQpl8hFQJyE7AMcLEeI8i4pL/vRdJZ1azRz7GrpPNUx5EoICPQA6DAHxAkxBTUUzLjEwMKqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqqgAAIADMGmxBLI9AeE8Aqx3atHw8h6ExscoiUfRzWf//bOrYtXX/+1LE7YPNHWkEoZk7QbqtH8CDJ1BoOn2fXVs6YnJhukgvimDhExUKdZbbxv/OsfedWzq2bVpGgxYWYuYuLsLYzSBnApSSxYIKA0xBTUUzLjEwMFVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVf/7UsTfgIlROPqkhPHZUKba4PA2aVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVV//tSxM6Dyx06yyYB80gEAEAAIAAEVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVVU=\";\nfunction subDing() {\n  try {\n    if (!subAC || subAC.state !== \"running\") return;\n    var play = function () { var n = subAC.createBufferSource(); n.buffer = DING; n.connect(subAC.destination); n.start(); };\n    if (DING) { play(); return; }\n    var s = atob(DING64), a = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) a[i] = s.charCodeAt(i);\n    var pr = subAC.decodeAudioData(a.buffer, function (b) { DING = b; play(); }, subBeep); if (pr && pr.catch) pr.catch(function () {});\n  } catch (e) { subBeep(); }\n}\nfunction subSay(txt, done) {\n  try {\n    if (!window.speechSynthesis) { if (done) done(); return; }\n    var u = new SpeechSynthesisUtterance(numSay(txt)); u.lang = \"zh-TW\"; u.rate = 0.95;\n    var vs = speechSynthesis.getVoices().filter(function (v) { return /zh[-_]TW/i.test(v.lang); }); if (vs[0]) u.voice = vs[0];\n    u.onend = function () { if (done) done(); };\n    u.onerror = function (ev) { if (ev && ev.error === \"not-allowed\") { subAC = null; sndShow(); } if (done) done(); };\n    speechSynthesis.speak(u);\n  } catch (e) { if (done) done(); }\n}\n// 班級一個字一個字唸：218 → 二一八（不要唸成兩百一十八）；313/314 → 三一三、三一四。1 寫成同音的「依」，不然語音會唸成「腰」\nfunction dig(s) { return String(s).replace(/\\d/g, function (d) { return \"零依二三四五六七八九\".charAt(+d); }); }\nfunction clsSay(s) { return dig(String(s).replace(/(\\d)\\s*[\\/、,，]\\s*(?=\\d)/g, \"$1、\")); }\n// 其他播報裡的班級（三位數、後面不是「張、件、元…」這種數量）也一樣\nfunction numSay(t) { return String(t).replace(/(^|[^\\d.$\\/:])([1-3]\\d\\d(?:[\\/、][1-3]\\d\\d)*)(?!\\d|\\s*[張件家筆則元塊份樣位堂次個分秒天週月日號組人盒包瓶顆條把片支克公斤兩台gGkKmM%％.:：\\/])/g, function (a, b, c) { return b + clsSay(c); }); }\nfunction subText(x) { var c = clsSay(x.cls || \"\"); return (c ? c + (/班$/.test(c) ? \"\" : \"班\") + \"，\" : \"\") + (x.proj || \"\") + \"，\" + x.m + \"月\" + x.d + \"號的料單送出了\"; }\nfunction subCheck(L) {\n  L = L || [];\n  if (subSeen === null) { try { subSeen = JSON.parse(lsGet(\"lights.subs\") || \"null\"); } catch (e) {} }\n  if (!subSeen) { subSeen = L.map(function (x) { return x.id; }); lsSet(\"lights.subs\", JSON.stringify(subSeen)); return; }   // 第一次打開：之前的不唸\n  var nw = L.filter(function (x) { return subSeen.indexOf(x.id) < 0; });\n  if (!nw.length) return;\n  nw.forEach(function (x) { subSeen.push(x.id); if (Date.now() - (x.ms || 0) < 30 * 60000) SUBQ.push(x); });\n  subSeen = subSeen.slice(-80); lsSet(\"lights.subs\", JSON.stringify(subSeen));\n  subNext();\n}\nvar subHideT = 0, subCur = null;\nfunction subClose() { clearTimeout(subHideT); $(\"sub\").classList.remove(\"show\"); subCur = null; if (window.SCRF) try { parent.scrSub(false); } catch (e) {} setTimeout(function () { subBusy = false; subNext(); }, 600); }\n$(\"sub\").addEventListener(\"click\", function (e) { e.stopPropagation(); subClose(); });\nfunction subNext() {\n  if (window.SCRF && !parent.scrPop()) { SUBQ = []; return; }   // 📺 我的螢幕沒勾「老師送料單時跳出來」\n  if (subBusy || !SUBQ.length) return;\n  subBusy = true; var x = SUBQ.shift(), b = $(\"sub\"); subCur = x;\n  var it = (x.items || []).map(function (r) { return '<div class=\"' + (r[2] ? \"ok\" : \"\") + '\"><span>' + esc(r[0]) + (r[2] ? \" <i>有貨<\/i>\" : \"\") + '<\/span><b>' + esc(r[1]) + '<\/b><\/div>'; }).join(\"\")\n    + (x.more ? '<div><span>…還有 ' + x.more + ' 樣<\/span><\/div>' : \"\") + (x.tools && x.tools.length ? '<div><span>🔧 器具：' + esc(x.tools.join(\"、\")) + '<\/span><\/div>' : \"\");\n  var meta = [[\"上課\", x.md + (x.time ? \" \" + x.time : \"\")], [\"老師\", x.who], [\"教室\", x.room], [\"組數\", x.groups ? x.groups + \" 組\" : \"\"], [\"食材\", (x.items || []).length + (x.more || 0) + \" 樣\"]]\n    .filter(function (p) { return p[1]; }).map(function (p) { return \"<span><b>\" + p[0] + \"<\/b>\" + esc(p[1]) + \"<\/span>\"; }).join(\"\");\n  b.innerHTML = '<div class=\"hd\"><span class=\"tag\">📝 新料單送來了<\/span><span class=\"q\">' + (SUBQ.length ? \"後面還有 \" + SUBQ.length + \" 張\" : \"\") + \"<\/span><\/div>\"\n    + '<div class=\"big\">' + esc(x.proj || \"（沒寫實作項目）\") + \"<small>\" + esc(x.md) + \" \" + esc(x.cls || \"\") + \"<\/small><\/div>\"\n    + '<div class=\"meta\">' + meta + \"<\/div>\" + (x.pend ? '<div class=\"warn\">⚠️ 有 ' + x.pend + \" 樣新食材，要先到網站審核新食材<\/div>\" : \"\")\n    + '<div class=\"it\">' + it + \"<\/div>\"\n    + '<div class=\"ft\"><span>點一下畫面關掉<\/span><div class=\"bar\"><i id=\"subBar\"><\/i><\/div><span id=\"subS\">60 秒<\/span><\/div>';\n  b.classList.remove(\"show\"); void b.offsetWidth; b.classList.add(\"show\"); if (window.SCRF) try { parent.scrSub(true); } catch (e) {}\n  var left = SUBQ.length ? 25 : 60, all = left;\n  var cnt = function () { if (subCur !== x) return; $(\"subS\").textContent = left + \" 秒\"; $(\"subBar\").style.width = (left / all * 100) + \"%\"; if (left-- <= 0) { subClose(); return; } subHideT = setTimeout(cnt, 1000); };\n  cnt();\n  if (SUBON && !subQuiet()) { subDing(); setTimeout(function () { subSay(subText(x)); }, 1400); }\n}\nif (SUBON) { try { subAC = new (window.AudioContext || window.webkitAudioContext)(); subAC.resume().then(sndShow, sndShow); } catch (e) {} }\nsetTimeout(sndShow, 500);\nsetInterval(load, 60000);\n<\/script>\n<\/body>\n<\/html>\n";
