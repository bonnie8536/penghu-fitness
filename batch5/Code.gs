// 澎湖肌力動起來！第五梯次 報名頁後端（Google Apps Script）
// 綁在「澎湖肌力動起來_第五梯次_報名整合表」那份 Google 試算表上。
// 前台用 JSONP 呼叫：?action=status 或 ?action=submit&...&callback=xxx
//
// 寫入規則（配合整合表的預放公式）：
//   第 1 列標題、第 2 列欄名，資料從第 3 列開始。
//   依第 2 列欄名找欄位，找「姓名」欄第一個空白列寫入；公式欄（序號、年齡、金額…）不寫。

const SHEET_ID = "1AYP5UeyHp1jwcTA6J36cXT9Ng5ERQG8QE19D8ee8Nw0";
const SHEET_NAME = "報名資料（第五梯次）";
const FIRST_ROW = 3;

// 報名開關：改成 false 就會關閉報名，前台會顯示 CLOSED_MESSAGE。
const REG_OPEN = true;
const CLOSED_MESSAGE = "第五梯次報名已截止，感謝大家支持！";

const WHO = ["澎湖鄉親", "協會會員"];
const PLANS = ["8堂完整課程", "單堂體驗"];
const SEX = ["男", "女"];
const REL = ["配偶", "子女", "父母", "兄弟姊妹", "朋友", "其他"];
const DATES = ["2027-01-24", "2027-02-21", "2027-03-21", "2027-04-18", "2027-05-23", "2027-06-20"];

function doGet(e) {
  const p = (e && e.parameter) || {};
  const cb = sanitizeCallback_(p.callback);
  let result;
  try {
    if (!REG_OPEN) result = { status: "closed", message: CLOSED_MESSAGE };
    else if (p.action === "submit") result = submit_(p);
    else result = { status: "open" };
  } catch (err) {
    result = { status: "error", message: "系統忙碌中，請稍後再試一次。" };
    console.error(err);
  }
  return output_(result, cb);
}

function submit_(p) {
  const t = k => String(p[k] || "").trim();
  const tel = k => t(k).replace(/[\s-]/g, "");
  const d = {
    name: t("name"), phone: tel("phone"), line: t("line"), sex: t("sex"), birth: t("birth"),
    who: t("who"), plan: t("plan"), date: t("date"), last5: t("last5"), memo: t("memo"),
    ename: t("ename"), erel: t("erel"), ephone: tel("ephone"), health: t("health")
  };

  // 後端再檢查一次，避免網址被手動改參數
  if (!d.name || d.name.length > 30) return bad_("姓名有問題，請再確認。");
  if (!/^09\d{8}$/.test(d.phone)) return bad_("手機號碼格式不對。");
  if (SEX.indexOf(d.sex) < 0) return bad_("請選性別。");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.birth)) return bad_("生日格式不對。");
  if (WHO.indexOf(d.who) < 0) return bad_("身分別不對。");
  if (PLANS.indexOf(d.plan) < 0) return bad_("方案不對。");
  if (d.plan === "單堂體驗" && DATES.indexOf(d.date) < 0) return bad_("請選體驗日期。");
  if (d.plan !== "單堂體驗") d.date = "";
  if (d.last5 && !/^\d{5}$/.test(d.last5)) return bad_("轉帳後五碼要 5 個數字。");
  // 緊急聯絡人已改為不收（2026-12-11），有填才檢查格式
  if (d.erel && REL.indexOf(d.erel) < 0) return bad_("緊急聯絡人關係不對。");
  if (d.health !== "已同意") return bad_("請勾選健康聲明。");

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    if (ss.getSpreadsheetTimeZone() !== "Asia/Taipei") ss.setSpreadsheetTimeZone("Asia/Taipei");
    const sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) throw new Error("找不到分頁：" + SHEET_NAME);
    // 依第 2 列欄名找欄位（2026-12-12 改）：試算表增刪欄位後也不會寫錯格。
    // 只寫下面這些欄；序號、年齡、金額等公式欄一律不碰。
    const head = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).replace(/\s/g, ""));
    const col = name => { const i = head.indexOf(name); return i < 0 ? 0 : i + 1; };
    const C = { time: col("報名時間"), name: col("姓名"), phone: col("聯絡電話"), sex: col("性別"), birth: col("出生日期"),
                who: col("身分別"), plan: col("報名方案"), date: col("單堂日期"), last5: col("轉帳後五碼"), memo: col("特殊狀況或備註"),
                health: col("健康聲明"), line: col("LINEID"), ename: col("緊急聯絡人姓名"), erel: col("關係"), ephone: col("電話") };
    const must = ["time", "name", "phone", "sex", "birth", "who", "plan", "last5", "memo", "health"];
    const miss = must.filter(k => !C[k]);
    if (miss.length) throw new Error("試算表第 2 列找不到欄位：" + miss.join(","));

    const last = Math.max(sh.getLastRow(), FIRST_ROW);
    const n = last - FIRST_ROW + 1;
    const names = sh.getRange(FIRST_ROW, C.name, n, 1).getValues();
    const phones = sh.getRange(FIRST_ROW, C.phone, n, 1).getValues();
    const plans = sh.getRange(FIRST_ROW, C.plan, n, 1).getValues();

    // 同名同電話同方案視為重複報名
    for (let i = 0; i < n; i++) {
      if (String(names[i][0]).trim() === d.name && String(phones[i][0]).replace(/\D/g, "") === d.phone && plans[i][0] === d.plan) {
        return { status: "duplicate", message: "您已經報名過這個方案了，不用再送一次。" };
      }
    }

    let row = -1;
    for (let i = 0; i < n; i++) { if (!String(names[i][0]).trim()) { row = FIRST_ROW + i; break; } }
    if (row < 0) row = last + 1;

    const birth = Utilities.parseDate(d.birth, "Asia/Taipei", "yyyy-MM-dd");
    const date = d.date ? Utilities.parseDate(d.date, "Asia/Taipei", "yyyy-MM-dd") : "";
    const put = (k, v) => { if (C[k]) sh.getRange(row, C[k]).setValue(v); };
    put("time", new Date()); put("name", d.name); put("phone", "'" + d.phone); put("sex", d.sex); put("birth", birth);
    put("who", d.who); put("plan", d.plan); put("date", date); put("last5", d.last5 ? "'" + d.last5 : "");
    put("memo", d.memo); put("health", d.health);
    if (d.line) put("line", d.line);
    if (d.ename) put("ename", d.ename);
    if (d.erel) put("erel", d.erel);
    if (d.ephone) put("ephone", "'" + d.ephone);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { status: "ok" };
}

function bad_(message) { return { status: "invalid", message: message }; }

function output_(result, cb) {
  const json = JSON.stringify(result);
  if (cb) return ContentService.createTextOutput(cb + "(" + json + ");").setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function sanitizeCallback_(cb) {
  const s = String(cb || "").trim();
  return /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(s) ? s : "";
}
