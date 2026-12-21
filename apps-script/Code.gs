/* 세특 분석기 저장 서버 (Google Apps Script)
   처음 한 번 setup을 실행하면 내 드라이브에 시트가 생기고, 매일 보관 기간이 지난 행을 지웁니다. */
const SHEET_TITLE = "세특 분석기 저장 데이터";
const RETENTION_DAYS = 365;   // config.js의 RETENTION 문구와 맞추세요.
const MAX_CHARS = 40000;      // 한 번에 저장할 수 있는 글자 수
const DAILY_LIMIT = 500;      // 하루 저장 건수 상한 (장난 전송 방지)
const HEADER = ["저장 시각", "접수번호", "학년", "과목", "희망 진로", "세특(가림 처리 후)", "문장 수", "문장 질 지수", "상", "중", "하", "동의"];

function setup() {
  const sheet = getSheet_();
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === "deleteExpired")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("deleteExpired").timeBased().everyDays(1).atHour(4).create();
  Logger.log("저장 시트: " + sheet.getParent().getUrl());
}

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("SHEET_ID");
  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  const ss = SpreadsheetApp.create(SHEET_TITLE);
  const sheet = ss.getSheets()[0];
  sheet.appendRow(HEADER);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(6, 600);
  props.setProperty("SHEET_ID", ss.getId());
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    const text = String(d.text || "").trim();
    const id = String(d.id || "");
    if (d.consent !== true) return reply_({ ok: false, error: "동의가 없습니다." });
    if (!text) return reply_({ ok: false, error: "내용이 없습니다." });
    if (text.length > MAX_CHARS) return reply_({ ok: false, error: "글이 너무 깁니다." });
    if (!/^[A-Z0-9]{10}$/.test(id)) return reply_({ ok: false, error: "접수번호가 올바르지 않습니다." });

    lock.waitLock(20000);
    const sheet = getSheet_();
    const last = sheet.getLastRow();
    // 응답이 끊겨 다시 보낸 경우 두 번 저장하지 않는다.
    if (last > 1 && sheet.getRange(2, 2, last - 1, 1).createTextFinder(id).matchEntireCell(true).findNext()) return reply_({ ok: true, id: id });

    const props = PropertiesService.getScriptProperties();
    const today = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd");
    const count = props.getProperty("DAY") === today ? Number(props.getProperty("COUNT")) : 0;
    if (count >= DAILY_LIMIT) return reply_({ ok: false, error: "오늘 저장 한도를 넘었습니다." });

    sheet.getRange(last + 1, 1, 1, HEADER.length).setValues([[
      new Date(), text_(id, 10), text_(d.grade, 5), text_(d.subject, 100), text_(d.career, 200), text_(text, MAX_CHARS),
      num_(d.count), num_(d.index), num_(d.high), num_(d.mid), num_(d.low), "동의함"
    ]]);
    props.setProperties({ DAY: today, COUNT: String(count + 1) });
    return reply_({ ok: true, id: id });
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: "저장 중 오류가 났습니다." });
  } finally {
    lock.releaseLock();
  }
}

function deleteExpired() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_();
    const last = sheet.getLastRow();
    if (last < 2) return;
    const limit = Date.now() - RETENTION_DAYS * 86400000;
    const times = sheet.getRange(2, 1, last - 1, 1).getValues();
    for (let i = times.length - 1; i >= 0; i--) {
      if (times[i][0] instanceof Date && times[i][0].getTime() < limit) sheet.deleteRow(i + 2);
    }
  } finally {
    lock.releaseLock();
  }
}

// 앞에 '를 붙여 "="로 시작하는 입력이 수식으로 실행되지 않게 한다. 시트에는 '가 보이지 않는다.
function text_(v, max) { const s = String(v == null ? "" : v).slice(0, max); return s ? "'" + s : ""; }
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function reply_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
