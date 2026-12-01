/**
 * 아이온2 편의 메이커 — 공개 건의 · 기능 제안 게시판 (Google Sheets + Apps Script)
 *
 * [설치 방법]
 * 1. 새 구글 스프레드시트 생성 후 상단 메뉴 [확장 프로그램] -> [Apps Script] 클릭
 * 2. 기본 코드를 모두 지우고 이 파일 전체를 붙여넣기
 * 3. 아래 ADMIN_PIN 값을 본인만 아는 관리자 비밀번호로 변경 후 저장(Ctrl+S)
 * 4. 우측 상단 [배포] -> [새 배포] -> 유형: [웹 앱]
 *    - 다음 사용자 권한으로 실행: 나(본인 계정)
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 5. [배포] 클릭 후 권한 승인 -> 생성된 웹 앱 URL(https://script.google.com/macros/s/.../exec)을
 *    index.html 의 FEEDBACK_API_URL 에 넣으면 연동 완료!
 */

const ADMIN_PIN = "1234"; // ★ 반드시 본인만 아는 비밀번호로 변경하세요!
const SHEET_NAME = "건의게시판";

const STATUS_TO_KO = {
  open: "접수됨",
  review: "검토중",
  progress: "개발중",
  done: "완료됨",
  hold: "보류"
};

const KO_TO_STATUS = {
  "접수됨": "open",
  "검토중": "review",
  "개발중": "progress",
  "완료됨": "done",
  "보류": "hold",
  open: "open",
  review: "review",
  progress: "progress",
  done: "done",
  hold: "hold"
};

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    const headers = [
      "ID",
      "작성일시",
      "진행상태",
      "유형",
      "희망기능",
      "상세내용",
      "작성자",
      "공감수",
      "개발자답변"
    ];
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange
      .setBackground("#3182f6")
      .setFontColor("#ffffff")
      .setFontWeight("bold");
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 140);
    sheet.setColumnWidth(3, 95);
    sheet.setColumnWidth(4, 140);
    sheet.setColumnWidth(5, 220);
    sheet.setColumnWidth(6, 360);
    sheet.setColumnWidth(7, 110);
    sheet.setColumnWidth(8, 75);
    sheet.setColumnWidth(9, 280);

    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["접수됨", "검토중", "개발중", "완료됨", "보류"], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 3, 500, 1).setDataValidation(rule);
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatNowKst_() {
  return Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy.MM.dd HH:mm");
}

function readAllItems_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const items = [];
  for (let i = rows.length - 1; i >= 0; i -= 1) {
    const row = rows[i];
    const id = String(row[0] || "").trim();
    if (!id) continue;
    const rawStatus = String(row[2] || "접수됨").trim();
    const rawPolls = String(row[4] || "").trim();
    items.push({
      id: id,
      date: String(row[1] || ""),
      status: KO_TO_STATUS[rawStatus] || "open",
      category: String(row[3] || "기타 의견"),
      polls: rawPolls ? rawPolls.split(",").map(function (s) { return s.trim(); }).filter(Boolean) : [],
      message: String(row[5] || ""),
      author: String(row[6] || "익명"),
      votes: Number(row[7]) || 0,
      reply: String(row[8] || "")
    });
  }
  return items;
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i += 1) {
    if (String(ids[i][0]).trim() === id) return i + 2;
  }
  return -1;
}

function doGet() {
  try {
    const sheet = getOrCreateSheet_();
    return jsonOut_({ ok: true, items: readAllItems_(sheet) });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const action = String(data.action || "create");
    const sheet = getOrCreateSheet_();

    if (action === "verify_admin") {
      const ok = String(data.pin || "") === String(ADMIN_PIN);
      return jsonOut_({ ok: ok, error: ok ? "" : "비밀번호가 일치하지 않습니다." });
    }

    if (action === "create") {
      const category = String(data.category || "기타 의견").slice(0, 40);
      const polls = Array.isArray(data.polls)
        ? data.polls.map(function (p) { return String(p).trim().slice(0, 40); }).filter(Boolean).slice(0, 10)
        : [];
      const message = String(data.message || "").trim().slice(0, 1000);
      const author = String(data.author || "익명").trim().slice(0, 40) || "익명";
      if (!message && !polls.length) {
        return jsonOut_({ ok: false, error: "내용을 입력해 주세요." });
      }
      const id = "fb_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6);
      const dateStr = formatNowKst_();
      sheet.appendRow([
        id,
        dateStr,
        "접수됨",
        category,
        polls.join(", "),
        message,
        author,
        1,
        ""
      ]);
      return jsonOut_({ ok: true, id: id, items: readAllItems_(sheet) });
    }

    if (action === "vote") {
      const id = String(data.id || "").trim();
      const delta = Number(data.delta) === -1 ? -1 : 1;
      const rowNum = findRowById_(sheet, id);
      if (rowNum === -1) return jsonOut_({ ok: false, error: "항목을 찾을 수 없습니다." });
      const cell = sheet.getRange(rowNum, 8);
      const nextVotes = Math.max(0, (Number(cell.getValue()) || 0) + delta);
      cell.setValue(nextVotes);
      return jsonOut_({ ok: true, votes: nextVotes, items: readAllItems_(sheet) });
    }

    if (action === "admin") {
      if (String(data.pin || "") !== String(ADMIN_PIN)) {
        return jsonOut_({ ok: false, error: "관리자 인증 실패" });
      }
      const id = String(data.id || "").trim();
      const rowNum = findRowById_(sheet, id);
      if (rowNum === -1) return jsonOut_({ ok: false, error: "항목을 찾을 수 없습니다." });
      const statusKey = KO_TO_STATUS[String(data.status || "open").trim()] || "open";
      const statusKo = STATUS_TO_KO[statusKey] || "접수됨";
      const reply = String(data.reply || "").trim().slice(0, 500);
      sheet.getRange(rowNum, 3).setValue(statusKo);
      sheet.getRange(rowNum, 9).setValue(reply);
      return jsonOut_({ ok: true, items: readAllItems_(sheet) });
    }

    if (action === "delete") {
      if (String(data.pin || "") !== String(ADMIN_PIN)) {
        return jsonOut_({ ok: false, error: "관리자 인증 실패" });
      }
      const id = String(data.id || "").trim();
      const rowNum = findRowById_(sheet, id);
      if (rowNum === -1) return jsonOut_({ ok: false, error: "항목을 찾을 수 없습니다." });
      sheet.deleteRow(rowNum);
      return jsonOut_({ ok: true, items: readAllItems_(sheet) });
    }

    return jsonOut_({ ok: false, error: "지원하지 않는 요청입니다." });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
