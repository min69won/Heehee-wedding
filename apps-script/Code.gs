/**
 * 연희 ♥ 태희 축하의 벽 - 쪽지 저장소 (Google Apps Script)
 *
 * 이 코드를 구글 시트의 [확장 프로그램 > Apps Script]에 통째로 붙여 넣고
 * "웹 앱"으로 배포하세요. 자세한 방법은 설정방법.md를 보세요.
 *
 * 시트 구조 ("쪽지" 탭, 처음 쪽지가 올 때 자동으로 만들어져요)
 *   id | 이름 | 메시지 | 색 | 시간 | 수정키
 * - 장난 글은 그 줄을 지우면 벽에서도 사라져요.
 * - "수정키"는 쓴 사람이 자기 쪽지를 고칠 때 쓰는 값이라, 벽에는 보이지 않아요.
 */

const SHEET_NAME = "쪽지";
const COLORS = ["#f6e58d", "#ffbfb3", "#bfe6cf", "#c9d9f5", "#f3d3ef"];
const MAX_NOTES = 300;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["id", "이름", "메시지", "색", "시간", "수정키"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 시트에서 =, +, -, @ 로 시작하는 글이 수식으로 바뀌지 않게 막아요
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// 쪽지 목록 읽기 (벽에 보여 줄 것만, 수정키는 빼고)
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const notes = rows
    .filter(r => r[0] && r[2])
    .map(r => ({
      id: String(r[0]),
      name: String(r[1]),
      msg: String(r[2]),
      color: COLORS.indexOf(String(r[3])) >= 0 ? String(r[3]) : COLORS[0],
      t: r[4] instanceof Date ? r[4].getTime() : 0
    }))
    .sort((a, b) => b.t - a.t)
    .slice(0, MAX_NOTES);
  return json_({ ok: true, notes: notes });
}

// 쪽지 붙이기 / 고치기
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return json_({ ok: false, error: "busy" });
  }
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const id = String(d.id || "");
    const token = String(d.token || "");
    const name = String(d.name || "").trim().slice(0, 20);
    const msg = String(d.msg || "").trim().slice(0, 300);
    const color = COLORS.indexOf(d.color) >= 0 ? d.color : COLORS[0];
    if (!/^[a-f0-9]{16,40}$/.test(id) || !/^[a-f0-9]{16,64}$/.test(token) || !name || !msg) {
      return json_({ ok: false, error: "bad_request" });
    }

    const sh = sheet_();
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === id) {
        if (String(rows[i][5]) !== token) return json_({ ok: false, error: "forbidden" });
        sh.getRange(i + 1, 2, 1, 4).setValues([[safe_(name), safe_(msg), color, new Date()]]);
        return json_({ ok: true, updated: true });
      }
    }
    sh.appendRow([id, safe_(name), safe_(msg), color, new Date(), token]);
    return json_({ ok: true, created: true });
  } catch (err) {
    return json_({ ok: false, error: "server" });
  } finally {
    lock.releaseLock();
  }
}
