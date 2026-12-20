/**
 * 동아리 열외보고 — Google Apps Script 서버
 * 구글 시트에 붙여 넣고 '웹 앱'으로 배포하세요. 자세한 방법은 README.md.
 */

// 관리자 코드: 현황 조회에 필요합니다. 반드시 바꾸세요.
const ADMIN_CODE = '여기에-관리자-코드';

const SHEET_NAME = '열외보고';
const HEADER = ['접수시각', '날짜', '동아리', '기수', '중대', '이름', '사유'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 시트에 글자 그대로 저장 (수식·날짜 자동변환 방지)
function txt_(v, max) {
  return "'" + String(v == null ? '' : v).trim().slice(0, max || 40);
}

function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  return String(v);
}

function sameKey_(row, d) {
  return str_(row[1]) === d.date && str_(row[2]) === d.club &&
         str_(row[3]) === d.gisu && str_(row[5]) === d.name;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    ['date', 'club', 'gisu', 'name'].forEach(k => {
      d[k] = String(d[k] || '').trim();
      if (!d[k]) throw new Error('빠진 항목: ' + k);
    });
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date)) throw new Error('날짜 형식 오류');

    const sh = sheet_();
    const rows = sh.getDataRange().getValues();
    // 같은 날·같은 동아리·같은 사람의 기존 보고는 지우고 새로 씀 (수정/취소)
    for (let i = rows.length - 1; i >= 1; i--) {
      if (sameKey_(rows[i], d)) sh.deleteRow(i + 1);
    }
    if (d.action === 'cancel') return out_({ ok: true, cancelled: true });

    if (!String(d.company || '').trim() || !String(d.reason || '').trim()) throw new Error('중대와 사유를 입력하세요');
    sh.appendRow([new Date(), txt_(d.date, 10), txt_(d.club), txt_(d.gisu, 10),
                  txt_(d.company, 10), txt_(d.name, 20), txt_(d.reason, 60)]);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action !== 'list') return out_({ ok: true, service: '동아리 열외보고' });
  if (p.code !== ADMIN_CODE) return out_({ ok: false, error: '관리자 코드가 틀렸습니다' });

  const rows = sheet_().getDataRange().getValues().slice(1);
  const items = rows
    .filter(r => str_(r[1]) === p.date)
    .map(r => ({
      time: r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Seoul', 'HH:mm') : '',
      date: str_(r[1]), club: str_(r[2]), gisu: str_(r[3]),
      company: str_(r[4]), name: str_(r[5]), reason: str_(r[6]),
    }));
  return out_({ ok: true, items: items });
}
