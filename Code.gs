/**
 * 철거 견적 상담 신청 → 디비센스 DB수신URL 전송 + 구글 시트 기록
 * 시트에는 연락처 뒷자리 4개와 시·군·구까지만 남기고, 실명·전체 번호·상세 주소는 저장하지 않습니다.
 */

var CONFIG = {
  RECEIVE_URL: 'https://dbsense.kr/l/cpa/receive.php',
  CID: '',                  // ★ 디비센스 무촌철거 DB수신URL의 cid 값을 넣으세요
  PID: '0123',              // ★ DB수신URL 안내와 같은지 확인하세요
  SHEET_NAME: '철거 신청내역'
};

var HEADERS = ['접수시간', '유입소재', '업종', '평수', '지역', '희망 시기', '연락처 뒷자리', '테스트', '전송결과', '디비센스 응답'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!CONFIG.CID) return out_({ ok: false, msg: 'cid' });
    var d = JSON.parse(e.postData.contents || '{}');
    var err = check_(d);
    if (err) return out_({ ok: false, msg: err });

    var inquire = '업종: ' + d.biz + ' / 희망 시기: ' + d.when + (d.memo ? ' / 요청: ' + String(d.memo).slice(0, 200) : '');
    var params = {
      pid: CONFIG.PID, cid: CONFIG.CID,
      ip: d.ip || '', referer: d.referer || '', agent: d.agent || '',
      name: d.name, tel: d.tel, area: d.area, job: d.job, inquire: inquire
    };
    var url = CONFIG.RECEIVE_URL + '?' + Object.keys(params).map(function (k) {
      return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
    }).join('&');

    var code = 0, body = '';
    try {
      var res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true, followRedirects: true });
      code = res.getResponseCode();
      body = res.getContentText().replace(/\s+/g, ' ').slice(0, 200);
    } catch (fe) {
      body = '전송 오류';
    }

    var sheet = sheet_();
    purgeOld_(sheet);
    sheet.appendRow([
      new Date(), safe_(d.src || 'direct'), safe_(d.biz), Number(d.job), safe_(String(d.area).split(/\s+/).slice(0, 2).join(' ')),
      safe_(d.when), "'" + d.tel.slice(-4), d.name === '테스트' ? 'Y' : '', code === 200 ? '전송됨' : '실패(' + code + ')', safe_(body)
    ]);
    return out_({ ok: code === 200 });
  } catch (ex) {
    return out_({ ok: false, msg: 'error' });
  } finally {
    lock.releaseLock();
  }
}

// 시트에서 수식으로 실행되지 않게 막음
function safe_(v) { v = String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

// 보관 기간(3개월)이 지난 접수 기록을 지움 — 신청이 들어올 때마다 자동 실행
function purgeOld_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var limit = new Date(); limit.setDate(limit.getDate() - 90);
  var times = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = times.length - 1; i >= 0; i--) {
    var t = times[i][0];
    if (t instanceof Date && t < limit) sh.deleteRow(i + 2);
  }
}

function doGet() { return out_({ ok: true, msg: 'running' }); }

function check_(d) {
  if (!d.name || !/^[가-힣a-zA-Z\s]{2,20}$/.test(d.name)) return 'name';
  if (!/^010-\d{4}-\d{4}$/.test(d.tel || '')) return 'tel';
  if (!d.area || String(d.area).length < 5 || String(d.area).length > 80) return 'area';
  var n = parseInt(d.job, 10);
  if (!(n >= 1 && n <= 5000)) return 'job';
  if (!d.biz || !d.when) return 'select';
  return '';
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#eaf1fc');
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
