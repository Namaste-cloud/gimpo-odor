/**
 * 김포 악취 제보 - Google Apps Script 백엔드
 * 설치: 새 구글 시트 > 확장 프로그램 > Apps Script > 이 코드 붙여넣기
 *       배포 > 새 배포 > 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → URL을 index.html의 API_URL에 입력
 *
 * 시트에 저장되는 값은 "정확한 좌표" (관리자 전용, 민원 증빙용)
 * 공개 지도(doGet)에는 약 100m 단위로 뭉갠 좌표만 내보냄
 * 숨기고 싶은 제보는 시트의 '숨김' 열에 O 입력
 */
var SHEET_NAME = '제보';
var HEADERS = ['접수ID', '발생일시', '지역', '위도', '경도', 'GPS정확도(m)', '강도(1~5)', '풍향', '풍속(m/s)', '기온(°C)', '메모', '숨김'];
var BOUNDS = { latMin: 37.60, latMax: 37.76, lngMin: 126.58, lngMax: 126.74 }; // 김포 한강신도시 일대
var MAX_PER_DEVICE_PER_HOUR = 1;

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

// 수식 주입 방지 (=, +, -, @ 로 시작하는 문자열 무력화)
function clean_(s, max) {
  s = String(s == null ? '' : s).replace(/[\r\n\t]+/g, ' ').trim().substring(0, max || 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function parseObservedAt_(raw) {
  var nowDate = new Date();
  var fallback = Utilities.formatDate(nowDate, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  var s = String(raw || '').trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return fallback;
  var dt = new Date(m[1] + '-' + m[2] + '-' + m[3] + 'T' + m[4] + ':' + m[5] + ':' + (m[6] || '00') + '+09:00');
  var ts = dt.getTime();
  if (isNaN(ts)) return fallback;
  var diff = nowDate.getTime() - ts;
  if (diff < -300000 || diff > 30 * 86400000) return fallback; // 미래(5분 초과) 또는 30일 초과 과거는 서버 시각 사용
  return Utilities.formatDate(dt, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var d = JSON.parse(e.postData.contents);

    var lat = Number(d.lat), lng = Number(d.lng), sev = Number(d.severity);
    if (!(lat >= BOUNDS.latMin && lat <= BOUNDS.latMax && lng >= BOUNDS.lngMin && lng <= BOUNDS.lngMax)) return json_({ status: 'error', msg: 'out_of_area' });
    if (!(sev >= 1 && sev <= 5)) return json_({ status: 'error', msg: 'bad_severity' });

    // 기기 단위 간단한 도배 방지
    var device = clean_(d.device, 40) || 'unknown';
    var cache = CacheService.getScriptCache();
    var key = 'rl_' + device;
    var n = Number(cache.get(key) || 0);
    if (n >= MAX_PER_DEVICE_PER_HOUR) return json_({ status: 'error', msg: 'rate_limited' });
    cache.put(key, String(n + 1), 3600);

    var sh = getSheet_();
    var now = parseObservedAt_(d.observedAt);
    var id = 'GP-' + Utilities.getUuid().substring(0, 8);
    sh.appendRow([
      id, now, clean_(d.region, 20), lat, lng,
      d.accuracy ? Math.round(Number(d.accuracy)) : '수동지정',
      sev, clean_(d.windDir, 20), clean_(d.windSpeed, 10), clean_(d.temp, 10),
      clean_(d.memo, 200), ''
    ]);
    return json_({ status: 'success', id: id });
  } catch (err) {
    return json_({ status: 'error', msg: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// 공개 데이터: 숨김 제외, 좌표 소수 3자리(≈100m), 최근 3000건
function doGet() {
  var sh = getSheet_();
  var last = sh.getLastRow();
  var out = [];
  if (last > 1) {
    var start = Math.max(2, last - 2999);
    var rows = sh.getRange(start, 1, last - start + 1, HEADERS.length).getValues();
    rows.forEach(function (r) {
      if (String(r[11]).trim() !== '') return;
      out.push({
        id: r[0],
        timestamp: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss') : String(r[1]),
        region: r[2],
        lat: Math.round(Number(r[3]) * 1000) / 1000,
        lng: Math.round(Number(r[4]) * 1000) / 1000,
        severity: Number(r[6]),
        windDir: r[7], windSpeed: r[8], temp: r[9],
        memo: r[10]
      });
    });
  }
  return json_({ status: 'ok', reports: out });
}
