/**
 * 픽셀 운동 체크리스트 — Google Apps Script 백엔드 v1.0
 *
 * 구글 시트에 붙여서 '웹 앱'으로 배포하면, GitHub Pages의 체크리스트 페이지가
 * 이 주소로 기록을 읽고(GET) 저장·삭제(POST)한다.
 *
 * 시트 구성 (setup() 실행 시 자동 생성)
 *   기록 : 날짜 | 이름 | 요일 | 평일/주말 | 근무 | 근력(분) | 유산소(분) | 총 운동(분) | 배달음식 | 음료 | 몸무게(kg) | 수정시각
 *   멤버 : 이름 목록 (처음 저장한 사람은 자동 추가)
 *
 * 팀 코드(선택): [프로젝트 설정] > [스크립트 속성]에 TEAM_CODE 를 넣으면
 *   그 코드를 입력한 사람만 읽기·저장할 수 있다. 비워두면 누구나 가능.
 */

var REC = '기록';
var MEM = '멤버';
var HEAD = ['날짜', '이름', '요일', '평일/주말', '근무', '근력(분)', '유산소(분)', '총 운동(분)', '배달음식', '음료', '몸무게(kg)', '수정시각'];
var WD = ['일', '월', '화', '수', '목', '금', '토'];
var NCOL = HEAD.length;

/* ---------- 최초 1회 실행 ---------- */
function setup() {
  ensure_();
  return '준비 완료';
}

function ensure_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rec = ss.getSheetByName(REC);
  if (!rec) rec = ss.insertSheet(REC);
  if (rec.getLastRow() === 0) {
    rec.appendRow(HEAD);
    rec.setFrozenRows(1);
    rec.getRange(1, 1, 1, NCOL).setFontWeight('bold').setBackground('#241d4f').setFontColor('#ffffff');
    rec.getRange('A:A').setNumberFormat('@');       // 날짜는 글자로 보관 (시간대 밀림 방지)
    rec.getRange('L:L').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  var mem = ss.getSheetByName(MEM);
  if (!mem) mem = ss.insertSheet(MEM);
  if (mem.getLastRow() === 0) {
    mem.appendRow(['이름']);
    mem.setFrozenRows(1);
    mem.getRange(1, 1).setFontWeight('bold').setBackground('#241d4f').setFontColor('#ffffff');
  }
  return { rec: rec, mem: mem };
}

/* ---------- 웹 앱 입구 ---------- */
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (!okCode_(p.code)) return out_({ ok: false, error: 'bad_code' });
    if (p.action === 'list') return out_(list_(p.month));
    return out_({ ok: true, app: 'pixel-workout', version: '1.0' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!okCode_(b.code)) return out_({ ok: false, error: 'bad_code' });
    lock.waitLock(15000);
    locked = true;
    if (b.action === 'save') return out_(save_(b.record));
    if (b.action === 'delete') return out_(del_(b.d, b.name));
    return out_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    if (locked) lock.releaseLock();
  }
}

/* ---------- 동작 ---------- */
function list_(month) {
  if (!/^\d{4}-\d{2}$/.test(String(month || ''))) throw new Error('month 형식은 YYYY-MM');
  var sh = ensure_();
  var all = readAll_(sh.rec);
  var records = all.filter(function (r) { return r.d.indexOf(month) === 0; });
  var weights = all.filter(function (r) { return r.wt !== null; })
                   .map(function (r) { return { d: r.d, name: r.name, wt: r.wt }; });
  return { ok: true, month: month, records: records, weights: weights, members: members_(sh.mem, all) };
}

function save_(raw) {
  var r = clean_(raw);
  var sh = ensure_();
  var row = toRow_(r);
  var idx = findRow_(sh.rec, r.d, r.name);
  if (idx > 0) sh.rec.getRange(idx, 1, 1, NCOL).setValues([row]);
  else sh.rec.appendRow(row);
  addMember_(sh.mem, r.name);
  return { ok: true, record: r };
}

function del_(d, name) {
  if (!validDate_(d)) throw new Error('날짜 형식 오류');
  name = cleanName_(name);
  var sh = ensure_();
  var idx = findRow_(sh.rec, d, name);
  if (idx > 0) sh.rec.deleteRow(idx);
  return { ok: true, deleted: idx > 0 };
}

/* ---------- 도우미 ---------- */
function okCode_(c) {
  var key = PropertiesService.getScriptProperties().getProperty('TEAM_CODE');
  return !key || String(c || '') === String(key);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function validDate_(d) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(d || ''))) return false;
  var p = d.split('-').map(Number);
  var x = new Date(p[0], p[1] - 1, p[2]);
  return x.getFullYear() === p[0] && x.getMonth() === p[1] - 1 && x.getDate() === p[2];
}

function dow_(d) {
  var p = d.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]).getDay();
}

function cleanName_(n) {
  n = String(n || '').replace(/\s+/g, ' ').trim();
  n = n.replace(/^[=+\-@']+/, '');           // 시트 수식으로 해석되는 것 방지
  if (!n || n.length > 20) throw new Error('이름은 1~20자');
  return n;
}

function clean_(r) {
  if (!r || !validDate_(r.d)) throw new Error('날짜 형식 오류');
  var name = cleanName_(r.name);
  var num = function (v) { var x = Math.round(Number(v) || 0); return Math.max(0, Math.min(600, x)); };
  var str = num(r.str), car = num(r.car);
  var dayType = r.dayType === '주말' ? '주말' : '평일';
  var w = parseFloat(r.wt);
  var wt = (dow_(r.d) === 1 && w >= 20 && w <= 300) ? Math.round(w * 10) / 10 : null;  // 월요일만
  return {
    d: r.d, name: name, dayType: dayType,
    shift: dayType === '주말' ? null : (r.shift === '야간' ? '야간' : '주간'),
    str: str, car: car, total: str + car,
    del: !!r.del,
    drink: (r.drink === 'zero' || r.drink === 'regular') ? r.drink : 'none',
    wt: wt
  };
}

function toRow_(r) {
  return [
    r.d, r.name, WD[dow_(r.d)], r.dayType, r.shift || '',
    r.str, r.car, r.total,
    r.del ? '먹음' : '안 먹음',
    r.drink === 'regular' ? '일반' : r.drink === 'zero' ? '제로' : '안 마심',
    r.wt === null ? '' : r.wt,
    new Date()
  ];
}

function dateStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v || '').trim();
}

function readAll_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, NCOL).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    var d = dateStr_(v[0]);
    var name = String(v[1] || '').trim();
    if (!validDate_(d) || !name) continue;          // 사람이 직접 넣은 이상한 줄은 건너뜀
    var str = Number(v[5]) || 0, car = Number(v[6]) || 0;
    var w = v[10] === '' || v[10] === null ? null : Number(v[10]);
    out.push({
      d: d, name: name,
      dayType: v[3] === '주말' ? '주말' : '평일',
      shift: v[3] === '주말' ? null : (v[4] === '야간' ? '야간' : '주간'),
      str: str, car: car, total: str + car,
      del: v[8] === '먹음',
      drink: v[9] === '일반' ? 'regular' : v[9] === '제로' ? 'zero' : 'none',
      wt: (w !== null && !isNaN(w) && dow_(d) === 1) ? w : null
    });
  }
  return out;
}

function findRow_(sh, d, name) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var vals = sh.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (dateStr_(vals[i][0]) === d && String(vals[i][1]).trim() === name) return i + 2;
  }
  return -1;
}

function members_(mem, all) {
  var names = [];
  var last = mem.getLastRow();
  if (last >= 2) {
    mem.getRange(2, 1, last - 1, 1).getValues().forEach(function (v) {
      var n = String(v[0] || '').trim();
      if (n && names.indexOf(n) < 0) names.push(n);
    });
  }
  all.forEach(function (r) { if (names.indexOf(r.name) < 0) names.push(r.name); });
  return names;
}

function addMember_(mem, name) {
  var last = mem.getLastRow();
  if (last >= 2) {
    var vals = mem.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === name) return;
  }
  mem.appendRow([name]);
}
