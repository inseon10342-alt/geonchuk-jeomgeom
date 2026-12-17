/**
 * 건축물관리점검 관리 · 서버 (Google Apps Script)
 * - 데이터: 구글 스프레드시트 「건축물관리점검 DB」 (setup 이 만듦)
 * - 로그인: 사용자 시트에 등록된 이메일로 6자리 인증번호 → 기기 등록(180일)
 * - 권한: 관리자 / 일반 / 조회 (조회는 읽기만)
 * - 통합관리(uto-erp)와는 별개 프로젝트 · 별개 DB
 */
const CFG = { DB_NAME: '건축물관리점검 DB', DEVICE_DAYS: 180, CODE_MIN: 10, BACKUP_KEEP: 30, BACKUP_FOLDER: '건축물관리점검 백업', PDF_FOLDER: '건축물관리점검 PDF' };
const P = PropertiesService.getScriptProperties();
const RANK = { 조회: 0, 일반: 1, 관리자: 2 };
const COLS = ['projects', 'rereviews', 'clients', 'config'];
let DB_ = null;

function doGet() { return ContentService.createTextOutput('건축물관리점검 관리 서버입니다. 화면은 GitHub Pages 주소로 여세요.'); }
function doPost(e) {
  let out;
  try {
    const q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fns = { requestCode: requestCode, verifyCode: verifyCode, list: list, write: write, savePdf: savePdf, bldInfo: bldInfo, aerial: aerial };
    if (!Object.prototype.hasOwnProperty.call(fns, q.fn)) throw new Error('허용되지 않은 요청');
    out = fns[q.fn].apply(null, Array.isArray(q.args) ? q.args.slice(0, 4) : []);
  } catch (err) { out = { ok: false, code: 'error', msg: '요청을 처리하지 못했습니다: ' + err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ---- 처음 한 번: setup (편집기에서 실행) ----
function setup() {
  if (!P.getProperty('SECRET')) P.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  let id = P.getProperty('DB_ID');
  if (!id || !tryOpen_(id)) { const ss = SpreadsheetApp.create(CFG.DB_NAME); id = ss.getId(); P.setProperty('DB_ID', id); DB_ = ss; }
  const ss = db_();
  sheet_(ss, '문서', ['키', '표', 'id', '내용(JSON)', '수정시각', '삭제']);
  sheet_(ss, '변경이력', ['시각', '사용자', '동작', '키']);
  const u = sheet_(ss, '사용자', ['이름', '이메일', '권한(관리자/일반/조회)', '상태(승인/차단)', '메모', 'PIN(선택, 6자 이상)']);
  if (u.getLastRow() < 2) u.appendRow(['관리자', Session.getEffectiveUser().getEmail(), '관리자', '승인', '설치한 사람']);
  sheet_(ss, '기기', ['해시', '이메일', '기기 이름', '등록일', '만료일', '상태(사용/해제/차단)']);
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'dailyBackup').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyBackup').timeBased().atHour(3).everyDays(1).inTimezone('Asia/Seoul').create();
  Logger.log('DB: https://docs.google.com/spreadsheets/d/' + id);
  return id;
}
function tryOpen_(id) { try { return SpreadsheetApp.openById(id); } catch (e) { return null; } }
function db_() { return DB_ || (DB_ = SpreadsheetApp.openById(P.getProperty('DB_ID'))); }
function sheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() < 1) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function hash_(s) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s + '|' + P.getProperty('SECRET'), Utilities.Charset.UTF_8);
  return b.map((x) => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }

// ---- 로그인 ----
function findUser_(email) {
  const v = db_().getSheetByName('사용자').getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][1]).trim().toLowerCase() === email) {
      const role = String(v[i][2]).trim();
      return { name: String(v[i][0]), email: email, role: RANK[role] == null ? '조회' : role, status: String(v[i][3]).trim(), pin: String(v[i][5] == null ? '' : v[i][5]).trim() };
    }
  }
  return null;
}
function requestCode(email) {
  email = String(email || '').trim().toLowerCase();
  const u = findUser_(email), C = CacheService.getScriptCache();
  if (!u || u.status !== '승인') return { ok: false, msg: '등록되지 않은 이메일입니다. 관리자에게 문의하세요.' };
  if (C.get('rl:' + email)) return { ok: false, msg: '잠시 후 다시 요청하세요. (30초)' };
  const code = String(Math.floor(100000 + Math.random() * 900000));
  C.put('code:' + email, hash_(code), CFG.CODE_MIN * 60); C.put('rl:' + email, '1', 30);
  try { MailApp.sendEmail({ to: email, subject: '[건축물관리점검 관리] 인증번호 ' + code, body: '인증번호: ' + code + '\n' + CFG.CODE_MIN + '분 안에 입력하세요. 본인이 요청하지 않았다면 무시하세요.' }); }
  catch (err) { return { ok: false, msg: '메일을 보내지 못했습니다. 관리자가 정해준 PIN으로 로그인하세요.' }; }
  return { ok: true };
}
function verifyCode(email, code, deviceName) {
  email = String(email || '').trim().toLowerCase();
  const C = CacheService.getScriptCache(), u = findUser_(email);
  if (!u || u.status !== '승인') return { ok: false, msg: '사용 권한이 없습니다.' };
  const tries = Number(C.get('try:' + email) || 0), want = C.get('code:' + email), given = String(code || '').trim();
  if (tries >= 5) return { ok: false, msg: '시도 횟수를 넘었습니다. 10분 뒤에 다시 하세요.' };
  const okCode = !!want && hash_(given) === want, okPin = u.pin.length >= 6 && given === u.pin;   // 인증번호(메일) 또는 관리자가 정한 PIN
  if (!okCode && !okPin) { C.put('try:' + email, String(tries + 1), 600); return { ok: false, msg: '인증번호(또는 PIN)가 맞지 않습니다.' }; }
  C.remove('code:' + email); C.remove('try:' + email);
  const token = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  db_().getSheetByName('기기').appendRow([hash_(token), email, String(deviceName || '').slice(0, 60), now_(), Utilities.formatDate(new Date(Date.now() + CFG.DEVICE_DAYS * 864e5), 'Asia/Seoul', 'yyyy-MM-dd'), '사용']);
  return { ok: true, token: token, user: { name: u.name, email: email, role: u.role } };
}
function auth_(token) {
  if (!token || String(token).length < 60) return { ok: false, code: 'auth', msg: '로그인이 필요합니다.' };
  const h = hash_(String(token)), C = CacheService.getScriptCache(), hit = C.get('a:' + h);
  if (hit) return JSON.parse(hit);
  const v = db_().getSheetByName('기기').getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] !== h) continue;
    if (String(v[i][5]) !== '사용') return { ok: false, code: 'auth', msg: '이 기기의 로그인이 해제되었습니다. 다시 로그인하세요.' };
    const exp = v[i][4] instanceof Date ? Utilities.formatDate(v[i][4], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][4]);
    if (exp < Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd')) return { ok: false, code: 'auth', msg: '로그인 기간이 끝났습니다. 다시 로그인하세요.' };
    const u = findUser_(String(v[i][1]).toLowerCase());
    if (!u || u.status !== '승인') return { ok: false, code: 'auth', msg: '사용 권한이 없습니다.' };
    const res = { ok: true, user: u };
    C.put('a:' + h, JSON.stringify(res), 300);
    return res;
  }
  return { ok: false, code: 'auth', msg: '등록되지 않은 기기입니다. 로그인하세요.' };
}

// ---- 데이터 ----
function ver_() { return P.getProperty('DATA_VER') || '0'; }
function list(token, ver) {
  const a = auth_(token); if (!a.ok) return a;
  const cur = ver_();
  if (ver && ver === cur) return { ok: true, same: true, ver: cur, user: a.user };
  const sh = db_().getSheetByName('문서'), n = sh.getLastRow(), docs = [];
  if (n > 1) sh.getRange(2, 1, n - 1, 6).getValues().forEach((r) => { if (String(r[5]) !== '삭제' && r[1]) docs.push({ col: r[1], id: String(r[2]), data: JSON.parse(r[3] || '{}') }); });
  return { ok: true, ver: cur, docs: docs, user: a.user };
}
function write(token, ops) {
  const a = auth_(token); if (!a.ok) return a;
  if (RANK[a.user.role] < RANK['일반']) return { ok: false, msg: '조회 권한은 수정할 수 없습니다.' };
  if (!Array.isArray(ops) || ops.length > 50) return { ok: false, msg: '요청이 올바르지 않습니다.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = db_().getSheetByName('문서'), n = sh.getLastRow(), keys = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map((r) => r[0]) : [], hist = [];
    ops.forEach((o) => {
      if (COLS.indexOf(o.col) < 0 || !/^[A-Za-z0-9_-]{1,40}$/.test(String(o.id))) throw new Error('잘못된 항목');
      const key = o.col + '/' + o.id, at = keys.indexOf(key), row = at + 2;
      if (o.op === 'delete') { if (at >= 0) sh.getRange(row, 5, 1, 2).setValues([[Date.now(), '삭제']]); }
      else {
        let data = o.data && typeof o.data === 'object' ? o.data : {};
        if (o.op === 'update' && at >= 0 && String(sh.getRange(row, 6).getValue()) !== '삭제') {
          const old = JSON.parse(sh.getRange(row, 4).getValue() || '{}'); data = Object.assign(old, data);
        }
        const txt = JSON.stringify(data);
        if (txt.length > 45000) throw new Error('자료가 너무 큽니다');
        if (at >= 0) sh.getRange(row, 4, 1, 3).setValues([[txt, Date.now(), '']]);
        else { sh.appendRow([key, o.col, o.id, txt, Date.now(), '']); keys.push(key); }
      }
      hist.push([now_(), a.user.email, o.op, key]);
    });
    if (hist.length) { const hs = db_().getSheetByName('변경이력'); hs.getRange(hs.getLastRow() + 1, 1, hist.length, 4).setValues(hist); }
    P.setProperty('DATA_VER', Date.now().toString(36));
    return { ok: true, ver: ver_() };
  } finally { lock.releaseLock(); }
}

// ---- PDF 를 구글 드라이브에 저장 (폴더: 건축물관리점검 PDF / 현장명) ----
function safeName_(s, fb) { s = String(s || '').replace(/[\\\/:*?"<>|\r\n]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80); return s || fb; }
function folderIn_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function savePdf(token, folderName, filename, b64) {
  const a = auth_(token); if (!a.ok) return a;
  if (RANK[a.user.role] < RANK['일반']) return { ok: false, msg: '조회 권한은 저장할 수 없습니다.' };
  if (!b64 || String(b64).length > 14000000) return { ok: false, msg: '파일이 너무 큽니다.' };
  const bytes = Utilities.base64Decode(String(b64));
  if (!(bytes.length > 4 && bytes[0] === 37 && bytes[1] === 80 && bytes[2] === 68 && bytes[3] === 70)) return { ok: false, msg: 'PDF 파일이 아닙니다.' };
  const root = (function () { const it = DriveApp.getFoldersByName(CFG.PDF_FOLDER); return it.hasNext() ? it.next() : DriveApp.createFolder(CFG.PDF_FOLDER); })();
  const sub = folderIn_(root, safeName_(folderName, '기타'));
  let name = safeName_(String(filename || '').replace(/\.pdf$/i, ''), '문서');
  if (sub.getFilesByName(name + '.pdf').hasNext()) name += ' ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd-HHmm');
  const f = sub.createFile(Utilities.newBlob(bytes, 'application/pdf', name + '.pdf'));
  const hs = db_().getSheetByName('변경이력'); hs.appendRow([now_(), a.user.email, 'PDF저장', sub.getName() + '/' + name + '.pdf']);
  return { ok: true, url: f.getUrl(), name: name + '.pdf' };
}

// ---- 백업 ----
function dailyBackup() {
  const it = DriveApp.getFoldersByName(CFG.BACKUP_FOLDER), f = it.hasNext() ? it.next() : DriveApp.createFolder(CFG.BACKUP_FOLDER);
  const cp = DriveApp.getFileById(P.getProperty('DB_ID')).makeCopy('관리점검DB 백업 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'), f);
  try { readable_(SpreadsheetApp.openById(cp.getId())); } catch (e) { Logger.log('읽기용 시트 실패: ' + e); }
  const files = []; const fi = f.getFiles(); while (fi.hasNext()) files.push(fi.next());
  files.sort((x, y) => y.getDateCreated() - x.getDateCreated()).slice(CFG.BACKUP_KEEP).forEach((x) => x.setTrashed(true));
}

// 백업 사본에만 사람이 읽을 수 있는 시트(프로젝트·재검토·거래처·설정)를 추가한다. 원본 DB는 건드리지 않는다.
function readable_(ss) {
  const src = ss.getSheetByName('문서'); if (!src || src.getLastRow() < 2) return;
  const NAMES = { projects: '읽기용_프로젝트', rereviews: '읽기용_재검토', clients: '읽기용_거래처', config: '읽기용_설정' }, by = {};
  src.getRange(2, 1, src.getLastRow() - 1, 6).getValues().forEach((r) => {
    if (String(r[5]) === '삭제' || !r[1]) return;
    let d = {}; try { d = JSON.parse(r[3] || '{}'); } catch (e) {}
    (by[r[1]] = by[r[1]] || []).push({ id: String(r[2]), d: d });
  });
  Object.keys(by).forEach((col) => {
    const rows = by[col], keys = [];
    rows.forEach((x) => Object.keys(x.d).forEach((k) => { if (keys.indexOf(k) < 0) keys.push(k); }));
    const cell = (v) => {
      if (v == null) return '';
      if (typeof v === 'object') v = JSON.stringify(v);
      v = String(v);
      if (v.indexOf('data:image') === 0) return '(이미지)';
      return v.length > 2000 ? v.slice(0, 2000) + '…' : v;
    };
    const sh = ss.insertSheet(NAMES[col] || '읽기용_' + col);
    const out = [['id'].concat(keys)].concat(rows.map((x) => [x.id].concat(keys.map((k) => cell(x.d[k])))));
    sh.getRange(1, 1, out.length, out[0].length).setValues(out);
    sh.getRange(1, 1, 1, out[0].length).setFontWeight('bold'); sh.setFrozenRows(1);
  });
}

// ---- 건축물대장 불러오기 (공공데이터포털 · 국토교통부 건축HUB 건축물대장정보 서비스) ----
// 스크립트 속성 DATA_GO_KR_KEY 에 공공데이터포털 인증키(Decoding 또는 Encoding)를 넣어 두면 됩니다.
function bldInfo(token, pk) {
  const a = auth_(token); if (!a.ok) return a;
  return bldInfoCore_(pk);
}
// 편집기에서 실행: 권한 허용 + 인증키 확인 (센타프라자 고유번호로 시험 조회 · 받은 항목 이름도 함께 표시)
// 오수정화시설(대장) 확인용: 실행 → 로그 전달 (키 값은 찍지 않음)
function testWclf() {
  const r = bldInfoCore_('1153011100-3-02770009');
  if (!r.ok) { Logger.log(JSON.stringify(r)); return; }
  Logger.log('오수정화시설 ' + (r.wclf ? r.wclf.length + '건: ' + JSON.stringify(r.wclf) : '조회 실패') + ' · 경고: ' + (r.warn.filter(function (w) { return /오수/.test(w); }).join(', ') || '없음'));
}
function testBld() {
  const r = bldInfoCore_('1153011100-3-02770009');
  if (!r.ok) { Logger.log(JSON.stringify(r)); return; }
  const it = r.items[0] || {};
  Logger.log('표제부 ' + r.items.length + '건 · 지역지구 ' + r.jijigu.length + '건 · 층별 ' + r.flr.length + '건 · 정기점검 이력 ' + (r.hist ? r.hist.length + '건' : '조회 실패'));
  Logger.log('표제부 항목: ' + JSON.stringify(it.raw));
  Logger.log('지역지구 예: ' + JSON.stringify(r.jijigu.slice(0, 3)));
  Logger.log('층별 예: ' + JSON.stringify(r.flr.slice(0, 2)));
  Logger.log('정기점검 이력 ' + (r.hist ? r.hist.length + '건: ' + JSON.stringify(r.hist.slice(0, 5)) : '조회 실패') + (r.warn.length ? ' · 경고: ' + r.warn.join(', ') : ''));
  Logger.log('건물명 ' + r.bname + ' · 도로명 ' + r.road + ' · 인허가 이력 ' + (r.pms ? r.pms.length + '건: ' + JSON.stringify(r.pms) : '조회 실패') + ' · 공작물 ' + (r.hdcr ? r.hdcr.length + '건' : '조회 실패'));
}
function bldFetch_(url) {   // 공공데이터포털 응답 → {items|msg} — 연결실패·타임아웃은 1.5초 뒤 한 번 더 (2026-12-17)
  const r1 = bldFetchOnce_(url);
  if (r1.msg && /연결실패|연결하지 못|TIMEOUT|SERVICE_?ERROR|HTTP 5/i.test(r1.msg)) { Utilities.sleep(1500); return bldFetchOnce_(url); }
  return r1;
}
function bldFetchOnce_(url) {
  let res;
  try { res = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); } catch (e) { return { msg: '조회 서버에 연결하지 못했습니다.' }; }
  const txt = res.getContentText('UTF-8');
  let j = null; try { j = JSON.parse(txt); } catch (e) {}
  if (!j && /<item>/.test(txt) && /<resultCode>00<\/resultCode>/.test(txt)) {   // XML로 온 정상 응답
    return { items: (txt.match(/<item>[\s\S]*?<\/item>/g) || []).map(function (b) { const o = {}; (b.match(/<(\w+)>([^<]*)<\/\1>/g) || []).forEach(function (f) { const m = f.match(/<(\w+)>([^<]*)<\/\1>/); o[m[1]] = m[2]; }); return o; }) };
  }
  if (!j && /<resultCode>00<\/resultCode>/.test(txt)) return { items: [] };
  if (!j) { const m = txt.match(/<returnAuthMsg>([^<]+)<\/returnAuthMsg>|<resultMsg>([^<]+)<\/resultMsg>/); return { msg: m ? (m[1] || m[2]) : ('응답 오류 (HTTP ' + res.getResponseCode() + ')') }; }
  const oe = (j.OpenAPI_ServiceResponse || {}).cmmMsgHeader;   // JSON으로 온 게이트웨이 오류 (등록되지 않은 키 등)
  if (oe) return { msg: oe.returnAuthMsg || oe.errMsg || '오류' };
  const body = (j.response || {}).body || {}, head = (j.response || {}).header || {};
  if (head.resultCode && head.resultCode !== '00') return { msg: head.resultMsg || head.resultCode };
  let it = Array.isArray(body.items) ? body.items : (body.items || {}).item || body.item; if (!it) return { items: [] }; if (!Array.isArray(it)) it = [it];   // K-apt: items 배열·item 단일도 받음
  return { items: it };
}
// 브이월드 토지특성정보 (국가중점데이터 getLandCharacteristics) → 도로접면·지목·용도지역·지형
// 스크립트 속성 VWORLD_KEY (키), VWORLD_DOMAIN (키 발급 때 적은 서비스 URL, 기본 GitHub Pages 주소)
function pnuOf_(q, plat) { return q.sigunguCd + q.bjdongCd + (plat === '1' ? '2' : '1') + q.bun + q.ji; }
function vworld_(op, pnu, extra) {   // 브이월드 국가중점데이터 호출 → {rows|msg} (키 없으면 {none:true})
  const key = String(P.getProperty('VWORLD_KEY') || '').trim();
  if (!key) return { none: true };
  const dom = String(P.getProperty('VWORLD_DOMAIN') || 'https://inseon10342-alt.github.io').trim();
  let txt = '';
  try { txt = UrlFetchApp.fetch('https://api.vworld.kr/ned/data/' + op + '?key=' + encodeURIComponent(key) + '&domain=' + encodeURIComponent(dom) + '&pnu=' + pnu + '&format=json&pageNo=1' + (extra || ''), { muteHttpExceptions: true }).getContentText(); }
  catch (e) { return { msg: '연결 실패' }; }
  let j = null; try { j = JSON.parse(txt); } catch (e) {}
  if (!j) { const m = txt.match(/<(?:resultMsg|message|errorMessage)>([^<]+)</); return { msg: m ? m[1] : '응답 형식 오류' }; }
  let rows = null;
  (function find(o) { if (rows || !o || typeof o !== 'object') return; if (Array.isArray(o) && o.length && o[0] && typeof o[0] === 'object' && 'pnu' in o[0]) { rows = o; return; } Object.keys(o).forEach(function (k) { find(o[k]); }); })(j);
  if (!rows) { const msg = JSON.stringify(j).match(/"(?:resultMsg|message|errorMsg|text)"\s*:\s*"([^"]+)"/); return msg && !/정상|NORMAL/i.test(msg[1]) ? { msg: msg[1] } : { rows: [] }; }
  return { rows: rows };
}
// 토지이용계획 (getLandUseAttr): 지역·지구·도시계획도로 + 포함/저촉/접함
function landUse_(pnu) {
  const r = vworld_('getLandUseAttr', pnu, '&numOfRows=200');
  if (r.none) return { data: null, msg: '' }; if (r.msg) return { data: null, msg: r.msg };
  const seen = {}, out = [];
  r.rows.forEach(function (x) { const nm = String(x.prposAreaDstrcCodeNm || '').trim(), c = String(x.cnflcAtNm || '').trim(), k = nm + '|' + c; if (nm && !seen[k]) { seen[k] = 1; out.push({ nm: nm, c: c }); } });
  return { data: out, msg: '' };
}
function landInfo_(q, plat, pnuIn) {
  const pnu = pnuIn || pnuOf_(q, plat);
  const vr = vworld_('getLandCharacteristics', pnu, '&numOfRows=20');
  if (vr.none) return { data: null, msg: '' }; if (vr.msg) return { data: null, msg: vr.msg };
  const rows = vr.rows; if (!rows.length) return { data: null, msg: '자료 없음' };
  rows.sort(function (a, b) { return String(b.stdrYear || '') + String(b.stdrMt || '') < String(a.stdrYear || '') + String(a.stdrMt || '') ? -1 : 1; });
  const r = rows[0], t = function (v) { return String(v == null ? '' : v).trim(); };
  return { data: { pnu: pnu, year: t(r.stdrYear), area: Number(r.lndpclAr) || 0, road: t(r.roadSideCodeNm), jimok: t(r.lndcgrCodeNm), zone: t(r.prposArea1Nm), use: t(r.ladUseSittnNm), shape: t(r.tpgrphFrmCodeNm), height: t(r.tpgrphHgCodeNm) }, msg: '' };
}
function testLand() {   // 실행 → 로그 확인 (키 값은 찍지 않음)
  const r = bldInfoCore_('1153011100102770009');
  Logger.log(r.ok ? '토지특성: ' + JSON.stringify(r.land) + ' · 토지이용계획 ' + (r.landUse ? r.landUse.length + '건: ' + JSON.stringify(r.landUse) : '없음') + ' · 부속지번: ' + JSON.stringify(r.atch) + (r.warn.length ? ' · 경고: ' + r.warn.join(', ') : '') : JSON.stringify(r));
}
// 한국승강기안전공단 승강기정보및검사이력 (B553664/ElevatorInformationService)
var SIDO_SHORT_ = { '서울특별시': '서울', '부산광역시': '부산', '대구광역시': '대구', '인천광역시': '인천', '광주광역시': '광주', '대전광역시': '대전', '울산광역시': '울산', '세종특별자치시': '세종', '경기도': '경기', '강원도': '강원', '강원특별자치도': '강원', '충청북도': '충북', '충청남도': '충남', '전라북도': '전북', '전북특별자치도': '전북', '전라남도': '전남', '경상북도': '경북', '경상남도': '경남', '제주특별자치도': '제주' };
function elevList_(plat, bname) {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(); if (!key || !bname) return { rows: null, msg: '' };
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key), t = String(plat || '').trim().split(/\s+/), sido = SIDO_SHORT_[t[0]] || String(t[0] || '').slice(0, 2), sgg = t[1] || '';
  const base = 'https://apis.data.go.kr/B553664/ElevatorInformationService/getElevatorListM?serviceKey=' + k + '&pageNo=1&numOfRows=100&_type=json&sido=' + encodeURIComponent(sido) + '&buld_nm=' + encodeURIComponent(bname);
  let r = bldFetch_(base + '&sigungu=' + encodeURIComponent(sgg));
  if (!r.msg && !r.items.length && sgg) r = bldFetch_(base);   // 시군구 표기가 달라 0건이면 시군구 없이
  if (r.msg) return { rows: null, msg: r.msg };
  const tv = function (v) { v = String(v == null ? '' : v).trim(); return /^-+$/.test(v) ? '' : v; };   // 필요한 항목만 (관리소장 이름·전화 등 개인정보는 저장 안 함)
  const rows = r.items.map(function (x) { return { no: tv(x.elevatorNo), ho: tv(x.elvtrAsignNo), div: tv(x.elvtrDivNm), kind: tv(x.elvtrKindNm), form: tv(x.elvtrFormNm), cap: tv(x.ratedCap), load: tv(x.liveLoad), sect: tv(x.shuttleSection), stts: tv(x.elvtrStts),
    inst: tv(x.installationDe), from: tv(x.applcBeDt), to: tv(x.applcEnDt), last: tv(x.lastInspctDe), lastKind: tv(x.lastInspctKind), result: tv(x.lastResultNm), mnt: tv(x.mntCpnyNm), bld: tv(x.buldNm) }; })
    .sort(function (a, b) { return (Number(a.ho) || 0) - (Number(b.ho) || 0); });
  return { rows: rows, msg: '' };
}
function testElv() {   // 실행 → 로그 전달 (키 값은 찍지 않음)
  const r = elevList_('서울특별시 구로구 천왕동 277-9번지', '천왕센타프라자');
  Logger.log('승강기목록 → ' + (r.msg ? '실패: ' + r.msg : r.rows.length + '건 · ' + JSON.stringify(r.rows.slice(0, 3))));
  if (!r.rows || !r.rows.length) return;
  const no = r.rows[0].no;
  if (!no) { Logger.log('승강기번호 항목을 못 찾음'); return; }
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(), k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key);
  ['getElevatorViewM', 'getElvtrInspctInqireM'].forEach(function (op) {
    const x = bldFetch_('https://apis.data.go.kr/B553664/ElevatorInformationService/' + op + '?serviceKey=' + k + '&elevator_no=' + encodeURIComponent(no) + '&pageNo=1&numOfRows=10&_type=json');
    Logger.log(op + ' (' + no + ') → ' + (x.msg ? '실패: ' + x.msg : x.items.length + '건 · ' + JSON.stringify(x.items.slice(0, 3))));
  });
}
// 공동주택(K-apt): 법정동 단지목록(V4) → 기본정보(V6)의 kaptAddr 지번이 대장과 같은 단지 → 상세정보(V6)
function aptInfo_(q, bname) {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(); if (!key) return { data: null, msg: '' };
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key), A = 'https://apis.data.go.kr/1613000/';
  const L = bldFetch_(A + 'AptListService4/getLegaldongAptList4?serviceKey=' + k + '&bjdCode=' + q.sigunguCd + q.bjdongCd + '&numOfRows=200&pageNo=1');
  if (L.msg) return { data: null, msg: L.msg };
  const jb = Number(q.bun) + (Number(q.ji) ? '-' + Number(q.ji) : ''), re = new RegExp('(^|\\s)' + jb.replace('-', '\\-') + '(\\s|번지|$)');
  const nm = String(bname || '').replace(/\s|아파트/g, '');
  const C = L.items.slice().sort(function (a, b) { const f = function (x) { const n = String(x.kaptName || '').replace(/\s|아파트/g, ''); return nm && (n.indexOf(nm) >= 0 || nm.indexOf(n) >= 0) ? 0 : 1; }; return f(a) - f(b); }).slice(0, 30);
  for (let i = 0; i < C.length; i++) {
    const b = bldFetch_(A + 'AptBasisInfoServiceV6/getAphusBassInfoV6?serviceKey=' + k + '&kaptCode=' + C[i].kaptCode);
    if (b.msg) return { data: null, msg: b.msg };
    const x = b.items[0]; if (!x || !re.test(String(x.kaptAddr || ''))) continue;
    const d = bldFetch_(A + 'AptBasisInfoServiceV6/getAphusDtlInfoV6?serviceKey=' + k + '&kaptCode=' + C[i].kaptCode), y = (d.items || [])[0] || {}, t = function (v) { return String(v == null ? '' : v).trim(); };
    return { data: { code: t(x.kaptCode), name: t(x.kaptName), addr: t(x.kaptAddr), hh: Number(x.kaptdaCnt) || 0, ho: Number(x.hoCnt) || 0, dong: t(x.kaptDongCnt), mgr: t(x.codeMgrNm), heat: t(x.codeHeatNm), sale: t(x.codeSaleNm), type: t(x.codeAptNm), used: t(x.kaptUsedate), top: t(x.ktownFlrNo || x.kaptTopFloor),
      elev: y.kaptdEcnt == null ? null : Number(y.kaptdEcnt) || 0, mgrCo: t(y.kaptCcompany), alarm: t(y.codeFalarm), struct: t(y.codeStr) }, msg: '' };
  }
  return { data: null, msg: L.items.length ? '지번이 같은 단지 없음 (공동주택관리정보시스템 미가입일 수 있음)' : '' };
}
// 건축물 생애이력 관리시스템 자체 API: 점검이력정보 (blcm.go.kr/api/LifSearch.do, target=chkHist, searchType=bldkey)
// 스크립트 속성 BLCM_KEY (인증키), BLCM_URL (인증키 발급 때 적은 서비스 URL, 기본 GitHub Pages 주소)
function blcmHist_(bldKey) {
  const key = String(P.getProperty('BLCM_KEY') || '').trim(); if (!key || !bldKey) return { rows: null, msg: '' };
  const su = String(P.getProperty('BLCM_URL') || 'https://inseon10342-alt.github.io').trim();
  let txt = '';
  try { txt = UrlFetchApp.fetch('https://blcm.go.kr/api/LifSearch.do?key=' + encodeURIComponent(key) + '&q=' + encodeURIComponent(bldKey) + '&target=chkHist&searchType=bldkey&url=' + encodeURIComponent(su) + '&output=json&result=50&pageno=1', { muteHttpExceptions: true }).getContentText(); }
  catch (e) { return { rows: null, msg: '연결 실패' }; }
  let j = null; try { j = JSON.parse(txt); } catch (e) {}
  if (!j) { const m = txt.match(/<codeNm>([^<]+)</); return { rows: null, msg: m ? m[1] : '응답 형식 오류' }; }
  const s = JSON.stringify(j), cm = s.match(/"code"\s*:\s*"?([^",}]+)"?/), nm = s.match(/"codeNm"\s*:\s*"([^"]*)"/);
  if (cm && String(cm[1]).trim() !== '0') return { rows: null, msg: (nm && nm[1]) || ('오류 ' + cm[1]) };
  let rows = [];
  (function find(o) { if (!o || typeof o !== 'object') return; if (Array.isArray(o)) { if (o.length && o[0] && typeof o[0] === 'object' && ('chkPrdDay' in o[0] || 'coNm' in o[0])) { rows = rows.concat(o); return; } o.forEach(find); return; } if ('chkPrdDay' in o && 'coNm' in o) { rows.push(o); return; } Object.keys(o).forEach(function (k) { find(o[k]); }); })(j);
  const t = function (v) { return String(v == null ? '' : v).trim(); };   // 점검자 개인 이름(mberNm)·사업자번호는 저장 안 함
  return { rows: rows.map(function (r) { return { co: t(r.coNm), period: t(r.chkPrdDay), next: t(r.chkenfmtPlanDay), opin: t(r.planSynthOpin), dong: t(r.dongNm), bld: t(r.bldNm) }; }), msg: '' };
}
// 생애이력 시스템 도면정보: 층별 도면목록 (DrawSearch.do, target=floor) — 기관 신청이 필요할 수 있음
function blcmDraw_(bldKey) {
  const key = String(P.getProperty('BLCM_KEY') || '').trim(); if (!key || !bldKey) return { rows: null, msg: '' };
  const su = String(P.getProperty('BLCM_URL') || 'https://inseon10342-alt.github.io').trim();
  let txt = '';
  try { txt = UrlFetchApp.fetch('https://blcm.go.kr/api/DrawSearch.do?key=' + encodeURIComponent(key) + '&q=' + encodeURIComponent(bldKey) + '&target=floor&searchType=bldkey&url=' + encodeURIComponent(su) + '&output=json&result=100&pageno=1', { muteHttpExceptions: true }).getContentText(); }
  catch (e) { return { rows: null, msg: '연결 실패' }; }
  let j = null; try { j = JSON.parse(txt); } catch (e) {}
  if (!j) { const m = txt.match(/<codeNm>([^<]+)</); return { rows: null, msg: m ? m[1] : '응답 형식 오류' }; }
  const sj = JSON.stringify(j), cm = sj.match(/"code"\s*:\s*"?([^",}]+)"?/), nm = sj.match(/"codeNm"\s*:\s*"([^"]*)"/);
  if (cm && String(cm[1]).trim() !== '0') return { rows: null, msg: (nm && nm[1]) || ('오류 ' + cm[1]) };
  let rows = [];
  (function find(o) { if (!o || typeof o !== 'object') return; if (Array.isArray(o)) { if (o.length && o[0] && typeof o[0] === 'object' && ('blprtKindName' in o[0] || 'fileId' in o[0])) { rows = rows.concat(o); return; } o.forEach(find); return; } if ('blprtKindName' in o) { rows.push(o); return; } Object.keys(o).forEach(function (k) { find(o[k]); }); })(j);
  const t = function (v) { return String(v == null ? '' : v).trim(); };
  return { rows: rows.map(function (r) { const img = t(r.image); return { kind: t(r.blprtKindName), flr: t(r.flrNoNm) || (t(r.flrGbCdName) + t(r.flrNo)), cnt: Number(r.blprtFileCnt) || 0, dong: t(r.dongNm), img: /key=/i.test(img) ? '' : img }; }), msg: '' };   // 키가 들어간 이미지 주소는 화면에 넘기지 않음
}
function testBlcm() {   // 실행 → 로그 전달 (키 값은 찍지 않음)
  const r = blcmHist_('10181100203100');
  Logger.log('생애이력 점검이력 → ' + (r.msg ? '실패: ' + r.msg : r.rows ? r.rows.length + '건: ' + JSON.stringify(r.rows) : '키 없음'));
  const d = blcmDraw_('10181100203100');
  Logger.log('생애이력 도면목록 → ' + (d.msg ? '실패: ' + d.msg : d.rows ? d.rows.length + '건: ' + JSON.stringify(d.rows.slice(0, 10)) : '키 없음'));
}
// 국가안전정보 통합공개: 건물명으로 시설 찾기 → 지번이 같은 시설만 → FMS(시설물안전법)·건축물 점검 이력
function safetyInfo_(q, plat, names) {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(); if (!key) return { data: null, msg: '' };
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key), B = 'https://apis.data.go.kr/1741000/FcltsSafetyInfoService2025/';
  const dong = (String(plat || '').trim().split(/\s+/).filter(function (w) { return /[동리가로]$/.test(w) && !/\d/.test(w); })[0]) || '';
  const jb = Number(q.bun) + (Number(q.ji) ? '-' + Number(q.ji) : ''), re = new RegExp((dong ? dong + '\\s+' : '') + jb.replace('-', '\\-') + '(\\s|번지|$|,)');
  const facs = [], seen = {}; let lastMsg = '';
  names.filter(function (n, i, a) { return n && a.indexOf(n) === i; }).forEach(function (nm) {
    const r = bldFetch_(B + 'getFcltsInfoSearch_4?serviceKey=' + k + '&resultType=json&pageNo=1&numOfRows=100&fclts_nm=' + encodeURIComponent(nm));
    if (r.msg) { lastMsg = r.msg; return; }
    r.items.forEach(function (x) { const cd = String(x.fcltyCd || ''); if (cd && !seen[cd] && re.test(String(x.lnmadr || ''))) { seen[cd] = 1; facs.push({ se: String(x.seCd || ''), nm: String(x.fcltyNm || ''), cd: cd }); } });
  });
  if (!facs.length) return { data: lastMsg ? null : { facs: [], chk: [] }, msg: lastMsg };
  const t = function (v) { return String(v == null ? '' : v).trim(); }, chk = [];
  facs.slice(0, 4).forEach(function (f) {
    const ops = /FMS/i.test(f.se) ? ['getFmsfcltySafetyInfoSearch_4'] : /건축물/.test(f.se) ? ['getBuildSafetyInfoSearch_4'] : [];
    ops.forEach(function (op) { const r = bldFetch_(B + op + '?serviceKey=' + k + '&resultType=json&pageNo=1&numOfRows=20&fclts_cd=' + encodeURIComponent(f.cd));
      (r.items || []).forEach(function (x) { chk.push({ fac: f.cd, se: f.se, start: t(x.chck_start_ymd), end: t(x.chck_end_ymd), type: t(x.chck_dtls_type), inst: t(x.chck_inst_nm), grade: t(x.chck_rslt_safe_grad), opin: t(x.chck_fllw_managt).slice(0, 600) }); }); });
  });
  chk.sort(function (a, b) { return a.start < b.start ? 1 : -1; });
  return { data: { facs: facs, chk: chk.slice(0, 10) }, msg: '' };
}
// 건물에너지(건축HUB BldEngyHubService): 사용년월 필수 → 최근 24개월 전기·가스를 한 번에 동시 요청 (fetchAll)
function energy_(q, plat) {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(); if (!key) return { data: null, msg: '' };
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key), now = new Date(), yms = [];
  for (let i = 1; i <= 24; i++) { const d = new Date(now.getFullYear(), now.getMonth() - i, 1); yms.push(String(d.getFullYear()) + ('0' + (d.getMonth() + 1)).slice(-2)); }
  const ops = ['getBeElctyUsgInfo', 'getBeGasUsgInfo'], urls = [];
  ops.forEach(function (op) { yms.forEach(function (ym) { urls.push('https://apis.data.go.kr/1613000/BldEngyHubService/' + op + '?serviceKey=' + k + '&sigunguCd=' + q.sigunguCd + '&bjdongCd=' + q.bjdongCd + '&platGbCd=' + plat + '&bun=' + q.bun + '&ji=' + q.ji + '&useYm=' + ym + '&_type=json&numOfRows=10&pageNo=1'); }); });
  let texts = [];
  try { texts = UrlFetchApp.fetchAll ? UrlFetchApp.fetchAll(urls.map(function (u) { return { url: u, muteHttpExceptions: true }; })).map(function (r) { return r.getContentText(); }) : urls.map(function (u) { return UrlFetchApp.fetch(u, { muteHttpExceptions: true }).getContentText(); }); }
  catch (e) { return { data: null, msg: '연결 실패' }; }
  const rows = {}; let err = '', got = 0;
  texts.forEach(function (t, i) {
    const op = i < yms.length ? 'elec' : 'gas', ym = yms[i % yms.length]; let j = null; try { j = JSON.parse(t); } catch (e) {}
    const oe = j && (j.OpenAPI_ServiceResponse || {}).cmmMsgHeader; if (oe) { err = oe.returnAuthMsg || oe.errMsg; return; }
    const it = (((j || {}).response || {}).body || {}).items; let a = it && it.item; if (!a) return; if (!Array.isArray(a)) a = [a];
    const sum = a.reduce(function (s2, x) { return s2 + (Number(x.useQty) || 0); }, 0); rows[ym] = rows[ym] || { ym: ym }; rows[ym][op] = sum; got++; });
  if (!got) return { data: err ? null : [], msg: err };
  return { data: Object.keys(rows).sort().map(function (ym) { return rows[ym]; }), msg: '' };
}
function bldInfoCore_(pk) {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim();
  if (!key) return { ok: false, msg: '서버에 공공데이터 인증키가 없습니다. Apps Script 스크립트 속성에 DATA_GO_KR_KEY 를 넣어 주세요.' };
  const d = String(pk || '').replace(/\D/g, '');
  if (d.length !== 19) return { ok: false, msg: '고유번호는 숫자 19자리입니다. 예: 1153011100-3-02770009' };
  const q = { sigunguCd: d.slice(0, 5), bjdongCd: d.slice(5, 10), bun: d.slice(11, 15), ji: d.slice(15, 19) };
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key);
  const bases = ['https://apis.data.go.kr/1613000/BldRgstHubService/'];   // 예전 BldRgstService_v2는 폐기됨 — 넣으면 건축HUB의 진짜 오류가 「폐기됨」 문구에 가려짐 (2026-12-17)
  const url = function (base, op, plat, rows) { return base + op + '?serviceKey=' + k + '&sigunguCd=' + q.sigunguCd + '&bjdongCd=' + q.bjdongCd + '&platGbCd=' + plat + '&bun=' + q.bun + '&ji=' + q.ji + '&_type=json&numOfRows=' + rows + '&pageNo=1'; };
  let lastMsg = '';
  for (const base of bases) {
    for (const plat of ['0', '1']) {
      const t = bldFetch_(url(base, 'getBrTitleInfo', plat, 50));
      if (t.msg) { lastMsg = t.msg; continue; }
      if (!t.items.length) continue;
      const items = t.items.map(function (x) { return {
        pk: String(x.mgmBldrgstPk || ''), kind: String(x.regstrKindCdNm || ''), main: String(x.mainAtchGbCdNm || ''),
        name: String(x.bldNm || '').trim(), dong: String(x.dongNm || '').trim(), plat: String(x.platPlc || '').trim(), road: String(x.newPlatPlc || '').trim(),
        use: String(x.mainPurpsCdNm || '').trim(), etc: String(x.etcPurps || '').trim(), area: Number(x.totArea) || 0,
        up: Number(x.grndFlrCnt) || 0, down: Number(x.ugrndFlrCnt) || 0, apr: String(x.useAprDay || '').trim(), strct: String(x.strctCdNm || '').trim(),
        height: Number(x.heit) || 0, elev: Number(x.rideUseElvtCnt) || 0, raw: x }; });
      const jj = bldFetch_(url(base, 'getBrJijiguInfo', plat, 50)), fl = bldFetch_(url(base, 'getBrFlrOulnInfo', plat, 300));   // 실패해도 표제부는 돌려줌
      // 정기점검 이력: 국토교통부_건축HUB_건축물유지점검정보 서비스 getMaintenanceHistory (활용가이드 1.0)
      const hs = bldFetch_('https://apis.data.go.kr/1613000/MtnChkHubService/getMaintenanceHistory?serviceKey=' + k + '&sigunguCd=' + q.sigunguCd + '&bjdongCd=' + q.bjdongCd + '&bun=' + q.bun + '&ji=' + q.ji + '&numOfRows=100&pageNo=1&_type=json');
      const hist = hs.msg ? null : (hs.items || []).map(function (h) { return { id: String(h.chkOprtnPk || ''), bpk: String(h.mgmBldrgstPk || ''), co: String(h.chkCoNm || '').trim(), start: String(h.chkStrtDay || '').trim(), submit: String(h.submitDe || '').trim(), bld: String(h.bldNm || '').trim(), dong: String(h.dongNm || '').trim() }; });
      // 대장 기본개요: 건물명(표제부 명칭이 지번뿐일 때)·도로명주소
      const bs = bldFetch_(url(base, 'getBrBasisOulnInfo', plat, 100)), pk0 = items[0] ? items[0].pk : '', cnt = {};
      let road = '';
      (bs.items || []).filter(function (r) { return !pk0 || String(r.mgmBldrgstPk) === pk0 || String(r.mgmUpBldrgstPk) === pk0; }).forEach(function (r) {
        const n = String(r.bldNm || '').trim(); if (n) cnt[n] = (cnt[n] || 0) + 1; if (!road) road = String(r.newPlatPlc || '').trim(); });
      const bname = Object.keys(cnt).sort(function (a, b) { return cnt[b] - cnt[a]; })[0] || '';
      // 오수정화시설(대장): 정화조 형식·용량 → 정화조청소 확인증 요청 여부 참고
      const wc = bldFetch_(url(base, 'getBrWclfInfo', plat, 50)), wcAll = wc.items || [], wcMine = wcAll.filter(function (r) { return !pk0 || String(r.mgmBldrgstPk) === pk0; });
      const wclf = wc.msg ? null : (wcMine.length ? wcMine : wcAll).map(function (r) { return { mode: String(r.modeCdNm || '').trim(), etc: String(r.etcMode || '').trim(), psper: Number(r.capaPsper) || 0, lube: Number(r.capaLube) || 0 }; }).filter(function (r) { return r.mode || r.etc || r.psper || r.lube; });
      // 건축인허가: 기본개요(신축·증축·용도변경 등) + 대수선 → 변동 이력
      const pmsUrl = function (op) { return 'https://apis.data.go.kr/1613000/ArchPmsHubService/' + op + '?serviceKey=' + k + '&sigunguCd=' + q.sigunguCd + '&bjdongCd=' + q.bjdongCd + '&platGbCd=' + plat + '&bun=' + q.bun + '&ji=' + q.ji + '&_type=json&numOfRows=100&pageNo=1'; };
      const pa = bldFetch_(pmsUrl('getApBasisOulnInfo')), pi = bldFetch_(pmsUrl('getApImprprInfo')), hd = bldFetch_(pmsUrl('getApHdcrMgmRgstInfo'));
      const hdcr = hd.msg ? null : (hd.items || []).map(function (r) { return Object.keys(r).map(function (k) { return String(r[k] == null ? '' : r[k]).trim(); }).filter(function (v) { return v && !/^[\d.\-]+$/.test(v); }).join(' '); });   // 공작물관리대장(옹벽 등): 글 항목만
      const day8 = function (r) { const ks = ['archPmsDay', 'pmsDay', 'imprprPmsDay', 'realStcnsDay', 'useAprDay']; for (let i = 0; i < ks.length; i++) { const v = String(r[ks[i]] || '').trim(); if (/^\d{8}$/.test(v)) return v; } return ''; };   // crtnDay(자료 등록일)는 변동일이 아니므로 쓰지 않음
      const pms = (pa.msg && pi.msg) ? null : [].concat((pa.items || []).map(function (r) { return { day: day8(r), kind: String(r.archGbCdNm || '').trim(), use: String(r.mainPurpsCdNm || '').trim(), name: String(r.bldNm || '').trim() }; }),
        (pi.items || []).map(function (r) { return { day: day8(r), kind: '대수선', use: String(r.mainPurpsCdNm || '').trim(), name: String(r.bldNm || '').trim() }; })).filter(function (r) { return r.kind; });   // 허가일 없는 건도 '허가일 없음'으로 남김
      const i0 = items[0] || {}, isApt = /공동주택|아파트|연립|다세대|기숙사/.test(i0.use + ' ' + i0.etc) || Number((i0.raw || {}).hhldCnt) > 0;
      const ap = isApt ? aptInfo_(q, bname || i0.name) : { data: null, msg: '' };   // 공동주택일 때만
      const bh = blcmHist_(i0.pk), bd = blcmDraw_(i0.pk);
      const sf = safetyInfo_(q, i0.plat, [bname, i0.name].filter(function (n) { return n && !/^\S*[동리가로]\s*\d+(-\d+)?$/.test(n); }));   // 국가안전정보 통합공개(FMS)   // 생애이력 점검이력(다음 점검기간·종합의견)
      const ev = elevList_(items[0] ? items[0].plat : '', bname || (items[0] ? items[0].name : ''));   // 승강기 목록(공단)
      let land = landInfo_(q, plat); if (!land.data && land.msg) land = landInfo_(q, plat);   // 실패하면 한 번 더   // 브이월드 토지특성(도로접면 등) · 키 없으면 null
      const lu = landUse_(pnuOf_(q, plat));   // 토지이용계획(도시계획도로 폭)
      // 부속지번 → 각 필지 도로접면 (최대 5필지)
      const aj = bldFetch_(url(base, 'getBrAtchJibunInfo', plat, 50)), atch = [], seenA = {}, atchPnus = [];
      (aj.items || []).forEach(function (a) {
        const b4 = String(a.atchBun || '').trim(), j4 = String(a.atchJi || '').trim(); if (!b4 || atch.length >= 5) return;
        const sg = String(a.atchSigunguCd || q.sigunguCd).trim(), bj = String(a.atchBjdongCd || q.bjdongCd).trim(), pg = String(a.atchPlatGbCd || '0').trim(), key = sg + bj + pg + b4 + j4; if (seenA[key]) return; seenA[key] = 1;
        const jb = (pg === '1' ? '산 ' : '') + Number(b4) + (Number(j4) ? '-' + Number(j4) : ''), li0 = land.data || land.msg ? landInfo_(q, plat, sg + bj + (pg === '1' ? '2' : '1') + b4 + j4) : { data: null, msg: '' }, li = li0.data || !li0.msg ? li0 : landInfo_(q, plat, sg + bj + (pg === '1' ? '2' : '1') + b4 + j4);   // 실패하면 한 번 더
        atchPnus.push(sg + bj + (pg === '1' ? '2' : '1') + b4 + j4);
        atch.push({ jibun: jb, road: li.data ? li.data.road : '', jimok: li.data ? li.data.jimok : '', area: li.data ? li.data.area : 0 }); });
      const en = isApt && Number((i0.raw || {}).hhldCnt) < 200 ? { data: null, msg: '' } : energy_(q, plat);   // 200세대 미만 공동주택은 제공 대상 아님
      const cr = cadRoads_([pnuOf_(q, plat)].concat(atchPnus));   // 지적도 기준 도로 면
      const la = cr.lotArea || {};   // 토지특성 면적이 빠진 필지는 지적도 계산 면적으로 (표시: 지적도 계산)
      atch.forEach(function (a, i) { if (!Number(a.area) && la[atchPnus[i]]) { a.area = la[atchPnus[i]]; a.areaSrc = 'cad'; } });
      if (land.data && !Number(land.data.area) && la[pnuOf_(q, plat)]) { land.data.area = la[pnuOf_(q, plat)]; land.data.areaSrc = 'cad'; }
      if (!land.data && la[pnuOf_(q, plat)]) land = { data: { area: la[pnuOf_(q, plat)], areaSrc: 'cad', road: '', jimok: '' }, msg: land.msg };
      return { ok: true, items: items, jijigu: jj.items || [], flr: fl.items || [], hist: hist, bname: bname, road: road, pms: pms, hdcr: hdcr, land: land.data, landUse: lu.data, atch: aj.msg ? null : atch, wclf: wclf, elev: ev.rows, apt: ap.data, blcm: bh.rows, draw: bd.rows, safety: sf.data, cad: cr.data, energy: en.data, 
        warn: [jj.msg ? '지역지구: ' + jj.msg : '', fl.msg ? '층별개요: ' + fl.msg : '', wc.msg ? '오수정화시설: ' + wc.msg : '', hs.msg ? '정기점검이력: ' + hs.msg : '', pa.msg ? '건축인허가: ' + pa.msg : '', land.msg ? '토지특성: ' + land.msg : '', lu.msg ? '토지이용계획: ' + lu.msg : '', ev.msg ? '승강기: ' + ev.msg : '', ap.msg ? '공동주택: ' + ap.msg : '', bh.msg ? '생애이력: ' + bh.msg : '', bd.msg ? '도면: ' + bd.msg : '', sf.msg ? '안전정보: ' + sf.msg : '', cr.msg || '', en.msg ? '건물에너지: ' + en.msg : ''].filter(String) };
    }
  }
  const hint = /LIMITED|EXCEEDS|한도/i.test(lastMsg) ? ' → 오늘 호출 한도를 넘었습니다. 내일 다시 하거나 공공데이터포털에서 운영계정(한도 늘리기)을 신청하세요.'
    : /NOT_REGISTERED|등록되지 않은|SERVICE_ACCESS_DENIED|ACCESS_DENIED/i.test(lastMsg) ? ' → 인증키 또는 건축HUB 활용신청 상태를 확인하세요.'
    : /연결실패|연결하지 못|HTTP 5|TIMEOUT|SERVICE ERROR|SERVICE_ERROR/i.test(lastMsg) ? ' → 건축HUB(국토부) 서버 쪽 일시 장애입니다. 한 번 더 시도했는데도 안 됐습니다. 10~30분 뒤 다시 누르세요.' : '';
  return { ok: false, msg: lastMsg ? '대장을 불러오지 못했습니다 (건축HUB): ' + lastMsg + hint : '해당 고유번호의 표제부를 찾지 못했습니다. 번호를 확인하세요.' };
}

// 공동주택(K-apt) API 확인용: 실행 → 로그 전달 (키 값은 찍지 않음)
// 국토교통부_공동주택 단지 목록제공 서비스 + 공동주택 기본 정보제공 서비스(V5) 활용신청 후 실행
function testApt() {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(), k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key);
  const raw = function (u) {   // 원문 응답 앞부분 (키 값은 찍지 않음)
    let t = ''; try { t = UrlFetchApp.fetch(u, { muteHttpExceptions: true }).getContentText(); } catch (e) { t = '연결 실패 ' + e; }
    return t.replace(/\s+/g, ' ').slice(0, 700);
  };
  const tries = [
    ['단지목록 법정동 V4', 'https://apis.data.go.kr/1613000/AptListService4/getLegaldongAptList4?serviceKey=' + k + '&bjdCode=1153011100&numOfRows=5&pageNo=1'],
    ['단지목록 시군구 V4', 'https://apis.data.go.kr/1613000/AptListService4/getSigunguAptList4?serviceKey=' + k + '&sigunguCode=11530&numOfRows=5&pageNo=1'],
    ['단지목록 전체 V4', 'https://apis.data.go.kr/1613000/AptListService4/getTotalAptList4?serviceKey=' + k + '&numOfRows=3&pageNo=1']];
  let code = '';
  tries.forEach(function (t) { const x = raw(t[1]); Logger.log(t[0] + ' → ' + x); if (!code) { const m = x.match(/"kaptCode"\s*:\s*"([^"]+)"|<kaptCode>([^<]+)</); if (m) code = m[1] || m[2]; } });
  if (!code) { Logger.log('단지코드를 못 찾음'); return; }
  ['getAphusBassInfoV6', 'getAphusDtlInfoV6'].forEach(function (op) { Logger.log(op + ' (' + code + ') → ' + raw('https://apis.data.go.kr/1613000/AptBasisInfoServiceV6/' + op + '?serviceKey=' + k + '&kaptCode=' + code)); });
}

// 행정안전부 안전정보 통합공개 (1741000/FcltsSafetyInfoService2025) 확인용: 실행 → 로그 전달 (키 값은 찍지 않음)
function testSafety() {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(), k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key), B = 'https://apis.data.go.kr/1741000/FcltsSafetyInfoService2025/';
  const raw = function (u) { let t = ''; try { t = UrlFetchApp.fetch(u, { muteHttpExceptions: true }).getContentText(); } catch (e) { t = '연결 실패 ' + e; } return t.replace(/\s+/g, ' '); };
  // 유형(seCd) 분포 확인 → 건축물·FMS·시설물 유형만 골라 점검 응답 확인
  const types = {}, picks = [];
  ['빌딩', '타워', '아파트', '센터', '청사'].forEach(function (nm) {
    const x = raw(B + 'getFcltsInfoSearch_4?serviceKey=' + k + '&resultType=json&pageNo=1&numOfRows=100&fclts_nm=' + encodeURIComponent(nm));
    (x.match(/\{[^{}]*"fcltyCd"[^{}]*\}/g) || []).forEach(function (o) { const se = (o.match(/"seCd":"([^"]*)"/) || [])[1] || '', cd = (o.match(/"fcltyCd":"([^"]*)"/) || [])[1], fn = (o.match(/"fcltyNm":"([^"]*)"/) || [])[1];
      types[se] = (types[se] || 0) + 1; if (cd && /건축|FMS|시설물|공동주택|아파트/.test(se) && picks.length < 4 && !picks.some(function (p) { return p[0] === se; })) picks.push([se, cd, fn]); });
  });
  Logger.log('시설 유형 분포: ' + JSON.stringify(types));
  if (!picks.length) { Logger.log('건축물·FMS 유형 시설을 못 찾음'); return; }
  picks.forEach(function (pc) { ['getBuildSafetyInfoSearch_4', 'getFmsfcltySafetyInfoSearch_4'].forEach(function (op) { Logger.log(pc[0] + ' ' + pc[2] + ' (' + pc[1] + ') · ' + op + ' → ' + raw(B + op + '?serviceKey=' + k + '&resultType=json&pageNo=1&numOfRows=5&fclts_cd=' + encodeURIComponent(pc[1])).slice(0, 700)); }); });
}

// ---- 항공사진 (브이월드 항공영상 WMTS) : 대지 경계 + 주변 타일 → 화면 표시용 (저장 안 함) ----
function aerial(token, pk, jibuns) {
  const a = auth_(token); if (!a.ok) return a;
  return aerialCore_(pk, jibuns);
}
function aerialCore_(pk, jibuns) {
  const key = String(P.getProperty('VWORLD_KEY') || '').trim(); if (!key) return { ok: false, msg: '서버에 브이월드 키(VWORLD_KEY)가 없습니다.' };
  const dom = String(P.getProperty('VWORLD_DOMAIN') || 'https://inseon10342-alt.github.io').trim();
  const d = String(pk || '').replace(/\D/g, ''); if (d.length !== 19) return { ok: false, msg: '고유번호는 숫자 19자리입니다.' };
  const pre = d.slice(0, 10), lots = [d.slice(11, 15) + d.slice(15, 19)];
  (jibuns || []).forEach(function (j) { const m = String(j).match(/(\d+)(?:-(\d+))?/); if (m) lots.push(('0000' + m[1]).slice(-4) + ('0000' + (m[2] || '0')).slice(-4)); });
  const rings = []; let err = '';
  lots.filter(function (v, i, A) { return A.indexOf(v) === i; }).slice(0, 8).forEach(function (bj, i) {
    ['1', '2'].some(function (sp) { const r = vwData_('LP_PA_CBND_BUBUN', '&attrFilter=' + encodeURIComponent('pnu:=:' + pre + sp + bj), 'EPSG:4326');
      if (r.err) { err = r.err; return true; } const f = r.feats[0]; if (!f) return false;
      polysOf_(f.geometry).forEach(function (poly) { rings.push({ main: i === 0, pts: poly[0] }); }); return true; }); });
  if (!rings.length) return { ok: false, msg: '지적도에서 대지 경계를 찾지 못했습니다.' + (err ? ' (' + err.slice(0, 120) + ')' : '') };
  const px = function (lon, lat, z) { const n = 256 * Math.pow(2, z), s = Math.sin(lat * Math.PI / 180); return [(lon + 180) / 360 * n, (0.5 - Math.log((1 + s) / (1 - s)) / (4 * Math.PI)) * n]; };
  let z = 19, bb, x0, y0, x1, y1;
  for (; z >= 16; z--) {
    bb = [Infinity, Infinity, -Infinity, -Infinity];
    rings.forEach(function (r) { r.pts.forEach(function (c) { const q = px(c[0], c[1], z); bb = [Math.min(bb[0], q[0]), Math.min(bb[1], q[1]), Math.max(bb[2], q[0]), Math.max(bb[3], q[1])]; }); });
    const m = 70; x0 = Math.floor((bb[0] - m) / 256); y0 = Math.floor((bb[1] - m) / 256); x1 = Math.floor((bb[2] + m) / 256); y1 = Math.floor((bb[3] + m) / 256);
    if (x1 - x0 < 4 && y1 - y0 < 4) break;
  }
  if (y1 === y0) { if (((bb[1] + bb[3]) / 2) % 256 < 128) y0--; else y1++; }   /* 최소 2×2 (위아래·좌우 여유) */
  if (x1 === x0) { if (((bb[0] + bb[2]) / 2) % 256 < 128) x0--; else x1++; }
  const req = []; for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) req.push({ url: 'https://api.vworld.kr/req/wmts/1.0.0/' + encodeURIComponent(key) + '/Satellite/' + z + '/' + y + '/' + x + '.jpeg', headers: { Referer: dom + '/' }, muteHttpExceptions: true });
  let res; try { res = UrlFetchApp.fetchAll(req); } catch (e) { return { ok: false, msg: '항공영상 연결 실패' }; }
  let bad = '';
  const tiles = res.map(function (r) { const c = r.getResponseCode(), b = r.getBlob(), t = String(b.getContentType() || '');
    if (c === 200 && /^image\//.test(t)) return 'data:' + t + ';base64,' + Utilities.base64Encode(b.getBytes());
    if (!bad) bad = c + ' ' + String(r.getContentText() || '').replace(/\s+/g, ' ').slice(0, 120); return null; });
  if (!tiles.some(Boolean)) return { ok: false, msg: '항공영상을 받지 못했습니다. (' + bad + ')' };
  const ox = x0 * 256, oy = y0 * 256, cx = (bb[0] + bb[2]) / 2, cy = (bb[1] + bb[3]) / 2, n = 256 * Math.pow(2, z);
  const lng = cx / n * 360 - 180, lat = Math.atan(Math.sinh(Math.PI * (1 - 2 * cy / n))) * 180 / Math.PI;
  return { ok: true, z: z, cols: x1 - x0 + 1, rows: y1 - y0 + 1, tiles: tiles, lat: Math.round(lat * 1e6) / 1e6, lng: Math.round(lng * 1e6) / 1e6,
    rings: rings.map(function (r) { return { main: r.main, pts: r.pts.map(function (c) { const q = px(c[0], c[1], z); return [Math.round((q[0] - ox) * 10) / 10, Math.round((q[1] - oy) * 10) / 10]; }) }; }), missing: tiles.filter(function (t) { return !t; }).length };
}
// 편집기에서 실행: 항공사진 확인 (센타프라자) → 로그 전달
function testAerial() {
  const r = aerialCore_('1153011100-3-02770009', ['277-10', '277-11']);
  Logger.log(r.ok ? '항공사진 OK · 줌 ' + r.z + ' · 타일 ' + r.cols + '×' + r.rows + ' (실패 ' + r.missing + ') · 경계 ' + r.rings.length + '개 · 좌표 ' + r.lat + ',' + r.lng : JSON.stringify(r));
}
// 연속지적도(브이월드 2D 데이터 LP_PA_CBND_BUBUN) 확인용: 대지와 맞닿은 도로 필지 + 접한 길이(지적도 기준)
function vwData_(layer, extra, crs) {
  const key = String(P.getProperty('VWORLD_KEY') || '').trim(), dom = String(P.getProperty('VWORLD_DOMAIN') || 'https://inseon10342-alt.github.io').trim();
  let txt = ''; try { txt = UrlFetchApp.fetch('https://api.vworld.kr/req/data?service=data&request=GetFeature&version=2.0&format=json&geometry=true&attribute=true&crs=' + (crs || 'EPSG:5186') + '&size=100&page=1&data=' + layer + '&key=' + encodeURIComponent(key) + '&domain=' + encodeURIComponent(dom) + extra, { muteHttpExceptions: true }).getContentText(); } catch (e) { return { err: '연결 실패' }; }
  let j = null; try { j = JSON.parse(txt); } catch (e) { return { err: txt.replace(/\s+/g, ' ').slice(0, 200) }; }
  const r = j.response || {}; if (r.status && r.status !== 'OK') return { err: r.status + ' ' + JSON.stringify(r.error || r).slice(0, 200), raw: txt.slice(0, 300) };
  return { feats: (((r.result || {}).featureCollection || {}).features) || [], raw: txt.slice(0, 300) };
}
function polysOf_(g) { if (!g) return []; return g.type === 'Polygon' ? [g.coordinates] : g.type === 'MultiPolygon' ? g.coordinates : []; }
function segDist_(p, a, b) { const dx = b[0] - a[0], dy = b[1] - a[1], L = dx * dx + dy * dy; let t = L ? ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L : 0; t = Math.max(0, Math.min(1, t)); const x = a[0] + t * dx - p[0], y = a[1] + t * dy - p[1]; return Math.sqrt(x * x + y * y); }
function sharedLen_(siteRings, roadRings, tol) {   // 대지 경계선 중 도로 필지 경계에서 tol(m) 안에 있는 부분의 길이
  let len = 0; const step = 0.25;
  siteRings.forEach(function (ring) { for (let i = 0; i < ring.length - 1; i++) { const a = ring[i], b = ring[i + 1], d = Math.hypot(b[0] - a[0], b[1] - a[1]), n = Math.max(1, Math.round(d / step));
    for (let s = 0; s < n; s++) { const t = (s + 0.5) / n, p = [a[0] + t * (b[0] - a[0]), a[1] + t * (b[1] - a[1])];
      if (roadRings.some(function (rr) { for (let k = 0; k < rr.length - 1; k++) if (segDist_(p, rr[k], rr[k + 1]) < tol) return true; return false; })) len += d / n; } } });
  return len;
}
function inRings_(p, rings) {   // 짝홀 규칙 (구멍 포함)
  let c = false; rings.forEach(function (r) { for (let i = 0, j = r.length - 1; i < r.length; j = i++) { const a = r[i], b = r[j]; if ((a[1] > p[1]) !== (b[1] > p[1]) && p[0] < (b[0] - a[0]) * (p[1] - a[1]) / (b[1] - a[1]) + a[0]) c = !c; } }); return c;
}
// 지적도 기준 도로 면: 대지 경계 중 도로 필지와 맞닿은 부분을 방향별로 묶어 면마다 길이·폭(대지 경계에서 직각으로 도로 필지 건너편까지)
function cadRoads_(pnus) {
  const key = String(P.getProperty('VWORLD_KEY') || '').trim(); if (!key) return { data: null, msg: '' };
  const site = [], sitePolys = []; let bb = [1e12, 1e12, -1e12, -1e12], err = '';
  const lotArea = {};
  pnus.forEach(function (pn) { const r = vwData_('LP_PA_CBND_BUBUN', '&attrFilter=' + encodeURIComponent('pnu:=:' + pn)); if (r.err) { err = r.err; return; }
    const f = r.feats[0]; if (!f) return;
    lotArea[pn] = Math.round(polysOf_(f.geometry).reduce(function (t, poly) { return t + poly.reduce(function (u, ring, ri) { let a2 = 0; for (let i = 0; i < ring.length - 1; i++) a2 += ring[i][0] * ring[i + 1][1] - ring[i + 1][0] * ring[i][1]; return u + (ri ? -1 : 1) * Math.abs(a2) / 2; }, 0); }, 0) * 10) / 10;   // 지적도 경계로 계산한 면적
    polysOf_(f.geometry).forEach(function (poly) { sitePolys.push(poly); poly.forEach(function (ring) { site.push(ring); ring.forEach(function (c) { bb = [Math.min(bb[0], c[0]), Math.min(bb[1], c[1]), Math.max(bb[2], c[0]), Math.max(bb[3], c[1])]; }); }); }); });
  if (!site.length) return { data: null, msg: err ? '지적도: ' + err : '', lotArea: lotArea };
  const nb = vwData_('LP_PA_CBND_BUBUN', '&geomFilter=' + encodeURIComponent('BOX(' + (bb[0] - 60) + ',' + (bb[1] - 60) + ',' + (bb[2] + 60) + ',' + (bb[3] + 60) + ')'));
  if (nb.err) return { data: null, msg: '지적도: ' + nb.err };
  const inSite = function (p) { return sitePolys.some(function (poly) { return inRings_(p, poly); }); };
  const faces = [];
  nb.feats.filter(function (f) { return /도$/.test(String(f.properties.jibun || '').trim()) && pnus.indexOf(String(f.properties.pnu)) < 0; }).forEach(function (f) {
    const rr = [], polys = polysOf_(f.geometry); polys.forEach(function (poly) { poly.forEach(function (r) { rr.push(r); }); });
    const inRoad = function (p) { return polys.some(function (poly) { return inRings_(p, poly); }); };
    const samples = [];
    site.forEach(function (ring) { for (let i = 0; i < ring.length - 1; i++) { const a = ring[i], b = ring[i + 1], d = Math.hypot(b[0] - a[0], b[1] - a[1]); if (d < 0.05) continue;
      const ux = (b[0] - a[0]) / d, uy = (b[1] - a[1]) / d, n = Math.max(1, Math.round(d / 0.5)), ang = (Math.atan2(uy, ux) * 180 / Math.PI + 180) % 180;
      for (let s = 0; s < n; s++) { const t = (s + 0.5) / n, p = [a[0] + t * (b[0] - a[0]), a[1] + t * (b[1] - a[1])];
        // 바깥쪽 법선 (대지 밖이면서 도로 필지 안인 쪽)
        let nx = -uy, ny = ux; if (inSite([p[0] + nx * 0.3, p[1] + ny * 0.3])) { nx = -nx; ny = -ny; }
        if (!inRoad([p[0] + nx * 0.3, p[1] + ny * 0.3])) continue;   // 이 점 바깥이 이 도로 필지가 아니면 제외 (모서리 오차 제거)
        let w = 0.3; while (w < 80 && inRoad([p[0] + nx * (w + 0.25), p[1] + ny * (w + 0.25)])) w += 0.25;
        samples.push({ len: d / n, ang: ang, w: w }); } } });
    // 방향별로 묶기 (30° 이내 같은 면)
    const groups = [];
    samples.forEach(function (sm) { let g = groups.filter(function (g) { const df = Math.abs(g.ang - sm.ang); return Math.min(df, 180 - df) < 30; })[0]; if (!g) { g = { ang: sm.ang, len: 0, ws: [] }; groups.push(g); } g.len += sm.len; g.ws.push(sm.w); });
    groups.filter(function (g) { return g.len >= 2; }).forEach(function (g) { g.ws.sort(function (x, y) { return x - y; }); faces.push({ road: String(f.properties.jibun || '').replace(/\s+/g, ' ').trim(), len: Math.round(g.len * 10) / 10, width: Math.round(g.ws[Math.floor(g.ws.length / 2)] * 10) / 10 }); });
  });
  faces.sort(function (a, b) { return b.width - a.width || b.len - a.len; });
  return { data: faces, msg: '', lotArea: lotArea };
}
function testCad() {
  const pnus = ['1153011100102770009', '1153011100102770010', '1153011100102770011'];   // 본번 + 부속지번
  const site = []; let bb = [1e12, 1e12, -1e12, -1e12];
  pnus.forEach(function (pn) { const r = vwData_('LP_PA_CBND_BUBUN', '&attrFilter=' + encodeURIComponent('pnu:=:' + pn));
    if (r.err) { Logger.log(pn + ' → 실패: ' + r.err); return; }
    const f = r.feats[0]; if (!f) { Logger.log(pn + ' → 0건 · ' + r.raw); return; }
    Logger.log(pn + ' → 속성 ' + JSON.stringify(f.properties) + ' · 도형 ' + (f.geometry || {}).type);
    polysOf_(f.geometry).forEach(function (poly) { poly.forEach(function (ring) { site.push(ring); ring.forEach(function (c) { bb = [Math.min(bb[0], c[0]), Math.min(bb[1], c[1]), Math.max(bb[2], c[0]), Math.max(bb[3], c[1])]; }); }); }); });
  if (!site.length) return;
  const box = 'BOX(' + (bb[0] - 40) + ',' + (bb[1] - 40) + ',' + (bb[2] + 40) + ',' + (bb[3] + 40) + ')';
  const nb = vwData_('LP_PA_CBND_BUBUN', '&geomFilter=' + encodeURIComponent(box));
  if (nb.err) { Logger.log('주변 필지 → 실패: ' + nb.err); return; }
  Logger.log('주변 필지 ' + nb.feats.length + '건 · 지번 예: ' + nb.feats.slice(0, 15).map(function (f) { return f.properties.jibun; }).join(', '));
  nb.feats.filter(function (f) { return /도$/.test(String(f.properties.jibun || '')) && pnus.indexOf(String(f.properties.pnu)) < 0; }).forEach(function (f) {
    const rings = []; polysOf_(f.geometry).forEach(function (poly) { poly.forEach(function (r) { rings.push(r); }); });
    const L = sharedLen_(site, rings, 0.5); if (L > 0.5) Logger.log('도로 필지 ' + f.properties.jibun + ' · 대지와 접한 길이 ≈ ' + L.toFixed(1) + 'm');
  });
  Logger.log('면별 결과: ' + JSON.stringify(cadRoads_(pnus)));
  const rd = vwData_('LT_L_SPRD', '&geomFilter=' + encodeURIComponent(box));   // 도로명주소 도로구간(도로폭 항목 확인용)
  Logger.log('도로구간 → ' + (rd.err ? '실패: ' + rd.err : rd.feats.length + '건 · 속성 예: ' + JSON.stringify(rd.feats.slice(0, 3).map(function (f) { return f.properties; }))));
}

// 건물에너지(건축HUB) · 급경사지(안전정보 통합공개) 확인용: 실행 → 로그 전달 (키 값은 찍지 않음)
function testMore() {
  const key = String(P.getProperty('DATA_GO_KR_KEY') || '').trim(), k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key);
  const raw = function (u) { let t = ''; try { t = UrlFetchApp.fetch(u, { muteHttpExceptions: true }).getContentText(); } catch (e) { t = '연결 실패 ' + e; } return t.replace(/\s+/g, ' ').slice(0, 700); };
  const q = 'sigunguCd=11530&bjdongCd=11100&bun=0277&ji=0009&platGbCd=0&_type=json&numOfRows=30&pageNo=1';
  ['getBeElctyUsgInfo', 'getBeGasUsgInfo'].forEach(function (op) {
    const B = 'https://apis.data.go.kr/1613000/BldEngyHubService/' + op + '?serviceKey=' + k + '&' + q;
    Logger.log(op + ' (2025-11) → ' + raw(B + '&useYm=202511'));
    Logger.log(op + ' (사용년월 없이) → ' + raw(B));
  });
}
