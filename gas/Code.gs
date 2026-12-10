/**
 * 정왕고 체험학습 작성기 — 담임 검토 서버 (구글 시트 + Apps Script)
 *
 * 설치(1회)
 *  1) 새 구글 시트 → 확장 프로그램 → Apps Script → 이 코드를 붙여넣고 저장
 *  2) 위쪽 함수 선택에서 setup 선택 → 실행 → 권한 허용
 *     ('신청' 탭, '설정' 탭, 드라이브 PDF 폴더가 만들어집니다)
 *  3) 배포 → 새 배포 → 유형: 웹 앱
 *       - 다음 사용자 인증 정보로 실행: 나
 *       - 액세스 권한이 있는 사용자: 모든 사용자
 *     → 배포 → 나온 웹 앱 URL(…/exec)을 앱 config.js에 넣습니다
 *  4) '설정' 탭에 반별 담임 비밀번호를 적습니다
 *  5) (선택) 담임 기록함 연동: 시트 메뉴 [체험학습] → [기록함 연동 설정]에서 기록함 주소와 연동 키 입력
 *
 * 코드를 고친 뒤에는 배포 → 배포 관리 → 수정(연필) → 버전: 새 버전 → 배포 (URL은 그대로 유지)
 */
const SHEET = '신청', CONF = '설정', FOLDER_NAME = '체험학습_검토_PDF';
const HEAD = ['ID', '구분', '학년', '반', '번호', '이름', '기간', '목적지', '상태', '보완사항', '요청시각', '검토시각', '검토자', '요청횟수', 'PIN', 'PDF파일ID', '데이터', '기록함', '자산ID', '수정내역'];
const C = {}; HEAD.forEach((h, i) => C[h] = i);
const DOCNAME = { app: '신청서', rep: '결과보고서' };

function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD); sh.setFrozenRows(1);
    sh.hideColumns(C['PIN'] + 1, 3); // PIN·PDF파일ID·데이터 숨김
  }
  const cf = ss.getSheetByName(CONF) || ss.insertSheet(CONF);
  if (cf.getLastRow() === 0) {
    cf.appendRow(['학년', '반', '담임 비밀번호', '비고']);
    for (let i = 1; i <= 12; i++) cf.appendRow([3, i, '', '3학년 ' + i + '반 담임 비밀번호']);
    cf.setFrozenRows(1);
  }
  folder_();
}

function folder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const f = DriveApp.createFolder(FOLDER_NAME);
  p.setProperty('FOLDER', f.getId());
  return f;
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function now_() { return "'" + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); } // 앞의 ' 는 시트가 날짜로 바꾸지 않게 하는 표시
function salt_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SALT');
  if (!s) { s = Utilities.getUuid(); p.setProperty('SALT', s); }
  return s;
}
function hash_(pin) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt_() + '|' + String(pin)));
}
function str_(v, n) { return String(v == null ? '' : v).trim().slice(0, n || 200); }

function doGet() { return out_({ ok: true, app: 'jw-field-trip' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, msg: '잘못된 요청입니다.' }); }
  const f = { submit: submit_, draft: draft_, status: status_, mine: mine_, mypdf: mypdf_, tlist: tlist_, tget: tget_, treview: treview_, tedit: tedit_, tdelete: tdelete_, tresetpin: tresetpin_, tmail: tmail_ }[b.action];
  if (!f) return out_({ ok: false, msg: '알 수 없는 요청입니다.' });
  // 읽기(로그인·목록·PDF 보기)는 잠그지 않고 동시에 처리, 쓰기만 한 줄로 세워 처리 — 많은 학생이 한꺼번에 써도 덜 막힘
  const WRITE = { submit: 1, draft: 1, treview: 1, tedit: 1, tdelete: 1, tresetpin: 1, tmail: 1 };
  const lock = WRITE[b.action] ? LockService.getScriptLock() : null;
  try {
    if (lock && !lock.tryLock(28000)) return out_({ ok: false, msg: '지금 요청이 몰려 있어요. 10초 뒤에 다시 눌러 주세요.' });
    return out_(f(b));
  } catch (err) {
    return out_({ ok: false, msg: String(err && err.message || err) });
  } finally { if (lock) { try { lock.releaseLock(); } catch (e) { } } }
}

function rows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  const v = sh.getDataRange().getValues();
  return { sh: sh, v: v };
}
function student_(b) {
  const n = x => { const t = str_(x, 3); return /^\d+$/.test(t) ? String(parseInt(t, 10)) : t; };
  const s = { grade: n(b.grade), cls: n(b.cls), num: n(b.num), name: str_(b.name, 20).replace(/\s+/g, ''), pin: str_(b.pin, 20) };
  if (!/^\d{1,2}$/.test(s.grade) || !/^\d{1,2}$/.test(s.cls) || !/^\d{1,3}$/.test(s.num) || !s.name) throw new Error('학년·반·번호·이름을 확인하세요.');
  if (!/^\d{4}$/.test(s.pin)) throw new Error('비밀번호는 숫자 4자리입니다.');
  return s;
}
function same_(r, s) { return String(r[C['학년']]) === s.grade && String(r[C['반']]) === s.cls && String(r[C['번호']]) === s.num && String(r[C['이름']]) === s.name; }

/* 학생: 검토 요청(같은 학생·같은 서류·같은 시작일이면 덮어쓰기) */
const DRAFT = '작성 중';
const RESET = 'RESET';
function claim_(v, i, h, phone) { // 담임이 초기화한 행: 이번에 입력한 비밀번호·휴대폰으로 새로 정함
  const sh = rows_().sh; v[i][C['PIN']] = h; sh.getRange(i + 1, C['PIN'] + 1).setValue(h);
  if (phone) { let d = {}; try { d = JSON.parse(String(v[i][C['데이터']] || '{}').replace(/^'/, '')); } catch (e) { }
    if (d && typeof d === 'object') { d.phone = String(phone); const j = JSON.stringify(d); v[i][C['데이터']] = j; sh.getRange(i + 1, C['데이터'] + 1).setValue("'" + j); } }
}
function guard_(v, s, b) { // 같은 학생의 기존 행이 있으면 비밀번호·휴대폰이 같아야 함
  const h = hash_(s.pin);
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][C['학년']]) === s.grade && String(v[i][C['반']]) === s.cls && String(v[i][C['번호']]) === s.num) {
      if (!same_(v[i], s)) throw new Error('같은 학번으로 다른 이름의 신청이 있습니다. 담임 선생님께 문의하세요.');
      if (v[i][C['PIN']] === RESET) claim_(v, i, h, b.phone);
      if (v[i][C['PIN']] !== h || (b.phone && !phoneOk_(v[i], b.phone))) throw new Error('처음 정한 비밀번호 또는 휴대폰 번호와 다릅니다.');
    }
  }
  return h;
}
function dropDraft_(sh, s, prevId, keepId) { // 기간을 바꿔 저장하면 예전 '작성 중' 행은 지움
  prevId = str_(prevId, 80);
  if (!prevId || prevId === keepId) return;
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][C['ID']] === prevId && same_(v[i], s) && v[i][C['상태']] === DRAFT) { sh.deleteRow(i + 1); return; }
}
/* 학생: 보관함에 작성 중으로 저장(담임 목록에는 안 보임) */
function draft_(b) {
  const s = student_(b);
  const doc = b.doc === 'rep' ? 'rep' : 'app';
  if (doc === 'rep') { // 결과보고서 분량: 일차마다 서식 4줄 칸 90% 이상이어야 검토 요청 가능(옛 화면에서 보내는 것도 막음)
    const pc = (b.data || {})._pct;
    if (!Array.isArray(pc) || !pc.length) throw new Error('앱이 예전 화면이에요. 새로고침한 뒤 다시 검토 요청하세요.');
    const bad = pc.map((v, i) => [i + 1, Number(v) || 0]).filter(x => x[1] < 90);
    if (bad.length) throw new Error('분량이 부족한 일차가 있어요: ' + bad.map(x => x[0] + '일차 ' + x[1] + '%').join(', ') + '. 일차마다 서식 4줄 칸을 90% 이상 채워야 검토 요청할 수 있어요.');
  }
  const start = str_(b.start, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start)) throw new Error('체험학습 날짜를 먼저 정하세요.');
  const id = [doc, s.grade, s.cls, s.num, start].join('-');
  const t = rows_(), sh = t.sh, v = t.v, h = guard_(v, s, b);
  let ri = -1;
  for (let i = 1; i < v.length; i++) if (v[i][C['ID']] === id) { ri = i; break; }
  if (ri > 0 && v[ri][C['상태']] !== DRAFT) return { ok: true, id: id, kept: true, status: String(v[ri][C['상태']]) };
  const row = ["'" + id, DOCNAME[doc], s.grade, s.cls, s.num, "'" + s.name, "'" + str_(b.period, 60), "'" + str_(b.dest, 100),
    DRAFT, '', now_(), '', '', 0, "'" + h, '', "'" + str_(JSON.stringify(b.data || {}), 40000)];
  if (ri > 0) sh.getRange(ri + 1, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  dropDraft_(sh, s, b.prevId, id);
  return { ok: true, id: id, status: DRAFT };
}

function submit_(b) {
  const s = student_(b);
  const doc = b.doc === 'rep' ? 'rep' : 'app';
  if (doc === 'rep') { // 결과보고서 분량: 일차마다 서식 4줄 칸 90% 이상이어야 검토 요청 가능(옛 화면에서 보내는 것도 막음)
    const pc = (b.data || {})._pct;
    if (!Array.isArray(pc) || !pc.length) throw new Error('앱이 예전 화면이에요. 새로고침한 뒤 다시 검토 요청하세요.');
    const bad = pc.map((v, i) => [i + 1, Number(v) || 0]).filter(x => x[1] < 90);
    if (bad.length) throw new Error('분량이 부족한 일차가 있어요: ' + bad.map(x => x[0] + '일차 ' + x[1] + '%').join(', ') + '. 일차마다 서식 4줄 칸을 90% 이상 채워야 검토 요청할 수 있어요.');
  }
  const start = str_(b.start, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start)) throw new Error('체험학습 날짜를 확인하세요.');
  if (!b.pdf || String(b.pdf).length > 30e6) throw new Error('PDF가 없거나 너무 큽니다.');
  const id = [doc, s.grade, s.cls, s.num, start].join('-');
  const t = rows_(); const sh = t.sh, v = t.v;
  let ri = -1;
  for (let i = 1; i < v.length; i++) if (v[i][C['ID']] === id) { ri = i; break; }
  const h = guard_(v, s, b);
  const fname = DOCNAME[doc] + '_' + s.grade + '-' + s.cls + '-' + s.num + '_' + s.name + '_' + start + '.pdf';
  const blob = Utilities.newBlob(Utilities.base64Decode(String(b.pdf)), 'application/pdf', fname);
  const file = folder_().createFile(blob);
  if (ri > 0 && v[ri][C['PDF파일ID']]) { try { DriveApp.getFileById(v[ri][C['PDF파일ID']]).setTrashed(true); } catch (e) { } }
  const sent = ri > 0 && v[ri][C['상태']] !== DRAFT;
  const cnt = sent ? (Number(v[ri][C['요청횟수']]) || 1) + 1 : 1;
  const row = ["'" + id, DOCNAME[doc], s.grade, s.cls, s.num, "'" + s.name, "'" + str_(b.period, 60), "'" + str_(b.dest, 100),
    cnt > 1 ? '재검토 대기' : '검토 대기', ri > 0 && v[ri][C['보완사항']] ? "'" + v[ri][C['보완사항']] : '', now_(), ri > 0 && v[ri][C['검토시각']] ? "'" + txt_(v[ri][C['검토시각']]) : '', ri > 0 && v[ri][C['검토자']] ? "'" + v[ri][C['검토자']] : '',
    cnt, "'" + h, "'" + file.getId(), "'" + str_(JSON.stringify(b.data || {}), 40000)];
  if (ri > 0) sh.getRange(ri + 1, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  saveAssets_(sh, ri > 0 ? ri + 1 : sh.getLastRow(), ri > 0 ? v[ri][C['자산ID']] : '', b.assets, id);
  dropDraft_(sh, s, b.prevId, id);
  notify_(s, doc, String(row[C['상태']]), str_(b.period, 60), str_(b.origin, 120));
  return { ok: true, id: id, status: String(row[C['상태']]) };
}

/* 학생: 내 요청 현황 */
function digits_(x) { return String(x == null ? '' : x).replace(/\D/g, ''); }
function phoneOk_(r, phone) { // 신청서에 적은 학생 휴대폰과 일치해야 함(적지 않은 경우는 통과)
  let d = {}; try { d = JSON.parse(r[C['데이터']] || '{}'); } catch (e) { }
  const saved = digits_(d.phone);
  return !saved || saved === digits_(phone);
}
function myRows_(b) {
  const s = student_(b);
  if (!/^01\d{8,9}$/.test(digits_(b.phone))) throw new Error('휴대폰 번호를 확인하세요.');
  const v = rows_().v, h = hash_(s.pin), out = [];
  let wrong = false;
  for (let i = 1; i < v.length; i++) {
    if (!same_(v[i], s)) continue;
    if (v[i][C['PIN']] === RESET) claim_(v, i, h, b.phone);
    if (v[i][C['PIN']] !== h || !phoneOk_(v[i], b.phone)) { wrong = true; continue; }
    out.push(v[i]);
  }
  if (!out.length && wrong) throw new Error('비밀번호 또는 휴대폰 번호가 다릅니다.');
  return out;
}
function mine_(b) { // 학생: 보낸 신청 내용을 작성칸으로 다시 불러오기
  const r = myRows_(b).filter(x => x[C['ID']] === str_(b.id, 80))[0];
  if (!r) throw new Error('불러올 신청을 찾을 수 없습니다.');
  let data = {}; try { data = JSON.parse(r[C['데이터']] || '{}'); } catch (e) { }
  return { ok: true, item: pub_(r), data: data };
}
function mypdf_(b) { // 학생: 담임이 승인한 서류 PDF(서명·사진 포함, 제출 당시 그대로) 받기
  const r = myRows_(b).filter(x => x[C['ID']] === str_(b.id, 80))[0];
  if (!r) throw new Error('서류를 찾을 수 없습니다.');
  if (r[C['상태']] !== '승인') throw new Error('담임 선생님이 검토완료한 뒤에 저장할 수 있어요.');
  let pdf = '';
  try { pdf = Utilities.base64Encode(DriveApp.getFileById(r[C['PDF파일ID']]).getBlob().getBytes()); } catch (e) { throw new Error('서류 파일을 찾을 수 없습니다. 담임 선생님께 문의하세요.'); }
  return { ok: true, item: pub_(r), pdf: pdf };
}
function status_(b) {
  const list = myRows_(b).map(pub_);
  list.sort((a, c) => String(c.at).localeCompare(String(a.at)));
  return { ok: true, list: list };
}
function txt_(x) { return x instanceof Date ? Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : String(x == null ? '' : x); }
function pub_(r) {
  return { id: r[C['ID']], doc: r[C['구분']], grade: r[C['학년']], cls: r[C['반']], num: r[C['번호']], name: r[C['이름']], period: r[C['기간']], dest: r[C['목적지']],
    status: r[C['상태']], comment: r[C['보완사항']], at: txt_(r[C['요청시각']]), reviewedAt: txt_(r[C['검토시각']]), count: r[C['요청횟수']], days: days_(r), edits: String(r[C['수정내역']] || '') };
}
function days_(r) { try { return String(JSON.parse(String(r[C['데이터']] || '{}')).days || ''); } catch (e) { return ''; } }

/* 담임 인증: 설정 탭의 반별 비밀번호 */
function teacher_(b) {
  const n = x => { const t = str_(x, 3); return /^\d+$/.test(t) ? String(parseInt(t, 10)) : t; };
  const pw = str_(b.tpw, 100), grade = n(b.grade), cls = n(b.cls);
  if (!pw) throw new Error('비밀번호를 입력하세요.');
  const v = SpreadsheetApp.getActive().getSheetByName(CONF).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    const g = String(v[i][0]).trim(), c = String(v[i][1]).trim(), p = String(v[i][2]).trim();
    if (!p || p !== pw) continue;
    if (g === grade && c === cls) return { grade: g, cls: c, label: g + '-' + c + ' 담임' };
    if (g === '관리' && /^\d{1,2}$/.test(grade) && /^\d{1,2}$/.test(cls)) return { grade: grade, cls: cls, label: grade + '-' + cls + ' (관리자)' }; // 설정 탭 학년칸 '관리' 행의 비밀번호: 모든 반 열람·일괄 정리용
  }
  throw new Error('학년·반 또는 비밀번호가 맞지 않습니다.');
}
function inScope_(t, r) { return String(r[C['학년']]) === t.grade && String(r[C['반']]) === t.cls; }

function tlist_(b) {
  const t = teacher_(b), v = rows_().v, list = [];
  for (let i = 1; i < v.length; i++) if (v[i][C['ID']] && v[i][C['상태']] !== DRAFT && inScope_(t, v[i])) list.push(pub_(v[i]));
  list.sort((a, c) => String(c.at).localeCompare(String(a.at)));
  return { ok: true, who: t.label, list: list, mail: mailOf_(t.grade, t.cls), cc: ccList_(t) };
}
/* 쉬운출결(기록함)의 이 반 체험학습 기록 — 종이·나이스로만 신청한 학생도 보고서 현황에 넣기 위함. 2분 캐시. */
function ccList_(t) {
  const p = PropertiesService.getScriptProperties(), url = p.getProperty('CC_URL'), key = p.getProperty('CC_KEY');
  if (!url || !key || !/^\d+$/.test(String(t.cls || ''))) return null;
  const user = String(t.grade) + String(t.cls).padStart(2, '0'), cache = CacheService.getScriptCache(), ck = 'cc_' + user;
  const hit = cache.get(ck); if (hit) { try { return JSON.parse(hit); } catch (e) { } }
  try {
    const res = UrlFetchApp.fetch(url + '/api/experience-intake?username=' + user, { method: 'get', headers: { 'x-intake-key': key }, muteHttpExceptions: true, followRedirects: false });
    if (res.getResponseCode() !== 200) return null;
    const j = JSON.parse(res.getContentText()); if (!j.ok) return null;
    const out = (j.records || []).map(r => ({ num: String(r.num), name: r.name, s: r.start, e: r.end, d: r.dates, rd: r.reportDates }));
    const text = JSON.stringify(out); if (text.length < 90000) cache.put(ck, text, 120);
    return out;
  } catch (e) { return null; }
}
function find_(t, id) {
  const r = rows_();
  for (let i = 1; i < r.v.length; i++) if (r.v[i][C['ID']] === id) {
    if (!inScope_(t, r.v[i])) throw new Error('다른 반 요청입니다.');
    return { sh: r.sh, i: i, r: r.v[i] };
  }
  throw new Error('요청을 찾을 수 없습니다.');
}
function saveAssets_(sh, rowNo, oldId, assets, id) { // 서명·사진(담임이 대신 고칠 때 다시 그리기용)
  if (!assets) return;
  const hd = sh.getRange(1, C['자산ID'] + 1);
  if (hd.getValue() !== '자산ID') { hd.setValue('자산ID'); try { sh.hideColumns(C['자산ID'] + 1); } catch (e) { } }
  if (oldId) { try { DriveApp.getFileById(String(oldId)).setTrashed(true); } catch (e) { } }
  const f = folder_().createFile(Utilities.newBlob(JSON.stringify(assets), 'application/json', id + '_자료.json'));
  sh.getRange(rowNo, C['자산ID'] + 1).setValue("'" + f.getId());
}
function tget_(b) {
  const t = teacher_(b), f = find_(t, str_(b.id, 80));
  let pdf = '';
  try { pdf = Utilities.base64Encode(DriveApp.getFileById(f.r[C['PDF파일ID']]).getBlob().getBytes()); } catch (e) { }
  let data = {};
  try { data = JSON.parse(f.r[C['데이터']] || '{}'); } catch (e) { }
  let assets = null;
  if (b.assets && f.r[C['자산ID']]) { try { assets = JSON.parse(DriveApp.getFileById(String(f.r[C['자산ID']])).getBlob().getDataAsString()); } catch (e) { } }
  return { ok: true, item: pub_(f.r), pdf: b.nopdf ? '' : pdf, data: data, assets: assets };
}
function tresetpin_(b) { // 담임이 학생 비밀번호 초기화: 다음 로그인 때 입력한 비밀번호·휴대폰이 새 값이 됨
  const t = teacher_(b), f = find_(t, str_(b.id, 80)), r = f.r, v = f.sh.getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][C['학년']]) === String(r[C['학년']]) && String(v[i][C['반']]) === String(r[C['반']]) && String(v[i][C['번호']]) === String(r[C['번호']])) { f.sh.getRange(i + 1, C['PIN'] + 1).setValue(RESET); n++; }
  return { ok: true, n: n };
}
function tdelete_(b) { // 담임이 학생 서류를 삭제(시트 행 + 드라이브 PDF·자료 휴지통)
  const t = teacher_(b), f = find_(t, str_(b.id, 80));
  [C['PDF파일ID'], C['자산ID']].forEach(c => { const v = f.r[c]; if (v) { try { DriveApp.getFileById(String(v)).setTrashed(true); } catch (e) { } } });
  f.sh.deleteRow(f.i + 1);
  return { ok: true };
}
function tedit_(b) { // 담임이 학생 서류 내용을 직접 고쳐 저장(상태는 그대로)
  const t = teacher_(b), f = find_(t, str_(b.id, 80));
  if (f.r[C['상태']] === DRAFT) throw new Error('학생이 아직 작성 중인 서류입니다.');
  if (!b.pdf || String(b.pdf).length > 30e6) throw new Error('PDF가 없거나 너무 큽니다.');
  const r = f.r, fname = r[C['구분']] + '_' + r[C['학년']] + '-' + r[C['반']] + '-' + r[C['번호']] + '_' + r[C['이름']] + '_담임수정.pdf';
  const file = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(String(b.pdf)), 'application/pdf', fname));
  if (r[C['PDF파일ID']]) { try { DriveApp.getFileById(String(r[C['PDF파일ID']])).setTrashed(true); } catch (e) { } }
  const data = "'" + str_(JSON.stringify(b.data || {}), 40000);
  f.sh.getRange(f.i + 1, C['기간'] + 1, 1, 2).setValues([["'" + str_(b.period, 60), "'" + str_(b.dest, 100)]]);
  f.sh.getRange(f.i + 1, C['PDF파일ID'] + 1, 1, 2).setValues([["'" + file.getId(), data]]);
  f.sh.getRange(f.i + 1, C['검토자'] + 1).setValue("'" + t.label + ' (내용 수정 ' + String(now_()).replace(/^'/, '') + ')');
  const ch = (Array.isArray(b.changes) ? b.changes : []).slice(0, 30).map(x => '· ' + str_(x, 300)).join('\n');
  if (ch) {
    const hd = f.sh.getRange(1, C['수정내역'] + 1);
    if (hd.getValue() !== '수정내역') hd.setValue('수정내역');
    const prev = String(r[C['수정내역']] || '');
    f.sh.getRange(f.i + 1, C['수정내역'] + 1).setValue("'" + ('[' + String(now_()).replace(/^'/, '') + ' 담임 수정]\n' + ch + (prev ? '\n\n' + prev : '')).slice(0, 4000));
  }
  let sync = null;
  if (r[C['상태']] === '승인') {
    const nr = f.sh.getRange(f.i + 1, 1, 1, HEAD.length).getValues()[0];
    sync = pushClassCalendar_(nr);
    if (!sync.off) f.sh.getRange(f.i + 1, C['기록함'] + 1).setValue("'" + (sync.ok ? '✔ ' : '✖ ') + sync.msg + ' (' + String(now_()).replace(/^'/, '') + ')');
  }
  return { ok: true, status: String(r[C['상태']]), sync: sync };
}
/* ── 담임 기록함(class-calendar) 연동: 승인 시 해당 반 기록함에 체험학습 기록 등록 ── */
const HOLIDAYS = ['2026-12-25', '2027-01-01'];
function onOpen() {
  SpreadsheetApp.getUi().createMenu('체험학습').addItem('기록함 연동 설정', 'setupClassCalendar').addItem('기록함 연동 끄기', 'disableClassCalendar').addSeparator().addItem('쉬운출결 전송 실패분 다시 보내기', 'resendFailedSync').addSeparator().addItem('3텀 남은 5일차 확인', 'previewLeftoverDays').addItem('3텀 남은 5일차 정리', 'cleanLeftoverDays').addToUi();
}
function setupClassCalendar() {
  const ui = SpreadsheetApp.getUi(), p = PropertiesService.getScriptProperties();
  const u = ui.prompt('기록함 연동 (1/2)', '담임 기록함 주소를 입력하세요. 예: https://class-calendar.vercel.app', ui.ButtonSet.OK_CANCEL);
  if (u.getSelectedButton() !== ui.Button.OK) return;
  const url = String(u.getResponseText()).trim().replace(/\/+$/, '');
  if (!/^https:\/\/[^\s/]+$/.test(url)) { ui.alert('주소 형식이 맞지 않습니다. https://로 시작하는 기본 주소만 입력하세요.'); return; }
  const k = ui.prompt('기록함 연동 (2/2)', '기록함 Vercel 환경변수 EXPERIENCE_INTAKE_KEY와 같은 연동 키를 입력하세요.', ui.ButtonSet.OK_CANCEL);
  if (k.getSelectedButton() !== ui.Button.OK) return;
  const key = String(k.getResponseText()).trim();
  if (key.length < 16) { ui.alert('연동 키는 16자 이상이어야 합니다.'); return; }
  p.setProperty('CC_URL', url); p.setProperty('CC_KEY', key);
  ui.alert('저장했습니다. 이제 담임이 승인하면 해당 반 기록함에 체험학습 기록이 자동으로 등록됩니다.');
}
function disableClassCalendar() { const p = PropertiesService.getScriptProperties(); p.deleteProperty('CC_URL'); p.deleteProperty('CC_KEY'); SpreadsheetApp.getUi().alert('기록함 연동을 껐습니다.'); }
function schoolDays_(s, e) { // 주말·휴일을 뺀 수업일(나이스 입력 날짜)
  const out = [], p = x => { const m = String(x).split('-').map(Number); return Date.UTC(m[0], m[1] - 1, m[2]); };
  for (let t = p(s); t <= p(e) && out.length < 60; t += 864e5) {
    const d = new Date(t), k = d.toISOString().slice(0, 10), w = d.getUTCDay();
    if (w !== 0 && w !== 6 && HOLIDAYS.indexOf(k) < 0) out.push(k);
  }
  return out;
}
function pushClassCalendar_(r) {
  const p = PropertiesService.getScriptProperties(), url = p.getProperty('CC_URL'), key = p.getProperty('CC_KEY');
  if (!url || !key) return { ok: false, off: true, msg: '기록함 연동 꺼짐' };
  let d = {}; try { d = JSON.parse(r[C['데이터']] || '{}'); } catch (e) { }
  const g = String(r[C['학년']]), c = String(r[C['반']]).padStart(2, '0'), n = String(r[C['번호']]).padStart(2, '0');
  const doc = r[C['구분']] === '결과보고서' ? 'rep' : 'app', half = d.type === 'half';
  const start = half ? d.hdate : d.start, end = half ? d.hdate : (d.end || d.start);
  if (!start) return { ok: false, msg: '기간 정보가 없어 쉬운출결에 보내지 못했습니다' };
  let pdf = '';
  // 쉬운출결에는 학번·이름·날짜 정보만 보냄(사진/PDF는 전송하지 않음 — 저장 용량·503 방지)
  const purpose = String(d.title || d.purpose || '').trim(), form = String(d.form || '').trim();
  const payload = { intakeId: String(r[C['ID']]), doc: doc, username: g + c, studentId: g + c + n, studentName: String(r[C['이름']]),
    startDate: start, endDate: end, attendanceDates: half ? [start] : schoolDays_(start, end), location: String(d.dest || ''),
    reason: (form ? form + (purpose ? ' - ' : '') : '') + purpose + (half ? ' (반일 ' + (d.ampm === 'pm' ? '오후' : '오전') + ')' : ''),
    approvedAt: String(now_()).replace(/^'/, ''), pdf: pdf };
  try {
    const res = UrlFetchApp.fetch(url + '/api/experience-intake', { method: 'post', contentType: 'application/json', headers: { 'x-intake-key': key }, payload: JSON.stringify(payload), muteHttpExceptions: true, followRedirects: false });
    let j = {}; try { j = JSON.parse(res.getContentText()); } catch (e) { }
    if (res.getResponseCode() === 200 && j.ok) return { ok: true, msg: j.created ? '쉬운출결에 새 체험학습 기록 등록' : '쉬운출결 체험학습 기록 갱신' };
    return { ok: false, msg: '쉬운출결 전송 실패: ' + (j.message || j.error || ('HTTP ' + res.getResponseCode())) };
  } catch (e) { return { ok: false, msg: '쉬운출결에 연결하지 못했습니다' }; }
}

function treview_(b) {
  const t = teacher_(b), f = find_(t, str_(b.id, 80));
  const st = b.status === '승인' ? '승인' : '보완 요청';
  const cm = str_(b.comment, 2000);
  if (st === '보완 요청' && !cm) throw new Error('보완할 내용을 적어 주세요.');
  f.sh.getRange(f.i + 1, C['상태'] + 1, 1, 1).setValue(st);
  f.sh.getRange(f.i + 1, C['보완사항'] + 1, 1, 1).setValue(cm ? "'" + cm : '');
  f.sh.getRange(f.i + 1, C['검토시각'] + 1, 1, 2).setValues([[now_(), "'" + t.label]]);
  let sync = null;
  if (st === '승인') {
    const hd = f.sh.getRange(1, C['기록함'] + 1);
    if (hd.getValue() !== '기록함') hd.setValue('기록함');
    sync = pushClassCalendar_(f.r);
    if (!sync.off) f.sh.getRange(f.i + 1, C['기록함'] + 1).setValue("'" + (sync.ok ? '✔ ' : '✖ ') + sync.msg + ' (' + String(now_()).replace(/^'/, '') + ')');
  }
  return { ok: true, status: st, sync: sync };
}


/* 담임 알림: 검토 요청이 오면 담임 이메일로 알림(폰 Gmail 앱 알림으로 받음) — 설정 탭 E열 '알림 이메일' */
const MAILCOL = 4;
function confRow_(grade, cls) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONF), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).trim() === String(grade) && String(v[i][1]).trim() === String(cls)) return { sh: sh, i: i, v: v[i] };
  return null;
}
function mailOf_(grade, cls) { const c = confRow_(grade, cls); return c ? String(c.v[MAILCOL] || '').trim() : ''; }
function tmail_(b) {
  const t = teacher_(b), m = str_(b.mail, 120);
  if (m && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(m)) throw new Error('이메일 주소를 확인하세요.');
  const c = confRow_(t.grade, t.cls); if (!c) throw new Error('설정 탭에서 반을 찾지 못했어요.');
  if (!String(c.sh.getRange(1, MAILCOL + 1).getValue())) c.sh.getRange(1, MAILCOL + 1).setValue('알림 이메일');
  c.sh.getRange(c.i + 1, MAILCOL + 1).setValue(m);
  if (b.origin) PropertiesService.getScriptProperties().setProperty('ORIGIN', str_(b.origin, 120));
  if (m && b.test) MailApp.sendEmail(m, '[체험학습] 알림 테스트', t.label + ' 검토 요청 알림이 이 주소로 옵니다.\n폰 Gmail 앱(또는 메일 앱) 알림을 켜 두세요.');
  return { ok: true, mail: m };
}
function notify_(s, doc, status, period, origin) {
  try {
    const m = mailOf_(s.grade, s.cls); if (!m) return;
    const o = /^https:\/\/[\w.-]+$/.test(origin) ? origin : (PropertiesService.getScriptProperties().getProperty('ORIGIN') || '');
    MailApp.sendEmail(m, '[체험학습] ' + s.grade + '-' + s.cls + ' ' + s.num + '번 ' + s.name + ' ' + DOCNAME[doc] + ' ' + status,
      s.num + '번 ' + s.name + ' 학생이 ' + DOCNAME[doc] + ' 검토를 요청했어요.\n기간: ' + period + '\n\n' + (o ? '담임 검토 화면: ' + o + '/teacher.html' : '담임 검토 화면에서 확인하세요.'));
  } catch (e) { }
}
function authMail() { MailApp.getRemainingDailyQuota(); } // 처음 한 번 실행해 메일 권한 허용


/* 쉬운출결 전송 실패(✖)·미전송 검토완료 건을 다시 보냄 — 메뉴 [체험학습] → [쉬운출결 전송 실패분 다시 보내기] 또는 편집기에서 실행.
   같은 학생·같은 날짜 기록은 쉬운출결에서 덮어쓰므로 여러 번 실행해도 중복되지 않음. 5분 넘으면 멈추고 다시 실행하면 이어서 보냄. */
function resendFailedSync() {
  const t0 = Date.now(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  let ok = 0, fail = 0, left = 0; const failed = [];
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET), v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      const r = v[i], st = String(r[C['기록함']] || '');
      if (r[C['상태']] !== '승인' || /^✔/.test(st)) continue;
      if (Date.now() - t0 > 300000) { left++; continue; }
      const sync = pushClassCalendar_(r);
      if (sync.off) throw new Error('쉬운출결(기록함) 연동이 꺼져 있습니다. [기록함 연동 설정]을 먼저 하세요.');
      sh.getRange(i + 1, C['기록함'] + 1).setValue("'" + (sync.ok ? '✔ ' : '✖ ') + sync.msg + ' (' + String(now_()).replace(/^'/, '') + ')');
      if (sync.ok) ok++; else { fail++; failed.push(r[C['학년']] + '-' + r[C['반']] + ' ' + r[C['번호']] + '번 ' + r[C['이름']] + ' ' + r[C['구분']] + ': ' + sync.msg); }
    }
  } finally { lock.releaseLock(); }
  const msg = '다시 보냄: 성공 ' + ok + '건, 실패 ' + fail + '건' + (left ? ', 시간 초과로 남은 ' + left + '건(한 번 더 실행하세요)' : '') + (failed.length ? '\n\n' + failed.slice(0, 20).join('\n') : '');
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return msg;
}

/* ── 3텀(12/14~12/17)으로 기간을 줄인 뒤 남은 '날짜 없는 일차'(보통 5일차)의 계획·결과·사진 정리 ──
   앱을 열지 않고 서버에서 처리: 저장된 PDF의 그 칸을 흰색으로 덮고, 입력 데이터에서도 지움(검토 상태는 그대로).
   편집기에서 previewLeftoverDays 실행 → 대상 확인, cleanLeftoverDays 실행 → 정리. 메뉴 [체험학습]에도 있음. */
const LEFT_FROM = '2026-12-14', LEFT_TO = '2026-12-17';
const JW_BOX = { pl: [350.71, 384.79, 418.87, 453.07, 487.15],
  rl: [[314.23, 336.67, 359.23, 381.67], [404.23, 426.67, 449.11, 471.67], [493.39, 514.51, 535.63, 556.63], [577.03, 598.15, 620.59, 643.15], [665.59, 688.03, 709.15, 730.27]],
  ph: [[99.35, 86.17, 263.35, 298.1], [334.45, 81.73, 498.45, 298.1], [99.35, 323.65, 263.35, 543.65], [334.45, 322.93, 498.45, 542.93], [216.9, 585.25, 380.9, 805.25]] };
function leftoverRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET), v = sh.getDataRange().getValues(), out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i]; if (!r[C['ID']] || r[C['상태']] === DRAFT || !r[C['PDF파일ID']]) continue;
    let d = {}; try { d = JSON.parse(r[C['데이터']] || '{}'); } catch (e) { continue; }
    if (d.type === 'half' || !d.start || d.start < LEFT_FROM || d.start > LEFT_TO) continue;
    const n = schoolDays_(d.start, d.end || d.start).length, doc = r[C['구분']] === '결과보고서' ? 'rep' : 'app', ks = [];
    for (let k = n; k < 5; k++) {
      const has = doc === 'app' ? String((d.plans || [])[k] || '').trim() : (String((d.reps || [])[k] || '').trim() || (d._ph || [])[k]);
      if (has) ks.push(k);
    }
    if (ks.length) out.push({ sh: sh, i: i, r: r, d: d, doc: doc, ks: ks });
  }
  return out;
}
function previewLeftoverDays() {
  const L = leftoverRows_();
  const msg = L.length ? '정리 대상 ' + L.length + '건 (날짜 없는 일차에 내용이 남음)\n\n' + L.map(x => x.r[C['학년']] + '-' + x.r[C['반']] + ' ' + x.r[C['번호']] + '번 ' + x.r[C['이름']] + ' ' + x.r[C['구분']] + ' (' + x.ks.map(k => k + 1).join('·') + '일차) · ' + x.r[C['상태']]).join('\n') : '정리할 서류가 없어요.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return msg;
}
function pdfLib_() {
  if (typeof PDFLib !== 'undefined') return PDFLib;
  globalThis.setTimeout = globalThis.setTimeout || function (f) { return f(); };
  eval(UrlFetchApp.fetch('https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js').getContentText());
  return globalThis.PDFLib;
}
async function whiteoutPdf_(bytes, doc, ks) {
  const L = pdfLib_(), pdf = await L.PDFDocument.load(Uint8Array.from(bytes)), pages = pdf.getPages(), W = L.rgb(1, 1, 1);
  const rect = (pg, x0, top, x1, bot) => { const H = pg.getHeight(), sx = pg.getWidth() / 595.28, sy = H / 841.89; pg.drawRectangle({ x: x0 * sx, y: H - bot * sy, width: (x1 - x0) * sx, height: (bot - top) * sy, color: W, borderWidth: 0 }); };
  ks.forEach(k => {
    if (doc === 'app') { const t = JW_BOX.pl[k]; rect(pages[0], 232, t - 5, 534.5, t + 14.96); }
    else {
      JW_BOX.rl[k].forEach(t => rect(pages[0], 147.6, t - 2, 533.3, t + 12.96));
      if (pages[1]) { const b = JW_BOX.ph[k]; rect(pages[1], b[0] + 1.5, b[1] + 1.5, b[2] - 1.5, b[3] - 1.5); }
    }
  });
  return Array.from(await pdf.save());
}
function cleanLeftoverDays() { cleanLeftoverDays_(); } // 편집기·메뉴에서 고를 수 있게(비동기 함수는 목록에 안 보임)
async function cleanLeftoverDays_() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let ok = 0; const fail = [];
  try {
    for (const x of leftoverRows_()) {
      const who = x.r[C['학년']] + '-' + x.r[C['반']] + ' ' + x.r[C['번호']] + '번 ' + x.r[C['이름']] + ' ' + x.r[C['구분']];
      try {
        const old = DriveApp.getFileById(String(x.r[C['PDF파일ID']]).replace(/^'/, ''));
        const out = await whiteoutPdf_(old.getBlob().getBytes(), x.doc, x.ks);
        const file = folder_().createFile(Utilities.newBlob(out.map(b => b > 127 ? b - 256 : b), 'application/pdf', old.getName()));
        x.ks.forEach(k => { if (x.d.plans) x.d.plans[k] = ''; if (x.d.reps) x.d.reps[k] = ''; if (x.d._ph) x.d._ph[k] = false; });
        const ch = x.ks.map(k => (k + 1) + '일차 ' + (x.doc === 'app' ? '학습계획' : '결과 내용·사진') + ': 지움(날짜 없는 일차)').join('\n');
        const prev = String(x.r[C['수정내역']] || '');
        x.sh.getRange(x.i + 1, C['PDF파일ID'] + 1, 1, 2).setValues([["'" + file.getId(), "'" + str_(JSON.stringify(x.d), 40000)]]);
        x.sh.getRange(x.i + 1, C['수정내역'] + 1).setValue("'" + ('[' + String(now_()).replace(/^'/, '') + ' 담임 수정]\n' + ch + (prev ? '\n\n' + prev : '')).slice(0, 4000));
        try { old.setTrashed(true); } catch (e) { }
        ok++;
      } catch (e) { fail.push(who + ': ' + (e && e.message || e)); }
    }
  } finally { lock.releaseLock(); }
  const msg = '정리 완료 ' + ok + '건' + (fail.length ? ', 실패 ' + fail.length + '건\n' + fail.join('\n') : '');
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return msg;
}

/* ── 실수로 삭제한 서류 되살리기: 시트 이전 버전에서 그 행을 찾아 다시 넣고, 휴지통의 PDF·자료 파일도 복원 ── */
function restoreDeleted() { return restoreDeleted_('박채이', '결과보고서'); }
function restoreDeleted_(name, doc) {
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SHEET), tok = ScriptApp.getOAuthToken(), H = { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true };
  const cur = new Set(sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues().map(r => String(r[0])));
  const rv = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + ss.getId() + '/revisions?fields=revisions(id,modifiedTime,exportLinks)&pageSize=200', H).getContentText());
  if (!rv.revisions) throw new Error('버전 목록을 못 읽었어요: ' + JSON.stringify(rv).slice(0, 300));
  const revs = rv.revisions.slice().reverse(), log = ['버전 ' + revs.length + '개']; // 최신부터
  for (const r of revs.slice(0, 25)) {
    let x = (r.exportLinks || {})['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'];
    if (!x) x = 'https://docs.google.com/spreadsheets/export?id=' + ss.getId() + '&revision=' + r.id + '&exportFormat=xlsx';
    const res = UrlFetchApp.fetch(x, H); if (res.getResponseCode() !== 200) { log.push(r.modifiedTime + ': 내보내기 실패 ' + res.getResponseCode()); continue; } const blob = res.getBlob();
    const meta = { name: 'tmp_restore_' + r.id, mimeType: 'application/vnd.google-apps.spreadsheet' }, bd = 'xx' + Utilities.getUuid();
    const body = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) + '\r\n--' + bd + '\r\nContent-Type: ' + blob.getContentType() + '\r\n\r\n').getBytes()
      .concat(blob.getBytes()).concat(Utilities.newBlob('\r\n--' + bd + '--').getBytes());
    const up = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', { method: 'post', contentType: 'multipart/related; boundary=' + bd, payload: body, headers: H.headers, muteHttpExceptions: true }).getContentText());
    if (!up.id) { log.push(r.modifiedTime + ': 변환 실패 ' + JSON.stringify(up).slice(0, 200)); continue; }
    let found = [];
    try {
      const t = SpreadsheetApp.openById(up.id).getSheetByName(SHEET), v = t.getDataRange().getValues();
      const nm = row => String(row[C['이름']]).replace(/\s/g, '');
      found = v.slice(1).filter(row => nm(row) === name && String(row[C['구분']]).indexOf(doc) >= 0 && row[C['ID']] && !cur.has(String(row[C['ID']])));
      log.push(r.modifiedTime + ': 행 ' + (v.length - 1) + ', ' + name + ' ' + v.slice(1).filter(row => nm(row) === name).map(row => row[C['구분']] + '/' + row[C['ID']] + (cur.has(String(row[C['ID']])) ? '(현재 있음)' : '(현재 없음)')).join(' '));
    } finally { DriveApp.getFileById(up.id).setTrashed(true); }
    if (!found.length) continue;
    found.forEach(row => {
      const out = row.map(c => (typeof c === 'string' && /^[0-9+\-=]/.test(c)) ? "'" + c : c);
      sh.appendRow(out);
      [C['PDF파일ID'], C['자산ID']].forEach(c => { const id = String(row[c] || '').replace(/^'/, ''); if (id) { try { DriveApp.getFileById(id).setTrashed(false); } catch (e) { } } });
    });
    const msg = '복원 완료: ' + found.map(row => row[C['학년']] + '-' + row[C['반']] + ' ' + row[C['번호']] + '번 ' + row[C['이름']] + ' ' + row[C['구분']] + ' (' + row[C['상태']] + ', 버전 ' + r.modifiedTime + ')').join(', ');
    Logger.log(msg); return msg;
  }
  const m = '최근 버전들에서 지워진 ' + name + ' ' + doc + '를 찾지 못했어요.\n' + log.join('\n'); Logger.log(m); return m;
}

/* 실수로 삭제한 박채이(3-8-11) 결과보고서 복원 — 휴지통의 PDF·서명 파일을 꺼내고, PDF에서 옮겨 적은 내용으로 행을 다시 만듦 */
function restoreFromTrash() {
  const S = { grade: '3', cls: '8', num: '11', name: '박채이', doc: '결과보고서', start: '2026-11-30', end: '2026-12-02', dest: '경기도 시흥시 일대', form: '체험활동', title: '수능 후 첫 체험학습', comp: '김미은',
    repDate: '2026-12-02', at: '2026-12-04 21:06', count: 2, pdfId: '1ylJlesTIh9wX3DTq_3axEMtg7QW-nSas', assetId: '1OjNZv3yt0RTVUCZWdWO4X2mYz3Jc4zWx',
    reps: ['부모님과 함께 오이도 해안에 놀러갔었다. 예전에도 부모님말고도 초등학교 체험학습으로 주로 간 터라 그리 신기하지는 않았지만은 오랜만에 느껴보는 바다의 냄새와 공기가 막막했던 내 마음을 뚫는 느낌처럼 참 시원하고 좋았다. 밥 먹고 해안 길을 따라 걷는 사람들도 많고 폭죽놀이를 하는 사람들도 많았다. 오랜만에 바닷가 일대를 놀러와서 기분이 좋았던 것 같다.',
      '10년 넘게 산 우리집 주위를 산책하듯이 둘러보았다. 익숙했던 가게 자리에 처음보는 가게들이 여러 들어왔다. 나의 어릴 적 생각도 돋고 부모님과 여러 이야기를 하며 동네를 둘러보았다. 처음으로 다문화 거리를 가보았다. 비록 한국어 보다는 외국어가 많이 들려 좀 익숙하지 않았지만, 이런 곳이 있다는 것이 매우매우 신기하였다. 조금은 무서웠다.',
      '나는 매주 며칠씩 운동을 간다. 배드민턴을 그리 잘하지는 않지만, 운동을 매우 좋아하는 내게는 참 만족스러운 운동이다. 새로운 배드민턴화도 사고 여러 사람들과 경기를 하며 땀범벅이 되었던 하루였다. 원래는 관심이 하나도 없었던 종목이였지만, 하다보니 재미있고 스릴이 있는 종목이라고 생각이 든다. 다른 사람들에게도 추천해주고 싶다.'] };
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET), v = sh.getDataRange().getValues();
  const id = 'rep-' + S.grade + '-' + S.cls + '-' + S.num + '-' + S.start;
  if (v.some(r => String(r[C['ID']]) === id)) { const m = '이미 시트에 ' + id + ' 행이 있어요.'; Logger.log(m); return m; }
  const pinRow = v.find(r => String(r[C['반']]) === S.cls && String(r[C['번호']]) === S.num && String(r[C['이름']]) === S.name && r[C['PIN']]);
  const pdf = DriveApp.getFileById(S.pdfId); pdf.setTrashed(false); let asset = null; try { asset = DriveApp.getFileById(S.assetId); asset.setTrashed(false); } catch (e) { }
  const data = { type: 'day', grade: S.grade, cls: S.cls, num: S.num, name: S.name, start: S.start, end: S.end, dest: S.dest, form: S.form, title: S.title, comp: S.comp, gName: S.comp, repDate: S.repDate, plans: [], reps: S.reps, _ph: [true, true, true, false, false], _sig: { repP: true, repS: true } };
  const row = HEAD.map(() => '');
  Object.assign(row, { [C['ID']]: id, [C['구분']]: S.doc, [C['학년']]: S.grade, [C['반']]: S.cls, [C['번호']]: S.num, [C['이름']]: S.name, [C['기간']]: "'" + S.start + ' ~ ' + S.end, [C['목적지']]: S.dest,
    [C['상태']]: '검토 대기', [C['요청시각']]: "'" + S.at, [C['요청횟수']]: S.count, [C['PIN']]: pinRow ? "'" + pinRow[C['PIN']] : '', [C['PDF파일ID']]: "'" + pdf.getId(), [C['데이터']]: "'" + JSON.stringify(data), [C['자산ID']]: asset ? "'" + asset.getId() : '' });
  sh.appendRow(row);
  const m = '복원 완료: ' + S.cls + '반 ' + S.num + '번 ' + S.name + ' ' + S.doc + ' (검토 대기) · PDF ' + pdf.getName() + ' · 서명파일 ' + (asset ? '있음' : '없음') + ' · PIN ' + (pinRow ? '연결' : '없음');
  Logger.log(m); return m;
}
