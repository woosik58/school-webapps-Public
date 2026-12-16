/**
 * 교원 연수 이수 조사 - Apps Script 서버 코드
 *
 * 1) 구글 시트를 새로 만들고 [확장 프로그램 > Apps Script]를 엽니다.
 * 2) 이 코드를 통째로 붙여 넣고, 아래 ADMIN_PW 를 바꾼 뒤 저장합니다.
 * 3) [배포 > 새 배포 > 유형: 웹 앱], 실행 사용자: 나, 액세스 권한: 모든 사용자 → 배포
 * 4) 나온 웹 앱 주소(…/exec)를 index.html 의 API_URL 에 붙여 넣습니다.
 *
 * - 관리자 비밀번호는 이 서버 코드에만 있어 웹페이지(공개 저장소)에는 드러나지 않습니다.
 * - 교사 명단과 응답 전체는 관리자 비밀번호를 넣어야만 내려 줍니다.
 * - 선생님 확인번호는 암호화(해시)해서 '확인번호' 시트에 저장합니다.
 * - 코드를 고친 뒤에는 [배포 > 배포 관리 > 수정 > 새 버전]으로 다시 배포해야 반영됩니다.
 */
const ADMIN_PW = '여기에-관리자-비밀번호';

const HEAD = ['제출 시각', '이름', '연수명', '연수기관', '이수번호', '이수일', '연수시간', '형태', '비고'];

function sh_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    if (head) { s.appendRow(head); s.setFrozenRows(1); s.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  }
  return s;
}
const resp_ = () => sh_('응답', HEAD);
const conf_ = () => sh_('설정', ['항목', '값']);
const pins_ = () => sh_('확인번호', ['이름', '확인번호(해시)']);

const norm_ = s => String(s || '').replace(/\s+/g, '');
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'tt:' + s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return out_({ ok: true, message: '연수 이수 조사 서버가 동작 중입니다.' }); }

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, message: '잘못된 요청입니다.' }); }
  try { return out_(handle_(b)); } catch (err) { return out_({ ok: false, message: '서버 오류: ' + err }); }
}

function readConfig_() {
  const s = conf_(), c = {};
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) c[r[0]] = String(r[1]); });
  return { title: c.title || '', notice: c.notice || '', deadline: c.deadline || '', teachers: c.teachers || '', trainings: c.trainings || '' };
}
function writeConfig_(c) {
  const s = conf_();
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).clearContent();
  const keys = ['title', 'notice', 'deadline', 'teachers', 'trainings'];
  s.getRange(2, 1, keys.length, 2).setNumberFormat('@').setValues(keys.map(k => [k, String(c[k] || '')]));
}

function getPin_(name) {
  const s = pins_();
  if (s.getLastRow() < 2) return { row: 0, hash: '' };
  const v = s.getRange(2, 1, s.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < v.length; i++) if (norm_(v[i][0]) === name) return { row: i + 2, hash: String(v[i][1]) };
  return { row: 0, hash: '' };
}

function allRows_() {
  const s = resp_();
  if (s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, HEAD.length).getDisplayValues().map(r => ({
    at: r[0], name: r[1], title: r[2], org: r[3], no: r[4], date: r[5], hours: Number(r[6]) || 0, type: r[7], memo: r[8]
  }));
}
function deleteRowsOf_(name) {
  const s = resp_();
  if (s.getLastRow() < 2) return;
  const names = s.getRange(2, 2, s.getLastRow() - 1, 1).getValues();
  for (let i = names.length - 1; i >= 0; i--) if (norm_(names[i][0]) === name) s.deleteRow(i + 2);
}

function handle_(b) {
  const admin = b.pw && b.pw === ADMIN_PW;
  const name = norm_(b.name).slice(0, 30);
  const pin = String(b.pin || '');

  switch (b.action) {
    case 'config': {
      const c = readConfig_();
      return { ok: true, config: { title: c.title, notice: c.notice, deadline: c.deadline, trainings: c.trainings } };
    }
    case 'mine': {
      if (!name) return { ok: false, message: '이름을 입력해 주세요.' };
      const p = getPin_(name);
      if (!p.row) return { ok: true, rows: [] };
      if (p.hash !== hash_(pin)) return { ok: false, message: '확인번호가 맞지 않습니다.' };
      return { ok: true, rows: allRows_().filter(r => norm_(r.name) === name) };
    }
    case 'submit': {
      if (!name) return { ok: false, message: '이름을 입력해 주세요.' };
      if (!/^\d{4}$/.test(pin)) return { ok: false, message: '확인번호는 숫자 4자리입니다.' };
      const rows = (Array.isArray(b.rows) ? b.rows : []).slice(0, 100);
      if (!rows.length) return { ok: false, message: '연수를 한 건 이상 입력해 주세요.' };
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const p = getPin_(name);
        if (p.row && p.hash !== hash_(pin)) return { ok: false, message: '확인번호가 맞지 않습니다. 처음 제출할 때 정한 번호를 넣어 주세요.' };
        if (!p.row) pins_().appendRow([name, hash_(pin)]);
        deleteRowsOf_(name);
        const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
        const t = v => String(v == null ? '' : v).slice(0, 200);
        const vals = rows.map(r => [now, name, t(r.title), t(r.org), t(r.no), t(r.date), Number(r.hours) || 0, t(r.type), t(r.memo)]);
        const s = resp_();
        const range = s.getRange(s.getLastRow() + 1, 1, vals.length, HEAD.length);
        range.setNumberFormat('@'); // 이수번호·날짜가 숫자/날짜로 바뀌지 않게
        s.getRange(s.getLastRow() + 1, 7, vals.length, 1).setNumberFormat('0.0');
        range.setValues(vals);
        return { ok: true, count: vals.length };
      } finally { lock.releaseLock(); }
    }
    case 'admin':
      if (!admin) return { ok: false, message: '비밀번호가 틀렸습니다.' };
      return { ok: true, config: readConfig_(), rows: allRows_() };
    case 'saveConfig':
      if (!admin) return { ok: false, message: '비밀번호가 틀렸습니다.' };
      writeConfig_(b.config || {});
      return { ok: true };
    case 'deleteTeacher': {
      if (!admin) return { ok: false, message: '비밀번호가 틀렸습니다.' };
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        deleteRowsOf_(name);
        const p = getPin_(name); if (p.row) pins_().deleteRow(p.row);
        return { ok: true };
      } finally { lock.releaseLock(); }
    }
  }
  return { ok: false, message: '알 수 없는 요청입니다.' };
}
