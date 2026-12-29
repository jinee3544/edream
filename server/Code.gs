/**
 * e드림iT컴퓨터 상담 접수 서버 (Google Apps Script)
 * 설치 방법은 ../상담관리_설치안내.md 를 보세요.
 * 비밀번호는 코드에 적지 말고 [프로젝트 설정 > 스크립트 속성]의 ADMIN_PASSWORD 에 넣습니다.
 */
const SHEET_NAME = '상담';
const HEADERS = ['id', '접수일시', '이름', '연락처', '문의종류', '수강대상', '관심과정', '희망시간', '문의내용', '상태', '메모', '수정일시'];
const KEYS = ['id', 'createdAt', 'name', 'phone', 'kind', 'target', 'course', 'time', 'message', 'status', 'memo', 'updatedAt'];
const STATUSES = ['신규', '연락완료', '상담중', '등록', '보류'];
const MAX_PER_HOUR = 30;   // 장난 접수 폭주 방지
const MAX_LOGIN_FAILS = 10; // 15분 동안

/** 주소를 브라우저에서 직접 열었을 때: 배포 확인용 */
function doGet() {
  return ContentService.createTextOutput('상담 접수 서버가 정상 작동 중입니다.');
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'submit') return json(submit(req));

    const denied = checkPassword(req.password);
    if (denied) return json({ ok: false, error: denied, auth: false });
    if (req.action === 'list') return json({ ok: true, items: list(), statuses: STATUSES });
    if (req.action === 'update') return json(withLock(() => update(req)));
    if (req.action === 'delete') return json(withLock(() => remove(req)));
    return json({ ok: false, error: '알 수 없는 요청입니다.' });
  } catch (err) {
    console.error(err);
    return json({ ok: false, error: '처리 중 오류가 발생했습니다.' });
  }
}

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    // 전체를 텍스트 서식으로: 전화번호 앞자리 0 유지
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat('@');
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 입력값 정리: 길이 제한 + 시트 수식 실행 방지 */
function clean(v, max) {
  const s = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function submit(req) {
  if (req.website) return { ok: true }; // 사람에게 안 보이는 칸이 채워지면 자동 프로그램

  const name = clean(req.name, 30);
  const phone = String(req.phone || '').replace(/[^0-9]/g, '');
  if (!name) return { ok: false, error: '이름을 입력해 주세요.' };
  if (!/^0\d{8,10}$/.test(phone)) return { ok: false, error: '연락처를 확인해 주세요.' };
  if (req.agree !== true) return { ok: false, error: '개인정보 수집·이용에 동의해 주세요.' };

  const row = withLock(() => {
    const cache = CacheService.getScriptCache();
    if (cache.get('dup:' + phone)) return { error: '방금 접수되었습니다. 잠시 후 다시 시도해 주세요.' };
    const hourKey = 'hour:' + Math.floor(Date.now() / 3600000);
    const count = Number(cache.get(hourKey) || 0);
    if (count >= MAX_PER_HOUR) return { error: '접수가 몰리고 있습니다. 전화로 문의해 주세요.' };

    const now = new Date().toISOString();
    const item = {
      id: Utilities.getUuid(), createdAt: now, name: name, phone: phone,
      kind: clean(req.kind, 20), target: clean(req.target, 20), course: clean(req.course, 30),
      time: clean(req.time, 20), message: clean(req.message, 1000),
      status: STATUSES[0], memo: '', updatedAt: now
    };
    getSheet().appendRow(KEYS.map(k => item[k]));
    cache.put('dup:' + phone, '1', 60);
    cache.put(hourKey, String(count + 1), 3600);
    return { item: item };
  });
  if (row.error) return { ok: false, error: row.error };
  notify(row.item);
  return { ok: true };
}

/** 새 상담 알림 메일. 실패해도 접수는 유지 */
function notify(item) {
  try {
    const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
    if (!to) return;
    MailApp.sendEmail(to, '[상담접수] ' + item.kind + ' - ' + item.name,
      ['이름: ' + item.name, '연락처: ' + item.phone, '수강 대상: ' + item.target,
        '관심 과정: ' + item.course, '희망 시간: ' + item.time, '', item.message].join('\n'));
  } catch (err) {
    console.error(err);
  }
}

function checkPassword(given) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real || real.length < 8) return '스크립트 속성 ADMIN_PASSWORD 를 8자 이상으로 설정해 주세요.';
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_LOGIN_FAILS) return '로그인 시도가 너무 많습니다. 15분 후 다시 시도해 주세요.';
  if (given !== real) {
    cache.put('fails', String(fails + 1), 900);
    return '비밀번호가 맞지 않습니다.';
  }
  return '';
}

function list() {
  const values = getSheet().getDataRange().getValues().slice(1);
  return values.filter(r => r[0]).map(r => {
    const o = {};
    KEYS.forEach((k, i) => { o[k] = r[i] instanceof Date ? r[i].toISOString() : String(r[i]); });
    return o;
  }).reverse();
}

function findRow(sh, id) {
  const ids = sh.getDataRange().getValues().map(r => r[0]);
  const i = ids.indexOf(id);
  return i < 1 ? 0 : i + 1;
}

function update(req) {
  const sh = getSheet();
  const row = findRow(sh, req.id);
  if (!row) return { ok: false, error: '해당 상담을 찾을 수 없습니다.' };
  if (STATUSES.indexOf(req.status) < 0) return { ok: false, error: '상태 값이 올바르지 않습니다.' };
  sh.getRange(row, KEYS.indexOf('status') + 1, 1, 3)
    .setValues([[req.status, clean(req.memo, 2000), new Date().toISOString()]]);
  return { ok: true };
}

function remove(req) {
  const sh = getSheet();
  const row = findRow(sh, req.id);
  if (!row) return { ok: false, error: '해당 상담을 찾을 수 없습니다.' };
  sh.deleteRow(row);
  return { ok: true };
}
