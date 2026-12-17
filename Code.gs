/**
 * 외포장실 예약 — 서버 코드 (Google Apps Script)
 * 설치 방법은 설치방법.md 를 보세요.
 *
 * 시트 3개를 씁니다. 처음 실행하면 자동으로 만들어집니다.
 *  - 설정   : 운영 시간, 예약 단위, 청소 시간, 공간, 관리자 PIN 등
 *  - 입주사 : 회사명 · PIN · 사용 여부
 *  - 예약   : 모든 예약·취소·체크아웃 기록 (지우지 말고 쌓아 두세요)
 */

const TZ = 'Asia/Seoul';
const S_CFG = '설정', S_CO = '입주사', S_BK = '예약';
const BK_HEAD = ['예약번호', '날짜', '공간', '시작', '종료', '회사', '담당자', '작업내용', '상태', '예약시각', '취소시각', '체크아웃시각', '청소확인', '특이사항', '처리자'];
const C = { id: 0, date: 1, room: 2, s: 3, e: 4, co: 5, who: 6, work: 7, st: 8, at: 9, cx: 10, out: 11, items: 12, note: 13, by: 14 };

/* ---------- 웹 페이지 ---------- */

function doGet() {
  ensure_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('외포장실 예약')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 설치 직후 편집기에서 한 번 실행하세요. 시트를 만들고 권한을 승인합니다. */
function setup() {
  ensure_();
  const pin = cfg_().adminPin;
  Logger.log('준비 완료. 관리자 PIN: ' + pin + ' (설정 시트에서 바꿀 수 있어요)');
  return pin;
}

/* ---------- 화면에서 부르는 함수 ---------- */

function apiLoad(a) {
  ensure_();
  let me = null, authError = '';
  if (a) { try { me = auth_(a); } catch (e) { authError = e.message; } }
  const c = cfg_(), n = now_();
  const from = addDays_(n.date, -14), to = addDays_(n.date, c.advance);
  const bookings = readBk_().filter(b => b.date >= from && b.date <= to).map(b => out_(b, me));
  return {
    cfg: pub_(c),
    companies: companies_().filter(x => x.active).map(x => x.name),
    now: n, me, authError, bookings,
    sheetUrl: me && me.admin ? SpreadsheetApp.getActive().getUrl() : ''
  };
}

function apiLogin(a) {
  return auth_(a, true);
}

function apiBook(a, r) {
  const me = auth_(a, true);
  const c = cfg_(), n = now_();
  r = r || {};
  const co = me.admin ? String(r.co || '') : me.co;
  if (me.admin && !companies_().some(x => x.name === co)) throw new Error('예약할 회사를 골라 주세요.');
  const date = String(r.date || ''), room = String(r.room || '');
  const s = Number(r.s), e = Number(r.e);
  const who = clean_(r.who, 40), work = clean_(r.work, 100);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('날짜가 올바르지 않아요.');
  if (c.rooms.indexOf(room) < 0) throw new Error('없는 공간이에요. 화면을 새로고침해 주세요.');
  if (!who) throw new Error('담당자 이름을 적어 주세요.');
  const dd = dayDiff_(n.date, date);
  if (dd < 0 || dd > c.advance) throw new Error('오늘부터 ' + c.advance + '일 뒤까지만 예약할 수 있어요.');
  if (!(isFinite(s) && isFinite(e) && s >= c.open && e <= c.close && e > s)) throw new Error('운영 시간(' + hm_(c.open) + '–' + hm_(c.close) + ') 안에서만 예약할 수 있어요.');
  if ((s - c.open) % c.step || (e - s) % c.step) throw new Error(c.step + '분 단위로 예약해 주세요.');
  if (e - s > c.maxMin) throw new Error('한 번에 최대 ' + dur_(c.maxMin) + '까지 예약할 수 있어요.');
  if (dd === 0 && s + c.step <= n.min) throw new Error('이미 지난 시간이에요.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const all = readBk_();
    const hit = all.find(b => b.st !== '취소' && b.date === date && b.room === room && s < b.e + c.buffer && b.s < e + c.buffer);
    if (hit) throw new Error(hm_(hit.s) + '–' + hm_(hit.e) + '에 ' + hit.co + ' 예약이 있어요(청소 ' + c.buffer + '분 포함). 다른 시간을 골라 주세요.');
    if (c.quotaH > 0) {
      const used = all.filter(b => b.st !== '취소' && b.co === co && b.date.slice(0, 7) === date.slice(0, 7)).reduce((t, b) => t + b.e - b.s, 0);
      if (used + e - s > c.quotaH * 60) throw new Error('이번 달 한도 ' + c.quotaH + '시간 중 ' + dur_(used) + '을 이미 썼어요. 남은 시간: ' + dur_(Math.max(0, c.quotaH * 60 - used)));
    }
    const id = 'B' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    const row = [id, date, room, hm_(s), hm_(e), co, who, work, '예약', n.stamp, '', '', '', '', me.admin ? '관리자' : ''];
    const sh = sheet_(S_BK), ri = sh.getLastRow() + 1;
    sh.getRange(ri, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    SpreadsheetApp.flush();
    return { id };
  } finally {
    lock.releaseLock();
  }
}

function apiCancel(a, id) {
  const me = auth_(a, true);
  const c = cfg_(), n = now_();
  return withBk_(id, (b, sh) => {
    if (b.st === '취소') throw new Error('이미 취소된 예약이에요.');
    if (!me.admin) {
      if (b.co !== me.co) throw new Error('우리 회사 예약만 취소할 수 있어요.');
      if (b.outAt || b.st === '노쇼') throw new Error('이미 끝난 예약은 취소할 수 없어요.');
      const left = dayDiff_(n.date, b.date) * 1440 + b.s - n.min;
      if (left < c.cutoff) throw new Error('시작 ' + dur_(c.cutoff) + ' 전까지만 취소할 수 있어요. 관리자에게 문의하세요.');
    }
    set_(sh, b.row, { st: '취소', cx: n.stamp, by: me.admin ? '관리자' : me.co });
  });
}

function apiCheckout(a, id, items, note) {
  const me = auth_(a, true);
  const c = cfg_(), n = now_();
  return withBk_(id, (b, sh) => {
    if (b.st === '취소') throw new Error('취소된 예약이에요.');
    if (b.outAt) throw new Error('이미 체크아웃했어요.');
    if (!me.admin && b.co !== me.co) throw new Error('우리 회사 예약만 체크아웃할 수 있어요.');
    if (dayDiff_(n.date, b.date) * 1440 + b.s - n.min > 0) throw new Error('예약 시작 시각 이후에 체크아웃할 수 있어요.');
    const ok = (Array.isArray(items) ? items : []).map(String).filter(x => c.checklist.indexOf(x) >= 0);
    set_(sh, b.row, { out: n.stamp, items: ok.join(', '), note: clean_(note, 300), by: me.admin ? '관리자' : me.co });
  });
}

function apiNoshow(a, id) {
  const me = auth_(a, true);
  if (!me.admin) throw new Error('관리자만 할 수 있어요.');
  const n = now_();
  return withBk_(id, (b, sh) => {
    if (b.st === '취소' || b.outAt) throw new Error('취소됐거나 체크아웃한 예약이에요.');
    if (dayDiff_(n.date, b.date) * 1440 + b.s - n.min > 0) throw new Error('시작 시각이 지나야 노쇼로 표시할 수 있어요.');
    set_(sh, b.row, { st: '노쇼', by: '관리자' });
  });
}

function apiMonth(a, ym) {
  const me = auth_(a, true);
  if (!me.admin) throw new Error('관리자만 볼 수 있어요.');
  ym = String(ym || '').slice(0, 7);
  return readBk_().filter(b => b.date.slice(0, 7) === ym).map(b => out_(b, me));
}

/* ---------- 내부 함수 (끝에 _ 가 붙은 함수는 화면에서 부를 수 없어요) ---------- */

function defCfg_() {
  const pin = String(Math.floor(100000 + Math.random() * 900000));
  return [
    ['운영시작', '08:00', '예약 가능한 첫 시각 (예: 08:00)'],
    ['운영종료', '20:00', '마지막 예약이 끝나야 하는 시각'],
    ['예약단위(분)', '30', '15, 30, 60 중 하나'],
    ['1회최대(분)', '240', '한 번에 예약할 수 있는 최대 시간'],
    ['청소시간(분)', '30', '예약이 끝난 뒤 다음 예약을 막는 시간. 0이면 없음'],
    ['예약가능일수', '14', '오늘부터 며칠 뒤까지 예약할 수 있는지'],
    ['회사별월한도(시간)', '0', '한 회사가 한 달에 쓸 수 있는 시간. 0이면 무제한'],
    ['취소마감(분전)', '60', '입주사가 직접 취소할 수 있는 마감 (시작 몇 분 전)'],
    ['공간', '외포장실', '여러 개면 쉼표로 구분: 외포장실 1, 외포장실 2 (이름을 바꾸면 이전 예약과 연결이 끊겨요)'],
    ['청소항목', '작업대·바닥 청소, 포장재·박스 잔여물 반출, 쓰레기 분리배출, 이물·파손 여부 확인, 전등·장비 전원 끄기', '체크아웃 때 확인할 항목. 쉼표로 구분'],
    ['공지', '', '예약 화면 맨 위에 보이는 안내문'],
    ['관리자PIN', pin, '관리 화면 비밀번호. 다른 사람에게 알려 주지 마세요']
  ];
}

function ensure_() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(S_CFG)) {
    const s = ss.insertSheet(S_CFG);
    const rows = [['항목', '값', '설명']].concat(defCfg_());
    s.getRange(1, 1, s.getMaxRows(), 3).setNumberFormat('@');
    s.getRange(1, 1, rows.length, 3).setValues(rows);
    s.getRange(1, 1, 1, 3).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 150); s.setColumnWidth(2, 320); s.setColumnWidth(3, 420);
  }
  if (!ss.getSheetByName(S_CO)) {
    const s = ss.insertSheet(S_CO);
    s.getRange(1, 1, s.getMaxRows(), 4).setNumberFormat('@');
    s.getRange(1, 1, 1, 4).setValues([['회사명', 'PIN', '사용', '메모']]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 200); s.setColumnWidth(4, 300);
  }
  if (!ss.getSheetByName(S_BK)) {
    const s = ss.insertSheet(S_BK);
    s.getRange(1, 1, s.getMaxRows(), BK_HEAD.length).setNumberFormat('@');
    s.getRange(1, 1, 1, BK_HEAD.length).setValues([BK_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
}

function sheet_(name) {
  ensure_();
  return SpreadsheetApp.getActive().getSheetByName(name);
}

function readKV_() {
  const s = sheet_(S_CFG), n = s.getLastRow() - 1, v = {};
  if (n < 1) return v;
  s.getRange(2, 1, n, 2).getDisplayValues().forEach(r => { if (r[0]) v[String(r[0]).trim()] = String(r[1]).trim(); });
  return v;
}

function cfg_() {
  const v = readKV_();
  const num = (k, d) => { const x = String(v[k] == null ? '' : v[k]).trim(); const n = Number(x); return x !== '' && isFinite(n) ? n : d; };
  const list = k => String(v[k] || '').split(/[,\n]/).map(x => x.trim()).filter(Boolean);
  let step = num('예약단위(분)', 30); if ([10, 15, 20, 30, 60].indexOf(step) < 0) step = 30;
  const open = toMin_(v['운영시작'] || '08:00'), close = toMin_(v['운영종료'] || '20:00');
  const rooms = list('공간');
  return {
    open, close: close > open ? close : open + 12 * 60, step,
    maxMin: Math.max(step, num('1회최대(분)', 240)),
    buffer: Math.max(0, num('청소시간(분)', 30)),
    advance: Math.min(90, Math.max(1, num('예약가능일수', 14))),
    quotaH: Math.max(0, num('회사별월한도(시간)', 0)),
    cutoff: Math.max(0, num('취소마감(분전)', 60)),
    rooms: rooms.length ? rooms : ['외포장실'],
    checklist: list('청소항목'),
    notice: String(v['공지'] || ''),
    adminPin: String(v['관리자PIN'] || '').trim()
  };
}

function pub_(c) {
  const o = Object.assign({}, c);
  delete o.adminPin;
  return o;
}

function companies_() {
  const s = sheet_(S_CO), n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, 3).getDisplayValues()
    .map(r => ({ name: String(r[0]).trim(), pin: String(r[1]).trim(), active: !/^(n|no|x|중지|아니오|미사용)$/i.test(String(r[2]).trim()) }))
    .filter(x => x.name);
}

function norm_(p) {
  p = String(p == null ? '' : p).trim();
  return /^\d+$/.test(p) ? String(Number(p)) : p;
}

function auth_(a, need) {
  if (!a) { if (need) throw new Error('로그인이 필요해요.'); return null; }
  const cache = CacheService.getScriptCache();
  const key = 'f:' + (a.admin ? '@admin' : String(a.co || '')).slice(0, 200);
  const f = Number(cache.get(key) || 0);
  if (f >= 5) throw new Error('비밀번호를 여러 번 틀렸어요. 10분 뒤에 다시 시도해 주세요.');
  let ok = null;
  if (a.admin) {
    const pin = cfg_().adminPin;
    if (pin && norm_(a.pin) === norm_(pin)) ok = { co: '', admin: true };
  } else {
    const x = companies_().find(r => r.name === a.co && r.active);
    if (x && x.pin && norm_(a.pin) === norm_(x.pin)) ok = { co: x.name, admin: false };
  }
  if (!ok) {
    cache.put(key, String(f + 1), 600);
    throw new Error(a.admin ? '관리자 PIN이 맞지 않아요.' : '회사 또는 PIN이 맞지 않아요.');
  }
  if (f) cache.remove(key);
  return ok;
}

function readBk_() {
  const s = sheet_(S_BK), n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, BK_HEAD.length).getDisplayValues().map((r, i) => ({
    row: i + 2, id: r[C.id], date: normDate_(r[C.date]), room: String(r[C.room]).trim(),
    s: toMin_(r[C.s]), e: toMin_(r[C.e]), co: String(r[C.co]).trim(), who: r[C.who], work: r[C.work],
    st: String(r[C.st]).trim() || '예약', at: r[C.at], cx: r[C.cx], outAt: r[C.out], items: r[C.items], note: r[C.note]
  })).filter(b => b.id && b.date);
}

function out_(b, me) {
  const own = !!(me && (me.admin || me.co === b.co));
  return {
    id: b.id, date: b.date, room: b.room, s: b.s, e: b.e, co: b.co,
    st: b.st === '취소' ? 'cx' : b.st === '노쇼' ? 'ns' : 'ok',
    who: own ? b.who : '', work: own ? b.work : '',
    out: b.outAt ? { at: b.outAt, items: own ? String(b.items || '').split(/,\s*/).filter(Boolean) : [], note: own ? b.note : '' } : null
  };
}

function withBk_(id, fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(S_BK);
    const b = readBk_().find(x => x.id === String(id));
    if (!b) throw new Error('예약을 찾을 수 없어요. 화면을 새로고침해 주세요.');
    fn(b, sh);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function set_(sh, row, o) {
  Object.keys(o).forEach(k => sh.getRange(row, C[k] + 1).setNumberFormat('@').setValue(o[k]));
}

function clean_(v, n) {
  let s = String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // 시트에서 수식으로 실행되지 않게
  return s;
}

function now_() {
  const d = new Date();
  return {
    date: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'),
    min: Number(Utilities.formatDate(d, TZ, 'H')) * 60 + Number(Utilities.formatDate(d, TZ, 'm')),
    stamp: Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm')
  };
}

function pad_(n) { return (n < 10 ? '0' : '') + n; }
function hm_(m) { return pad_(Math.floor(m / 60)) + ':' + pad_(m % 60); }
function toMin_(s) { const p = String(s || '').trim().split(':'); return Number(p[0]) * 60 + Number(p[1] || 0); }
function dur_(m) { const h = Math.floor(m / 60), r = m % 60; return ((h ? h + '시간' : '') + (r ? (h ? ' ' : '') + r + '분' : '')) || '0분'; }
function normDate_(s) {
  const m = String(s || '').trim().match(/^(\d{4})[-./]\s*(\d{1,2})[-./]\s*(\d{1,2})/);
  return m ? m[1] + '-' + pad_(Number(m[2])) + '-' + pad_(Number(m[3])) : '';
}
function addDays_(s, n) {
  const p = s.split('-').map(Number), d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.getUTCFullYear() + '-' + pad_(d.getUTCMonth() + 1) + '-' + pad_(d.getUTCDate());
}
function dayDiff_(a, b) {
  const f = s => { const p = s.split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]) / 864e5; };
  return f(b) - f(a);
}
