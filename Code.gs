/* HOKMA FC · 구글시트 서버 (Apps Script)
   처음 한 번 setup() 을 실행한 뒤 웹 앱으로 배포하세요. */
const TZ = 'Asia/Seoul';
const MUSIC = 'HOKMA FC 음악'; // 내 드라이브의 이 폴더에 넣은 mp3 가 배경음악이 됩니다
const TABLES = {
  members: ['id','name','role','status','birth','sex','num','pos','size','phone','guardianName','guardianPhone','guardianAgreedAt','consentAt','salt','hash'],
  events:  ['id','title','date','time','place','due','votes','came','fixed','created'],
  matches: ['id','date','time','home','opp','us','them','scorers'],
  money:   ['id','date','type','label','amount','member','year'],
  notices: ['id','date','text'],
  sessions:['token','member','expires'],
  settings:['key','value']
};
const JSONCOL = ['votes','came','fixed','scorers'];
const NUMCOL = ['us','them','amount','expires'];

/* ── 설치 ── */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), TABLES[name].length).setNumberFormat('@');
    TABLES[name].forEach((c, i) => { if (NUMCOL.indexOf(c) >= 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('0'); });
    sh.getRange(1, 1, 1, TABLES[name].length).setValues([TABLES[name]]);
    sh.setFrozenRows(1);
  });
  const s = read_('settings');
  const add = (key, value) => { if (!s.some(x => x.key === key)) s.push({ key: key, value: value }); };
  add('adminCode', code_(10));
  write_('settings', s);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('pepper')) props.setProperty('pepper', Utilities.getUuid() + Utilities.getUuid());
  musicFolder_() || DriveApp.getRootFolder().createFolder(MUSIC);
  Logger.log('설치 완료. settings 탭에서 adminCode(첫 관리자 코드)를 확인하세요.');
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('HOKMA FC')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL) // github.io 화면 안에 띄울 수 있게
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* ── 배경음악 (드라이브 폴더) ── */
function musicFolder_() {
  const it = DriveApp.getRootFolder().getFoldersByName(MUSIC);
  return it.hasNext() ? it.next() : null;
}
function songs_() {
  const list = [], folder = musicFolder_();
  if (!folder) return list;
  const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (/\.mp3$/i.test(f.getName())) list.push(f); }
  return list;
}

/* 배경음악이 안 나올 때 실행해 보세요: 찾은 노래 이름이 실행 로그에 나옵니다 */
function checkMusic() { Logger.log(songs_().map(f => f.getName())); }

/* ── 공통 ── */
const code_ = n => Utilities.getUuid().replace(/-/g, '').slice(0, n).toUpperCase();
const id_ = () => Utilities.getUuid().replace(/-/g, '').slice(0, 10);
const now_ = () => Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm");
const today_ = () => now_().slice(0, 10);
const fail_ = msg => { throw new Error(msg); };

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name) || fail_('먼저 setup() 을 실행해 주세요.'); }

function read_(name) {
  const cols = TABLES[name], v = sheet_(name).getDataRange().getValues();
  return v.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {};
    cols.forEach((c, i) => {
      let x = r[i] === undefined ? '' : r[i];
      if (NUMCOL.indexOf(c) >= 0) x = Number(x) || 0;
      else { x = String(x); if (x.charAt(0) === "'") x = x.slice(1); }
      if (JSONCOL.indexOf(c) >= 0) x = x ? JSON.parse(x) : null;
      o[c] = x;
    });
    return o;
  });
}

function write_(name, list) {
  const cols = TABLES[name], sh = sheet_(name);
  const rows = list.map(o => cols.map(c => {
    let x = o[c];
    if (NUMCOL.indexOf(c) >= 0) return Number(x) || 0;
    if (JSONCOL.indexOf(c) >= 0) return x ? JSON.stringify(x) : '';
    x = x === undefined || x === null ? '' : String(x);
    return /^[=+\-@']/.test(x) ? "'" + x : x; // 시트 수식으로 실행되지 않게
  }));
  const old = sh.getLastRow();
  // 나중에 추가된 member 칸: 다시 setup() 을 하지 않아도 되게 여기서 준비
  if (name === 'money') { sh.getRange(1, 6, sh.getMaxRows(), 2).setNumberFormat('@'); sh.getRange(1, 6, 1, 2).setValues([['member', 'year']]); }
  if (name === 'events') { sh.getRange(1, 10, sh.getMaxRows(), 1).setNumberFormat('@'); sh.getRange(1, 10, 1, 1).setValues([['created']]); }
  if (rows.length) sh.getRange(2, 1, rows.length, cols.length).setValues(rows);
  if (old > rows.length + 1) sh.getRange(rows.length + 2, 1, old - rows.length - 1, cols.length).clearContent();
}

const setting_ = key => (read_('settings').filter(x => x.key === key)[0] || {}).value || '';

function hash_(pw, salt) {
  const pepper = PropertiesService.getScriptProperties().getProperty('pepper');
  let x = salt + ':' + pw;
  for (let i = 0; i < 300; i++) x = Utilities.base64Encode(Utilities.computeHmacSha256Signature(x, pepper));
  return x;
}

/* 비밀번호·관리자 코드 대입 시도 막기 */
function tries_(key) { return Number(CacheService.getScriptCache().get(key)) || 0; }
function miss_(key, msg) { CacheService.getScriptCache().put(key, String(tries_(key) + 1), 600); fail_(msg); }

const clean_ = (x, max) => String(x === undefined || x === null ? '' : x).trim().slice(0, max || 100);
const isDate_ = x => /^\d{4}-\d{2}-\d{2}$/.test(x);
const oneOf_ = (x, list) => list.indexOf(x) >= 0 ? x : '';
const age_ = b => { const t = today_(); return Number(t.slice(0, 4)) - Number(b.slice(0, 4)) - (t.slice(5) < b.slice(5) ? 1 : 0); };
const start_ = e => e.date + 'T' + (e.time || '23:59');
const deadline_ = e => e.due && e.due < start_(e) ? e.due : start_(e);
const isManager_ = m => m.role === 'admin' || m.role === 'sub';

function profile_(m, v) {
  const birth = clean_(v.birth, 10);
  if (!isDate_(birth) || birth > today_()) fail_('생년월일을 확인해 주세요.');
  m.birth = birth;
  m.sex = oneOf_(v.sex, ['남', '여']) || fail_('성별을 선택해 주세요.');
  m.num = clean_(v.num, 2).replace(/\D/g, '');
  m.pos = oneOf_(v.pos, ['GK', 'CB', 'LB', 'RB', 'WB', 'DF', 'CDM', 'CM', 'CAM', 'LM', 'RM', 'MF', 'ST', 'CF', 'LW', 'RW', 'FW']);
  m.size = oneOf_(v.size, ['S', 'M', 'L', 'XL', '2XL','3XL','4XL','5XL']);
  m.phone = clean_(v.phone, 20);
}

function session_(memberId) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  const list = read_('sessions').filter(s => s.expires > Date.now());
  list.push({ token: token, member: memberId, expires: Date.now() + 30 * 864e5 });
  write_('sessions', list);
  return token;
}
function who_(token) {
  const s = read_('sessions').filter(x => x.token === token && x.expires > Date.now())[0];
  const me = s && read_('members').filter(m => m.id === s.member && m.status !== 'pending')[0];
  return me || null;
}
function dropSessions_(memberId) { write_('sessions', read_('sessions').filter(s => s.member !== memberId)); }

/* ── 연회비 ── */
const DEFAULT_FEE = 100000;
const DUES_FREE_AGE = 19; // 만 나이가 이 값 이하면 면제 (사람별 금액을 정하면 그 금액)
const won_ = x => Math.max(0, Math.min(1e8, Math.round(Number(x) || 0)));
function setSetting_(key, value) {
  const list = read_('settings').filter(x => x.key !== key);
  if (value !== '') list.push({ key: key, value: String(value) });
  write_('settings', list);
}
const year_ = y => /^20\d\d$/.test(String(y)) ? String(y) : today_().slice(0, 4);
/* 작년, 올해, 내년의 회비 현황 */
function duesYears_(members) {
  const now = Number(today_().slice(0, 4)), set = {}, money = read_('money'), out = {};
  read_('settings').forEach(x => set[x.key] = x.value);
  [now - 1, now, now + 1].forEach(y => out[y] = dues_(String(y), members, set, money));
  return out;
}
function dues_(y, members, set, money) {
  const paid = {}, out = {};
  money.forEach(x => { if (x.member && x.type === 'in' && (x.year || x.date.slice(0, 4)) === y) paid[x.member] = (paid[x.member] || 0) + x.amount; });
  const annual = set['fee:' + y] ? Number(set['fee:' + y]) : DEFAULT_FEE;
  members.forEach(m => {
    const own = set['fee:' + y + ':' + m.id];
    const fee = own ? Number(own) : (m.birth && age_(m.birth) <= DUES_FREE_AGE ? 0 : annual);
    out[m.id] = { fee: fee, paid: paid[m.id] || 0, own: !!own };
  });
  return { fee: annual, list: out };
}

/* 역할에 따라 보내는 정보를 걸러 냅니다 */
function state_(me) {
  const mgr = isManager_(me);
  const members = read_('members').filter(m => mgr || m.status !== 'pending').map(m => {
    const o = { id: m.id, name: m.name, role: m.role || 'member', status: m.status, num: m.num, pos: m.pos, size: m.size, sex: m.sex, joined: !!m.hash };
    if (mgr || m.id === me.id) { o.birth = m.birth; o.phone = m.phone; }
    if (mgr && m.guardianName) o.guardian = { name: m.guardianName, phone: m.guardianPhone, agreedAt: m.guardianAgreedAt };
    return o;
  });
  const d = duesYears_(read_('members').filter(m => m.status !== 'pending' && (mgr || m.id === me.id)));
  return {
    me: me.id, members: members,
    events: read_('events').map(e => ({ id: e.id, title: e.title, date: e.date, time: e.time, place: e.place, due: e.due, votes: e.votes || {}, came: e.came || {}, fixed: e.fixed, created: e.created, closed: false, attendees: [] })),
    matches: read_('matches').map(m => ({ id: m.id, date: m.date, time: m.time, home: m.home, opp: m.opp, us: m.us, them: m.them, scorers: m.scorers || {} })),
    money: mgr ? read_('money') : [], dues: d, year: today_().slice(0, 4), notices: read_('notices')
  };
}

/* ── 화면에서 부르는 유일한 함수 ── */
function api(action, token, args) {
  // 보기만 하는 요청은 줄을 세우지 않아 여러 명이 열어도 덜 느립니다
  const lock = ['boot', 'songs', 'song', 'info'].indexOf(action) >= 0 ? null : LockService.getScriptLock();
  if (lock) lock.waitLock(20000);
  try {
    const r = handle_(action, token, args || {});
    SpreadsheetApp.flush();
    return r;
  } catch (e) {
    return { error: e.message };
  } finally {
    if (lock) lock.releaseLock();
  }
}

function handle_(action, token, a) {
  if (action === 'signup') return signup_(a);
  if (action === 'login') return login_(a);
  // 관리자가 이미 있으면 가입 화면에서 관리자 코드 칸을 숨깁니다
  if (action === 'info') return { hasAdmin: read_('members').some(m => m.role === 'admin' && m.hash) };

  // 노래는 로그인 전에도 들을 수 있고, 음악 폴더 안의 파일만 보냅니다
  if (action === 'songs') return { songs: songs_().map(f => f.getId()) };
  if (action === 'song') {
    const f = songs_().filter(x => x.getId() === a.id)[0] || fail_('노래를 찾지 못했습니다.');
    return { data: Utilities.base64Encode(f.getBlob().getBytes()) };
  }

  const me = who_(token);
  if (!me) return { logout: true };
  const mgr = isManager_(me);
  const need = ok => { if (!ok) fail_('권한이 없습니다.'); };
  const find = (list, id) => list.filter(x => x.id === id)[0] || fail_('이미 삭제된 항목입니다. 화면을 새로 열어 주세요.');
  const drop = (table, id) => write_(table, read_(table).filter(x => x.id !== id));
  // id 가 있으면 수정, 없으면 추가
  const upsert = (table, values) => {
    const list = read_(table);
    if (a.id) Object.assign(find(list, a.id), values);
    else list.push(Object.assign({ id: id_() }, values));
    write_(table, list);
  };
  const editEvent = fn => { const list = read_('events'); fn(find(list, a.id)); write_('events', list); };

  switch (action) {
    case 'boot': break;
    case 'logout': write_('sessions', read_('sessions').filter(s => s.token !== token)); return { logout: true };

    case 'vote': editEvent(e => {
      if (now_() >= deadline_(e)) fail_('투표가 마감되었습니다.');
      e.votes = e.votes || {}; e.votes[me.id] = oneOf_(a.v, ['y', 'm', 'n']) || fail_('잘못된 값입니다.');
    }); break;
    case 'came': editEvent(e => {
      if (e.date !== today_()) fail_('경기 당일에만 체크할 수 있습니다.');
      e.came = e.came || {};
      const on = !e.came[me.id];
      if (on) e.came[me.id] = true; else delete e.came[me.id];
      if (e.fixed) e.fixed = e.fixed.filter(x => x !== me.id).concat(on ? [me.id] : []);
    }); break;
    case 'fix': need(mgr); editEvent(e => {
      if (now_() < start_(e)) fail_('경기 시작 후에 수정할 수 있습니다.');
      e.fixed = (a.who || []).map(String);
    }); break;
    case 'saveEvent': {
      need(mgr);
      if (!isDate_(a.date)) fail_('날짜를 확인해 주세요.');
      upsert('events', { title: clean_(a.title) || fail_('제목을 입력해 주세요.'), date: a.date, time: clean_(a.time, 5), place: clean_(a.place), due: clean_(a.due, 16), ...(a.id ? {} : { created: today_() }) });
      break;
    }
    case 'delEvent': need(mgr); drop('events', a.id); break;

    case 'saveMember': {
      const list = read_('members');
      const m = a.id ? find(list, a.id) : { id: id_(), role: 'member' };
      const self = m.id === me.id;
      need(self || (mgr && (m.role !== 'admin' || me.role === 'admin')));
      const name = clean_(a.name, 20) || fail_('이름을 입력해 주세요.');
      if (list.some(x => x.id !== m.id && x.name === name)) fail_('같은 이름이 있습니다. 뒤에 A, B를 붙여 주세요.');
      m.name = name;
      profile_(m, a);
      if (a.role && me.role === 'admin' && !self) m.role = oneOf_(a.role, ['member', 'sub']) || 'member';
      if (!a.id) list.push(m);
      if (a.resetPw && mgr && !self) { m.hash = ''; m.salt = ''; dropSessions_(m.id); }
      write_('members', list);
      break;
    }
    case 'approve': {
      need(mgr);
      const list = read_('members'); find(list, a.id).status = ''; write_('members', list);
      break;
    }
    case 'delMember': {
      const t = find(read_('members'), a.id);
      need(mgr && t.id !== me.id && (t.role !== 'admin' || me.role === 'admin'));
      drop('members', a.id); dropSessions_(a.id);
      break;
    }
    case 'password': {
      const list = read_('members'), m = find(list, me.id), key = 'pw:' + me.id;
      if (tries_(key) >= 5) fail_('10분 뒤에 다시 시도해 주세요.');
      if (hash_(String(a.old), m.salt) !== m.hash) miss_(key, '지금 비밀번호가 맞지 않습니다.');
      if (String(a.pw).length < 6) fail_('새 비밀번호는 6자 이상이어야 합니다.');
      m.salt = id_(); m.hash = hash_(String(a.pw), m.salt);
      write_('members', list); dropSessions_(me.id);
      return { token: session_(me.id), state: state_(m), message: '비밀번호를 바꿨습니다.' };
    }
    case 'withdraw': {
      if (me.role === 'admin') fail_('관리자는 탈퇴할 수 없습니다. 시트 담당자에게 문의하세요.');
      drop('members', me.id); dropSessions_(me.id);
      return { logout: true };
    }

    case 'saveMatch': {
      const n = x => Math.max(0, Math.min(99, Math.floor(Number(x) || 0)));
      const list = read_('matches');
      list.push({ id: id_(), date: today_(), time: now_().slice(11), home: clean_(a.home, 20) || 'HOKMA', opp: clean_(a.opp, 20) || '상대팀', us: n(a.us), them: n(a.them), scorers: {} });
      write_('matches', list);
      break;
    }
    case 'delMatch': need(mgr); drop('matches', a.id); break;
    case 'myGoal': {
      const list = read_('matches'), x = find(list, a.id);
      const side = oneOf_(a.side, ['home', 'opp']) || fail_('잘못된 값입니다.');
      const g = Math.max(0, Math.floor(Number(a.goals) || 0)), as = Math.max(0, Math.floor(Number(a.assists) || 0));
      x.scorers = x.scorers || {};
      const score = side === 'home' ? x.us : x.them;
      const others = k => Object.keys(x.scorers).filter(i => i !== me.id && x.scorers[i].side === side).reduce((s, i) => s + (x.scorers[i][k] || 0), 0);
      if (g + as > score || g + others('goals') > score || as + others('assists') > score) fail_('팀 점수를 넘을 수 없습니다.');
      if (g || as) x.scorers[me.id] = { side: side, goals: g, assists: as };
      else if (x.scorers[me.id] && x.scorers[me.id].side === side) delete x.scorers[me.id];
      write_('matches', list);
      break;
    }

    case 'saveMoney': {
      need(mgr);
      if (!isDate_(a.date)) fail_('날짜를 확인해 주세요.');
      const type = oneOf_(a.type, ['in', 'out']) || 'in', amount = Math.abs(Math.round(Number(a.amount) || 0));
      const year = year_(a.year || a.date.slice(0, 4));
      let label = clean_(a.label), member = type === 'in' ? clean_(a.member, 20) : '';
      if (member) {
        const m = read_('members').filter(x => x.id === member)[0];
        const old = a.id && read_('money').filter(x => x.id === a.id)[0];
        if (m) label = year + '년 회비 · ' + m.name;
        else if (old && old.member === member) label = old.label; // 탈퇴한 사람의 옛 내역
        else fail_('회원을 선택해 주세요.');
        if (!amount) fail_('금액을 입력해 주세요.');
      }
      upsert('money', { date: a.date, type: type, label: label || fail_('내용을 입력해 주세요.'), amount: amount, member: member, year: member ? year : '' });
      break;
    }
    case 'fee': need(mgr); if (clean_(a.amount) === '') fail_('금액을 입력해 주세요.'); setSetting_('fee:' + year_(a.year), String(won_(a.amount))); break;
    case 'memberFee': {
      need(mgr);
      const m = find(read_('members'), a.id), x = clean_(a.amount, 10);
      // 빈칸이면 기본 금액, 0 이면 면제
      setSetting_('fee:' + year_(a.year) + ':' + m.id, x === '' ? '' : String(won_(x)));
      break;
    }
    case 'delMoney': need(mgr); drop('money', a.id); break;
    case 'saveNotice': {
      need(mgr);
      const text = clean_(a.text, 1000) || fail_('내용을 입력해 주세요.');
      upsert('notices', a.id ? { text: text } : { text: text, date: today_() });
      break;
    }
    case 'delNotice': need(mgr); drop('notices', a.id); break;
    default: fail_('알 수 없는 요청입니다.');
  }
  return { state: state_(read_('members').filter(m => m.id === me.id)[0]) };
}

function signup_(a) {
  const list = read_('members');
  const name = clean_(a.name, 20) || fail_('이름을 입력해 주세요.');
  const pw = String(a.p || '');
  if (pw.length < 6) fail_('비밀번호는 6자 이상이어야 합니다.');
  if (!a.agree) fail_('개인정보 수집·이용에 동의해 주세요.');
  let m = list.filter(x => x.name === name)[0];
  if (m && m.hash) fail_('이미 가입된 이름입니다. 동명이인은 이름 뒤에 A, B를 붙여 주세요.');
  if (m && m.birth !== a.birth) fail_('등록된 선수 정보와 다릅니다. 운영진에게 문의해 주세요.');
  const isNew = !m;
  if (isNew) m = { id: id_(), role: 'member' };
  const keepPhone = m.phone;
  m.name = name;
  profile_(m, a);
  m.phone = m.phone || keepPhone || '';

  // 첫 관리자는 관리자 코드를 아는 사람만
  const adminCode = clean_(a.adminCode).toUpperCase();
  if (adminCode) {
    if (tries_('admin') >= 20) fail_('10분 뒤에 다시 해 주세요.');
    if (list.some(x => x.role === 'admin' && x.hash)) fail_('관리자가 이미 있습니다. 관리자 코드는 비워 주세요.');
    if (adminCode !== setting_('adminCode').toUpperCase()) miss_('admin', '관리자 코드가 맞지 않습니다.');
    m.role = 'admin';
  }
  if (age_(m.birth) < 14) {
    const gname = clean_(a.gname, 20), gphone = clean_(a.gphone, 20);
    if (!gname || gphone.replace(/\D/g, '').length < 9 || !a.gok) fail_('만 14세 미만은 보호자 이름, 연락처, 동의가 필요합니다.');
    m.guardianName = gname; m.guardianPhone = gphone; m.guardianAgreedAt = today_();
    m.status = 'pending'; // 운영진이 보호자에게 확인한 뒤 승인
  }
  m.consentAt = today_();
  m.salt = id_(); m.hash = hash_(pw, m.salt);
  if (isNew) list.push(m);
  write_('members', list);
  if (m.status === 'pending') return { message: '가입 신청을 받았습니다. 운영진이 보호자께 확인한 뒤 로그인할 수 있어요.', toLogin: true };
  return { token: session_(m.id), state: state_(m) };
}

function login_(a) {
  const name = clean_(a.n, 20), key = 'login:' + name;
  if (tries_(key) >= 5) fail_('여러 번 틀렸습니다. 10분 뒤에 다시 해 주세요.');
  const m = read_('members').filter(x => x.name === name)[0];
  if (!m || !m.hash || hash_(String(a.p || ''), m.salt) !== m.hash) miss_(key, '이름 또는 비밀번호가 맞지 않습니다.');
  if (m.status === 'pending') fail_('운영진의 보호자 확인을 기다리고 있습니다.');
  return { token: session_(m.id), state: state_(m) };
}
