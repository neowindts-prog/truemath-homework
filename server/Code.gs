/* 트루매쓰 숙제앱 - 서버 코드 (Apps Script의 Code.gs에 통째로 붙여넣기) */
const TZ = 'Asia/Seoul';
const HEADS = {
  '반': ['반', '수업요일'],
  '학생': ['이름', '전화번호', '반', '학교', '부를이름', '사용', '등록일', '코드'],
  '제출': ['제출ID', '제출시각', '코드', '이름', '수업일', '질문', '메모', '사진', '해결한질문', '반'],
  '기록': ['시각', '종류', '코드', '수업일', '점수', '반'],
  '대화': ['시각', '방', '코드', '제목', '보낸이', '내용', '사진'],
  '알림': ['시각', '알림ID', '코드', '문구', '방'],
  '구독': ['시각', '코드', '주소'],
  '설정': ['항목', '값'],
  '얼굴': ['코드', '사진'],
  '오류': ['시각', '코드', '이름', '어디서', '내용', '사진', '기기']
};
const DEFAULTS = [
  ['마감일수', '2'],
  ['독촉문구1', '{이름} 아직 숙제를 제출하지 않았어. 얼릉 숙제 찍고 질문 보내줘'],
  ['독촉문구2', '{이름}, 아까 말했는데 숙제가 아직도 안 왔어! 미루지 말고 지금 숙제 찍고 질문까지 보내줘.'],
  ['독촉문구3', '{이름}, 벌써 {횟수}번째 말하는 거야. 선생님 계속 기다리고 있어. 다른 거 멈추고 지금 당장 숙제 올려!'],
  ['선생님링크', ''],
  ['학생링크', ''],
  ['점수_제시간', '10'],
  ['점수_하루이상일찍', '3'],
  ['점수_늦음', '3'],
  ['점수_질문', '2'],
  ['점수_연속최대', '5'],
  ['점수_오답노트', '3'],
  ['점수_가산', '3'],
  ['점수판이름', '상위3'],
  ['정식시작일', '']
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('숙제앱')
    .addItem('1. 처음 설정', 'setup')
    .addItem('2. 링크 만들기', 'makeLinks')
    .addToUi();
}

function setup() {
  const ui = SpreadsheetApp.getUi();
  init_();
  ui.alert('설정 완료! [반] 시트에 반과 수업요일(예: 일 또는 월,목)을, [학생] 시트에 이름, 전화번호, 반을 적어주세요. 여러 반을 들으면 쉼표로 이어 적습니다.');
}

function makeLinks() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const ask = function (text, key) {
    const old = props.getProperty(key);
    const r = ui.prompt(text + (old ? '\n(비워 두면 지금 값 유지: ' + old + ')' : ''));
    return r.getSelectedButton() === ui.Button.OK ? (r.getResponseText().trim() || old || '') : null;
  };
  const exec = ask('1/2. Apps Script 웹 앱 주소 (/exec 로 끝남)를 붙여넣어 주세요.', 'EXEC');
  if (exec === null) return;
  if (!/^https:\/\/script\.google\.com\/.*\/s\/[\w-]+\/exec$/.test(exec)) { ui.alert('주소가 /exec 로 끝나는지 확인해 주세요.'); return; }
  const app = ask('2/2. 숙제앱 주소 (예: https://truemath-hw.pages.dev)를 붙여넣어 주세요.', 'APP');
  if (app === null) return;
  if (!/^https:\/\/[^\s?#]+$/.test(app) || /script\.google/.test(app)) { ui.alert('https:// 로 시작하는 숙제앱 주소를 넣어주세요.'); return; }
  saveUrl_(exec, app);
  ui.alert('완료! 선생님 링크는 [설정] 시트에, 학생 링크는 [설정] 시트에, 학생은 휴대폰 번호 뒤 8자리로 들어옵니다.');
}

function doGet() {
  return ContentService.createTextOutput('트루매쓰 숙제앱 서버가 켜져 있습니다. 학생은 받은 링크로 들어와 주세요.');
}

/* 숙제앱(PWA)이 보내는 요청을 받는 곳 */
/* 요청 하나를 처리하는 동안 같은 시트를 두 번 읽지 않게 기억해 둔다. 쓰거나 잠그면 잊는다. */
let MEMO = null;
function doPost(e) {
  let out;
  MEMO = {};
  try {
    const b = JSON.parse(e.postData.contents);
    out = { ok: true, data: api(b.action, b.key, b.arg) };
  } catch (x) {
    out = { ok: false, error: String((x && x.message) || x) };
  }
  MEMO = null;
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* 화면에서 부르는 유일한 입구. 여기서 누구인지 먼저 확인한다. */
function api(action, key, arg) {
  arg = arg || {};
  if (action === 'login') return login_(arg);
  const me = who_(key);
  if (!me) throw new Error('로그인이 필요합니다.');
  if (action === 'load') { if (!me.teacher && arg.app) installed_(me.student['코드']); return me.teacher ? loadTeacher_() : loadStudent_(me.student); }
  if (action === 'view') return viewPhoto_(me, arg.id);
  if (action === 'photo') return savePhoto_(me, arg);
  if (action === 'say') return say_(me, arg);
  if (action === 'oops') return oops_(me, arg);
  const box = me.teacher ? BOSS : me.student['코드'];
  if (action === 'sub') return subscribe_(box, arg);
  if (action === 'inbox') return notices_(box, 1, 5);
  if (me.teacher) {
    if (action === 'check') return check_(arg);
    if (action === 'notify') return notify_(arg);
    if (action === 'student') return saveStudent_(arg);
    if (action === 'leave') return leave_(arg);
    if (action === 'class') return saveClass_(arg);
    if (action === 'solve') return solve_(arg);
    if (action === 'log') return log_(arg);
    if (action === 'unlog') return unlog_(arg);
    if (action === 'note') return note_(arg);
    if (action === 'rename') return rename_(arg);
    if (action === 'history') return history_(arg);
    if (action === 'faces') return faces_();
    if (action === 'face') return saveFaces_(arg);
  } else {
    if (action === 'submit') return submit_(me.student, arg);
    if (action === 'unsub') return unsubscribe_(me.student, arg);
  }
  throw new Error('할 수 없는 작업입니다.');
}

/* ---------- 내부 함수 (이름 끝에 _ 가 있으면 밖에서 부를 수 없음) ---------- */
/* 알림과 구독 시트에서 선생님 본인을 가리키는 이름 */
const BOSS = '선생님';
function book_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function token_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); }
function clean_(s, n) { return String(s == null ? '' : s).replace(/^[\s=+@]+/, '').trim().slice(0, n); }
function addDays_(d, n) {
  const p = d.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2] + n)).toISOString().slice(0, 10);
}
function dow_(d) { return '일월화수목금토'.charAt(new Date(d + 'T00:00:00Z').getUTCDay()); }

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  if (MEMO) MEMO = {};
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}

function init_() {
  const b = book_();
  Object.keys(HEADS).forEach(function (n) {
    let s = b.getSheetByName(n);
    if (!s) s = b.insertSheet(n);
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, s.getMaxRows(), HEADS[n].length).setNumberFormat('@');
      s.getRange(1, 1, 1, HEADS[n].length).setValues([HEADS[n]]).setFontWeight('bold');
      s.setFrozenRows(1);
    }
    s.getRange(1, 1, 1, HEADS[n].length).setValues([HEADS[n]]);
  });
  const have = settings_();
  DEFAULTS.forEach(function (r) { if (!(r[0] in have)) add_('설정', r); });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TEACHER')) props.setProperty('TEACHER', token_());
  if (!props.getProperty('FOLDER')) props.setProperty('FOLDER', DriveApp.createFolder('트루매쓰 숙제 사진').getId());
}

function rows_(name) {
  if (!MEMO) return read_(name);
  return (MEMO[name] = MEMO[name] || read_(name)).map(function (r) { return Object.assign({}, r); });
}
function read_(name) {
  const s = book_().getSheetByName(name);
  if (!s) return [];
  const last = s.getLastRow();
  if (last < 2) return [];
  const h = HEADS[name];
  return s.getRange(2, 1, last - 1, h.length).getDisplayValues().map(function (r, i) {
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = String(r[j]).trim(); });
    return o;
  });
}
function add_(name, values) {
  if (MEMO) delete MEMO[name];
  let s = book_().getSheetByName(name);
  if (!s) {
    s = book_().insertSheet(name);
    s.getRange(1, 1, 1, HEADS[name].length).setNumberFormat('@').setValues([HEADS[name]]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  s.getRange(s.getLastRow() + 1, 1, 1, values.length).setNumberFormat('@').setValues([values]);
}
function cut_(name, row) { if (MEMO) delete MEMO[name]; book_().getSheetByName(name).deleteRow(row); }
function put_(name, row, col, v) {
  if (MEMO) delete MEMO[name];
  book_().getSheetByName(name).getRange(row, HEADS[name].indexOf(col) + 1).setNumberFormat('@').setValue(v);
}
function settings_() {
  const o = {};
  rows_('설정').forEach(function (r) { o[r['항목']] = r['값']; });
  return o;
}
function lag_() {
  const n = parseInt(settings_()['마감일수'], 10);
  return n >= 0 && n < 7 ? n : 2;
}

function saveUrl_(exec, app) {
  init_();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('EXEC', exec);
  props.setProperty('APP', app);
  const url = app.replace(/\/$/, '') + '/?a=' + exec.split('/s/')[1].split('/')[0];
  props.setProperty('URL', url);
  rows_('설정').forEach(function (r) {
    if (r['항목'] === '선생님링크') put_('설정', r._row, '값', url + '&s=' + props.getProperty('TEACHER'));
    if (r['항목'] === '학생링크') put_('설정', r._row, '값', url);
  });
  students_(true);
}

/* 학생 명단. 새로 적은 학생에게는 코드를 자동으로 붙인다. */
function students_(fill) {
  let list = rows_('학생').filter(function (r) { return r['이름']; });
  if (fill && list.some(function (r) { return !r['코드'] || !r['등록일']; })) {
    locked_(function () {
      list = rows_('학생').filter(function (r) { return r['이름']; });
      list.forEach(function (r) {
        if (!r['코드']) put_('학생', r._row, '코드', r['코드'] = token_());
        if (!r['등록일']) put_('학생', r._row, '등록일', r['등록일'] = today_());
      });
    });
  }
  return list.filter(function (r) { return r['사용'] !== '쉼'; });
}

/* 로그인 열쇠 = 학생 코드 + 전화번호로 만든 도장. 시트에서 전화번호를 바꾸면 기존 로그인은 모두 풀린다. */
function phone_(v) { const d = String(v || '').replace(/\D/g, ''); return d.length >= 8 ? d.slice(-8) : ''; }
/* 학생 한 명이 여러 반을 들으면 반마다 한 줄로 펼친다 */
function enroll_(list) {
  const days = {}, out = [], began = {}, added = {};
  /* 앱에서 반을 추가하면 '수강' 기록을 남긴다. 그 날짜 전에 마감된 수업은 안 낸 것으로 세지 않는다. */
  rows_('기록').forEach(function (r) { if (r['종류'] === '수강') began[r['코드'] + '@' + r['반']] = r['수업일'];
    /* 새로 생긴 요일은 바꾼 날부터만 센다 */
    if (r['종류'] === '요일') r['코드'].split('').forEach(function (d) { (added[r['반']] = added[r['반']] || {})[d] = r['수업일']; });
  });
  rows_('반').forEach(function (r) { days[r['반']] = r['수업요일']; });
  list.forEach(function (s) {
    s['반'].split(',').map(function (x) { return x.trim(); }).filter(String).forEach(function (c) {
      out.push({ s: s, code: s['코드'], name: s['이름'], cls: c, days: days[c] || '', fresh: added[c] || {}, since: [s['등록일'], began[s['코드'] + '@' + c] || ''].sort()[1] });
    });
  });
  return out;
}
function stamp_(s) {
  const t = s['코드'] + phone_(s['전화번호']) + PropertiesService.getScriptProperties().getProperty('TEACHER');
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t).map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('').slice(0, 32);
}
function who_(key) {
  key = String(key || '');
  if (key.length < 30) return null;
  if (key === PropertiesService.getScriptProperties().getProperty('TEACHER')) return { teacher: true };
  const p = key.split('-');
  const s = p.length === 2 && students_(false).filter(function (r) { return r['코드'] && r['코드'] === p[0]; })[0];
  return s && stamp_(s) === p[1] ? { student: s } : null;
}
function login_(a) {
  const num = String(a.phone || '').replace(/\D/g, ''), cache = CacheService.getScriptCache();
  if (num.length !== 8) throw new Error('010 뒤의 숫자 8개를 모두 눌러주세요.');
  /* 번호를 마구 넣어보는 것을 막는다: 10분에 60번 넘게 틀리면 잠시 멈춤 */
  const n = Number(cache.get('fails') || 0);
  if (n >= 60) throw new Error('잠시 로그인을 멈췄습니다. 10분 뒤에 다시 해주세요.');
  const hit = students_(false).filter(function (r) { return r['코드'] && phone_(r['전화번호']) === num; });
  if (hit.length !== 1) {
    cache.put('fails', String(n + 1), 600);
    throw new Error(hit.length ? '같은 번호가 두 명입니다. 선생님께 말씀해 주세요.' : '등록된 번호가 아닙니다. 선생님께 말씀해 주세요.');
  }
  locked_(function () { add_('기록', [now_(), '로그인', hit[0]['코드'], today_(), '', '']); });
  return hit[0]['코드'] + '-' + stamp_(hit[0]);
}

/* 홈 화면에 설치한 앱으로 처음 들어온 때를 한 번만 적는다 */
function installed_(code) {
  const had = function () { return rows_('기록').some(function (r) { return r['종류'] === '설치' && r['코드'] === code; }); };
  if (!had()) locked_(function () { if (!had()) add_('기록', [now_(), '설치', code, today_(), '', '']); });
}

function nextLessons_(days, n) {
  const out = [];
  for (let i = 0, d = today_(); i < 15 && out.length < n; i++, d = addDays_(d, 1)) {
    if (days.indexOf(dow_(d)) >= 0) out.push(d);
  }
  return out;
}
function sub_(r) {
  const list = function (s) { return s ? s.split('\n').filter(String) : []; };
  return {
    id: r['제출ID'], at: r['제출시각'], code: r['코드'], cls: r['반'], lesson: r['수업일'], memo: r['메모'],
    questions: list(r['질문']), solved: list(r['해결한질문']), photos: r['사진'] ? r['사진'].split(',') : []
  };
}

function logs_() {
  return rows_('기록').map(function (r) {
    return { at: r['시각'], type: r['종류'], code: r['코드'], cls: r['반'], lesson: r['수업일'], pts: Number(r['점수']) || 0 };
  });
}
function talks_(from, code) {
  return rows_('대화').filter(function (r) { return r['시각'] >= from && (!code || r['코드'] === code); }).map(function (r) {
    return { at: r['시각'], room: r['방'], code: r['코드'], title: r['제목'], who: r['보낸이'], text: r['내용'],
      photos: r['사진'].split(',').filter(function (x) { return x && x.indexOf(':') < 0; }), clips: r['사진'].split(',').filter(function (x) { return x.indexOf(':') > 0; }) };
  });
}
function points_(set) {
  const g = function (k, d) { const n = parseInt(set['점수_' + k], 10); return isNaN(n) ? d : n; };
  return { ontime: g('제시간', 10), early: g('하루이상일찍', 3), late: g('늦음', 3), ask: g('질문', 2), note: g('오답노트', 3), streak: g('연속최대', 5), extra: g('가산', 3) };
}

/* 학생 한 명의 수업별 기록. k: ok 제때, late 늦음, miss 안 냄, skip 제외, wait 마감 전이거나 연습 기간
   note: 1 완료, 0 안 함, null 그 반이 그날 오답노트 검사를 하지 않음 */
function hist_(s, subs, logs, set, from) {
  const lag = lag_(), today = today_(), begin = set['정식시작일'] || '', out = [];
  const mine = subs.filter(function (x) { return x.code === s.code && x.cls === s.cls; });
  const notes = logs.filter(function (x) { return x.type === '오답노트' && x.cls === s.cls; });
  const skips = logs.filter(function (x) { return x.type === '제외' && x.code === s.code && x.cls === s.cls; });
  for (let d = [s.since || today, from].sort()[1]; d <= addDays_(today, 7); d = addDays_(d, 1)) {
    const sub = mine.filter(function (x) { return x.lesson === d; })[0], due = addDays_(d, -lag), trial = due < begin;
    const on = s.days.indexOf(dow_(d)) >= 0 && (due >= (s.since || '') || trial) && due >= (s.fresh[dow_(d)] || '');
    if (!sub && !on) continue;
    const skip = skips.some(function (x) { return x.lesson === d; });
    const k = sub ? (sub.at.slice(0, 10) > due ? 'late' : 'ok') : skip ? 'skip' : today > due && !trial ? 'miss' : 'wait';
    if (d > today && k === 'wait' && today <= due) continue;
    const day = notes.filter(function (x) { return x.lesson === d; }), did = day.some(function (x) { return x.code === s.code; });
    out.push({ l: d, k: k, at: sub ? sub.at : '', note: did ? 1 : day.length && k !== 'skip' ? 0 : null });
  }
  return out;
}
/* 반 평균은 숫자만 보낸다. 다른 학생이 냈는지 안 냈는지는 학생 앱에 보내지 않는다. */
function average_(lists, trial) {
  /* 마감이 지난 수업만 센다. 아직 낼 수 있는 숙제를 세면 먼저 낸 학생만 잡혀 평균이 부풀려진다 */
  const edge = addDays_(today_(), lag_()), all = [].concat.apply([], lists).filter(function (r) { return r.l < edge; }), pc = function (on, of) { return of.length ? Math.round(of.filter(on).length / of.length * 100) : null; };
  return {
    /* 연습 기간에는 안 낸 것을 세지 않으므로 숙제 평균을 내지 않는다 */
    hw: trial ? null : pc(function (r) { return r.k !== 'miss'; }, all.filter(function (r) { return r.k !== 'skip' && r.k !== 'wait'; })),
    note: pc(function (r) { return r.note; }, all.filter(function (r) { return r.note !== null; }))
  };
}
/* 선생님이 학생 한 명의 처음부터 지금까지 기록을 볼 때 */
function history_(a) {
  const s = students_(false).filter(function (r) { return r['코드'] && r['코드'] === a.code; }), all = rows_('제출').map(sub_), logs = logs_(), set = settings_();
  if (!s.length) throw new Error('학생을 찾을 수 없습니다. 새로고침해 주세요.');
  return enroll_(s).map(function (e) { return { cls: e.cls, rows: hist_(e, all, logs, set, '') }; });
}

/* 반별 점수판. 점수는 저장하지 않고 제출 기록에서 매번 새로 계산한다. 매달 0점에서 다시 시작. */
function board_(mates, subs, logs, set) {
  const p = points_(set), lag = lag_(), today = today_();
  const nexts = mates.map(function (s) { return nextLessons_(s.days, 1)[0]; }).filter(String).sort();
  const month = (nexts[0] || today).slice(0, 7);
  const list = mates.map(function (s) {
    const o = { code: s.code, name: s.name, pts: 0, streak: 0, ontime: 0, extra: 0, notes: 0 };
    const start = [s.since || today, addDays_(today, -63)].sort()[1];
    for (let d = start; d <= addDays_(today, 14); d = addDays_(d, 1)) {
      const mine = subs.filter(function (x) { return x.code === o.code && x.cls === s.cls && x.lesson === d; });
      const due = addDays_(d, -lag), first = mine.length ? mine[0].at.slice(0, 10) : '';
      let got = 0;
      if (!mine.length && (s.days.indexOf(dow_(d)) < 0 || due < (s.fresh[dow_(d)] || ''))) continue;
      if (!mine.length) {
        const skip = logs.some(function (x) { return x.type === '제외' && x.code === o.code && x.cls === s.cls && x.lesson === d; });
        /* 정식 시작일 전에 마감된 숙제는 안 내도 연속 기록이 끊기지 않는다 */
        if (!skip && today > due && due >= (set['정식시작일'] || '')) o.streak = 0;
        continue;
      }
      if (first <= due) {
        o.streak++;
        got = p.ontime + (first < due ? p.early : 0) + Math.min(o.streak - 1, p.streak);
      } else { o.streak = 0; got = p.late; }
      if (mine.some(function (x) { return x.questions.length; })) got += p.ask;
      if (d.slice(0, 7) === month) { o.pts += got; if (first <= due) o.ontime++; }
    }
    logs.forEach(function (x) { if (x.type === '가산' && x.code === o.code && x.cls === s.cls && x.lesson.slice(0, 7) === month) o.extra += x.pts; });
    /* 수업 때 오답노트 검사를 받으면 숙제를 냈는지와 상관없이 더한다 */
    logs.forEach(function (x) { if (x.type === '오답노트' && x.code === o.code && x.cls === s.cls && x.lesson.slice(0, 7) === month) o.notes++; });
    o.pts += o.extra + o.notes * p.note;
    return o;
  }).sort(function (a, b) { return b.pts - a.pts || (a.name < b.name ? -1 : 1); });
  list.forEach(function (o) { o.rank = 1 + list.filter(function (x) { return x.pts > o.pts; }).length; });
  return { month: month, points: p, list: list };
}

function loadStudent_(s) {
  const from = addDays_(today_(), -35), set = settings_(), all = rows_('제출').map(sub_), logs = logs_();
  const everyone = enroll_(students_(false).filter(function (r) { return r['코드']; }));
  const open = set['점수판이름'] === '전체', now = today_();
  /* 수업 중 검사하는 동안 차례가 안 온 학생에게 '안 함'이 먼저 보이지 않게, 그날 수업의 '안 함'은 다음 날부터 보낸다 */
  const calm = function (rows) { return rows.map(function (r) { return r.note === 0 && r.l >= now ? Object.assign({}, r, { note: null }) : r; }); };
  return {
    role: 'student', today: today_(), lag: lag_(), name: s['이름'],
    subs: all.filter(function (r) { return r.code === s['코드'] && r.lesson >= from; }),
    talks: talks_(from, s['코드']), vapid: vapidKey_().pub, notices: notices_(s['코드'], 30, 50),
    classes: everyone.filter(function (e) { return e.code === s['코드'] && nextLessons_(e.days, 1).length; }).map(function (e) {
      const mates = everyone.filter(function (m) { return m.cls === e.cls; }), b = board_(mates, all, logs, set);
      const me = b.list.filter(function (o) { return o.code === e.code; })[0];
      const above = b.list.filter(function (o) { return o.pts > me.pts; }).pop();
      const lessons = nextLessons_(e.days, 2), past = addDays_(today_(), -63);
      return {
        cls: e.cls, lessons: lessons, total: mates.length, hist: calm(hist_(e, all, logs, set, past)),
        avg: average_(mates.map(function (m) { return hist_(m, all, logs, set, past).map(function (r) { return r.l >= now ? Object.assign({}, r, { note: null }) : r; }); }), today_() <= (set['정식시작일'] || '')),
        done: lessons.map(function (l) {
          return mates.filter(function (m) { return all.some(function (x) { return x.code === m.code && x.cls === e.cls && x.lesson === l; }); }).length;
        }),
        board: {
          month: b.month, points: b.points, total: b.list.length, gap: above ? above.pts - me.pts : 0,
          me: { rank: me.rank, pts: me.pts, streak: me.streak, extra: me.extra, notes: me.notes },
          list: b.list.filter(function (o, i) { return open || i < 3 || o === me || o === above; })
            .map(function (o) { return { rank: o.rank, name: o.name, pts: o.pts, streak: o.streak, notes: o.notes, me: o === me }; })
        }
      };
    })
  };
}

function loadTeacher_() {
  const from = addDays_(today_(), -63), set = settings_(), logs = logs_(), subs = rows_('구독');
  const list = enroll_(students_(true)), all = rows_('제출').map(sub_), boards = {};
  list.forEach(function (r) {
    if (r.days && !boards[r.cls]) boards[r.cls] = board_(list.filter(function (x) { return x.cls === r.cls; }), all, logs, set);
  });
  return {
    role: 'teacher', faces: PropertiesService.getScriptProperties().getProperty('FACES') || '', today: today_(), lag: lag_(), start: set['정식시작일'] || '', templates: [1, 2, 3].map(function (n) { return set['독촉문구' + n] || DEFAULTS[n][1]; }),
    appUrl: PropertiesService.getScriptProperties().getProperty('URL') || '',
    students: list.map(function (r) {
      return {
        id: r.code + '@' + r.cls, code: r.code, name: r.name, school: r.s['학교'], cls: r.cls,
        days: r.days, fresh: r.fresh, call: r.s['부를이름'], since: r.since, phone: r.s['전화번호'],
        push: subs.some(function (x) { return x['코드'] === r.code; }),
        app: (logs.filter(function (x) { return x.type === '설치' && x.code === r.code; })[0] || { at: '' }).at,
        joined: logs.some(function (x) { return x.type === '로그인' && x.code === r.code; })
      };
    }),
    boards: boards, talks: talks_(from), vapid: vapidKey_().pub, notices: notices_(BOSS, 30, 60),
    classes: rows_('반').filter(function (r) { return r['반']; }).map(function (r) { return { cls: r['반'], days: r['수업요일'] }; }),
    subs: all.filter(function (r) { return r.lesson >= from; }),
    logs: logs.filter(function (r) { return r.lesson >= from; })
  };
}

/* 사진 파일의 '설명'에 학생 코드를 적어 두고, 본인 사진인지 확인할 때 쓴다. */
function savePhoto_(me, a) {
  const data = String(a.data || '');
  if (!/^[A-Za-z0-9+\/=]+$/.test(data) || data.length > 5e6) throw new Error('사진을 저장할 수 없습니다.');
  const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER'));
  const name = (me.teacher ? '선생님답변' : me.student['이름']) + '_' + now_().replace(':', '시') + '분.jpg';
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', name));
  f.setDescription(me.teacher ? '선생님' : me.student['코드']);
  return f.getId();
}

/* 앱에서 사진을 못 열거나 못 올렸을 때 [오류] 시트에 한 줄 남긴다. 원인을 찾는 데만 쓴다. */
function oops_(me, a) {
  locked_(function () {
    add_('오류', [now_(), me.teacher ? BOSS : me.student['코드'], me.teacher ? BOSS : me.student['이름'],
      clean_(a.where, 40), clean_(a.why, 300), clean_(a.file, 60), clean_(a.ua, 250)]);
  });
  return true;
}

function checkPhotos_(ids, owner) {
  ids.forEach(function (id) {
    if (!/^[\w-]+$/.test(id) || DriveApp.getFileById(id).getDescription() !== owner) throw new Error('사진을 확인할 수 없습니다.');
  });
}

/* 동영상은 저장하지 않는다. 선생님이 붙인 유튜브 링크만 'y:영상번호'로 적는다. */
function checkClips_(clips) {
  clips.forEach(function (c) { if (!/^y:[\w-]{11}$/.test(c)) throw new Error('유튜브 링크를 확인할 수 없습니다.'); });
}

function submit_(s, a) {
  const photos = (a.photos || []).slice(0, 15).map(String);
  if (!photos.length) throw new Error('숙제 사진을 올려주세요.');
  const mine = enroll_([s]).filter(function (e) { return e.cls === a.cls; })[0];
  if (!mine || nextLessons_(mine.days, 2).indexOf(a.lesson) < 0) throw new Error('수업일이 맞지 않습니다. 화면을 새로 열어주세요.');
  checkPhotos_(photos, s['코드']);
  const q = (a.questions || []).slice(0, 40).map(function (x) { return clean_(x, 60).replace(/\n/g, ' '); }).filter(String);
  if (!q.length && !a.none) throw new Error('질문할 문제 번호를 적거나 "질문 없음"을 눌러주세요.');
  locked_(function () {
    add_('제출', [token_().slice(0, 12), now_(), s['코드'], s['이름'], a.lesson, q.join('\n'), clean_(a.memo, 300), photos.join(','), '', a.cls]);
  });
  return loadStudent_(s);
}

function viewPhoto_(me, id) {
  id = String(id || '');
  const ok = rows_('제출').concat(rows_('대화')).some(function (r) {
    return (me.teacher || r['코드'] === me.student['코드']) && r['사진'].split(',').indexOf(id) >= 0;
  });
  if (!ok) throw new Error('볼 수 없는 사진입니다.');
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes());
}

function mark_(id, q, on) {
  const r = rows_('제출').filter(function (x) { return x['제출ID'] === id; })[0];
  if (!r) throw new Error('제출 기록을 찾을 수 없습니다.');
  const s = sub_(r), next = s.solved.filter(function (x) { return x !== q; });
  if (on && s.questions.indexOf(q) >= 0) next.push(q);
  put_('제출', r._row, '해결한질문', next.join('\n'));
  return next;
}
function solve_(a) { return locked_(function () { return mark_(a.id, a.q, a.on); }); }

/* 질문방. 숙제 질문의 방 번호는 '제출ID|질문', 따로 보낸 질문은 'q...', 학생마다 하나인 1:1 대화는 'c:학생코드' */
function room_(id) {
  id = String(id || '');
  const i = id.indexOf('|');
  if (id.indexOf('c:') === 0) {
    const s = students_(false).filter(function (x) { return x['코드'] && x['코드'] === id.slice(2); })[0];
    if (s) return { id: id, code: s['코드'], title: '1:1 대화', chat: true };
  } else if (i > 0) {
    const r = rows_('제출').filter(function (x) { return x['제출ID'] === id.slice(0, i); })[0];
    if (r && sub_(r).questions.indexOf(id.slice(i + 1)) >= 0) return { id: id, code: r['코드'], title: id.slice(i + 1), sub: r['제출ID'] };
  } else {
    const t = rows_('대화').filter(function (x) { return x['방'] === id; })[0];
    if (t) return { id: id, code: t['코드'], title: t['제목'] };
  }
  throw new Error('질문을 찾을 수 없습니다.');
}
function say_(me, a) {
  const text = clean_(a.text, 1000), photos = (a.photos || []).slice(0, 6).map(String), clips = me.teacher ? (a.clips || []).slice(0, 3).map(String) : [];
  if (!text && !photos.length && !clips.length) throw new Error('내용을 쓰거나 사진을 올려주세요.');
  checkPhotos_(photos, me.teacher ? '선생님' : me.student['코드']);
  checkClips_(clips);
  let rooms;
  if (me.teacher) rooms = (a.rooms || []).slice(0, 60).map(room_);
  else if (a.room) rooms = [room_(a.room)];
  else {
    const title = clean_(a.title, 60).replace(/\n/g, ' ');
    if (!title) throw new Error('어떤 문제인지 적어주세요.');
    rooms = [{ id: 'q' + token_().slice(0, 14), code: me.student['코드'], title: title }];
  }
  if (!rooms.length) throw new Error('보낼 질문이 없습니다.');
  if (!me.teacher && rooms[0].code !== me.student['코드']) throw new Error('질문을 찾을 수 없습니다.');
  locked_(function () {
    rooms.forEach(function (r) {
      add_('대화', [now_(), r.id, r.code, r.title, me.teacher ? '선생님' : '학생', text, photos.concat(clips).join(',')]);
      if (r.sub) mark_(r.sub, r.title, !!me.teacher);
    });
  });
  const body = (text || (clips.length ? '유튜브 링크를 보냈어요' : '사진을 보냈어요')).replace(/\s+/g, ' ').slice(0, 200);
  try {
    tell_(rooms.map(function (r) {
      if (!me.teacher) return { code: BOSS, room: r.id, text: me.student['이름'] + (r.chat ? '' : ' 질문 (' + r.title + ')') + ': ' + body };
      return { code: r.code, room: r.id, text: r.chat ? '선생님: ' + body : '선생님 답변이 왔어요: ' + r.title + (clips.length ? ' (풀이 동영상)' : '') };
    }));
  } catch (x) { console.error(x); }
  return me.teacher ? loadTeacher_() : loadStudent_(me.student);
}
function check_(a) {
  const r = room_(a.room);
  locked_(function () {
    add_('대화', [now_(), r.id, r.code, r.title, '확인', '', '']);
    if (r.sub) mark_(r.sub, r.title, true);
  });
  return loadTeacher_();
}
/* ---------- 선생님 화면에서 학생과 반 관리 ---------- */
function saveStudent_(a) {
  const name = clean_(a.name, 20), num = phone_(a.phone);
  if (!name) throw new Error('학생 이름을 적어주세요.');
  if (String(a.phone || '').replace(/\D/g, '').length !== 8) throw new Error('010 뒤의 숫자 8개를 모두 적어주세요.');
  const known = rows_('반').map(function (r) { return r['반']; });
  const classes = (a.classes || []).map(String).filter(function (c, i, all) { return known.indexOf(c) >= 0 && all.indexOf(c) === i; });
  if (!classes.length) throw new Error('수강반을 하나 이상 골라주세요.');
  const phone = '010-' + num.slice(0, 4) + '-' + num.slice(4), from = addDays_(today_(), 1);
  locked_(function () {
    const all = rows_('학생').filter(function (r) { return r['이름']; });
    const same = all.filter(function (r) { return phone_(r['전화번호']) === num && r['코드'] !== a.code; });
    let me = a.code ? all.filter(function (r) { return r['코드'] === a.code; })[0] : null;
    if (a.code && !me) throw new Error('학생을 찾을 수 없습니다. 새로고침해 주세요.');
    if (same.some(function (r) { return r['사용'] !== '쉼'; })) throw new Error('이미 등록된 번호입니다: ' + same[0]['이름']);
    /* 그만뒀던 학생이 같은 이름과 번호로 다시 오면 예전 기록을 이어 쓴다 */
    if (!me) me = same.filter(function (r) { return r['이름'] === name && r['코드']; })[0] || null;
    const back = me && me['사용'] === '쉼';
    const had = me && !back ? me['반'].split(',').map(function (x) { return x.trim(); }) : [];
    let code;
    if (me) {
      code = me['코드'];
      put_('학생', me._row, '이름', name); put_('학생', me._row, '전화번호', phone);
      put_('학생', me._row, '반', classes.join(', ')); put_('학생', me._row, '사용', '');
    } else {
      code = token_();
      add_('학생', [name, phone, classes.join(', '), '', '', '', from, code]);
    }
    classes.forEach(function (c) { if (had.indexOf(c) < 0) add_('기록', [now_(), '수강', code, from, '', c]); });
  });
  return loadTeacher_();
}
function leave_(a) {
  locked_(function () {
    const r = rows_('학생').filter(function (x) { return x['코드'] && x['코드'] === a.code; })[0];
    if (!r) throw new Error('학생을 찾을 수 없습니다. 새로고침해 주세요.');
    put_('학생', r._row, '사용', '쉼');
  });
  return loadTeacher_();
}
function saveClass_(a) {
  const name = clean_(a.name, 40).replace(/[,@\n]/g, ' ').replace(/\s+/g, ' ').trim();
  const days = '월화수목금토일'.split('').filter(function (d) { return String(a.days || '').indexOf(d) >= 0; }).join(',');
  if (!name) throw new Error('반 이름을 적어주세요.');
  if (!days) throw new Error('수업 요일을 하나 이상 골라주세요.');
  locked_(function () {
    const r = rows_('반').filter(function (x) { return x['반'] === name; })[0];
    if (a.edit) {
      if (!r) throw new Error('반을 찾을 수 없습니다. 새로고침해 주세요.');
      const plus = days.split(',').filter(function (d) { return r['수업요일'].indexOf(d) < 0; }).join('');
      put_('반', r._row, '수업요일', days);
      if (plus) add_('기록', [now_(), '요일', plus, addDays_(today_(), 1), '', name]);
    } else {
      if (r) throw new Error('같은 이름의 반이 이미 있습니다.');
      add_('반', [name, days]);
    }
  });
  return loadTeacher_();
}

function log_(a) {
  if (['독촉', '제외', '가산'].indexOf(a.type) < 0) throw new Error('잘못된 기록입니다.');
  const at = now_(), pts = a.type === '가산' ? String(points_(settings_()).extra) : '';
  locked_(function () { add_('기록', [at, a.type, clean_(a.code, 40), clean_(a.lesson, 10), pts, clean_(a.cls, 60)]); });
  return at;
}
function unlog_(a) {
  return locked_(function () {
    let done = false;
    rows_('기록').reverse().forEach(function (r) {
      if (done && a.type === '가산') return;
      if (r['종류'] === a.type && r['코드'] === a.code && r['반'] === a.cls && r['수업일'] === a.lesson) { cut_('기록', r._row); done = true; }
    });
    return true;
  });
}

/* 오답노트 검사. 완료한 학생만 [기록]에 한 줄 남긴다. 같은 날 같은 반에 줄이 하나라도 있으면 검사한 날이고, 줄이 없는 학생은 안 한 것이다.
   검사했는데 아무도 안 했으면 코드 자리에 * 를 적는다. */
function note_(a) {
  const items = (a.items || []).slice(0, 200);
  locked_(function () {
    const same = function (r, x) { return r['종류'] === '오답노트' && r['코드'] === String(x.code) && r['반'] === String(x.cls) && r['수업일'] === String(x.lesson); };
    const now = rows_('기록'), off = items.filter(function (x) { return !x.on; });
    items.forEach(function (x) {
      if (x.on && !now.some(function (r) { return same(r, x); })) add_('기록', [now_(), '오답노트', clean_(x.code, 40), clean_(x.lesson, 10), '', clean_(x.cls, 60)]);
    });
    if (off.length) rows_('기록').reverse().forEach(function (r) { if (off.some(function (x) { return same(r, x); })) cut_('기록', r._row); });
  });
  return true;
}

/* 학생이 적은 질문 이름을 선생님이 바꾼다. 나눈 대화와 알림도 새 이름으로 따라간다. */
function rename_(a) {
  const to = clean_(a.to, 60).replace(/\n/g, ' ');
  if (!to) throw new Error('바꿀 문제 번호를 적어주세요.');
  locked_(function () {
    (a.rooms || []).slice(0, 60).map(String).forEach(function (id) {
      const i = id.indexOf('|');
      if (id.indexOf('c:') === 0) return;
      let next = id;
      if (i > 0) {
        const old = id.slice(i + 1), r = rows_('제출').filter(function (x) { return x['제출ID'] === id.slice(0, i); })[0];
        if (!r) throw new Error('제출 기록을 찾을 수 없습니다. 새로고침해 주세요.');
        const s = sub_(r);
        if (s.questions.indexOf(old) < 0) throw new Error('이미 바뀐 질문입니다. 새로고침해 주세요.');
        if (old === to) return;
        /* 같은 학생이 이미 그 번호로도 적었으면 하나로 합친다. 둘 다 답했을 때만 답한 것으로 둔다. */
        const done = function (q) { return s.solved.indexOf(q) >= 0; }, twin = s.questions.indexOf(to) >= 0, ok = done(old) && (!twin || done(to));
        const qs = s.questions.map(function (q) { return q === old ? to : q; }).filter(function (q, k, all) { return all.indexOf(q) === k; });
        put_('제출', r._row, '질문', qs.join('\n'));
        put_('제출', r._row, '해결한질문', s.solved.filter(function (q) { return q !== old && q !== to; }).concat(ok ? [to] : []).join('\n'));
        next = id.slice(0, i + 1) + to;
      }
      rows_('대화').forEach(function (x) { if (x['방'] === id) { if (next !== id) put_('대화', x._row, '방', next); put_('대화', x._row, '제목', to); } });
      if (next !== id) rows_('알림').forEach(function (x) { if (x['방'] === id) put_('알림', x._row, '방', next); });
    });
  });
  return loadTeacher_();
}

/* 학생 얼굴 사진(작은 정사각형). 선생님 화면에서만 읽을 수 있다. */
function faces_() {
  const list = {};
  rows_('얼굴').forEach(function (r) { if (r['사진']) list[r['코드']] = r['사진']; });
  return { v: PropertiesService.getScriptProperties().getProperty('FACES') || '', list: list };
}
function saveFaces_(a) {
  const known = rows_('학생').map(function (r) { return r['코드']; }), items = (a.items || []).slice(0, 60);
  items.forEach(function (x) {
    if (!x.code || known.indexOf(x.code) < 0) throw new Error('학생을 찾을 수 없습니다. 새로고침해 주세요.');
    if (!/^[A-Za-z0-9+\/=]{100,45000}$/.test(String(x.data || ''))) throw new Error('사진을 저장할 수 없습니다.');
  });
  locked_(function () {
    items.forEach(function (x) {
      const r = rows_('얼굴').filter(function (y) { return y['코드'] === x.code; })[0];
      if (r) put_('얼굴', r._row, '사진', x.data); else add_('얼굴', [x.code, x.data]);
    });
    PropertiesService.getScriptProperties().setProperty('FACES', String(Date.now()));
  });
  return faces_();
}

/* ---------- 휴대폰 알림 (웹 푸시) ----------
   알림 자체에는 내용을 싣지 않는다. 앱이 신호를 받으면 본인 알림 문구를 서버에서 읽어와 띄운다. */
const PUSH_HOSTS = /^https:\/\/(fcm\.googleapis\.com|[a-z0-9.-]+\.push\.apple\.com|[a-z0-9.-]+\.push\.services\.mozilla\.com|[a-z0-9.-]+\.notify\.windows\.com)\//;

/* 편집기에서 한 번 실행하면 알림 전송 권한을 묻는다 */
function allowPush() {
  UrlFetchApp.fetch('https://fcm.googleapis.com/', { muteHttpExceptions: true });
}

function notices_(code, days, max) {
  const from = addDays_(today_(), -days);
  return rows_('알림').filter(function (r) { return r['코드'] === code && r['시각'] >= from; }).slice(-max)
    .map(function (r) { return { id: r['알림ID'], at: r['시각'], text: r['문구'], room: r['방'] }; });
}
function subscribe_(code, a) {
  const url = String(a.endpoint || '');
  if (!PUSH_HOSTS.test(url) || url.length > 1500) throw new Error('이 브라우저는 알림을 지원하지 않습니다.');
  locked_(function () { drop_([url]); add_('구독', [now_(), code, url]); });
  return true;
}
function unsubscribe_(s, a) {
  const mine = rows_('구독').some(function (r) { return r['코드'] === s['코드'] && r['주소'] === a.endpoint; });
  if (mine) locked_(function () { drop_([a.endpoint]); });
  return true;
}
function drop_(urls) {
  rows_('구독').reverse().forEach(function (r) { if (urls.indexOf(r['주소']) >= 0) cut_('구독', r._row); });
}

/* 선생님이 보내는 독촉 알림. 실제로 전달된 학생만 독촉 기록에 남긴다. */
function notify_(a) {
  const items = (a.items || []).slice(0, 80).map(function (x) {
    return { code: clean_(x.code, 40), cls: clean_(x.cls, 60), lesson: clean_(x.lesson, 10), text: clean_(x.text, 300) };
  }).filter(function (x) { return x.code && x.text; });
  const seen = {}, once = items.filter(function (x) { return seen[x.code] ? false : (seen[x.code] = true); });
  const sent = tell_(once), at = now_();
  locked_(function () {
    items.forEach(function (x) { if (sent.indexOf(x.code) >= 0) add_('기록', [at, '독촉', x.code, x.lesson, '', x.cls]); });
  });
  return { at: at, sent: sent };
}
function tell_(items) {
  locked_(function () { items.forEach(function (x) { add_('알림', [now_(), token_().slice(0, 12), x.code, x.text, x.room || '']); }); });
  const codes = items.map(function (x) { return x.code; });
  const subs = rows_('구독').filter(function (r) { return codes.indexOf(r['코드']) >= 0 && PUSH_HOSTS.test(r['주소']); });
  if (!subs.length) return [];
  const auth = {}, sent = [], dead = [];
  const reqs = subs.map(function (r) {
    const origin = r['주소'].split('/').slice(0, 3).join('/');
    auth[origin] = auth[origin] || vapidAuth_(origin);
    return { url: r['주소'], method: 'post', payload: '', muteHttpExceptions: true, headers: { TTL: '86400', Urgency: 'high', Authorization: auth[origin] } };
  });
  UrlFetchApp.fetchAll(reqs).forEach(function (res, i) {
    const n = res.getResponseCode();
    if (n >= 200 && n < 300) { if (sent.indexOf(subs[i]['코드']) < 0) sent.push(subs[i]['코드']); }
    else if (n === 404 || n === 410) dead.push(subs[i]['주소']);
    else console.error('push ' + n + ' ' + res.getContentText().slice(0, 300));
  });
  if (dead.length) locked_(function () { drop_(dead); });
  return sent;
}

/* 알림 서버에 "트루매쓰가 보낸 것"임을 증명하는 서명 (VAPID, ES256) */
const EC = {
  p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
  n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  g: [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')]
};
function mod_(a, m) { const r = a % m; return r < BigInt(0) ? r + m : r; }
function inv_(a, m) {
  let r0 = m, r1 = mod_(a, m), t0 = BigInt(0), t1 = BigInt(1);
  while (r1 > BigInt(0)) { const q = r0 / r1; [r0, r1] = [r1, r0 - q * r1]; [t0, t1] = [t1, t0 - q * t1]; }
  return mod_(t0, m);
}
function mulG_(k) {
  const p = EC.p, B = BigInt, gx = EC.g[0], gy = EC.g[1], bits = k.toString(2);
  let X = B(0), Y = B(1), Z = B(0);
  for (let i = 0; i < bits.length; i++) {
    if (Z !== B(0)) {
      const d = mod_(Z * Z, p), g = mod_(Y * Y, p), b = mod_(X * g, p), al = mod_(B(3) * (X - d) * (X + d), p);
      const x3 = mod_(al * al - B(8) * b, p), z3 = mod_((Y + Z) * (Y + Z) - g - d, p);
      Y = mod_(al * (B(4) * b - x3) - B(8) * g * g, p); X = x3; Z = z3;
    }
    if (bits.charAt(i) === '1') {
      if (Z === B(0)) { X = gx; Y = gy; Z = B(1); continue; }
      const z2 = mod_(Z * Z, p), h = mod_(gx * z2 - X, p), r = mod_(gy * z2 * Z - Y, p), h2 = mod_(h * h, p), h3 = mod_(h * h2, p), v = mod_(X * h2, p);
      const x3 = mod_(r * r - h3 - B(2) * v, p);
      Y = mod_(r * (v - x3) - Y * h3, p); X = x3; Z = mod_(Z * h, p);
    }
  }
  const zi = inv_(Z, p), zi2 = mod_(zi * zi, p);
  return [mod_(X * zi2, p), mod_(Y * zi2 * zi, p)];
}
function hex_(n) { return n.toString(16).padStart(64, '0'); }
function sha_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}
function b64_(hex) {
  const bytes = hex.match(/../g).map(function (h) { const v = parseInt(h, 16); return v > 127 ? v - 256 : v; });
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
}
function text64_(t) { return Utilities.base64EncodeWebSafe(t, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function random_() { return mod_(BigInt('0x' + sha_(token_() + token_()) + sha_(token_() + token_()).slice(0, 32)), EC.n - BigInt(1)) + BigInt(1); }
function vapidKey_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('VAPID')) {
    locked_(function () {
      if (props.getProperty('VAPID')) return;
      const d = random_(), q = mulG_(d);
      props.setProperty('VAPID', hex_(d) + ' ' + b64_('04' + hex_(q[0]) + hex_(q[1])));
    });
  }
  const v = props.getProperty('VAPID').split(' ');
  return { d: BigInt('0x' + v[0]), pub: v[1] };
}
function vapidAuth_(origin) {
  const key = vapidKey_(), app = String(PropertiesService.getScriptProperties().getProperty('APP') || 'https://neowindts-prog.github.io');
  const body = text64_('{"typ":"JWT","alg":"ES256"}') + '.' + text64_(JSON.stringify({ aud: origin, exp: Math.floor(Date.now() / 1000) + 43200, sub: app }));
  const e = BigInt('0x' + sha_(body));
  let r = BigInt(0), s = BigInt(0);
  while (r === BigInt(0) || s === BigInt(0)) {
    const k = random_();
    r = mod_(mulG_(k)[0], EC.n);
    s = mod_(inv_(k, EC.n) * (e + r * key.d), EC.n);
  }
  return 'vapid t=' + body + '.' + b64_(hex_(r) + hex_(s)) + ', k=' + key.pub;
}
