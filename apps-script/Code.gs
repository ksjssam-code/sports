/**
 * 덕장중 스포츠클럽 반 대항 빅발리볼 — 데이터 서버(API)
 * 화면은 GitHub Pages(index.html), 데이터는 이 스크립트가 붙은 구글 시트에 저장돼요.
 * 학생 명단은 이 파일에 넣지 마세요(공개 저장소). 구글 시트 [명단] 탭에만 붙여넣어요.
 * 1) 새 구글 시트 > 확장 프로그램 > Apps Script 에 이 파일을 붙여넣고 setup 을 한 번 실행
 * 2) 배포 > 새 배포 > 웹 앱, 실행: 나, 액세스 권한: 모든 사용자 → 웹앱 URL을 config.js 에 넣기
 */
const SH = { set: '접속코드', rule: '규칙', roster: '명단', team: '조편성', draw: '대진', match: '경기결과' };
const HEAD = {
  roster: ['학년', '반', '번호', '이름', '성별', '클럽'],
  set: ['구분', '학년', '반', '접속코드', '마감'],
  rule: ['학년', '출전인원', '여학생최소', '남학생최대', '파워최대'],
  team: ['학년', '반', '번호', '이름', '성별', '클럽', '조', '역할', '대표', '제출시각', '원반'],
  draw: ['학년', '①', '②', '③', '④'],
  match: ['학년', '경기', '반1', '반2', '반1_A', '반1_B', '반2_A', '반2_B', '반1_서브', '반2_서브', '입력시각']
};
const RULE_KEYS = ['출전인원', '여학생최소', '남학생최대', '파워최대'];
const RULE_DEFAULT = { '출전인원': 6, '여학생최소': 1, '남학생최대': 5, '파워최대': 4 };
const GUEST_G = [3]; // 다른 반 여학생 지원 출전 허용 학년
const ST_MIN = 5; // 조별 최소 출전 인원 (최대는 규칙 [출전인원])
const MATCHES = ['R1-1', 'R1-2', 'P34', 'F'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  const get = (k) => ss.getSheetByName(SH[k]) || ss.insertSheet(SH[k]);
  const r = get('roster');
  if (r.getLastRow() < 1) r.getRange(1, 1, 1, 6).setValues([HEAD.roster]); // 학생 명단은 2행부터 직접 붙여넣기
  const s = get('set');
  if (s.getLastRow() < 2) {
    const used = {}; const code = (len) => { let c; do { c = String(Math.floor(Math.random() * Math.pow(10, len))).padStart(len, '0'); } while (used[c]); used[c] = 1; return c; };
    const rows = [['교사', '', '', code(6), '']];
    [2, 3].forEach(g => [1, 2, 3, 4].forEach(c => rows.push(['대표', g, c, code(4), false])));
    s.clear(); s.getRange(1, 1, 1, 5).setValues([HEAD.set]); s.getRange(2, 1, rows.length, 5).setValues(rows);
    s.getRange(2, 4, rows.length, 1).setNumberFormat('@'); s.getRange(2, 4, rows.length, 1).setValues(rows.map(x => [x[3]]));
  }
  const ru = get('rule');
  if (ru.getLastRow() < 2) { ru.clear(); ru.getRange(1, 1, 1, 5).setValues([HEAD.rule]); ru.getRange(2, 1, 2, 5).setValues([2, 3].map(g => [g].concat(RULE_KEYS.map(k => RULE_DEFAULT[k])))); }
  ['team', 'draw', 'match'].forEach(k => { const x = get(k); if (x.getLastRow() < 1) x.getRange(1, 1, 1, HEAD[k].length).setValues([HEAD[k]]); });
  SpreadsheetApp.flush();
  Logger.log('완료: [접속코드] 시트에서 코드 확인');
}

function doGet() {
  return ContentService.createTextOutput('빅발리볼 API 동작 중 · 화면은 GitHub Pages 주소');
}
// 화면(GitHub Pages)에서 보내는 요청: { fn: 함수이름, args: [...] } → { ok, data } 또는 { ok:false, error }
const API = { getData: getData, saveTeam: saveTeam, setLock: setLock, setRules: setRules, setDraw: setDraw, saveMatch: saveMatch, clearMatch: clearMatch };
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const f = API[req.fn];
    if (!f) throw new Error('알 수 없는 요청');
    out = { ok: true, data: f.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 시트 도우미 ---------- */
function sh_(k) { const s = SpreadsheetApp.getActive().getSheetByName(SH[k]); if (!s) throw new Error('setup 실행 필요'); return s; }
function table_(k) {
  const v = sh_(k).getDataRange().getValues(); const h = HEAD[k];
  return v.slice(1).filter(r => r.some(x => x !== '')).map(r => { const o = {}; h.forEach((key, i) => { let x = r[i]; if (x instanceof Date) x = Utilities.formatDate(x, 'Asia/Seoul', 'MM/dd HH:mm'); o[key] = x; }); return o; });
}
function write_(k, objs) {
  const s = sh_(k), h = HEAD[k];
  s.clearContents(); s.getRange(1, 1, 1, h.length).setValues([h]);
  if (objs.length) s.getRange(2, 1, objs.length, h.length).setValues(objs.map(o => h.map(key => o[key] === undefined ? '' : o[key])));
}
function rules_() {
  const o = {}; [2, 3].forEach(g => { o[g] = Object.assign({}, RULE_DEFAULT); });
  table_('rule').forEach(r => { const g = Number(r['학년']); if (!o[g]) return; RULE_KEYS.forEach(k => { const v = Number(r[k]); if (r[k] !== '' && !isNaN(v)) o[g][k] = v; }); });
  return o;
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'MM/dd HH:mm'); }
function auth_(code) {
  code = String(code || '').trim();
  const row = table_('set').find(r => String(r['접속코드']).trim() === code && code !== '');
  if (!row) throw new Error('접속코드 불일치');
  if (row['구분'] === '교사') return { role: 'teacher' };
  if (row['구분'] === '지도교사') return { role: 'coach' };
  if (row['구분'] === '기장' || row['구분'] === '부기장') {
    // 기장·부기장이 같은 코드를 쓰면 '기장·부기장'으로 표시
    const same = table_('set').filter(r => (r['구분'] === '기장' || r['구분'] === '부기장') && String(r['접속코드']).trim() === code);
    return { role: 'captain', title: same.length > 1 ? '기장·부기장' : row['구분'], g: Number(row['학년']) };
  }
  return { role: 'rep', g: Number(row['학년']), c: Number(row['반']), locked: row['마감'] === true || row['마감'] === 'TRUE' };
}
function staff_(code) { const a = auth_(code); if (a.role !== 'teacher' && a.role !== 'coach') throw new Error('교사 코드 필요'); return a; }
function teacher_(code) { const a = auth_(code); if (a.role !== 'teacher') throw new Error('교사 코드 필요'); return a; }
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }

/* ---------- 조회 ---------- */
function getData(code) {
  const a = auth_(code);
  const roster = table_('roster'), team = table_('team'), draw = table_('draw'), match = table_('match'), set = table_('set');
  const out = { role: a.role, rules: rules_(), draw: draw, match: match };
  if (a.role === 'coach') {
    // 지도교사: 현황 보기·점수 입력만 (코드·규칙 변경 불가)
    out.roster = roster; out.team = team;
    out.classes = set.filter(r => r['구분'] === '대표').map(r => ({ g: Number(r['학년']), c: Number(r['반']), locked: r['마감'] === true || r['마감'] === 'TRUE' }));
  } else if (a.role === 'teacher') {
    out.roster = roster; out.team = team;
    out.classes = set.filter(r => r['구분'] === '대표').map(r => ({ g: Number(r['학년']), c: Number(r['반']), code: String(r['접속코드']), locked: r['마감'] === true || r['마감'] === 'TRUE' }));
    out.captains = set.filter(r => ['기장', '부기장', '지도교사'].indexOf(r['구분']) >= 0).map(r => ({ g: Number(r['학년']), title: r['구분'], code: String(r['접속코드']) }));
  } else if (a.role === 'captain') {
    // 기장·부기장: 같은 학년 전체 명단·조 편성
    const grade = (r) => Number(r['학년']) === a.g;
    Object.assign(out, { g: a.g, title: a.title, roster: roster.filter(grade), team: team.filter(grade) });
    out.classes = set.filter(r => r['구분'] === '대표' && Number(r['학년']) === a.g).map(r => ({ g: a.g, c: Number(r['반']), locked: r['마감'] === true || r['마감'] === 'TRUE' }));
    out.rules = { [a.g]: out.rules[a.g] };
    out.draw = draw.filter(grade); out.match = match.filter(grade);
  } else {
    const mine = (r) => Number(r['학년']) === a.g && Number(r['반']) === a.c;
    // 같은 학년 반별 전체 명단은 공유, 조 편성은 자기 반 것만
    const grade = (r) => Number(r['학년']) === a.g;
    Object.assign(out, { g: a.g, c: a.c, locked: a.locked, roster: roster.filter(grade).map(r => ({ '학년': r['학년'], '반': r['반'], '번호': r['번호'], '이름': r['이름'], '성별': r['성별'], '클럽': r['클럽'] })), team: team.filter(r => mine(r) || (grade(r) && Number(r['원반']) === a.c)) });
    out.rules = { [a.g]: out.rules[a.g] };
    out.draw = draw.filter(r => Number(r['학년']) === a.g); out.match = match.filter(r => Number(r['학년']) === a.g);
  }
  return out;
}

/* ---------- 조 편성 ---------- */
function validate_(students, assign, R) {
  // 학생 키: _k (자기 반 '번호', 지원 학생 'g원반-번호')
  const errs = [], by = {}; assign.forEach(x => by[x.k] = x);
  const miss = students.filter(s => { const x = by[s._k]; return !x || (!x.team && x.role !== '결시'); });
  if (miss.length) errs.push('조 미배정: ' + miss.map(s => s['이름']).join(', '));
  const pres = students.filter(s => by[s._k] && by[s._k].role !== '결시');
  const girls = pres.filter(s => s['성별'] === '여').length;
  const minF = Math.min(R['여학생최소'], girls);
  // A·B 겸임(AB) 학생은 두 조 모두 출전으로 계산
  const T = { A: [], B: [] };
  pres.forEach(s => { const x = by[s._k]; ['A', 'B'].forEach(t => { if (x.team === t || x.team === 'AB') T[t].push({ s: s, role: x.team === 'AB' ? ((x.role === '출전' || x.role === t + '출전') ? '출전' : '예비') : x.role }); }); });
  if (Math.abs(T.A.length - T.B.length) > 1) errs.push('A조·B조 인원 차이 1명 이하');
  ['A', 'B'].forEach(t => {
    const st = T[t].filter(x => x.role === '출전'), lo = Math.min(ST_MIN, T[t].length), hi = Math.min(R['출전인원'], T[t].length);
    if (st.length < lo || st.length > hi) errs.push(t + '조 출전 ' + (lo === hi ? hi : lo + '~' + hi) + '명 필요 (현재 ' + st.length + '명)');
    const f = st.filter(x => x.s['성별'] === '여').length, m = st.filter(x => x.s['성별'] === '남').length, p = st.filter(x => x.s['클럽'] === '파워스포츠').length;
    const tf = T[t].filter(x => x.s['성별'] !== '남').length, maxM = Math.max(R['남학생최대'], st.length - tf);
    if (f < minF) errs.push(t + '조 출전 여학생 ' + minF + '명 이상 (현재 ' + f + '명)');
    if (m > maxM) errs.push(t + '조 출전 남학생 ' + maxM + '명 이하 (현재 ' + m + '명)');
    if (p > R['파워최대']) errs.push(t + '조 출전 파워스포츠 ' + R['파워최대'] + '명 이하 (현재 ' + p + '명)');
  });
  return errs;
}
function saveTeam(code, repName, assign, cls, guests) {
  const a = auth_(code);
  if (a.role === 'captain') {
    a.c = Number(cls);
    if (!(a.c >= 1 && a.c <= 4)) throw new Error('반 선택 필요');
    const row = table_('set').find(r => r['구분'] === '대표' && Number(r['학년']) === a.g && Number(r['반']) === a.c);
    a.locked = !!row && (row['마감'] === true || row['마감'] === 'TRUE');
    repName = (String(repName || '').trim() || a.title).slice(0, 20) + '(' + a.title + ')';
  } else if (a.role !== 'rep') throw new Error('반 대표 또는 기장 코드 필요');
  if (a.locked) throw new Error('마감된 반 · 수정 불가');
  repName = String(repName || '').trim().slice(0, 30);
  if (!repName) throw new Error('이름 입력 필요');
  const cleanOne = x => {
    const role = x.role === '결시' ? '결시' : x.role === '예비' ? '예비' : '출전';
    const team = role === '결시' ? '' : (['A', 'B', 'AB'].indexOf(x.team) >= 0 ? x.team : '');
    const abr = ['A출전', 'B출전'].indexOf(x.role) >= 0 ? x.role : '출전';
    return { team: team, role: team === 'AB' ? abr : role };
  };
  return withLock_(() => {
    const roster = table_('roster').filter(r => Number(r['학년']) === a.g), all = table_('team');
    // 지원 학생(다른 반 여학생)
    const gl = [];
    (GUEST_G.indexOf(a.g) >= 0 ? (guests || []) : []).forEach(x => {
      const c = Number(x.c), n = Number(x.n);
      const s = roster.find(r => Number(r['반']) === c && Number(r['번호']) === n);
      if (!s || c === a.c) throw new Error('지원 학생 확인 필요');
      if (s['성별'] !== '여') throw new Error('지원 출전은 여학생만 가능');
      if (gl.some(y => y.c === c && y.n === n)) return;
      gl.push(Object.assign({ c: c, n: n, s: s, k: 'g' + c + '-' + n }, cleanOne(x)));
    });
    const own = roster.filter(r => Number(r['반']) === a.c);
    const byN = {}; (assign || []).forEach(x => byN[Number(x.n)] = x);
    const clean = own.map(s => Object.assign({ k: String(s['번호']) }, byN[Number(s['번호'])] ? cleanOne(byN[Number(s['번호'])]) : { team: '', role: '출전' }))
      .concat(gl.map(x => ({ k: x.k, team: x.team, role: x.role })));
    const students = own.map(s => Object.assign({ _k: String(s['번호']) }, s)).concat(gl.map(x => Object.assign({ _k: x.k }, x.s)));
    const errs = validate_(students, clean, rules_()[a.g]);
    // A조끼리·B조끼리 동시 경기: 같은 학생은 A조 한 반, B조 한 반에서만
    const slots = t => t === 'AB' ? ['A', 'B'] : (t === 'A' || t === 'B') ? [t] : [];
    students.forEach(s => {
      const x = clean.find(y => y.k === s._k); if (!x || x.role === '결시') return;
      const c0 = s._k.charAt(0) === 'g' ? Number(s['반']) : a.c, n = Number(s['번호']);
      const other = all.filter(r => Number(r['학년']) === a.g && Number(r['반']) !== a.c && r['역할'] !== '결시' && Number(r['번호']) === n && Number(r['원반'] || r['반']) === c0);
      slots(x.team).forEach(t => { const o = other.find(r => slots(r['조']).indexOf(t) >= 0); if (o) errs.push(s['이름'] + ': ' + o['반'] + '반 ' + t + '조에서 이미 출전 · ' + t + '조는 한 반에서만'); });
    });
    if (errs.length) throw new Error(errs.join('\n'));
    const by = {}; clean.forEach(x => by[x.k] = x); const t = now_();
    const keep = all.filter(r => !(Number(r['학년']) === a.g && Number(r['반']) === a.c));
    own.forEach(s => keep.push(Object.assign({}, s, { '조': by[String(s['번호'])].team, '역할': by[String(s['번호'])].role, '대표': repName, '제출시각': t, '원반': '' })));
    gl.forEach(x => keep.push(Object.assign({}, x.s, { '반': a.c, '조': x.team, '역할': x.role, '대표': repName, '제출시각': t, '원반': x.c })));
    keep.sort((x, y) => x['학년'] - y['학년'] || x['반'] - y['반'] || String(x['조']).localeCompare(y['조']) || x['번호'] - y['번호']);
    write_('team', keep);
    return getData(code);
  });
}
function setLock(code, g, c, val) {
  teacher_(code);
  return withLock_(() => { const rows = table_('set'); rows.forEach(r => { if (r['구분'] === '대표' && Number(r['학년']) === Number(g) && Number(r['반']) === Number(c)) r['마감'] = !!val; }); write_('set', rows); sh_('set').getRange(2, 4, rows.length, 1).setNumberFormat('@').setValues(rows.map(r => [String(r['접속코드'])])); return getData(code); });
}
function setRules(code, g, r) {
  teacher_(code); g = Number(g);
  if (g !== 2 && g !== 3) throw new Error('학년 확인 필요');
  const v = {}; RULE_KEYS.forEach(k => v[k] = Number(r[k]));
  if (!(v['출전인원'] >= ST_MIN && v['출전인원'] <= 9) || RULE_KEYS.some(k => !(v[k] >= 0 && v[k] <= v['출전인원'] && Math.floor(v[k]) === v[k]))) throw new Error('규칙 숫자 확인 필요');
  if (v['출전인원'] < ST_MIN || v['여학생최소'] + v['남학생최대'] < ST_MIN) throw new Error('출전 최대 ≥ 5, 여학생 최소 + 남학생 최대 ≥ 5 필요');
  return withLock_(() => {
    const all = rules_(); all[g] = v;
    write_('rule', [2, 3].map(x => Object.assign({ '학년': x }, all[x])));
    return getData(code);
  });
}

/* ---------- 대진·결과 ---------- */
function winner_(m) {
  const v = ['반1_A', '반1_B', '반2_A', '반2_B'].map(k => m[k]);
  if (v.some(x => x === '' || x === undefined || x === null)) return null;
  const t1 = Number(v[0]) + Number(v[1]), t2 = Number(v[2]) + Number(v[3]);
  if (t1 !== t2) return t1 > t2 ? Number(m['반1']) : Number(m['반2']);
  const s1 = m['반1_서브'], s2 = m['반2_서브'];
  if (s1 === '' || s2 === '' || s1 === undefined || s2 === undefined || Number(s1) === Number(s2)) return null;
  return Number(s1) > Number(s2) ? Number(m['반1']) : Number(m['반2']);
}
function pairs_(g, draw, match) {
  const d = draw.find(r => Number(r['학년']) === g); if (!d) return {};
  const o = ['①', '②', '③', '④'].map(k => Number(d[k]));
  const get = id => match.find(r => Number(r['학년']) === g && r['경기'] === id);
  const p = { 'R1-1': [o[0], o[1]], 'R1-2': [o[2], o[3]] };
  const m1 = get('R1-1'), m2 = get('R1-2'), w1 = m1 && winner_(m1), w2 = m2 && winner_(m2);
  if (w1 && w2) { const l1 = w1 === o[0] ? o[1] : o[0], l2 = w2 === o[2] ? o[3] : o[2]; p['P34'] = [l1, l2]; p['F'] = [w1, w2]; }
  return p;
}
function setDraw(code, g, order) {
  teacher_(code); g = Number(g);
  const o = (order || []).map(Number);
  if (o.length !== 4 || new Set(o).size !== 4 || o.some(x => x < 1 || x > 4)) throw new Error('1~4반 한 번씩 입력 필요');
  return withLock_(() => {
    if (table_('match').some(r => Number(r['학년']) === g)) throw new Error('경기 결과 존재 · 결과 삭제 후 대진 변경 가능');
    const rows = table_('draw').filter(r => Number(r['학년']) !== g); rows.push({ '학년': g, '①': o[0], '②': o[1], '③': o[2], '④': o[3] });
    rows.sort((x, y) => x['학년'] - y['학년']); write_('draw', rows); return getData(code);
  });
}
function saveMatch(code, g, id, v) {
  staff_(code); g = Number(g);
  if (MATCHES.indexOf(id) < 0) throw new Error('경기 이름 오류');
  const num = x => (x === '' || x === null || x === undefined) ? '' : (isFinite(Number(x)) && Number(x) >= 0 ? Math.floor(Number(x)) : (() => { throw new Error('점수: 0 이상 숫자'); })());
  return withLock_(() => {
    const all = table_('match'), p = pairs_(g, table_('draw'), all)[id];
    if (!p) throw new Error(id === 'R1-1' || id === 'R1-2' ? '대진 추첨 먼저 저장' : '1라운드 두 경기 승패 확정 후 입력 가능');
    const rows = all.filter(r => !(Number(r['학년']) === g && r['경기'] === id));
    rows.push({ '학년': g, '경기': id, '반1': p[0], '반2': p[1], '반1_A': num(v.a1), '반1_B': num(v.b1), '반2_A': num(v.a2), '반2_B': num(v.b2), '반1_서브': num(v.s1), '반2_서브': num(v.s2), '입력시각': now_() });
    rows.sort((x, y) => x['학년'] - y['학년'] || MATCHES.indexOf(x['경기']) - MATCHES.indexOf(y['경기']));
    write_('match', rows); return getData(code);
  });
}
function clearMatch(code, g, id) {
  staff_(code); g = Number(g);
  return withLock_(() => {
    const all = table_('match');
    if ((id === 'R1-1' || id === 'R1-2') && all.some(r => Number(r['학년']) === g && (r['경기'] === 'P34' || r['경기'] === 'F'))) throw new Error('12월 22일 경기 결과 먼저 삭제');
    write_('match', all.filter(r => !(Number(r['학년']) === g && r['경기'] === id))); return getData(code);
  });
}
