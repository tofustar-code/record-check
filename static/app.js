// 화면: 올리기 → 열 확인 → 고칠 곳 → 내려받기. 저장소(localStorage)와 서버를 쓰지 않습니다.
import { colName, download, make, makeBook, open } from './excel.js?v=20261230d';
import { flow, pageRow, split, trimEdges } from './pages.js?v=20261230d';
import { apply, bytes, check, clubEntries, sizeOf } from './check.js?v=20261230d';
import { YEARS } from './rules/index.js?v=20261230d';
import { SAMPLE, WIDTHS } from './sample.js?v=20261230d';

const $ = (s) => document.querySelector(s);
function el(tag, props = {}, ...kids) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) if (k === 'class') n.className = v; else if (k.startsWith('aria-')) n.setAttribute(k, v); else if (v !== undefined) n[k] = v;
  n.append(...kids.flat().filter((x) => x != null && x !== false));
  return n;
}
const btn = (text, onclick, cls = 'btn') => el('button', { type: 'button', class: cls, onclick }, text);
const say = (text) => { $('#message').textContent = text || ''; $('#message').hidden = !text; if (text) $('#message').scrollIntoView({ block: 'center' }); };
const num = (n) => n.toLocaleString();

let R = YEARS[0], S = null; // S: 지금 다루는 파일의 모든 상태
const ROLES = ['학번', '학년', '반', '번호', '성명', '과목', '영역'];
const BY = '영역 열에 적힌 대로';
const PAGE = 20;
const basis = () => { $('#basis').textContent = `점검 기준: ${R.title}`; };
basis();

// ---------- 1. 파일 ----------
async function load(file) {
  say();
  try {
    // PDF를 읽는 코드는 PDF를 올렸을 때만 받습니다
    const pdf = /\.pdf$/i.test(file.name), book = pdf ? await (await import('./pdf.js?v=20261230d')).open(file) : await open(file);
    S = { book, sheet: book.sheets[0], roles: [], head: 1, join: true, records: null, picked: new Set(), passed: new Set(), saved: true };
    $('#again').hidden = false; $('#s3').hidden = $('#s4').hidden = true;
    guess(); drawColumns();
    $('#s2').hidden = false; $('#s2').scrollIntoView({ behavior: 'smooth' });
  } catch (e) { say(e.message || '파일을 읽지 못했습니다.'); }
}
const okToLeave = () => !S || S.saved || confirm('아직 내려받지 않은 고친 내용이 있습니다. 그만두고 새로 시작할까요?');
$('#file').onchange = (e) => { const f = e.target.files[0]; e.target.value = ''; if (f && okToLeave()) load(f); };
for (const t of ['dragenter', 'dragover']) $('#drop').addEventListener(t, (e) => { e.preventDefault(); $('#drop').classList.add('over'); });
for (const t of ['dragleave', 'drop']) $('#drop').addEventListener(t, () => $('#drop').classList.remove('over'));
for (const t of ['dragover', 'drop']) addEventListener(t, (e) => e.preventDefault()); // 빗나가게 놓아도 파일이 열리지 않게
$('#drop').addEventListener('drop', (e) => { const f = e.dataTransfer.files[0]; if (f && okToLeave()) load(f); });
const sample = () => make('연습', SAMPLE, WIDTHS);
$('#sample').onclick = async () => download(await sample(), '연습용 생활기록부.xlsx');
$('#try').onclick = async () => { if (okToLeave()) load(new File([await sample()], '연습용 생활기록부.xlsx')); };
$('#again').onclick = () => { if (!okToLeave()) return; S = null; for (const s of ['#s2', '#s3', '#s4', '#again']) $(s).hidden = true; say(); scrollTo({ top: 0 }); };
addEventListener('beforeunload', (e) => { if (S && !S.saved) e.preventDefault(); });

// ---------- 2. 열 ----------
const tidy = (s) => String(s).replace(/\s/g, '');
const isClub = (t) => /^(?:동아리|부서|클럽|동아리부서)(?:명|명칭|이름)$/.test(tidy(t)); // 이름만 적는 열
function areaOf(s) {
  const t = tidy(s);
  if (/행동특성|종합의견|행특/.test(t)) return '행동특성 및 종합의견';
  if (/자유학기|주제선택|진로탐색활동|진로선택|예술.?체육/.test(t)) return '자유학기활동';
  if (/세부능력|세특/.test(t)) return '과목별 세특';
  if (/봉사/.test(t) && !/자율|자치/.test(t)) return '봉사활동 실적';
  if (/동아리/.test(t)) return '동아리활동';
  if (/진로/.test(t)) return '진로활동';
  if (/자율|자치/.test(t)) return '자율·자치활동';
  return '';
}
function roleOf(t) {
  t = tidy(t);
  if (/^(학번|학적번호)$/.test(t)) return '학번';
  if (/^학년$/.test(t)) return '학년';
  if (/^(반|학급)$/.test(t)) return '반';
  if (/^(번호|번)$/.test(t)) return '번호';
  if (/^(성명|이름|학생명|학생성명)$/.test(t)) return '성명';
  if (/^(과목|과목명|교과목|교과|교과목명)$/.test(t)) return '과목';
  if (/^(영역|영역명|활동영역|구분)$/.test(t)) return '영역';
  return '';
}
function guess() {
  const { sheet } = S; let best = 1, score = 0;
  for (let r = 1; r <= Math.min(15, sheet.rows); r++) {
    let n = 0;
    for (let c = 1; c <= sheet.cols; c++) { const t = sheet.text(c, r); if (t && t.length < 30) n += roleOf(t) ? 3 : areaOf(t) || /특기사항|내용/.test(t) ? 1 : 0; }
    if (n > score) { score = n; best = r; }
  }
  S.head = best; guessRoles();
}
// 제목이 두 줄인 양식(나이스 창의적체험활동상황): 번호, 성명은 두 줄을 합친 칸이고 '창의적체험활동' 아래에 '영역', '특기사항'이 있습니다
function hasSub() {
  const { sheet, head } = S, r = head + 1; let names = 0, joined = 0;
  for (let c = 1; c <= sheet.cols; c++) {
    const t = sheet.text(c, r).trim(); if (t.length > 30) return false;
    if (t && (roleOf(t) || areaOf(t) || /특기사항|내용/.test(t))) names++;
    if (!t && roleOf(sheet.top(c, head)) && sheet.top(c, r) === sheet.top(c, head)) joined++;
  }
  return names > 0 && joined > 0;
}
const title = (sheet, c) => (S.sub && sheet.top(c, S.head + 1)) || sheet.top(c, S.head);
function guessRoles() {
  const { sheet, head } = S, len = [];
  S.roles = []; S.sub = hasSub();
  for (let c = 1; c <= sheet.cols; c++) {
    len[c] = 0;
    for (let r = head + 1; r <= sheet.rows; r++) len[c] = Math.max(len[c], sheet.text(c, r).length);
    const r = roleOf(title(sheet, c)); S.roles[c] = r && !S.roles.includes(r) ? r : '';
  }
  let about = sheet.name; for (let r = 1; r < head; r++) for (let c = 1; c <= sheet.cols; c++) about += ` ${sheet.text(c, r)}`;
  for (let c = 1; c <= sheet.cols; c++) {
    const t = title(sheet, c), a = areaOf(t), starts = sheet.text(c, head) || (S.sub && sheet.text(c, head + 1));
    if (S.roles[c] || len[c] < (t && !starts ? 60 : 15) || isClub(t)) continue; // 합친 제목의 뒤쪽 열에는 희망분야처럼 짧은 말이 듭니다
    S.roles[c] = `글:${a || (S.roles.includes('영역') ? BY : S.roles.includes('과목') ? '과목별 세특' : areaOf(about) || '그 밖의 글')}`;
  }
}
const twins = () => S.book.sheets.filter((s) => s !== S.sheet && Array.from({ length: S.sheet.cols }, (_, i) => i + 1).every((c) => !S.roles[c] || tidy(title(s, c)) === tidy(title(S.sheet, c))));
function drawColumns() {
  const { sheet, book } = S, box = $('#columns'), same = twins();
  const peek = (c) => { for (let r = S.head + (S.sub ? 2 : 1); r <= sheet.rows; r++) { const t = sheet.text(c, r).trim(); if (t) return t.length > 36 ? `${t.slice(0, 36)}…` : t; } return ''; };
  const pick = (label, value, list, on) => el('label', {}, label, el('select', { onchange: (e) => on(e.target.value) }, list.map(([v, t]) => el('option', { value: v, selected: v === value }, t))));
  const rows = [];
  for (let c = 1; c <= sheet.cols; c++) {
    const name = title(sheet, c), p = peek(c);
    if (!name && !p) continue;
    const role = S.roles[c] || '', opt = (v, t) => el('option', { value: v, selected: v === role }, t);
    rows.push(el('tr', { class: role ? '' : 'off' }, el('td', {}, name || `${colName(c)}열`), el('td', { class: 'peek' }, p),
      el('td', {}, el('select', { 'aria-label': `${name || colName(c)} 열의 쓰임`, onchange: (e) => { S.roles[c] = e.target.value; drawColumns(); } }, opt('', '점검하지 않음'),
        el('optgroup', { label: '학생 구분' }, ROLES.map((r) => opt(r, r))),
        el('optgroup', { label: '점검할 글' }, Object.entries(R.areas).map(([a, n]) => opt(`글:${a}`, n ? `${a} (${num(n)}바이트)` : a)), opt(`글:${BY}`, BY))))));
  }
  const texts = S.roles.filter((r) => r?.startsWith('글:')), who = ['학번', '성명', '번호'].some((r) => S.roles.includes(r));
  const wrong = !texts.length ? '점검할 글이 든 열을 하나 넘게 골라 주세요.' : !who ? '학번이나 성명이 든 열을 골라 주세요.' : texts.includes(`글:${BY}`) && !S.roles.includes('영역') ? "'영역 열에 적힌 대로'를 쓰려면 영역이 든 열도 골라 주세요." : '';
  const subject = texts.includes('글:과목별 세특') && !S.roles.includes('과목');
  box.replaceChildren(
    el('p', { class: 'hint' }, `${book.name}에서 찾은 열입니다. 쓰임이 맞는지 보고 다르면 고쳐 주세요.`),
    book.pdf ? el('p', { class: 'hint' }, 'PDF에는 칸과 줄바꿈 정보가 남지 않아 글자의 자리를 보고 표를 되살렸습니다. 줄이 바뀐 곳은 띄어쓰기가 원본과 다를 수 있습니다. 같은 자료를 엑셀로 받을 수 있으면 엑셀이 더 정확합니다.') : '',
    book.lost ? el('p', { class: 'hint' }, `글자 ${num(book.lost)}개는 PDF에 정보가 없어 □로 적었습니다. 원본을 보고 고쳐 주세요.`) : '',
    el('div', { class: 'picks' },
      YEARS.length > 1 && pick('점검 기준', String(YEARS.indexOf(R)), YEARS.map((y, i) => [String(i), y.title]), (v) => { R = YEARS[+v]; basis(); guessRoles(); drawColumns(); }),
      book.sheets.length > 1 && pick('시트', String(book.sheets.indexOf(sheet)), book.sheets.map((s, i) => [String(i), s.name]), (v) => { S.sheet = book.sheets[+v]; guess(); drawColumns(); }),
      el('label', {}, '제목이 있는 줄', el('input', { type: 'number', min: 1, max: sheet.rows, value: S.head, onchange: (e) => { S.head = Math.min(sheet.rows, Math.max(1, Math.round(+e.target.value) || 1)); guessRoles(); drawColumns(); } }))),
    same.length ? el('label', { class: 'check' }, el('input', { type: 'checkbox', checked: S.join, onchange: (e) => { S.join = e.target.checked; } }), `제목이 같은 다른 시트 ${same.length}개도 함께 점검하기(${same.slice(0, 5).map((s) => s.name).join(', ')}${same.length > 5 ? ' 등' : ''})`) : '',
    el('div', { class: 'scroll' }, el('table', {}, el('thead', {}, el('tr', {}, el('th', {}, '열 이름'), el('th', {}, '들어 있는 글'), el('th', {}, '쓰임'))), el('tbody', {}, rows))),
    subject ? el('p', { class: 'hint' }, '과목 열이 없으면 1학기와 2학기를 더한 크기는 보지 못하고 칸마다 따로 봅니다.') : '',
    wrong ? el('p', { class: 'hint' }, wrong) : '',
    el('div', { class: 'row' }, el('button', { type: 'button', class: 'btn main', disabled: !!wrong, onclick: start }, '점검하기')));
}

// ---------- 글 모으기 ----------
function collect() {
  const out = [], at = (r) => S.roles.indexOf(r), cols = S.roles.map((r, c) => [c, r]).filter(([, r]) => r?.startsWith('글:'));
  const above = pageRow(S.sheet, S.head), joins = flow(S.sheet, (c) => title(S.sheet, c), S.roles);
  // 표 위에 적힌 '1학년 3반'. 반 열이 없을 때 씁니다
  const classAt = (sheet, r) => { for (let c = 1; c <= sheet.cols; c++) { const m = /^(\d)학년(\d{1,2})반(?:[가-힣]{2,8}:.*)?$/.exec(tidy(sheet.text(c, r))); if (m) return m; } return null; };
  let room = null; for (let r = 1; r < S.head; r++) room = classAt(S.sheet, r) || room; // 쪽이 바뀌며 나뉜 글을 잇습니다(pages.js)
  let club = 0; for (let c = 1; c <= S.sheet.cols; c++) if (!club && isClub(title(S.sheet, c))) club = c;
  let term = 0; for (let c = 1; c <= S.sheet.cols; c++) if (!term && !S.roles[c] && /^(?:이수)?학기$/.test(tidy(title(S.sheet, c)))) term = c;
  let before = null;
  for (const sheet of [S.sheet, ...(S.join ? twins() : [])]) {
    let last = null;
    joins.turn();
    const get = (role, r) => (at(role) > 0 ? sheet.top(at(role), r).trim() : '');
    for (let r = S.head + 1; r <= sheet.rows; r++) {
      const heads = S.roles.filter((x, c) => x && sheet.text(c, r) && tidy(sheet.text(c, r)) === tidy(title(S.sheet, c))).length;
      if (heads >= 2 || above(sheet, r)) { joins.turn(); continue; } // 쪽마다 되풀이되는 제목 줄과 쪽 번호
      const id = Object.fromEntries(ROLES.map((k) => [k, get(k, r)])), own = !!(id.학번 || id.성명 || id.번호);
      const texts = cols.map(([c, role]) => [c, role.slice(2), tidy(sheet.text(c, r)) === '희망분야' ? '' : sheet.text(c, r)]); // 진로 희망분야 줄은 점검할 글이 아닙니다
      const now = !texts.some(([, , t]) => t.trim()) && classAt(sheet, r); if (now) { room = now; joins.turn(); continue; }
      if (room && own && !id.학번 && at('반') < 0 && (!id.학년 || id.학년 === room[1])) { id.학년 = room[1]; id.반 = room[2]; }
      if (!own && !texts.some(([, , t]) => t.trim())) continue;
      if (!own && !last) last = before; // 시트가 쪽마다 나뉜 파일
      let who = own ? id : last || id; // 이름이 빈 줄은 바로 위 학생에게 이어진 것으로 봅니다
      if (!own && last) who = { ...last, 과목: id.과목 || last.과목, 영역: id.영역 || last.영역 };
      if (own && last && !id.학년 && !id.반 && !id.학번) who = { ...id, 학년: last.학년, 반: last.반 };
      last = before = who;
      const no = who.학번 || [who.학년, who.반, who.번호].filter(Boolean).join('-'), label = [no, who.성명].filter(Boolean).join(' ') || `${r}번째 줄`, key = no || who.성명 ? `${no}|${who.성명}` : `${sheet.name}|${r}`;
      for (const [c, kind, text] of texts) {
        const area = kind === BY ? areaOf(who.영역) || '그 밖의 글' : kind;
        const prev = joins.find(sheet, c, r, { key, area, subject: who.과목, own, text });
        if (prev) { joins.add(prev, sheet, c, r, text); continue; }
        out.push({ id: out.length, parts: [{ sheet, col: c, row: r, from: 0, text }], seams: sheet.seams && [...sheet.seams(c, r)], orig: text, text, area, subject: who.과목, club: club ? sheet.top(club, r).trim() : '', term: term ? sheet.top(term, r).trim() : '', who, title: [area, who.과목].filter(Boolean).join(' · '), student: { key, label, no, name: who.성명 }, group: `${key}|${area}|${who.과목}|${kind === '그 밖의 글' || kind === '자유학기활동' ? c : ''}`, locked: sheet.locked(c, r) });
        joins.put(out.at(-1), sheet, c, r, own);
      }
    }
  }
  // 글이 있는 영역의 빈 줄(쪽이 바뀌며 생긴 것)은 뺍니다
  const full = new Set(out.filter((r) => r.text.trim()).map((r) => r.group)), list = out.filter((r) => r.text.trim() || !full.has(r.group)).map(trimEdges);
  // 전체의 일부만 담긴 파일(3 / 10쪽에서 끝남)이면 마지막 글은 잘린 것이므로 마침표를 보지 않습니다
  const end = list.at(-1), tail = S.join && twins().length ? twins().at(-1) : S.sheet; let page = tail.page || null;
  for (let r = tail.rows; r > tail.rows - 6 && r > 0 && !page; r--) { let t = ''; for (let c = 1; c <= tail.cols; c++) t += tidy(tail.text(c, r)); page = /^(\d{1,4})\/(\d{1,4})/.exec(t); }
  if (end && page && +page[1] < +page[2]) end.open = true;
  return list;
}

// ---------- 3. 점검 결과 ----------
function start() {
  if (!S.saved && !confirm('다시 점검하면 지금까지 체크하고 고친 내용이 사라집니다. 다시 점검할까요?')) return;
  say();
  S.records = collect(); S.picked = new Set(); S.passed = new Set(); S.saved = true; S.view = { mode: 'student', level: '', type: '', q: '', show: PAGE, edit: null };
  if (!S.records.some((r) => r.text.trim())) return say('점검할 글을 찾지 못했습니다. 제목이 있는 줄과 열의 쓰임을 다시 확인해 주세요.');
  recheck();
  $('#s3').hidden = $('#s4').hidden = false; draw();
  $('#s3').scrollIntoView({ behavior: 'smooth' }); $('#s3 h2').focus({ preventScroll: true });
}
function recheck() {
  S.issues = check(S.records, R);
  for (const i of S.issues) if (i.rec.locked) { i.fix = null; i.sure = false; }
  const ids = new Set(S.issues.map((i) => i.id));
  for (const k of [...S.picked]) if (!ids.has(k)) S.picked.delete(k);
}
// 글이 바뀌면 몇 번째 말인지도 달라지므로 그 글의 체크와 '문제없음'은 새로 고르게 합니다
function forget(rec) { for (const set of [S.picked, S.passed]) for (const k of [...set]) if (k.startsWith(`${rec.id}|`)) set.delete(k); }
// 체크한 것을 반영해 크기가 한도 안으로 들어오면 '글자 수 초과'는 뺍니다
const solved = (i) => i.recs && i.recs.reduce((n, r) => n + sizeOf(r.area, result(r)), 0) <= i.limit;
const remain = () => S.issues.filter((i) => !S.passed.has(i.id) && !solved(i));
const chosen = (rec) => S.issues.filter((i) => i.rec === rec && S.picked.has(i.id) && !S.passed.has(i.id));
const result = (rec) => apply(rec.text, chosen(rec));
const matches = (i) => (!S.view.level || i.level === S.view.level) && (!S.view.type || i.type === S.view.type) && (!S.view.q || i.rec.student.label.includes(S.view.q));
function pick(issues, on) { for (const i of issues) if (i.fix != null) { if (on) S.picked.add(i.id); else S.picked.delete(i.id); } S.saved = false; }
function draw() { drawSummary(); drawTools(); drawList(); drawSave(); }

function drawSummary() {
  const list = remain(), count = (f) => list.filter(f).length, types = new Map();
  for (const i of list) { const t = types.get(i.type) || { n: 0, must: false }; t.n++; t.must ||= i.level === 'must'; types.set(i.type, t); }
  const chip = (label, n, on, click, cls = '') => el('button', { type: 'button', class: `chip ${cls}`, 'aria-pressed': String(on), onclick: click }, `${label} `, el('b', {}, num(n)));
  const set = (o) => { Object.assign(S.view, { show: PAGE }, o); if (S.view.mode === 'size') S.view.mode = 'student'; draw(); }, v = S.view;
  const people = new Set(S.records.map((r) => r.student.key)).size;
  $('#summary').replaceChildren(
    el('p', { class: 'total' }, el('span', {}, '모두 ', el('b', {}, num(list.length)), '건'), el('span', { class: 'must' }, '꼭 고칠 것 ', el('b', {}, num(count((i) => i.level === 'must')))), el('span', { class: 'look' }, '살펴볼 것 ', el('b', {}, num(count((i) => i.level === 'look'))))),
    el('p', { class: 'hint' }, `학생 ${num(people)}명, 글 ${num(S.records.filter((r) => r.text.trim()).length)}칸을 점검했습니다.${S.passed.size ? ` '문제없음'으로 넘긴 것 ${num(S.passed.size)}건은 뺐습니다.` : ''} 종류를 누르면 그것만 보입니다.`),
    el('div', { class: 'chips' }, chip('전체', list.length, !v.level && !v.type, () => set({ level: '', type: '' })),
      chip('꼭 고칠 것', count((i) => i.level === 'must'), v.level === 'must', () => set({ level: v.level === 'must' ? '' : 'must', type: '' }), 'must'),
      [...types].sort((a, b) => b[1].must - a[1].must || b[1].n - a[1].n).map(([t, x]) => chip(t, x.n, v.type === t, () => set({ type: v.type === t ? '' : t, level: '' }), x.must ? 'must' : ''))));
}
function drawTools() {
  const v = S.view, sure = remain().filter((i) => i.sure && !S.picked.has(i.id)), any = S.picked.size;
  const mode = (m, t) => el('button', { type: 'button', class: 'chip', 'aria-pressed': String(v.mode === m), onclick: () => { v.mode = m; v.show = PAGE; draw(); } }, t);
  $('#tools').replaceChildren(mode('student', '학생별로 보기'), mode('type', '항목별로 보기'), mode('size', '분량 표'),
    el('input', { type: 'search', placeholder: '학번이나 이름 찾기', 'aria-label': '학번이나 이름 찾기', value: v.q, oninput: (e) => { v.q = e.target.value.trim(); v.show = PAGE; drawList(); } }),
    el('button', { type: 'button', class: 'btn small', disabled: !sure.length, title: '날짜 지우기, 활동 이름, 빈칸, 오탈자처럼 바꿀 말이 분명한 것입니다', onclick: () => { pick(sure, true); draw(); } }, `바꿀 말이 분명한 것 모두 체크 (${num(sure.length)})`),
    any ? btn(`체크 모두 풀기 (${num(any)})`, () => { S.picked.clear(); draw(); }, 'btn small') : '',
    S.passed.size ? btn(`'문제없음' 모두 되돌리기 (${num(S.passed.size)})`, () => { S.passed.clear(); draw(); }, 'btn small') : '');
}
// 학생마다 영역별로 몇 바이트를 썼는지. 비었거나 넘친 칸을 한눈에 봅니다
function drawSizes(box, more) {
  const v = S.view, people = new Map(), cols = new Map();
  for (const rec of S.records) {
    const { key, label } = rec.student, n = sizeOf(rec.area, result(rec)), t = rec.title;
    if (!people.has(key)) people.set(key, { label, cells: new Map() });
    const cells = people.get(key).cells; cells.set(t, (cells.get(t) || 0) + n);
    if (!cols.has(t)) cols.set(t, R.areas[rec.area] || 0);
  }
  const all = [...people.values()], list = all.filter((p) => !v.q || p.label.includes(v.q));
  const mean = (t) => { const x = all.map((p) => p.cells.get(t)).filter(Boolean); return x.length ? Math.round(x.reduce((a, b) => a + b, 0) / x.length) : 0; };
  const cell = (p, [t, limit]) => { const n = p.cells.get(t); return el('td', { class: n && limit && n > limit ? 'over' : n ? '' : 'empty' }, n ? num(n) : n === 0 ? '없음' : '-'); };
  box.replaceChildren(el('p', { class: 'hint' }, '쓴 바이트입니다. 체크한 것과 직접 고친 것을 반영했습니다. 붉은 숫자는 한도를 넘은 것입니다. 평균은 글이 있는 학생만 셉니다.'),
    el('div', { class: 'scroll' }, el('table', { class: 'sizes' }, el('thead', {}, el('tr', {}, el('th', {}, '학생'), [...cols].map(([t, limit]) => el('th', {}, t, el('small', {}, `평균 ${num(mean(t))}${limit ? ` / 한도 ${num(limit)}` : ''}`))))),
      el('tbody', {}, list.slice(0, v.show).map((p) => el('tr', {}, el('th', {}, p.label), [...cols].map((c) => cell(p, c))))))), more(list.length, '명'));
}

// ---------- 복사 ----------
const flat = (s) => s.trim().replace(/\s*\n\s*/g, ' ');
const entries = (rec, s) => (rec.area === '동아리활동' ? clubEntries(s) : [{ name: '', text: s }]); // 나이스에는 동아리마다 따로 넣습니다
async function copy(text, b) {
  let ok = true;
  try { await navigator.clipboard.writeText(text); } catch {
    const t = el('textarea', { value: text }); document.body.append(t); t.select(); ok = document.execCommand('copy'); t.remove(); b.focus({ preventScroll: true });
  }
  const was = b.dataset.name || (b.dataset.name = b.textContent); b.textContent = ok ? '복사했습니다' : '복사하지 못했습니다';
  clearTimeout(b.timer); b.timer = setTimeout(() => { b.textContent = was; }, 1500);
}
function copyButtons(rec) {
  const list = entries(rec, result(rec)).filter((e) => e.text.trim());
  return list.map((e) => { const b = btn(list.length > 1 ? `${e.name.split(/\s*[:：]/)[0] || '앞 글'} 복사` : '글 복사', () => copy(flat(e.text), b), 'btn small'); return b; });
}

// 고칠 곳 한 줄. redraw: 바뀐 뒤 다시 그릴 부분
function line(i, redraw, withName) {
  const seen = i.found.length > 60 ? `${i.found.slice(0, 60)}…` : i.found.trim() ? i.found : i.found ? '(빈칸)' : '';
  const to = i.fix === '' ? '지우기' : i.fix?.trim() ? i.fix : '빈칸 하나';
  const body = el('span', {}, el('span', { class: `tag ${i.level}` }, i.type), withName ? el('b', {}, `${i.rec.student.label} `) : '',
    i.fix != null ? [el('del', {}, seen), ' → ', el('ins', {}, to)] : seen ? `"${seen}"` : '', el('small', {}, `${i.why} (${i.src})${i.rec.locked ? ' 수식으로 만든 칸이라 이 페이지에서는 고칠 수 없습니다.' : ''}`));
  const pass = btn('문제없음', () => { S.passed.add(i.id); S.picked.delete(i.id); redraw(); }, 'link');
  pass.setAttribute('aria-label', `${i.type} ${seen} 문제없음`);
  if (i.fix == null) return el('li', {}, el('div', { class: 'plain' }, body), pass);
  return el('li', {}, el('label', {}, el('input', { type: 'checkbox', checked: S.picked.has(i.id), onchange: (e) => { pick([i], e.target.checked); redraw(); } }), body), pass);
}
function painted(rec, issues) {
  const p = el('p', { class: 'text' }), s = rec.text; let at = 0;
  const spots = issues.filter((i) => i.start != null).sort((a, b) => a.start - b.start || b.end - a.end), words = spots.filter((i) => !/같은 문장|되풀이/.test(i.type)), dups = spots.filter((i) => /같은 문장|되풀이/.test(i.type));
  const plain = (from, to) => { // 같은 문장은 밑줄로만
    let x = from;
    for (const d of dups) { const a = Math.max(x, d.start), b = Math.min(to, d.end); if (a >= b) continue; p.append(s.slice(x, a), el('mark', { class: 'dup' }, s.slice(a, b))); x = b; }
    p.append(s.slice(x, to));
  };
  for (const i of words) {
    plain(at, i.start);
    if (S.picked.has(i.id)) p.append(el('del', {}, i.found), i.fix ? el('ins', {}, i.fix) : ''); else p.append(el('mark', { class: i.level }, i.found));
    at = i.end;
  }
  plain(at, s.length);
  return p;
}
function drawRec(rec) {
  const box = el('div', { class: 'rec' });
  const paint = () => {
    const all = remain().filter((i) => i.rec === rec), limit = R.areas[rec.area], n = sizeOf(rec.area, result(rec)), editing = S.view.edit === rec.id;
    const refresh = () => { const at = [...box.querySelectorAll('input, button')].indexOf(document.activeElement); paint(); const next = [...box.querySelectorAll('input, button')]; next[Math.min(at, next.length - 1)]?.focus({ preventScroll: true }); drawSummary(); drawTools(); drawSave(); };
    const size = (k) => `${num(k)}${limit ? ` / ${num(limit)}` : ''}바이트`;
    const parts = [el('div', { class: 'rec-top' }, el('h3', {}, rec.title, rec.text !== rec.orig ? ' (직접 고침)' : ''), el('span', { class: `size ${limit && n > limit ? 'over' : ''}` }, size(n)))];
    if (editing) {
      const meter = el('span', { class: 'size' }), area = el('textarea', { value: result(rec), 'aria-label': `${rec.student.label} ${rec.title} 고치기` });
      const count = () => { const k = sizeOf(rec.area, area.value); meter.textContent = size(k); meter.className = `size ${limit && k > limit ? 'over' : ''}`; };
      area.oninput = count; count();
      const close = (text) => { S.view.edit = null; if (text != null) { rec.text = text; rec.seams = null; S.saved = false; forget(rec); recheck(); draw(); } else paint(); };
      parts.push(el('div', { class: 'edit' }, area, el('div', { class: 'row' }, btn('고친 글 쓰기', () => close(area.value.replace(/\r\n?/g, '\n').trim()), 'btn main small'), btn('그만두기', () => close(null), 'btn small'), rec.text !== rec.orig ? btn('처음 글로 되돌리기', () => close(rec.orig), 'btn small') : '', meter)));
      box.replaceChildren(...parts); area.focus(); return;
    }
    if (rec.parts.length > 1) parts.push(el('p', { class: 'hint' }, `쪽이 바뀌며 나뉜 글 ${rec.parts.length}칸을 이어서 봤습니다. 이은 곳의 띄어쓰기를 확인해 주세요.`));
    if (rec.text) parts.push(painted(rec, all));
    parts.push(el('ul', { class: 'issues' }, all.length ? all.map((i) => line(i, refresh)) : el('li', { class: 'hint' }, '남은 것이 없습니다.')));
    parts.push(el('div', { class: 'row' }, rec.locked ? '' : btn('직접 고치기', () => { S.view.edit = rec.id; paint(); }, 'btn small'), copyButtons(rec)));
    box.replaceChildren(...parts);
  };
  paint();
  return box;
}
function drawList() {
  const v = S.view, hits = remain().filter(matches), box = $('#list');
  const more = (total, unit) => (total > v.show ? btn(`${num(total - v.show)}${unit} 더 보기`, () => { v.show += PAGE; drawList(); }, 'btn more') : '');
  if (v.mode === 'size') return drawSizes(box, more);
  if (!hits.length) return box.replaceChildren(el('p', { class: 'none' }, remain().length ? '고른 조건에 맞는 것이 없습니다.' : '규칙에 걸린 것이 없습니다. 규칙에 없는 내용은 찾지 못하니 기재요령과 함께 한 번 더 읽어 주세요.'));
  if (v.mode === 'student') {
    const people = new Map(), recs = new Set(hits.map((i) => i.rec));
    for (const rec of S.records) if (recs.has(rec)) { if (!people.has(rec.student.key)) people.set(rec.student.key, []); people.get(rec.student.key).push(rec); }
    return box.replaceChildren(...[...people.values()].slice(0, v.show).map((list) => el('article', { class: 'card' }, el('header', {}, list[0].student.label), list.map(drawRec))), more(people.size, '명'));
  }
  const groups = new Map();
  for (const i of hits) { const k = `${i.type}|${/같은 문장|되풀이|초과/.test(i.type) ? '' : i.found}|${i.fix}`; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(i); }
  const sorted = [...groups.values()].sort((a, b) => (b[0].level === 'must') - (a[0].level === 'must') || b.length - a.length);
  box.replaceChildren(...sorted.slice(0, v.show).map((list) => {
    const can = list.filter((i) => i.fix != null), allOn = can.length && can.every((i) => S.picked.has(i.id)), short = list[0].found.trim().slice(0, 30);
    return el('section', { class: 'group' }, el('header', {}, el('span', {}, `${list[0].type}${short && !/같은 문장|되풀이/.test(list[0].type) ? ` · ${short}` : ''} (${num(list.length)}건)`), el('span', { class: 'acts' }, can.length ? btn(allOn ? '모두 풀기' : '모두 체크', () => { pick(can, !allOn); draw(); }, 'btn small') : '', btn('모두 문제없음', () => { for (const i of list) { S.passed.add(i.id); S.picked.delete(i.id); } draw(); }, 'btn small'))),
      el('ul', { class: 'issues' }, list.slice(0, 100).map((i) => line(i, draw, true)), list.length > 100 ? el('li', { class: 'hint' }, `나머지 ${num(list.length - 100)}건은 학생별로 보기에서 볼 수 있습니다.`) : ''));
  }), more(sorted.length, '묶음'));
}

// ---------- 4. 내려받기 ----------
const changed = () => S.records.map((rec) => ({ rec, text: result(rec) })).filter((x) => x.text !== x.rec.orig);
function drawSave() {
  const list = changed(), left = remain().filter((i) => i.level === 'must' && !S.picked.has(i.id)).length;
  $('#save').replaceChildren(
    el('p', {}, list.length ? `글 ${num(list.length)}칸을 고친 새 파일을 만듭니다. 올린 파일은 그대로 있습니다.` : '아직 고친 것이 없습니다. 지금 내려받으면 올린 글이 그대로 들어갑니다.'),
    el('p', { class: 'hint' }, "나이스에 붙여 넣을 때는 '나이스 붙여넣기용'을 받습니다. 영역마다 시트가 나뉘고 학생의 글이 한 칸에 들어 있어, 내용 칸을 복사해 붙여 넣으면 됩니다. 동아리활동은 동아리마다 한 줄로 나누고 동아리명을 따로 적습니다. 글 앞뒤의 빈칸은 빼고, 글 가운데의 줄바꿈은 빈칸으로 바꿉니다."),
    left ? el('p', { class: 'hint' }, `꼭 고칠 것 ${num(left)}건이 남아 있습니다. 남은 채로도 내려받을 수 있습니다.`) : '',
    el('label', { class: 'check row' }, el('input', { type: 'checkbox', checked: S.log !== false, onchange: (e) => { S.log = e.target.checked; } }), "무엇을 고쳤는지 적은 '점검 기록' 시트도 넣기"),
    el('div', { class: 'row' }, btn('나이스 붙여넣기용 내려받기', () => saveFile(true), 'btn main'), el('button', { type: 'button', class: 'btn', disabled: !list.length && !S.book.pdf, onclick: () => saveFile(false) }, S.book.pdf ? 'PDF 표 모양으로 내려받기' : '올린 양식 그대로 내려받기')));
}
// 영역마다 시트 하나, 글마다 한 줄. 내용 칸만 복사하면 됩니다
function pasteSheets() {
  const areas = new Map(), left = new Map();
  for (const rec of S.records) if (result(rec).trim()) { if (!areas.has(rec.area)) areas.set(rec.area, []); areas.get(rec.area).push(rec); }
  for (const i of remain()) if (i.level === 'must' && !S.picked.has(i.id)) { if (!left.has(i.rec)) left.set(i.rec, []); left.get(i.rec).push(i); }
  return [...areas].map(([area, recs]) => {
    const limit = R.areas[area], cols = [['학번', 10, (r) => r.who.학번], ['학년', 6, (r) => r.who.학년], ['반', 6, (r) => r.who.반], ['번호', 6, (r) => r.who.번호], ['성명', 10, (r) => r.who.성명], ['학기', 6, (r) => r.term], ['과목', 12, (r) => r.subject], ].filter(([, , get]) => recs.some((r) => get(r))), clubs = area === '동아리활동' && recs.some((r) => r.club || clubEntries(result(r)).some((e) => e.name));
    const rows = [[...cols.map(([name]) => name), ...(clubs ? ['동아리명'] : []), '내용', '바이트', '확인']];
    const total = new Map(); for (const r of recs) total.set(r.group, (total.get(r.group) || 0) + sizeOf(area, result(r)));
    for (const rec of recs) {
      const before = entries(rec, rec.orig).map((e) => flat(e.text)), sum = total.get(rec.group);
      for (const e of entries(rec, result(rec))) {
        const text = flat(e.text), n = bytes(text); if (!text) continue; // 이름만 적힌 동아리는 붙여 넣을 글이 없습니다
        const must = [...new Set((left.get(rec) || []).filter((i) => !i.found || e.text.includes(i.found)).map((i) => i.type))];
        rows.push([...cols.map(([, , get]) => get(rec) || ''), ...(clubs ? [e.name || rec.club] : []), text, !limit ? num(n) : sum > n ? `${num(n)} (합계 ${num(sum)} / ${num(limit)})` : `${num(n)} / ${num(limit)}`, [before.includes(text) ? '' : '고침', must.length ? `꼭 고칠 것 남음: ${must.join(', ')}` : ''].filter(Boolean).join('. ')]);
      }
    }
    return { name: area, rows, widths: [...cols.map(([, w]) => w), ...(clubs ? [24] : []), 90, 18, 24] };
  });
}
async function saveFile(paste) {
  say();
  try {
    const list = changed(), log = [['학번', '성명', '영역', '고친 종류', '처음 글', '고친 글', '까닭']];
    for (const { rec, text } of list) { const used = chosen(rec), hand = rec.text !== rec.orig; log.push([rec.student.no, rec.student.name, rec.title, [...new Set([...(hand ? ['직접 고침'] : []), ...used.map((i) => i.type)])].join(', '), rec.orig, text, [...new Set(used.map((i) => i.why))].join(' ')]); }
    // PDF는 새 엑셀로 만들므로, 고치지 않은 글도 나뉜 칸을 하나로 모읍니다
    const rest = S.book.pdf ? S.records.filter((r) => r.parts.length > 1 && !list.some((x) => x.rec === r)).map((rec) => ({ rec, text: rec.orig })) : [];
    const note = S.log === false || log.length < 2 ? null : log;
    const blob = paste ? await makeBook([...pasteSheets(), ...(note ? [{ name: '점검 기록', rows: note, widths: [10, 10, 16, 16, 50, 50, 50] }] : [])]) : await S.book.save([...list, ...rest].flatMap(({ rec, text }) => split(rec, text, S.book.pdf)), note);
    const m = /^(.*?)(\.xls[xm]|\.pdf)?$/i.exec(S.book.name);
    download(blob, paste ? `${m[1]}_나이스붙여넣기.xlsx` : `${m[1]}_점검반영${S.book.pdf ? '.xlsx' : m[2] || '.xlsx'}`);
    S.saved = true;
  } catch (e) { say(e.message || '파일을 만들지 못했습니다.'); }
}
