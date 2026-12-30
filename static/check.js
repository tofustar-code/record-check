// 점검하기: 글의 목록과 규칙을 받아 고칠 곳의 목록을 돌려줍니다. 화면이나 파일은 다루지 않습니다.
//
// 글(record): { id, text, area, subject, student, group, club, locked }
// 고칠 곳(issue): { id, rec, type, level, start, end, found, fix, sure, why, src }
//   start가 null이면 글 전체에 대한 것, fix가 null이면 교사가 직접 고칠 것입니다.

const enc = new TextEncoder();
export const bytes = (s) => enc.encode(s).length; // 한글 3, 영문·숫자·빈칸·줄바꿈 1
// 나이스 출력물은 동아리활동 한 칸에 '(동아리명) 글'이 여러 개 들어 있습니다. 동아리마다 나눕니다. 이름은 나이스가 붙이는 것이라 글자 수에 넣지 않습니다.
// 이름으로 보는 것: 글이나 문단의 맨 앞 '(이름)', 문장 뒤의 '(이름)(34시간)', 어디에 있든 '(이름 : 자율동아리)'와 '(이름 : 방과후학교스포츠클럽)'
const KIND = /[:：]\s*[가-힣\s]*(?:동아리|스포츠\s?클럽|방과\s?후\s?학교)\s*$/;
function clubHeads(s) {
  const out = [];
  for (const m of s.matchAll(/\(((?:[^()\n]|\([^()\n]*\)){1,80})\)(\s*\(\s*\d+\s*시간[^()\n]*\))?[ \t]*/g)) {
    const before = s.slice(0, m.index), name = m[1];
    if (!/[A-Za-z가-힣]/.test(name) || /^\s*\d+\s*시간/.test(name)) continue;
    if (!before.trim() || KIND.test(name) || (m[2] && /[.!?\n]\s*$/.test(before)) || /(?:\n\s*|[.)]\s*)\n\s*$/.test(before)) out.push({ start: m.index, end: m.index + m[0].length, name: name.trim(), at: m.index + 1, size: name.length });
  }
  return out;
}
export function clubEntries(s) {
  const heads = clubHeads(s), out = heads.map((h, i) => ({ name: h.name, text: s.slice(h.end, heads[i + 1]?.start ?? s.length).trim() })), first = s.slice(0, heads[0]?.start ?? s.length).trim();
  return first ? [{ name: '', text: first }, ...out] : out;
}
export const sizeOf = (area, s) => (area === '동아리활동' ? clubEntries(s).reduce((n, e) => n + bytes(e.text), 0) : bytes(s));
const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

// ---------- 바꾼 말에 맞춰 조사 고치기 ----------
const JOSA = [['을', '를'], ['은', '는'], ['이', '가'], ['과', '와'], ['으로', '로'], ['으로서', '로서'], ['으로써', '로써']];
const JOSA_RE = /^(으로써|으로서|으로|로써|로서|로|을|를|은|는|이|가|과|와)(?=[\s.,)'"’”]|$)/;
function josa(word, j) {
  const pair = JOSA.find((p) => p.includes(j)), c = word.charCodeAt(word.length - 1) - 0xac00;
  if (!pair || c < 0 || c > 11171) return j;
  const last = c % 28;
  return last === 0 || (last === 8 && pair[1].startsWith('로')) ? pair[1] : pair[0];
}

// ---------- 규칙 준비 ----------
function compile(R) {
  const list = R.words.map((w) => {
    const src = w.re ?? w.find.slice().sort((a, b) => b.length - a.length).map((f) => (/^[A-Za-z]+$/.test(f) ? `(?<![A-Za-z])${f}(?![A-Za-z])` : escRe(f))).join('|');
    return { ...w, rx: new RegExp(src, w.re ? 'gu' : 'giu'), after: w.after && new RegExp(w.after), swap: !!w.find && w.to != null };
  });
  for (const [bad, good, ask] of R.typos) list.push({ type: '오탈자 후보', level: 'look', rx: new RegExp(escRe(bad), 'g'), to: good, sure: !ask, why: '자주 틀리는 말입니다.', src: '한글 맞춤법' });
  list.push({ type: '오탈자 후보', level: 'look', rx: new RegExp(R.spacing, 'g'), to: '$1 수 $2', sure: true, same: true, why: "'수'는 앞말과 띄어 씁니다.", src: '한글 맞춤법' });
  for (const name of R.activities) {
    const loose = [...name.replace(/\s/g, '')].map(escRe).join('\\s?');
    list.push({ type: '활동 이름', level: 'look', areas: R.activityAreas, rx: new RegExp(loose, 'g'), to: name, sure: true, same: true, why: '학교 활동 표의 이름과 띄어쓰기가 다릅니다.', src: R.activitySrc });
  }
  return list;
}
let cache = {};
const ready = (R) => (cache.R === R ? cache.list : (cache = { R, list: compile(R) }).list);

// 문장 나누기: [{ text, start, end }] — 마침표 뒤가 빈칸, 줄바꿈, 한글이거나 글의 끝일 때 나눕니다
export function sentences(s) {
  const out = [], rx = /[^\n]*?[.!?]+(?=\s|[가-힣]|$)|[^\n]+/g;
  for (const m of s.matchAll(rx)) { const lead = m[0].length - m[0].trimStart().length, t = m[0].trim(); if (t) out.push({ text: t, start: m.index + lead, end: m.index + lead + t.length }); }
  return out;
}

// 끝맺음과 같은 문장을 볼 문장들. 동아리명은 문장에서 빼고, 동아리마다 따로 봅니다.
//   last: 그 글(동아리)의 마지막 문장, final: 칸 전체의 마지막, name: 동아리 소개처럼 문장이 아닌 것(마침표도, 겹침도 보지 않음)
const mieum = (s) => { const c = s.charCodeAt(s.length - 1) - 0xac00; return c >= 0 && c <= 11171 && c % 28 === 16; };
function units(rec) {
  const s = rec.text, club = rec.area === '동아리활동', heads = club ? clubHeads(s) : [], out = [];
  const spans = [{ from: 0, to: heads[0]?.start ?? s.length, name: '' }, ...heads.map((h, i) => ({ from: h.end, to: heads[i + 1]?.start ?? s.length, name: h.name }))];
  for (const p of spans) {
    const list = sentences(s.slice(p.from, p.to)), intro = /자율\s?동아리\s*$/.test(p.name);
    list.forEach((x, i) => {
      const open = !/[.!?]$/.test(x.text), alone = club && list.length === 1 && (!mieum(x.text) || /(?:모임|프로그램|팀)$/.test(x.text)) && !/[다요까]$/.test(x.text);
      out.push({ text: x.text, start: x.start + p.from, end: x.end + p.from, last: i === list.length - 1, name: intro || (open && (alone || /(?:동아리|클럽|방과\s?후\s?학교)$/.test(x.text))) });
    });
  }
  if (out.length) out.at(-1).final = true;
  return out;
}

// ---------- 동아리명 ----------
// 동아리 이름에 든 '방과후'나 영문은 고칠 것이 아니므로 점검하지 않습니다.
// 이름으로 보는 것: '(이름)(34시간)', 동아리활동 글의 맨 앞 '(이름)'과 '이름(34시간)', 동아리명 열(rec.club), 그리고 이렇게 찾은 이름이 다시 나온 곳
const PAREN = '[(\\[]([^()\\[\\]\\n]*(?:\\([^()\\n]*\\)[^()\\[\\]\\n]*)*)[)\\]]', HOURS = '\\s*[(\\[]\\s*\\d+\\s*시간';
const CLUB_AT = [[new RegExp(PAREN + HOURS, 'g'), ['동아리활동', '자유학기활동']], [new RegExp('^[ \\t]*' + PAREN, 'gm'), ['동아리활동']], [new RegExp('^[ \\t]*([^()\\[\\]\\n.]{2,30})' + HOURS, 'gm'), ['동아리활동']]];
// 글 속의 '방과후 영어 동아리', 'AI 동아리', '방과후학교스포츠클럽'. 여기서는 '방과후'와 영문만 넘기고 나머지 규칙은 그대로 봅니다
const CLUB_WORD = /(?:방과\s?후(?:\s?학교)?\s?)?(?:[A-Za-z][\w&·.'\u2019-]*\s){0,3}(?:[A-Za-z][\w&·.'\u2019-]*\s?)?(?:[가-힣]{1,9}(?<![을를이가은는로서의과와도에고며및])\s?){0,2}(?:동아리|스포츠\s?클럽)|['"\u2018\u201c][^'"\u2018\u2019\u201c\u201d\n]{1,30}['"\u2019\u201d]\s?(?:동아리|스포츠\s?클럽)/g;
const softly = (type, word) => type === '영문·줄임말' || type === '방과후·사교육' || (type === '상호명' && /^[A-Za-z ]+$/.test(word));
function namesIn(rec) {
  const out = [];
  for (const [rx, areas] of CLUB_AT) if (areas.includes(rec.area)) for (const m of rec.text.matchAll(rx)) if (m[1].length <= 50 && /[A-Za-z가-힣]/.test(m[1])) { const start = m.index + m[0].indexOf(m[1]); out.push({ start, end: start + m[1].length, name: m[1] }); }
  if (rec.area === '동아리활동') for (const h of clubHeads(rec.text)) if (!out.some((o) => o.start === h.at)) out.push({ start: h.at, end: h.at + h.size, name: h.name });
  return out;
}
function clubNames(records) {
  const all = new Set();
  const put = (name) => { const n = name.trim(); if (n.length > 3 && /[A-Za-z]|(?:반|부|단|동아리|클럽)$/.test(n)) all.add(n); };
  for (const rec of records) { if (rec.club) put(rec.club); if (rec.area === '동아리활동') for (const { name } of namesIn(rec)) { put(name); put(name.split(/[:：]/)[0]); } }
  return [...all];
}
function clubSpots(rec, names) {
  const s = rec.text, out = namesIn(rec);
  for (const n of names) for (let i = s.indexOf(n); i >= 0; i = s.indexOf(n, i + n.length)) out.push({ start: i, end: i + n.length });
  for (const m of s.matchAll(CLUB_WORD)) if (!/수업|강좌|프로그램|보충/.test(m[0])) out.push({ start: m.index, end: m.index + m[0].length, soft: true });
  return out;
}

function inText(rec, R, names) {
  const s = rec.text, found = [], clubs = clubSpots(rec, names);
  const add = (w, start, end, fix) => clubs.some((c) => start < c.end && end > c.start && (!c.soft || softly(w.type, s.slice(start, end)))) || found.push({ rec, type: w.type, level: w.level, start, end, found: s.slice(start, end), fix, sure: !!w.sure && fix != null, why: w.why, src: w.src });
  for (const w of ready(R)) {
    if (w.areas && !w.areas.includes(rec.area)) continue;
    for (const m of s.matchAll(w.rx)) {
      let start = m.index, end = start + m[0].length;
      if (start === end) continue;
      if (w.skip?.some((k) => { for (let i = s.indexOf(k); i >= 0; i = s.indexOf(k, i + 1)) if (i < end && i + k.length > start) return true; return false; })) continue;
      if (w.type === '오탈자 후보' && rec.seams?.some((x) => x > start && x < end)) continue; // PDF에서 줄이 바뀐 자리
      if (w.after?.test(s.slice(Math.max(0, start - 20), start))) continue;
      let fix = w.to == null ? null : w.to.replace(/\$(\d)/g, (_, n) => m[n] ?? '');
      if (w.same && fix === m[0]) continue;
      if (w.swap) { const j = JOSA_RE.exec(s.slice(end)); if (j) { end += j[0].length; fix += josa(fix, j[0]); } }
      add(w, start, end, fix);
    }
  }
  const ok = new Set(R.english.map((x) => x.toLowerCase()));
  for (const m of s.matchAll(/[A-Za-z][A-Za-z'’ .-]*[A-Za-z]|[A-Za-z]/g)) if (!m[0].split(/[^A-Za-z]+/).every((x) => ok.has(x.toLowerCase()))) add({ type: '영문·줄임말', level: 'look', why: '한글로 적는 것이 원칙입니다. 외국인 이름, 책 제목과 저자, 단위, 널리 쓰는 말은 그대로 둘 수 있습니다.', src: R.englishSrc }, m.index, m.index + m[0].length, null);

  if (!R.noEnding.includes(rec.area)) {
    units(rec).forEach((x) => {
      if (x.name) return; // 동아리명과 동아리 소개에는 마침표를 찍지 않습니다
      const w = { type: '문장 끝맺음', level: 'look', src: R.endingSrc }, body = x.text.replace(/[.!?]+$/, ''), stop = x.start + body.length;

      const e = R.endings.find(([a]) => body.endsWith(a));
      if (e) add({ ...w, why: "끝을 '~함', '~임' 같은 명사형으로 맺습니다." }, stop - e[0].length, stop, e[1]);
      else if (/[가-힣](?:다|요|까)$/.test(body)) add({ ...w, why: "끝을 '~함', '~임' 같은 명사형으로 맺습니다." }, stop - 2, stop, null);
      else if (x.last && !(rec.open && x.final) && x.text === body && /[가-힣]$/.test(body)) add({ ...w, why: '마지막 문장에 마침표가 없습니다.' }, stop - 1, stop, `${body.at(-1)}.`);
    });
  }
  // 겹친 곳은 하나만: 꼭 고칠 것, 바꿀 말이 있는 것, 긴 것 순서로 남깁니다
  found.sort((a, b) => (a.level === b.level ? 0 : a.level === 'must' ? -1 : 1) || (b.fix != null) - (a.fix != null) || (b.end - b.start) - (a.end - a.start) || a.start - b.start);
  const kept = [];
  for (const f of found) if (!kept.some((k) => f.start < k.end && f.end > k.start)) kept.push(f);
  return kept.sort((a, b) => a.start - b.start);
}

const key = (s) => s.replace(/[\s.,!?'"‘’“”·]/g, '');

export function check(records, R) {
  const out = [], groups = new Map(), seen = new Map(), names = clubNames(records);
  const whole = (rec, type, level, why, src, more = {}) => out.push({ rec, type, level, start: null, end: null, found: '', fix: null, sure: false, why, src, ...more });
  for (const rec of records) {
    out.push(...inText(rec, R, names));
    if (!groups.has(rec.group)) groups.set(rec.group, []);
    groups.get(rec.group).push(rec);
    if (R.noEnding.includes(rec.area)) continue;
    for (const x of units(rec)) {
      if (x.name) continue; // 같은 동아리에 든 학생끼리는 이름과 소개가 같은 것이 맞습니다
      const k = key(x.text);
      if (k.length < 12) continue;
      if (!seen.has(k)) seen.set(k, []);
      seen.get(k).push({ rec, ...x });
    }
  }
  // 크기와 빈칸: 같은 학생, 같은 영역(세특은 같은 과목)의 글을 한 해 치로 더합니다
  for (const list of groups.values()) {
    const { area } = list[0], limit = R.areas[area] || 0, written = list.filter((r) => r.text.trim());
    if (!written.length) { if (R.needText.includes(area)) whole(list[0], '내용 없음', 'look', '적힌 내용이 없습니다.', '점검 항목'); continue; }
    const joinable = area !== '과목별 세특' || list.every((r) => r.subject), over = (n) => `${n.toLocaleString()}바이트로 ${(n - limit).toLocaleString()}바이트 넘었습니다. 한도는 ${limit.toLocaleString()}바이트입니다.`;
    if (!limit) continue;
    const big = written.filter((r) => sizeOf(area, r.text) > limit), sum = written.reduce((n, r) => n + sizeOf(area, r.text), 0);
    if (big.length) for (const r of big) whole(r, '글자 수 초과', 'must', over(sizeOf(area, r.text)), R.areasSrc, { recs: [r], limit });
    else if (written.length > 1 && joinable && sum > limit) whole(written.at(-1), '글자 수 초과', 'must', `한 해 기준입니다. 이 학생의 ${area} ${written.length}칸을 더하면 ${over(sum)}`, R.areasSrc, { recs: written, limit });
  }
  // 같은 문장
  for (const list of seen.values()) {
    if (list.length < 2) continue;
    const people = new Map(list.map((x) => [x.rec.student.key, x.rec.student.label]));
    for (const x of list) {
      const mine = list.filter((y) => y.rec.student.key === x.rec.student.key), others = [...people].filter(([k]) => k !== x.rec.student.key).map(([, l]) => l);
      const spot = { start: x.start, end: x.end, found: x.text };
      if (mine.length > 1 && mine[0] !== x) whole(x.rec, '되풀이된 문장', 'look', '이 학생의 기록에 같은 문장이 또 있습니다.', '점검 항목', spot);
      else if (others.length) whole(x.rec, '학생끼리 같은 문장', 'look', `다른 학생 ${others.length}명에게도 있습니다: ${others.slice(0, 3).join(', ')}${others.length > 3 ? ' 등' : ''}`, R.sameSrc, spot);
    }
  }
  const nth = new Map();
  for (const i of out) { const k = `${i.rec.id}|${i.type}|${i.found}`, n = nth.get(k) || 0; nth.set(k, n + 1); i.id = `${k}|${n}`; }
  return out;
}

// 고른 것만 반영한 글
export function apply(text, issues) {
  let s = text;
  for (const i of issues.filter((x) => x.fix != null && x.start != null).sort((a, b) => b.start - a.start)) s = s.slice(0, i.start) + i.fix + s.slice(i.end);
  return s;
}
