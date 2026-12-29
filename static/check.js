// 점검하기: 글의 목록과 규칙을 받아 고칠 곳의 목록을 돌려줍니다. 화면이나 파일은 다루지 않습니다.
//
// 글(record): { id, text, area, subject, student, group, inherited, locked }
// 고칠 곳(issue): { id, rec, type, level, start, end, found, fix, sure, why, src }
//   start가 null이면 글 전체에 대한 것, fix가 null이면 교사가 직접 고칠 것입니다.

const enc = new TextEncoder();
export const bytes = (s) => enc.encode(s).length; // 한글 3, 영문·숫자·빈칸·줄바꿈 1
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

function inText(rec, R) {
  const s = rec.text, found = [];
  const add = (w, start, end, fix) => found.push({ rec, type: w.type, level: w.level, start, end, found: s.slice(start, end), fix, sure: !!w.sure && fix != null, why: w.why, src: w.src });
  for (const w of ready(R)) {
    if (w.areas && !w.areas.includes(rec.area)) continue;
    for (const m of s.matchAll(w.rx)) {
      let start = m.index, end = start + m[0].length;
      if (start === end) continue;
      if (w.skip?.some((k) => { for (let i = s.indexOf(k); i >= 0; i = s.indexOf(k, i + 1)) if (i < end && i + k.length > start) return true; return false; })) continue;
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
    const list = sentences(s);
    list.forEach((x, i) => {
      const w = { type: '문장 끝맺음', level: 'look', src: R.endingSrc }, body = x.text.replace(/[.!?]+$/, ''), stop = x.start + body.length;
      const e = R.endings.find(([a]) => body.endsWith(a));
      if (e) add({ ...w, why: "끝을 '~함', '~임' 같은 명사형으로 맺습니다." }, stop - e[0].length, stop, e[1]);
      else if (/[가-힣](?:다|요|까)$/.test(body)) add({ ...w, why: "끝을 '~함', '~임' 같은 명사형으로 맺습니다." }, stop - 2, stop, null);
      else if (i === list.length - 1 && x.text === body && /[가-힣]$/.test(body)) add({ ...w, why: '마지막 문장에 마침표가 없습니다.' }, stop - 1, stop, `${body.at(-1)}.`);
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
  const out = [], groups = new Map(), seen = new Map();
  const whole = (rec, type, level, why, src, more = {}) => out.push({ rec, type, level, start: null, end: null, found: '', fix: null, sure: false, why, src, ...more });
  for (const rec of records) {
    out.push(...inText(rec, R));
    if (!groups.has(rec.group)) groups.set(rec.group, []);
    groups.get(rec.group).push(rec);
    if (R.noEnding.includes(rec.area)) continue;
    for (const x of sentences(rec.text)) {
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
    const big = written.filter((r) => bytes(r.text) > limit), sum = written.reduce((n, r) => n + bytes(r.text), 0);
    if (big.length) for (const r of big) whole(r, '글자 수 초과', 'must', over(bytes(r.text)), R.areasSrc, { recs: [r], limit });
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
