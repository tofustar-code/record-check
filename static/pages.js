// 쪽이 바뀌며 두 칸으로 나뉜 글을 하나로 잇고, 고친 뒤에는 원래 칸으로 다시 나눕니다. 화면은 다루지 않습니다.
// 나이스 출력물은 글이 길면 다음 쪽의 새 줄에 나머지를 적습니다. 칸마다 따로 보면 앞 칸이 문장 중간에서 끊긴 것으로 잘못 잡힙니다.

const tidy = (s) => String(s).replace(/\s/g, '');
const done = (s) => /[.!?]["'”’)\]]*\s*$/.test(s); // 문장이 끝났는지
// '~함', '~임'처럼 ㅁ 받침으로 끝나면 마침표를 빠뜨린 것일 수 있습니다
const nounEnd = (s) => { const c = s.trimEnd().charCodeAt(s.trimEnd().length - 1) - 0xac00; return c >= 0 && c <= 11171 && c % 28 === 16; };
const PAGE_NO = /^(?:[-–]?\d{1,4}[-–]?|\d{1,4}\/\d{1,4}|\d{1,4}(?:쪽|페이지)|(?:page|쪽)\d{1,4}(?:\/\d{1,4})?)$/i;
// 나이스 출력물의 맨 아래 줄: 학교명/출력한 날과 시각/IP/출력한 사람
export const PRINT = /[/|]?\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}\.?\d{1,2}:\d{2}(?::\d{2})?[/|]?[\d*xX]{1,3}(?:[.:][\d*xX]{1,4}){3,7}[/|]?/;
const PAGE_LINE = /^\d{1,4}\/\d{1,4}(?:\S{2,30}(?:학교|유치원))?$/; // '1 / 10  ○○중학교'
const printed = (t) => PRINT.test(t) && t.length < 90;
const ONE_BY_ONE = ['봉사활동 실적', '그 밖의 글']; // 문장으로 적지 않는 글은 잇지 않습니다

// 쪽마다 되풀이되는 머리글이나 쪽 번호, 출력 정보만 있는 줄인지
export function pageRow(first, head) {
  const top = new Set();
  for (let r = 1; r < head; r++) for (let c = 1; c <= first.cols; c++) { const t = tidy(first.text(c, r)); if (t) top.add(t); }
  return (sheet, r) => {
    const all = []; for (let c = 1; c <= sheet.cols; c++) { const t = tidy(sheet.text(c, r)); if (t) all.push(t); }
    if (printed(all.join('')) || PAGE_LINE.test(all.join(''))) return true;
    // 번호 하나만 있는 줄은 글이 빈 학생일 수 있어 둘째 칸 뒤에 있을 때만 쪽 번호로 봅니다
    return all.length > 0 && all.every((t) => top.has(t) || PAGE_NO.test(t)) && (all.some((t) => top.has(t)) || (all.length === 1 && !tidy(sheet.text(1, r))) || all.some((t) => /\/|쪽|페이지|page|[-–]/i.test(t)));
  };
}

// title(열): 그 열의 제목
export function flow(first, title, roles) {
  const tails = new Map(); let page = 0; // 열마다 마지막으로 적힌 글
  const terms = []; for (let c = 1; c <= first.cols; c++) if (!roles[c] && /학기|이수|영역|과목|교과|활동명/.test(tidy(title(c)))) terms.push(c);
  const same = (a, b) => terms.every((c) => { const x = tidy(a.sheet.top(c, a.row)), y = tidy(b.sheet.top(c, b.row)); return !x || !y || x === y; });
  return {
    turn() { page++; },
    put(rec, sheet, col, row) { if (rec.text.trim()) tails.set(col, { rec, sheet, row, page }); },
    // 이 칸이 바로 앞 글에서 이어지는 칸이면 앞 글을 돌려줍니다
    find(sheet, col, row, now) {
      const t = tails.get(col);
      if (!t || !now.text.trim() || ONE_BY_ONE.includes(now.area) || t.rec.student.key !== now.key || t.rec.area !== now.area || t.rec.subject !== now.subject) return null;
      if (!same(t, { sheet, row })) return null;
      // 문장이 끝난 자리에서 쪽이 바뀌었으면 같은 칸의 글이 이어진 것입니다. '(동아리명)'이나 '(이름)(34시간)'으로 시작하면 새 글입니다
      if (done(t.rec.text) && now.area === '동아리활동' && /^\s*\([^()\n]{1,60}\)/.test(now.text)) return null;
      if (done(t.rec.text)) return (!now.own || (t.sheet === sheet && t.page !== page)) && !/^\s*[([][^\n]{1,60}?\d+\s*시간/.test(now.text) ? t.rec : null;
      return !now.own || t.page !== page || !nounEnd(t.rec.text) ? t.rec : null;
    },
    add(rec, sheet, col, row, text) {
      // 나뉜 자리에 줄바꿈이 끼어 있으면 문장이 끊긴 것으로 보이므로 빈칸 하나로 바꿉니다
      let head = rec.text, tail = text;
      if (/\n\s*$/.test(head) || /^\s*\n/.test(tail) || done(head) || (/\s$/.test(head) && /^\s/.test(tail))) { head = `${head.trimEnd()} `; tail = tail.trimStart(); }
      else if (sheet.spaced?.(col, row) && !/\s$/.test(head)) head += ' '; // 낱말 단위로 줄을 바꾸는 PDF
      const from = head.length, skip = text.length - tail.length;
      if (rec.seams) { if (!/\s$/.test(head) && !/^\s/.test(tail)) rec.seams.push(from); rec.seams.push(...sheet.seams(col, row).map((x) => x + from - skip)); }
      rec.parts.push({ sheet, col, row, from, text });
      rec.text = rec.orig = head + tail;
      rec.locked ||= sheet.locked(col, row);
      tails.set(col, { rec, sheet, row, page });
    },
  };
}

// 글 앞뒤의 빈칸과 줄바꿈은 출력하며 생긴 것이라 점검하지 않습니다. 원래 양식으로 저장할 때만 되돌려 붙입니다(split).
export function trimEdges(rec) {
  const raw = rec.orig, text = raw.trim(), at = text ? raw.indexOf(text) : 0;
  if (rec.seams) rec.seams = rec.seams.map((x) => x - at);
  Object.assign(rec, { raw, lead: raw.slice(0, at), tail: raw.slice(at + text.length), orig: text, text });
  return rec;
}

// 고친 글을 원래 칸 수대로 나눕니다. 앞뒤에서 바뀌지 않은 글을 찾아 원래 자리에 가장 가깝게 자릅니다.
// one이 참이면(PDF) 첫 칸에 모두 적고 나머지 칸은 비웁니다.
export function split(rec, fixed, one) {
  const { parts } = rec, orig = rec.raw ?? rec.orig, text = one ? fixed : (rec.lead ?? '') + fixed + (rec.tail ?? ''), cell = (p, t) => ({ sheet: p.sheet, col: p.col, row: p.row, text: t });
  if (parts.length === 1) return [cell(parts[0], text)];
  if (one) return parts.map((p, i) => cell(p, i ? '' : text));
  const most = Math.min(orig.length, text.length); let a = 0, b = 0;
  while (a < most && orig[a] === text[a]) a++;
  while (b < most - a && orig[orig.length - 1 - b] === text[text.length - 1 - b]) b++;
  const cut = (at) => {
    if (at <= a) return at;
    if (at >= orig.length - b) return text.length - (orig.length - at);
    const guess = Math.round(a + (at - a) * (text.length - a - b) / Math.max(1, orig.length - a - b));
    for (const size of [12, 6]) for (const [from, plus] of [[at, 0], [at - size, size]]) {
      const key = orig.slice(Math.max(0, from), from + size); if (key.length < size) continue;
      let best = -1; for (let i = text.indexOf(key); i >= 0; i = text.indexOf(key, i + 1)) if (best < 0 || Math.abs(i + plus - guess) < Math.abs(best - guess)) best = i + plus;
      if (best >= 0) return best;
    }
    return guess;
  };
  let last = 0;
  const cuts = parts.map((p, i) => (last = i ? Math.min(text.length, Math.max(last, cut(p.from))) : 0));
  return parts.map((p, i) => cell(p, text.slice(cuts[i], cuts[i + 1] ?? text.length))).filter((x, i) => x.text !== parts[i].text);
}
