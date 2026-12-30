// PDF의 표를 엑셀과 같은 모양(시트, 줄, 열)으로 읽습니다. PDF를 올렸을 때만 불러옵니다.
// 모두 브라우저 안에서 하며 밖으로 보내지 않습니다. 다른 곳에서 받아 온 코드는 없습니다.
// open(file) → excel.js의 open과 같은 모양. save는 표를 새 엑셀 파일로 만듭니다.
//
// 읽는 순서: 객체 찾기 → 쪽마다 글자의 자리와 표의 선 모으기 → 선으로 둘러싸인 칸에 글자 넣기
// 읽지 못하는 것: 암호가 걸린 파일, 사진으로 스캔한 파일, 글자 정보가 빠진 파일, 선이 없는 표. 까닭을 알려 주고 멈춥니다.
import { make } from './excel.js?v=20261230c';
import { PRINT } from './pages.js?v=20261230c';

const latin = (b) => { let s = ''; for (let i = 0; i < b.length; i += 32768) s += String.fromCharCode.apply(null, b.subarray(i, i + 32768)); return s; };
const toBytes = (s) => Uint8Array.from(s, (c) => c.charCodeAt(0));

// ---------- 낱말 읽기 ----------
// 이름은 '/이름', 글자열은 { s }, 다른 객체를 가리키는 것은 { ref }, 명령은 { op }, 사전은 Map
const END = Symbol('끝'), CLOSE = Symbol('닫기'), SPACE = /[\0\t\n\f\r ]*(?:%[^\r\n]*[\0\t\n\f\r ]*)*/y, NUM = /[+-]?(?:\d+\.?\d*|\.\d+)/y, REF = /(\d+)\s+(\d+)\s+R(?![A-Za-z])/y, WORD = /[^\0\t\n\f\r ()<>[\]{}/%]+/y;
class Reader {
  constructor(s, at = 0) { this.s = s; this.at = at; }
  hit(rx) { rx.lastIndex = this.at; const m = rx.exec(this.s); if (m) this.at = rx.lastIndex; return m; }
  next(refs = true) {
    this.hit(SPACE);
    const { s } = this, c = s[this.at];
    if (c === undefined) return END;
    if (c === '/') { this.at++; const m = this.hit(WORD); return `/${(m ? m[0] : '').replace(/#([0-9a-f]{2})/gi, (_, h) => String.fromCharCode(parseInt(h, 16)))}`; }
    if (c === '(') return { s: this.string() };
    if (c === '<' && s[this.at + 1] === '<') { this.at += 2; return this.dict(refs); }
    if (c === '<') { const end = s.indexOf('>', this.at), h = s.slice(this.at + 1, end < 0 ? s.length : end).replace(/[^0-9a-f]/gi, ''); this.at = end < 0 ? s.length : end + 1; let o = ''; for (let i = 0; i < h.length; i += 2) o += String.fromCharCode(parseInt(h.slice(i, i + 2).padEnd(2, '0'), 16)); return { s: o }; }
    if (c === '[') { this.at++; const a = []; for (;;) { const x = this.next(refs); if (x === CLOSE || x === END) return a; a.push(x); } }
    if (c === ']') { this.at++; return CLOSE; }
    if (c === '>') { this.at += s[this.at + 1] === '>' ? 2 : 1; return CLOSE; }
    if (refs) { const m = this.hit(REF); if (m) return { ref: +m[1] }; }
    const n = this.hit(NUM); if (n) return +n[0];
    const w = this.hit(WORD); if (!w) { this.at++; return this.next(refs); }
    return w[0] === 'true' ? true : w[0] === 'false' ? false : w[0] === 'null' ? null : { op: w[0] };
  }
  dict(refs) { const d = new Map(); for (;;) { const k = this.next(refs); if (k === CLOSE || k === END) return d; const v = this.next(refs); if (v === CLOSE || v === END) return d; if (typeof k === 'string') d.set(k.slice(1), v); } }
  string() {
    const { s } = this; let o = '', deep = 1;
    for (this.at++; this.at < s.length; this.at++) {
      const c = s[this.at];
      if (c === '\\') {
        const e = s[++this.at], oct = /^[0-7]{1,3}/.exec(s.slice(this.at, this.at + 3));
        if (oct) { o += String.fromCharCode(parseInt(oct[0], 8) & 255); this.at += oct[0].length - 1; } else if (e === '\r') { if (s[this.at + 1] === '\n') this.at++; } else if (e !== '\n') o += { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f' }[e] ?? e ?? '';
      } else if (c === '(') { deep++; o += c; } else if (c === ')') { if (!--deep) { this.at++; break; } o += c; } else o += c;
    }
    return o;
  }
}

// ---------- 객체 ----------
const STOP = {
  lock: '암호가 걸린 PDF라 읽을 수 없습니다. 암호를 풀어 다시 저장한 뒤 올려 주세요.',
  scan: '글자가 없는 PDF입니다. 종이를 스캔했거나 사진으로 만든 파일은 읽을 수 없습니다. 엑셀로 내려받아 올려 주세요.',
  code: '이 PDF에는 글자 정보가 빠져 있어 내용을 옮길 수 없습니다. 엑셀로 내려받아 올려 주세요.',
  table: 'PDF에서 표를 찾지 못했습니다. 선이 있는 표만 읽을 수 있습니다. 엑셀로 내려받아 올려 주세요.',
  broken: 'PDF를 읽지 못했습니다. 다른 프로그램으로 다시 저장하거나 엑셀로 내려받아 올려 주세요.',
};
const stop = (k) => { throw new Error(STOP[k]); };

async function inflate(bytes) {
  const reader = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate')).getReader(), out = [];
  try { for (;;) { const { done, value } = await reader.read(); if (done) break; out.push(value); } } catch { /* 끝이 조금 어긋난 파일은 읽은 데까지 씁니다 */ }
  return out.map(latin).join('');
}
class Doc {
  constructor(s) {
    this.s = s; this.found = new Map(); this.kept = new Map(); this.data = new Map();
    const rx = /(\d+)\s+\d+\s+obj\b/g;
    for (let m; (m = rx.exec(s));) {
      this.found.set(+m[1], rx.lastIndex); // 고쳐서 덧붙인 파일은 뒤에 나온 것이 새 것입니다
      const end = s.indexOf('endobj', rx.lastIndex), body = s.slice(rx.lastIndex, end < 0 ? s.length : end), at = body.search(/stream\r?\n/);
      if (at >= 0) { const e = s.indexOf('endstream', rx.lastIndex + at); if (e > 0) rx.lastIndex = e; }
    }
  }
  get(x) {
    for (let n = 0; x && typeof x === 'object' && 'ref' in x && n < 20; n++) x = this.load(x.ref);
    return x;
  }
  load(id) {
    if (this.kept.has(id)) return this.kept.get(id);
    const at = this.found.get(id); if (at === undefined) return null;
    const r = new Reader(this.s, at), v = r.next(); this.kept.set(id, v);
    if (v instanceof Map) { r.hit(SPACE); if (this.s.startsWith('stream', r.at)) { let p = r.at + 6; if (this.s[p] === '\r') p++; if (this.s[p] === '\n') p++; v.from = p; } }
    return v;
  }
  async stream(x) {
    const d = this.get(x); if (!(d instanceof Map) || d.from === undefined) return '';
    if (this.data.has(d)) return this.data.get(d);
    let size = this.get(d.get('Length'));
    if (!(size >= 0) || !/^\s*endstream/.test(this.s.slice(d.from + size, d.from + size + 14))) { let e = this.s.indexOf('endstream', d.from); if (e < 0) e = this.s.length; if (this.s[e - 1] === '\n') e--; if (this.s[e - 1] === '\r') e--; size = e - d.from; }
    let raw = this.s.slice(d.from, d.from + size); const f = this.get(d.get('Filter')), filters = (Array.isArray(f) ? f : f ? [f] : []).map((n) => this.get(n));
    for (const n of filters) {
      if (n === '/FlateDecode' || n === '/Fl') raw = await inflate(toBytes(raw));
      else if (n === '/ASCIIHexDecode' || n === '/AHx') raw = new Reader(`<${raw}`).next().s;
      else if (n === '/ASCII85Decode' || n === '/A85') raw = ascii85(raw);
      else { raw = ''; break; }
    }
    this.data.set(d, raw); return raw;
  }
  async ready() {
    for (const m of this.s.matchAll(/\/Encrypt\b/g)) { const near = this.s.slice(m.index, m.index + 40); if (/^\/Encrypt\s*(?:\d+\s+\d+\s+R|<<)/.test(near)) stop('lock'); }
    for (const id of [...this.found.keys()]) {
      const d = this.load(id); if (!(d instanceof Map) || d.get('Type') !== '/ObjStm') continue;
      const s = await this.stream(d), first = this.get(d.get('First')), r = new Reader(s), list = [];
      for (let i = this.get(d.get('N')); i > 0; i--) list.push([r.next(false), r.next(false)]);
      for (const [no, at] of list) if (!this.found.has(no)) this.kept.set(no, new Reader(s, first + at).next());
    }
  }
  pages() {
    const roots = [...this.s.matchAll(/\/Root\s+(\d+)\s+\d+\s+R/g)].map((m) => this.load(+m[1])).filter((x) => x instanceof Map), root = roots.at(-1) || [...this.kept.values()].find((x) => x instanceof Map && x.get('Type') === '/Catalog');
    if (!root) stop('broken');
    const out = [], seen = new Set(), walk = (x, up) => {
      const d = this.get(x); if (!(d instanceof Map) || seen.has(d)) return; seen.add(d);
      const now = { res: this.get(d.get('Resources')) || up.res, turn: this.get(d.get('Rotate')) ?? up.turn };
      const kids = this.get(d.get('Kids')); if (Array.isArray(kids)) kids.forEach((k) => walk(k, now)); else out.push({ d, ...now });
    };
    walk(root.get('Pages'), { res: null, turn: 0 });
    return out;
  }
}
function ascii85(s) {
  let o = '', g = []; const put = (n) => { let v = 0; for (let i = 0; i < 5; i++) v = v * 85 + (g[i] ?? 84); for (let i = 0; i < n; i++) o += String.fromCharCode(Math.floor(v / 256 ** (3 - i)) % 256); g = []; };
  for (const c of s) { if (c === '~') break; if (c === 'z' && !g.length) { o += '\0\0\0\0'; continue; } const n = c.charCodeAt(0) - 33; if (n < 0 || n > 84) continue; g.push(n); if (g.length === 5) put(4); }
  if (g.length > 1) put(g.length - 1);
  return o;
}

// ---------- 글꼴: 글자 번호를 글자로 ----------
const code = (s) => [...s].reduce((n, c) => n * 256 + c.charCodeAt(0), 0);
const utf16 = (s) => { let o = ''; for (let i = 0; i + 1 < s.length; i += 2) o += String.fromCharCode(s.charCodeAt(i) * 256 + s.charCodeAt(i + 1)); return s.length === 1 ? s : o; };
const NAMES = { space: ' ', period: '.', comma: ',', hyphen: '-', parenleft: '(', parenright: ')', colon: ':', slash: '/', zero: '0', one: '1', two: '2', three: '3', four: '4', five: '5', six: '6', seven: '7', eight: '8', nine: '9' };
async function fontOf(doc, x) {
  const f = doc.get(x); if (!(f instanceof Map)) return null;
  const wide = f.get('Subtype') === '/Type0', map = new Map(), src = f.has('ToUnicode') ? await doc.stream(f.get('ToUnicode')) : '', enc = doc.get(f.get('Encoding')), widths = new Map(), font = { map, widths, size: wide ? 2 : 1, first: 1000, unit: 0.001 };
  if (src) {
    const spans = /begincodespacerange\s*<([0-9a-f\s]+)>/i.exec(src); if (spans && wide) font.size = Math.max(1, Math.round(spans[1].replace(/\s/g, '').length / 2));
    for (const block of src.matchAll(/begin(bfchar|bfrange)([\s\S]*?)end\1/g)) {
      const r = new Reader(block[2]);
      for (;;) {
        const a = r.next(false); if (a === END) break;
        if (block[1] === 'bfchar') { const b = r.next(false); if (a?.s !== undefined && b?.s !== undefined) map.set(code(a.s), utf16(b.s)); continue; }
        const b = r.next(false), c = r.next(false); if (a?.s === undefined || b?.s === undefined) continue;
        const from = code(a.s), to = Math.min(code(b.s), from + 65535);
        if (Array.isArray(c)) c.forEach((v, i) => { if (v?.s !== undefined) map.set(from + i, utf16(v.s)); });
        else if (c?.s !== undefined) { const t = utf16(c.s), last = t.charCodeAt(t.length - 1); for (let i = from; i <= to; i++) map.set(i, t.slice(0, -1) + String.fromCharCode(last + i - from)); }
      }
    }
  }
  if (wide) {
    const kid = doc.get(doc.get(f.get('DescendantFonts'))?.[0]), w = kid instanceof Map ? doc.get(kid.get('W')) || [] : [], name = typeof enc === 'string' ? enc : '';
    font.first = kid instanceof Map ? doc.get(kid.get('DW')) ?? 1000 : 1000;
    if (/^\/UniKS-(?:UCS2|UTF16)/.test(name)) { font.size = 2; font.read = (n) => String.fromCharCode(n); } else if (/^\/KSC/.test(name)) { const ko = new TextDecoder('euc-kr'); font.mixed = true; font.read = (n) => ko.decode(n > 255 ? new Uint8Array([n >> 8, n & 255]) : new Uint8Array([n])); }
    if (!font.read) for (let i = 0; i < w.length;) { const a = doc.get(w[i]), b = doc.get(w[i + 1]); if (Array.isArray(b)) { b.forEach((v, k) => widths.set(a + k, doc.get(v))); i += 2; } else { const v = doc.get(w[i + 2]); for (let k = a; k <= Math.min(b, a + 65535); k++) widths.set(k, v); i += 3; } }
  } else {
    const from = doc.get(f.get('FirstChar')) || 0; (doc.get(f.get('Widths')) || []).forEach((v, i) => widths.set(from + i, doc.get(v)));
    font.first = 500; if (f.get('Subtype') === '/Type3') font.unit = Math.abs(doc.get(doc.get(f.get('FontMatrix'))?.[0])) || 0.001;
    const names = new Map(); if (enc instanceof Map) { let at = 0; for (const v of doc.get(enc.get('Differences')) || []) { if (typeof v === 'number') at = v; else { const n = String(v).slice(1), u = /^uni([0-9A-F]{4})$/.exec(n); names.set(at++, u ? String.fromCharCode(parseInt(u[1], 16)) : NAMES[n] ?? (n.length === 1 ? n : '')); } } }
    if (f.get('Subtype') !== '/Type3') font.read = (n) => names.get(n) ?? (n > 31 && n < 127 ? String.fromCharCode(n) : '');
  }
  return font;
}

// ---------- 쪽 읽기: 글자의 자리와 선 ----------
const mul = (m, n) => [m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3], m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3], m[4] * n[0] + m[5] * n[2] + n[4], m[4] * n[1] + m[5] * n[3] + n[5]];
const spot = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
const TURN = { 90: [0, -1, 1, 0, 0, 0], 180: [-1, 0, 0, -1, 0, 0], 270: [0, 1, -1, 0, 0, 0] };
async function readPage(doc, page, fonts) {
  const glyphs = [], up = [], across = [], count = { all: 0, lost: 0 };
  const line = (a, b) => { const dx = Math.abs(a[0] - b[0]), dy = Math.abs(a[1] - b[1]); if (dx < 1.5 && dy > 2) up.push({ at: (a[0] + b[0]) / 2, from: Math.min(a[1], b[1]), to: Math.max(a[1], b[1]) }); else if (dy < 1.5 && dx > 2) across.push({ at: (a[1] + b[1]) / 2, from: Math.min(a[0], b[0]), to: Math.max(a[0], b[0]) }); };
  const paint = (paths, stroke, fill) => {
    for (const p of paths) {
      if (p.length < 2) continue;
      const xs = p.map((q) => q[0]), ys = p.map((q) => q[1]), x1 = Math.min(...xs), x2 = Math.max(...xs), y1 = Math.min(...ys), y2 = Math.max(...ys);
      if (stroke) for (let i = 1; i < p.length; i++) line(p[i - 1], p[i]);
      else if (fill && Math.min(x2 - x1, y2 - y1) < 3) { if (x2 - x1 < y2 - y1) line([(x1 + x2) / 2, y1], [(x1 + x2) / 2, y2]); else line([x1, (y1 + y2) / 2], [x2, (y1 + y2) / 2]); }
    }
  };
  async function run(src, res, base, deep) {
    const r = new Reader(src), args = [], stack = []; let paths = [], tm = [1, 0, 0, 1, 0, 0], tl = tm;
    let g = { m: base, font: null, size: 0, tc: 0, tw: 0, th: 1, lead: 0, rise: 0 };
    const part = (kind, name) => { const d = res && doc.get(res.get(kind)); return d instanceof Map ? d.get(String(name).slice(1)) : null; };
    const move = (x, y) => { tl = mul([1, 0, 0, 1, x, y], tl); tm = tl; };
    const show = (s) => {
      const f = g.font; if (!f) return;
      for (let i = 0; i < s.length;) {
        const n = f.mixed ? (s.charCodeAt(i) > 128 ? 2 : 1) : f.size, c = code(s.slice(i, i + n)); i += n;
        const w = (f.widths.get(c) ?? (f.mixed && n === 1 ? 500 : f.first)) * f.unit * g.size, m = mul([g.th, 0, 0, 1, 0, g.rise], mul(tm, g.m)), a = spot(m, 0, 0), b = spot(m, w, 0);
        let u = f.map.get(c) || f.read?.(c) || ''; count.all++;
        if (!u || /[\ue000-\uf8ff\ufffd\0]/.test(u)) { count.lost++; u = '□'; }
        glyphs.push({ u: u.replace(/\u00a0/g, ' '), x: Math.min(a[0], b[0]), to: Math.max(a[0], b[0]), y: a[1], size: Math.hypot(m[2], m[3]) * g.size || 1 });
        tm = mul([1, 0, 0, 1, (w + g.tc + (n === 1 && c === 32 ? g.tw : 0)) * g.th, 0], tm);
      }
    };
    for (;;) {
      const x = r.next(false); if (x === END) break;
      if (!x || typeof x !== 'object' || !('op' in x)) { if (x !== CLOSE) args.push(x); if (args.length > 200) args.shift(); continue; }
      const a = args.splice(0), n = a.map((v) => (typeof v === 'number' ? v : 0));
      switch (x.op) {
        case 'q': stack.push({ ...g }); break;
        case 'Q': g = stack.pop() || g; break;
        case 'cm': if (n.length === 6) g.m = mul(n, g.m); break;
        case 'BT': tm = tl = [1, 0, 0, 1, 0, 0]; break;
        case 'Tf': { const f = part('Font', a[0]), k = f?.ref ?? f; if (f && !fonts.has(k)) fonts.set(k, await fontOf(doc, f)); g.font = fonts.get(k) || null; g.size = n[1]; break; }
        case 'Tc': g.tc = n[0]; break; case 'Tw': g.tw = n[0]; break; case 'Tz': g.th = n[0] / 100; break; case 'TL': g.lead = n[0]; break; case 'Ts': g.rise = n[0]; break;
        case 'Td': move(n[0], n[1]); break; case 'TD': g.lead = -n[1]; move(n[0], n[1]); break;
        case 'Tm': if (n.length === 6) tm = tl = n; break; case 'T*': move(0, -g.lead); break;
        case 'Tj': if (a[0]?.s) show(a[0].s); break;
        case "'": move(0, -g.lead); if (a[0]?.s) show(a[0].s); break;
        case '"': g.tw = n[0]; g.tc = n[1]; move(0, -g.lead); if (a[2]?.s) show(a[2].s); break;
        case 'TJ': for (const v of Array.isArray(a[0]) ? a[0] : []) if (typeof v === 'number') tm = mul([1, 0, 0, 1, -v / 1000 * g.size * g.th, 0], tm); else if (v?.s) show(v.s); break;
        case 'm': paths.push([spot(g.m, n[0], n[1])]); break;
        case 'l': paths.at(-1)?.push(spot(g.m, n[0], n[1])); break;
        case 'c': case 'v': case 'y': paths.at(-1)?.push(spot(g.m, n.at(-2), n.at(-1))); break;
        case 'h': { const p = paths.at(-1); if (p) p.push(p[0]); break; }
        case 're': { const [X, Y, W, H] = n; paths.push([[X, Y], [X + W, Y], [X + W, Y + H], [X, Y + H], [X, Y]].map(([p, q]) => spot(g.m, p, q))); break; }
        case 's': { const p = paths.at(-1); if (p) p.push(p[0]); } // 이어서 S
        case 'S': case 'B': case 'B*': case 'b': case 'b*': paint(paths, true, true); paths = []; break;
        case 'f': case 'F': case 'f*': paint(paths, false, true); paths = []; break;
        case 'n': paths = []; break;
        case 'BI': { const e = /\sID\s[\s\S]*?\sEI(?=\s|$)/g; e.lastIndex = r.at; if (e.exec(src)) r.at = e.lastIndex; break; }
        case 'Do': { const f = doc.get(part('XObject', a[0])); if (f instanceof Map && f.get('Subtype') === '/Form' && deep < 8) await run(await doc.stream(f), doc.get(f.get('Resources')) || res, mul((doc.get(f.get('Matrix')) || [1, 0, 0, 1, 0, 0]).map((v) => doc.get(v)), g.m), deep + 1); break; }
        default:
      }
    }
  }
  const body = doc.get(page.d.get('Contents')), list = Array.isArray(body) ? body : body ? [page.d.get('Contents')] : [], src = [];
  for (const x of list) src.push(await doc.stream(x));
  await run(src.join('\n'), page.res, TURN[((page.turn % 360) + 360) % 360] || [1, 0, 0, 1, 0, 0], 0);
  return { glyphs, up: weld(up), across: weld(across), count };
}
// 칸마다 따로 그은 선을 하나로 잇습니다
function weld(lines) {
  const out = [];
  for (const l of lines.sort((a, b) => a.at - b.at || a.from - b.from)) {
    const near = out.find((o) => Math.abs(o.at - l.at) < 1.6 && l.from <= o.to + 2.5 && l.to >= o.from - 2.5);
    if (near) { near.from = Math.min(near.from, l.from); near.to = Math.max(near.to, l.to); } else out.push({ ...l });
  }
  return out;
}

// ---------- 출력 정보 줄 빼기 ----------
// 쪽 맨 아래의 '학교명/출력한 날과 시각/IP/출력한 사람'은 기록이 아니므로 표를 되살리기 전에 뺍니다. 같은 높이에 있는 표의 글자는 남깁니다.
function unprint(glyphs) {
  // 이어서 찍은 글자끼리(표와 겹쳐 찍힌 경우) 먼저 보고, 다음으로 높이가 같은 글자끼리 봅니다
  const runs = [], rows = [], gone = new Set();
  for (const g of glyphs) {
    if (!g.u.trim()) continue;
    const r = runs.at(-1); if (r && Math.abs(r.y - g.y) < g.size * 0.3 && g.x > r.all.at(-1).x - g.size * 0.3) r.all.push(g); else runs.push({ y: g.y, all: [g] });
    const l = rows.find((q) => Math.abs(q.y - g.y) < g.size * 0.3); if (l) l.all.push(g); else rows.push({ y: g.y, all: [g] });
  }
  for (const row of [...runs, ...rows]) {
    const all = row.all.filter((g) => !gone.has(g));
    if (!all.some((g) => g.u.includes(':'))) continue;
    const line = []; // 겹쳐 쓴 글자는 하나로 묶습니다
    for (const g of all.sort((a, b) => a.x - b.x)) { const p = line.at(-1); if (p && p[0].u === g.u && Math.abs(p[0].x - g.x) < g.size * 0.15) p.push(g); else line.push([g]); }
    let text = ''; const owner = []; line.forEach((q, i) => { for (const c of q[0].u) { text += c; owner.push(i); } });
    const m = PRINT.exec(text); if (!m) continue;
    const near = (i) => line[i + 1] && line[i + 1][0].x - line[i][0].to < line[i][0].size * 1.5;
    let from = owner[m.index], to = owner[m.index + m[0].length - 1];
    while (from > 0 && near(from - 1)) from--;
    while (near(to)) to++;
    for (let i = from; i <= to; i++) for (const g of line[i]) gone.add(g);
  }
  return gone.size ? glyphs.filter((g) => !gone.has(g)) : glyphs;
}

// ---------- 표 되살리기 ----------
const place = (list, v) => { let best = 0; list.forEach((x, i) => { if (Math.abs(x - v) < Math.abs(list[best] - v)) best = i; }); return best; };
const cluster = (values, gap) => { const out = []; for (const v of values.sort((a, b) => a - b)) if (!out.length || v - out.at(-1) > gap) out.push(v); return out; };
function cellsOf({ glyphs, up, across }) {
  const cells = new Map(), loose = [];
  for (const g of glyphs) {
    const x = (g.x + g.to) / 2, y = g.y + g.size * 0.3; let left, right, above, below;
    for (const l of up) if (l.from - 1 <= y && l.to + 1 >= y) { if (l.at <= x) { if (!left || l.at > left.at) left = l; } else if (!right || l.at < right.at) right = l; }
    for (const l of across) if (l.from - 1 <= x && l.to + 1 >= x) { if (l.at >= y) { if (!above || l.at < above.at) above = l; } else if (!below || l.at > below.at) below = l; }
    // 양 끝의 세로선이나 쪽 경계의 가로선을 긋지 않은 표도 있어, 없는 쪽은 다른 선의 끝으로 봅니다
    if (!(left || right) || !(above || below)) { loose.push(g); continue; }
    const side = above || below, post = left || right, box = { left: left?.at ?? side.from, right: right?.at ?? side.to, top: above?.at ?? post.to, bottom: below?.at ?? post.from }, k = `${Math.round(box.left)}|${Math.round(box.top)}`;
    if (!cells.has(k)) cells.set(k, { ...box, glyphs: [] });
    cells.get(k).glyphs.push(g);
  }
  return { cells: [...cells.values()], loose };
}
function linesOf(glyphs) {
  const lines = [];
  for (const g of glyphs) { const l = lines.find((q) => Math.abs(q.y - g.y) < Math.max(q.size, g.size) * 0.45); if (l) { l.all.push(g); l.size = Math.max(l.size, g.size); } else lines.push({ y: g.y, size: g.size, all: [g] }); }
  lines.sort((a, b) => b.y - a.y);
  return lines.map((l) => {
    let text = '', end = null, last = null;
    for (const g of l.all.sort((a, b) => a.x - b.x)) {
      if (last && last.u === g.u && g.u !== ' ' && Math.abs(last.x - g.x) < g.size * 0.15) continue; // 굵게 보이려고 겹쳐 쓴 글자
      if (end !== null && g.x - end > g.size * 0.17 && !text.endsWith(' ') && g.u !== ' ') text += ' ';
      text += g.u; end = Math.max(end ?? g.to, g.to); last = g;
    }
    const ink = l.all.filter((g) => g.u.trim()); if (!ink.length) return null;
    return { text, y: l.y, size: l.size, end: Math.max(...ink.map((g) => g.to)), first: ink[0].to - ink[0].x };
  }).filter(Boolean);
}
// 줄이 바뀐 곳: 다음 글자가 들어갈 자리가 남았는데 줄을 바꿨으면 낱말 사이이므로 빈칸을 넣습니다.
// 그런 곳이 많은 열은 낱말 단위로 줄을 바꾸는 표이므로 모든 줄 사이에 넣습니다.
const roomy = (p, l, edge) => edge - p.end > l.first * 1.05;
function byWord(cells, edge) {
  let all = 0, wide = 0;
  for (const { lines } of cells) for (let i = 1; i < lines.length; i++) if (!/[.!?,\s]$/.test(lines[i - 1].text)) { all++; if (roomy(lines[i - 1], lines[i], edge)) wide++; }
  return all > 0 && wide / all > 0.2;
}
// seams: 빈칸이 있었는지 알 수 없는 채로 이은 자리. 여기에 걸친 띄어쓰기는 오류로 보지 않습니다
function joinLines(lines, edge, words, seams = []) {
  // 줄 사이가 한 줄 넘게 비었으면 문단이 바뀐 것입니다(동아리활동 한 칸에 든 여러 동아리)
  const gaps = lines.slice(1).map((l, i) => lines[i].y - l.y).sort((a, b) => a - b), pitch = gaps[0] || 0;
  return lines.reduce((s, l, i) => {
    if (!i) return l.text;
    const p = lines[i - 1];
    if (p.y - l.y > pitch * 1.6 || (p.y - l.y > l.size * 1.9 && /^\s*\(/.test(l.text)) || /^\s*\([^()]*:[^()]*(?:클럽|동아리)\s*\)/.test(l.text) || (/[.!?)]\s*$/.test(p.text) && /^\s*\([^()]*(?:클럽|동아리)\s*\)/.test(l.text))) return `${s.trimEnd()}\n\n${l.text.trimStart()}`;
    const gap = words || /\s$/.test(p.text) || /^\s/.test(l.text) || /[.!?,]$/.test(p.text) || roomy(p, l, edge);
    if (!gap) seams.push(s.length);
    return gap ? `${s.trimEnd()} ${l.text.trimStart()}` : s + l.text;
  }, '').trim();
}

export async function open(file) {
  if (!('DecompressionStream' in window)) throw new Error('이 브라우저에서는 PDF를 읽을 수 없습니다. 크롬이나 엣지를 새 버전으로 바꾼 뒤 다시 열어 주세요.');
  if (file.size > 30e6) throw new Error('파일이 너무 큽니다(30MB까지). 학급이나 학년별로 나누어 올려 주세요.');
  const s = latin(new Uint8Array(await file.arrayBuffer()));
  if (!s.slice(0, 1024).includes('%PDF-')) throw new Error('PDF 파일이 아닙니다.');
  const pages = [], count = { all: 0, lost: 0 };
  try {
    const doc = new Doc(s), fonts = new Map(); await doc.ready();
    for (const p of doc.pages()) { const got = await readPage(doc, p, fonts); count.all += got.count.all; count.lost += got.count.lost; got.glyphs = unprint(got.glyphs); pages.push(cellsOf(got)); }
  } catch (e) { if (Object.values(STOP).includes(e.message)) throw e; stop('broken'); }
  if (count.all < 5) stop('scan');
  if (count.lost > count.all * 0.02) stop('code');
  const cells = pages.flatMap((p) => p.cells); if (cells.length < 4) stop('table');

  const lefts = cluster(cells.map((c) => c.left), 4), grid = new Map(), covered = new Map(), edges = new Map(), worded = new Set(), seams = new Map(); let rows = 0;
  for (const c of cells) { c.lines = linesOf(c.glyphs); c.col = place(lefts, c.left) + 1; const k = `${c.col}|${Math.round(c.right)}`; for (const l of c.lines) edges.set(k, Math.max(edges.get(k) ?? -1e9, l.end)); }
  const keyOf = (c) => `${c.col}|${Math.round(c.right)}`, words = new Map([...edges].map(([k, edge]) => [k, byWord(cells.filter((c) => keyOf(c) === k), edge)]));
  pages.forEach((p, i) => {
    const tops = cluster(p.cells.map((c) => -c.top), 3);
    if (!i && tops.length) { const head = linesOf(p.loose.filter((g) => g.y > -tops[0])); for (const l of head) grid.set(`1,${++rows}`, l.text.trim()); } // 첫 쪽의 표 위에 적힌 제목
    for (const c of p.cells) {
      const top = place(tops, -c.top), at = `${c.col},${rows + top + 1}`, cuts = [], text = joinLines(c.lines, edges.get(keyOf(c)), words.get(keyOf(c)), cuts);
      if (cuts.length && !grid.has(at)) seams.set(at, cuts);
      if (words.get(keyOf(c))) worded.add(at);
      grid.set(at, grid.has(at) ? `${grid.get(at)} ${text}` : text);
      for (let y = top; y < tops.length && (y === top || tops[y] < -c.bottom - 3); y++) for (let x = c.col; x <= lefts.length && (x === c.col || lefts[x - 1] < c.right - 4); x++) covered.set(`${x},${rows + y + 1}`, at);
    }
    rows += tops.length;
  });
  // 마지막 쪽의 '3 / 10'. 일부만 담긴 파일인지 볼 때 씁니다
  const foot = linesOf((pages.filter((p) => p.cells.length).at(-1) || { loose: [] }).loose).map((l) => /^\s*(\d{1,4})\s*\/\s*(\d{1,4})(?!\d)/.exec(l.text)).find(Boolean);
  const cols = lefts.length, text = (c, r) => grid.get(`${c},${r}`) ?? '';
  const sheet = { name: 'PDF에서 옮긴 표', rows, cols, text, top: (c, r) => grid.get(covered.get(`${c},${r}`) || `${c},${r}`) ?? '', locked: () => false, spaced: (c, r) => worded.has(`${c},${r}`), seams: (c, r) => seams.get(`${c},${r}`) || [], page: foot };
  return { name: file.name, pdf: true, lost: count.lost, sheets: [sheet], save: (edits, log) => save(sheet, edits, log) };
}

// 되풀이된 제목 줄과, 글을 앞 칸에 모아 비게 된 줄은 빼고 새 엑셀을 만듭니다
function save(sheet, edits, log) {
  const now = new Map(edits.map((e) => [`${e.col},${e.row}`, e.text])), moved = new Set(edits.filter((e) => e.text === '').map((e) => e.row)), seen = new Set(), out = [];
  for (let r = 1; r <= sheet.rows; r++) {
    const was = [], row = []; for (let c = 1; c <= sheet.cols; c++) { was.push(sheet.text(c, r)); row.push(now.get(`${c},${r}`) ?? sheet.text(c, r)); }
    const filled = row.filter((v) => v.trim()), key = was.join('\u0001');
    if (!filled.length || (was.filter((v) => v.trim()).length > 1 && seen.has(key))) continue;
    if (moved.has(r) && out.length && row.every((v, i) => !v.trim() || v === out.at(-1)[i])) continue;
    seen.add(key); out.push(row);
  }
  const widths = Array.from({ length: sheet.cols }, (_, i) => Math.min(60, Math.max(8, ...out.slice(0, 200).map((r) => r[i].length * 1.6))));
  return make('PDF에서 옮긴 표', out, widths, log);
}
