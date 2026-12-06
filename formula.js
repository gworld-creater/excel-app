/* 수식 토크나이저 / 파서 / 평가기 / 참조 이동 */
(function (XL) {
'use strict';
const COLMAX = 16384, ROWMAX = 1048576;
const colIdx = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const colName = c => { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
const cellName = (r, c) => colName(c) + (r + 1);

class XlErr { constructor(c) { this.code = c; } toString() { return this.code; } }
const ERR = {};
['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'].forEach(c => ERR[c] = new XlErr(c));
const eDIV = ERR['#DIV/0!'], eVAL = ERR['#VALUE!'], eREF = ERR['#REF!'], eNAME = ERR['#NAME?'], eNUM = ERR['#NUM!'], eNA = ERR['#N/A'];
class ParseErr extends Error {}
class Rg {
  constructor(sh, r1, c1, r2, c2) { this.sh = sh; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2; }
  get rows() { return this.r2 - this.r1 + 1; } get cols() { return this.c2 - this.c1 + 1; }
}
class Arr {
  constructor(d) { this.d = d; this.rows = d.length; this.cols = d.length ? d[0].length : 0; }
}
const MISSING = { missing: true };
const isErr = v => v instanceof XlErr;

/* ---------- 토크나이저 ---------- */
const RE = {
  ws: /\s+/y, num: /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y,
  err: /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)/iy,
  sheet: /(?:'((?:[^']|'')+)'|([A-Za-z_À-￿][\w.À-￿]*))!/y,
  cell: /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(!À-￿])/y,
  cellNoLook: /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y,
  colr: /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w.(!À-￿])/y,
  rowr: /(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w.(!À-￿])/y,
  id: /[A-Za-z_\\À-￿][\w.À-￿]*/y
};
function m(re, s, i) { re.lastIndex = i; return re.exec(s); }
function validCell(cl, rw) { return cl >= 0 && cl < COLMAX && rw >= 0 && rw < ROWMAX; }

function tokenize(src) {
  const toks = []; let i = 0; const n = src.length;
  const push = (t, s, e, o) => { const k = { t, s, e }; if (o) Object.assign(k, o); toks.push(k); return k; };
  const lastSig = () => { for (let j = toks.length - 1; j >= 0; j--) if (toks[j].t !== 'ws') return toks[j]; return null; };
  function tryRef(p, sheet, start) {
    let r;
    if ((r = m(RE.colr, src, p))) {
      const c1 = colIdx(r[2]), c2 = colIdx(r[4]);
      if (c1 < COLMAX && c2 < COLMAX) return push('ref', start, p + r[0].length, { sheet, kind: 'col', r1: 0, r2: ROWMAX - 1, c1, c2, a: [false, !!r[1], false, !!r[3]] });
    }
    if ((r = m(RE.rowr, src, p))) {
      const r1 = +r[2] - 1, r2 = +r[4] - 1;
      if (r1 >= 0 && r2 >= 0 && r1 < ROWMAX && r2 < ROWMAX) return push('ref', start, p + r[0].length, { sheet, kind: 'row', c1: 0, c2: COLMAX - 1, r1, r2, a: [!!r[1], false, !!r[3], false] });
    }
    if ((r = m(RE.cell, src, p))) {
      const c1 = colIdx(r[2]), r1 = +r[4] - 1;
      if (validCell(c1, r1)) {
        let end = p + r[0].length; let c2 = c1, r2 = r1, a2 = [!!r[1], !!r[3]]; let kind = 'cell';
        if (src[end] === ':') {
          const r2m = m(RE.cell, src, end + 1);
          if (r2m) { const cc = colIdx(r2m[2]), rr = +r2m[4] - 1; if (validCell(cc, rr)) { c2 = cc; r2 = rr; a2 = [!!r2m[1], !!r2m[3]]; end = end + 1 + r2m[0].length; kind = 'range'; } }
        }
        return push('ref', start, end, { sheet, kind, r1, c1, r2, c2, a: [!!r[3], !!r[1], kind === 'range' ? a2[1] : !!r[3], kind === 'range' ? a2[0] : !!r[1]] });
      }
    }
    if (src.startsWith('#REF!', p)) return push('ref', start, p + 5, { sheet, kind: 'bad' });
    return null;
  }
  while (i < n) {
    const ch = src[i]; let r;
    if (/\s/.test(ch)) { r = m(RE.ws, src, i); push('ws', i, i + r[0].length); i += r[0].length; continue; }
    if (ch === '"') {
      let j = i + 1, s = '';
      while (j < n) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; }
      if (j >= n) throw new ParseErr('문자열 닫힘');
      push('str', i, j + 1, { v: s }); i = j + 1; continue;
    }
    if (ch === '#') {
      if ((r = m(RE.err, src, i))) { push('err', i, i + r[0].length, { v: r[0].toUpperCase() }); i += r[0].length; continue; }
      push('op', i, i + 1, { v: '#' }); i++; continue;
    }
    if (/[0-9$]/.test(ch) || (ch === '.' && /\d/.test(src[i + 1] || ''))) {
      const last = lastSig();
      const afterRef = last && (last.t === 'ref' || last.t === 'rp') ;
      if (!afterRef && (/[0-9$]/.test(ch)) && (r = m(RE.rowr, src, i))) { if (tryRef(i, null, i)) { i = toks[toks.length - 1].e; continue; } }
      if (ch === '$') { if (tryRef(i, null, i)) { i = toks[toks.length - 1].e; continue; } throw new ParseErr('$'); }
      if ((r = m(RE.num, src, i))) { push('num', i, i + r[0].length, { v: parseFloat(r[0]) }); i += r[0].length; continue; }
    }
    // 시트 접두사
    if (ch === "'" || /[A-Za-z_À-￿]/.test(ch)) {
      if ((r = m(RE.sheet, src, i))) {
        const sname = r[1] !== undefined ? r[1].replace(/''/g, "'") : r[2];
        const p = i + r[0].length;
        if (tryRef(p, sname, i)) { i = toks[toks.length - 1].e; continue; }
        if ((r = m(RE.id, src, p))) { push('name', i, p + r[0].length, { v: r[0], sheet: sname }); i = p + r[0].length; continue; }
        throw new ParseErr('시트 참조');
      }
      if (ch !== "'") {
        if (tryRef(i, null, i)) { i = toks[toks.length - 1].e; continue; }
        if ((r = m(RE.id, src, i))) {
          const id = r[0]; let e = i + id.length;
          if (src[e] === '(') { push('func', i, e, { v: id }); i = e; continue; }
          if (/^(TRUE|FALSE)$/i.test(id) && src[e] !== '[') { push('bool', i, e, { v: id.toUpperCase() === 'TRUE' }); i = e; continue; }
          if (src[e] === '[') { const be = bracketEnd(src, e); push('struct', i, be, { table: id, text: src.slice(e, be) }); i = be; continue; }
          push('name', i, e, { v: id }); i = e; continue;
        }
      }
    }
    if (ch === '[') { const be = bracketEnd(src, i); push('struct', i, be, { table: null, text: src.slice(i, be) }); i = be; continue; }
    const two = src.substr(i, 2);
    if (two === '<>' || two === '<=' || two === '>=') { push('op', i, i + 2, { v: two }); i += 2; continue; }
    if ('+-*/^&=<>%:'.includes(ch)) { push('op', i, i + 1, { v: ch }); i++; continue; }
    if (ch === '(') { push('lp', i, i + 1); i++; continue; }
    if (ch === ')') { push('rp', i, i + 1); i++; continue; }
    if (ch === ',') { push('comma', i, i + 1); i++; continue; }
    if (ch === ';') { push('semi', i, i + 1); i++; continue; }
    if (ch === '{') { push('lb', i, i + 1); i++; continue; }
    if (ch === '}') { push('rb', i, i + 1); i++; continue; }
    if (ch === '@') { push('op', i, i + 1, { v: '@' }); i++; continue; }
    throw new ParseErr('알 수 없는 문자 ' + ch);
  }
  return toks;
}
function bracketEnd(src, i) {
  let d = 0;
  for (let j = i; j < src.length; j++) {
    if (src[j] === '[') d++;
    else if (src[j] === ']') { d--; if (d === 0) return j + 1; }
    else if (src[j] === "'") j++;
  }
  throw new ParseErr('대괄호');
}

/* ---------- 파서 ---------- */
const PREC = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
const parseCache = new Map();
function parse(src) {
  let a = parseCache.get(src);
  if (a) { if (a instanceof Error) throw a; return a; }
  try {
    a = parseInner(src);
  } catch (e) { if (parseCache.size > 20000) parseCache.clear(); parseCache.set(src, e instanceof ParseErr ? e : new ParseErr(String(e))); throw e; }
  if (parseCache.size > 20000) parseCache.clear();
  parseCache.set(src, a); return a;
}
function parseInner(src) {
  const toks = tokenize(src).filter(t => t.t !== 'ws');
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  function expect(t) { const k = next(); if (!k || k.t !== t) throw new ParseErr('예상: ' + t); return k; }
  function parseExpr(min) {
    let left = parsePrefix();
    for (;;) {
      const t = peek();
      if (!t || t.t !== 'op' || !(t.v in PREC) || PREC[t.v] < min) break;
      const pr = PREC[t.v]; next();
      const right = parseExpr(pr + 1);
      left = { t: 'bin', op: t.v, l: left, r: right };
    }
    return left;
  }
  function parsePrefix() {
    const t = peek();
    if (t && t.t === 'op' && (t.v === '-' || t.v === '+')) { next(); const e = parsePrefix(); return { t: 'un', op: t.v, e }; }
    if (t && t.t === 'op' && t.v === '@') { next(); return parsePrefix(); }
    return parsePostfix(parsePrimary());
  }
  function parsePostfix(node) {
    for (;;) {
      const t = peek();
      if (!t || t.t !== 'op') break;
      if (t.v === '%') { next(); node = { t: 'pct', e: node }; continue; }
      if (t.v === '#') { next(); node = { t: 'spill', e: node }; continue; }
      if (t.v === ':') {
        next(); const r = parsePrimary();
        if (node.t === 'ref' && r.t === 'ref' && node.kind !== 'bad' && r.kind !== 'bad' && (!r.sheet || !node.sheet || r.sheet === node.sheet))
          node = { t: 'ref', sheet: node.sheet || r.sheet, kind: 'range', r1: Math.min(node.r1, r.r1), c1: Math.min(node.c1, r.c1), r2: Math.max(node.r2, r.r2), c2: Math.max(node.c2, r.c2), a: [node.a[0], node.a[1], r.a[2], r.a[3]] };
        else node = { t: 'rangeop', l: node, r };
        continue;
      }
      break;
    }
    return node;
  }
  function parsePrimary() {
    const t = next();
    if (!t) throw new ParseErr('수식이 끝남');
    switch (t.t) {
      case 'num': return { t: 'num', v: t.v };
      case 'str': return { t: 'str', v: t.v };
      case 'bool': return { t: 'bool', v: t.v };
      case 'err': return { t: 'err', v: t.v };
      case 'ref': return t.kind === 'bad' ? { t: 'err', v: '#REF!' } : { t: 'ref', sheet: t.sheet, kind: t.kind, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2, a: t.a };
      case 'name': return { t: 'name', name: t.v, sheet: t.sheet };
      case 'struct': return { t: 'struct', table: t.table, text: t.text };
      case 'func': {
        next(); // (
        const args = [];
        if (peek() && peek().t === 'rp') { next(); return { t: 'func', name: normFn(t.v), args }; }
        for (;;) {
          const k = peek();
          if (!k) throw new ParseErr('괄호');
          if (k.t === 'comma') { args.push({ t: 'missing' }); next(); continue; }
          if (k.t === 'rp') { args.push({ t: 'missing' }); next(); break; }
          args.push(parseExpr(1));
          const d = next();
          if (!d) throw new ParseErr('괄호');
          if (d.t === 'rp') break;
          if (d.t !== 'comma') throw new ParseErr('쉼표');
          if (peek() && peek().t === 'rp') { args.push({ t: 'missing' }); next(); break; }
        }
        return { t: 'func', name: normFn(t.v), args };
      }
      case 'lp': { const e = parseExpr(1); expect('rp'); return { t: 'paren', e }; }
      case 'lb': {
        const rows = [[]];
        for (;;) {
          let k = next(); if (!k) throw new ParseErr('중괄호');
          let neg = false;
          if (k.t === 'op' && (k.v === '-' || k.v === '+')) { neg = k.v === '-'; k = next(); }
          if (k.t === 'num') rows[rows.length - 1].push(neg ? -k.v : k.v);
          else if (k.t === 'str') rows[rows.length - 1].push(k.v);
          else if (k.t === 'bool') rows[rows.length - 1].push(k.v);
          else if (k.t === 'err') rows[rows.length - 1].push(ERR[k.v] || eVAL);
          else throw new ParseErr('배열 상수');
          const d = next();
          if (!d) throw new ParseErr('중괄호');
          if (d.t === 'rb') break;
          if (d.t === 'semi') rows.push([]);
          else if (d.t !== 'comma') throw new ParseErr('배열 상수');
        }
        return { t: 'arr', d: rows };
      }
    }
    throw new ParseErr('예상치 못한 토큰');
  }
  const ast = parseExpr(1);
  if (p < toks.length) throw new ParseErr('수식 끝에 불필요한 내용');
  return ast;
}
function normFn(n) { return n.toUpperCase().replace(/^_XL(FN|WS)\./, '').replace(/^_XLFN\./, ''); }

/* ---------- 참조 문자열 ---------- */
function sheetPrefix(name) {
  if (name == null) return '';
  if (/^[A-Za-z_À-￿][\w.À-￿]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^R\d*C\d*$/i.test(name)) return name + '!';
  return "'" + name.replace(/'/g, "''") + "'!";
}
function refToStr(t) {
  const pre = sheetPrefix(t.sheet);
  if (t.kind === 'bad') return pre + '#REF!';
  const [ar1, ac1, ar2, ac2] = t.a;
  const cn = (c, a) => (a ? '$' : '') + colName(c);
  const rn = (r, a) => (a ? '$' : '') + (r + 1);
  if (t.kind === 'col') return pre + cn(t.c1, ac1) + ':' + cn(t.c2, ac2);
  if (t.kind === 'row') return pre + rn(t.r1, ar1) + ':' + rn(t.r2, ar2);
  if (t.kind === 'cell') return pre + cn(t.c1, ac1) + rn(t.r1, ar1);
  return pre + cn(t.c1, ac1) + rn(t.r1, ar1) + ':' + cn(t.c2, ac2) + rn(t.r2, ar2);
}
function rewrite(src, fn) {
  let toks; try { toks = tokenize(src); } catch (e) { return src; }
  let out = '', last = 0;
  for (const t of toks) {
    if (t.t === 'ref' || t.t === 'name' || t.t === 'func' || t.t === 'bool') {
      const nt = fn(t);
      if (nt != null) { out += src.slice(last, t.s) + nt; last = t.e; }
    }
  }
  return out + src.slice(last);
}
function normalize(src) {
  return rewrite(src, t => t.t === 'ref' ? refToStr(t) : t.t === 'func' ? t.v.toUpperCase() : t.t === 'bool' ? (t.v ? 'TRUE' : 'FALSE') : null);
}
function translate(f, dr, dc) {
  if (!dr && !dc) return f;
  return rewrite(f, t => {
    if (t.t !== 'ref' || t.kind === 'bad') return null;
    const n = Object.assign({}, t);
    const [ar1, ac1, ar2, ac2] = t.a;
    if (t.kind !== 'col') { if (!ar1) n.r1 += dr; if (!ar2) n.r2 += dr; }
    if (t.kind !== 'row') { if (!ac1) n.c1 += dc; if (!ac2) n.c2 += dc; }
    if (n.r1 < 0 || n.c1 < 0 || n.r2 >= ROWMAX || n.c2 >= COLMAX || n.r2 < 0 || n.c2 < 0 || n.r1 >= ROWMAX || n.c1 >= COLMAX) return '#REF!';
    return refToStr(n);
  });
}
/* 행/열 삽입·삭제 시 수식 조정. op: {dim:'row'|'col', at, n} (n>0 삽입, n<0 삭제) */
function adjust(f, ownerName, targetName, op) {
  const tn = targetName.toLowerCase();
  return rewrite(f, t => {
    if (t.t !== 'ref' || t.kind === 'bad') return null;
    if ((t.sheet == null ? ownerName : t.sheet).toLowerCase() !== tn) return null;
    const n = Object.assign({}, t);
    const row = op.dim === 'row';
    if ((row && t.kind === 'col') || (!row && t.kind === 'row')) return null;
    let a = row ? t.r1 : t.c1, b = row ? t.r2 : t.c2;
    if (op.n > 0) { if (a >= op.at) a += op.n; if (b >= op.at) b += op.n; }
    else {
      const k = -op.n;
      const na = a < op.at ? a : (a >= op.at + k ? a - k : op.at);
      const nb = b < op.at ? b : (b >= op.at + k ? b - k : op.at - 1);
      if (nb < na || (a >= op.at && b < op.at + k)) return '#REF!';
      a = na; b = nb;
    }
    if (row) { n.r1 = a; n.r2 = b; } else { n.c1 = a; n.c2 = b; }
    return refToStr(n);
  });
}
function renameSheet(f, oldName, newName) {
  const o = oldName.toLowerCase();
  return rewrite(f, t => {
    if ((t.t === 'ref' || t.t === 'name') && t.sheet && t.sheet.toLowerCase() === o) {
      if (t.t === 'ref') return refToStr(Object.assign({}, t, { sheet: newName }));
      return sheetPrefix(newName) + t.v;
    }
    return null;
  });
}
function refsIn(f) {
  const out = [];
  try { for (const t of tokenize(f)) if (t.t === 'ref' && t.kind !== 'bad') out.push(t); } catch (e) { }
  return out;
}
/* A1 문자열 → {r1,c1,r2,c2,sheet} */
function parseRef(s) {
  try {
    const toks = tokenize(s).filter(t => t.t !== 'ws');
    if (toks.length === 1 && toks[0].t === 'ref' && toks[0].kind !== 'bad') return toks[0];
  } catch (e) { }
  return null;
}

/* ---------- 값 변환 ---------- */
function getV(sh, r, c) {
  const k = r * COLMAX + c;
  const cell = sh.cells.get(k);
  if (!cell) { if (sh.spill.size) { const sp = sh.spill.get(k); if (sp !== undefined) return sp; } return null; }
  if (cell.f === undefined) return cell.v === undefined ? null : cell.v;
  return calcCell(sh, k, cell, r, c);
}
const PENDING = { pending: true };
function calcCell(sh, k, cell, r, c) {
  const memo = sh.calc.get(k);
  if (memo !== undefined) { if (memo === PENDING) { sh.wb.circ = true; return 0; } return memo; }
  sh.calc.set(k, PENDING);
  let out;
  try {
    const ast = parse(cell.f);
    const v = ev(ast, { wb: sh.wb, sh, r, c });
    out = finalize(sh, k, cell, v, r, c);
  } catch (e) {
    if (e instanceof XlErr) out = e;
    else if (e instanceof ParseErr) out = eNAME;
    else { out = eVAL; if (XL.debug) console.error(cell.f, e); }
  }
  if (out === eNAME && cell.cv !== undefined) out = cell.cv;
  sh.calc.set(k, out);
  return out;
}
function finalize(sh, k, cell, v, r, c) {
  if (v instanceof Rg) {
    if (v.rows * v.cols === 1) return derefNull(getV(v.sh, v.r1, v.c1));
    if (cell.ii) {
      // 암시적 교차
      if (v.cols === 1 && r >= v.r1 && r <= v.r2) return derefNull(getV(v.sh, r, v.c1));
      if (v.rows === 1 && c >= v.c1 && c <= v.c2) return derefNull(getV(v.sh, v.r1, c));
      return eVAL;
    }
    v = rangeArr(v);
  }
  if (v instanceof Arr) {
    if (v.rows * v.cols === 1) return derefNull(v.d[0][0]);
    if (cell.ii) return derefNull(v.d[0][0]);
    return doSpill(sh, k, r, c, v);
  }
  return derefNull(v);
}
function derefNull(v) { return v === null || v === undefined ? 0 : v; }
function doSpill(sh, k, r, c, arr) {
  const r2 = r + arr.rows - 1, c2 = c + arr.cols - 1;
  if (r2 >= ROWMAX || c2 >= COLMAX) return eSPILL();
  for (let i = r; i <= r2; i++) for (let j = c; j <= c2; j++) {
    if (i === r && j === c) continue;
    const kk = i * COLMAX + j;
    const ce = sh.cells.get(kk);
    if ((ce && (ce.v !== undefined && ce.v !== null && ce.v !== '' || ce.f !== undefined)) ) return eSPILL();
    const ow = sh.spillOwner.get(kk);
    if (ow !== undefined && ow !== k) return eSPILL();
  }
  for (let i = r; i <= r2; i++) for (let j = c; j <= c2; j++) {
    const kk = i * COLMAX + j;
    sh.spillOwner.set(kk, k);
    if (!(i === r && j === c)) sh.spill.set(kk, arr.d[i - r][j - c]);
  }
  sh.spillRanges.set(k, { r1: r, c1: c, r2, c2 });
  return arr.d[0][0];
}
const eSPILL = () => ERR['#SPILL!'];

function extentClip(rg) {
  const ex = rg.sh.extent();
  return new Rg(rg.sh, rg.r1, rg.c1, Math.min(rg.r2, Math.max(rg.r1, ex.r)), Math.min(rg.c2, Math.max(rg.c1, ex.c)));
}
function rangeArr(rg) {
  if (rg.r2 - rg.r1 > 100000 || rg.rows * rg.cols > 2000000) rg = extentClip(rg);
  const d = [];
  for (let r = rg.r1; r <= rg.r2; r++) { const row = []; for (let c = rg.c1; c <= rg.c2; c++) row.push(getV(rg.sh, r, c)); d.push(row); }
  return new Arr(d);
}
function toArr(v) {
  if (v instanceof Arr) return v;
  if (v instanceof Rg) return rangeArr(v);
  return new Arr([[v]]);
}
function scalar(v) {
  if (v instanceof Rg) { if (v.rows * v.cols === 1) return getV(v.sh, v.r1, v.c1); const a = rangeArr(v); return a.d[0][0]; }
  if (v instanceof Arr) return v.d[0][0];
  return v;
}
function isMulti(v) { return (v instanceof Rg && v.rows * v.cols > 1) || (v instanceof Arr && v.rows * v.cols > 1); }

function parseNumStr(s) { const r = XL.fmt.parseTyped(s); return r ? r.v : null; }
function toNum(v) {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') { const n = parseNumStr(v); if (n === null) throw eVAL; return n; }
  if (v instanceof XlErr) throw v;
  throw eVAL;
}
function toStr(v) {
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return XL.fmt.numToStr(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v === null || v === undefined) return '';
  if (v instanceof XlErr) throw v;
  return String(v);
}
function toBool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null || v === undefined) return false;
  if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; throw eVAL; }
  if (v instanceof XlErr) throw v;
  throw eVAL;
}
function typeRank(v) { return typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 0; }
function cmp(a, b) {
  if (a === null || a === undefined) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null || b === undefined) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = typeRank(a), rb = typeRank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (ra === 2) { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  if (ra === 1) { if (a === b) return 0; if (Math.abs(a - b) <= 1e-15 * Math.max(Math.abs(a), Math.abs(b))) return 0; return a < b ? -1 : 1; }
  return a === b ? 0 : (a ? 1 : -1);
}

/* ---------- 평가 ---------- */
const FN = {};
function resolveSheet(node, ctx) {
  if (node.sheet == null) return ctx.sh;
  const s = ctx.wb.sheetByName(node.sheet);
  if (!s) throw eREF;
  return s;
}
function binScalar(op, a, b) {
  if (a instanceof XlErr) return a; if (b instanceof XlErr) return b;
  try {
    switch (op) {
      case '+': return toNum(a) + toNum(b);
      case '-': return toNum(a) - toNum(b);
      case '*': return toNum(a) * toNum(b);
      case '/': { const d = toNum(b); if (d === 0) return eDIV; return toNum(a) / d; }
      case '^': { const x = toNum(a), y = toNum(b); if (x === 0 && y === 0) return eNUM; const r = Math.pow(x, y); if (isNaN(r) || !isFinite(r)) return eNUM; return r; }
      case '&': return toStr(a) + toStr(b);
      case '=': return cmp(a, b) === 0;
      case '<>': return cmp(a, b) !== 0;
      case '<': return cmp(a, b) < 0;
      case '>': return cmp(a, b) > 0;
      case '<=': return cmp(a, b) <= 0;
      case '>=': return cmp(a, b) >= 0;
    }
  } catch (e) { if (e instanceof XlErr) return e; throw e; }
  return eVAL;
}
function bcast(a, b, f) {
  const A = toArr(a), B = toArr(b);
  const rows = Math.max(A.rows, B.rows), cols = Math.max(A.cols, B.cols);
  const d = [];
  for (let i = 0; i < rows; i++) {
    const row = [];
    for (let j = 0; j < cols; j++) {
      const ai = A.rows === 1 ? 0 : i, aj = A.cols === 1 ? 0 : j, bi = B.rows === 1 ? 0 : i, bj = B.cols === 1 ? 0 : j;
      if (ai >= A.rows || aj >= A.cols || bi >= B.rows || bj >= B.cols) row.push(eNA);
      else row.push(f(A.d[ai][aj], B.d[bi][bj]));
    }
    d.push(row);
  }
  return new Arr(d);
}
function ev(n, ctx) {
  switch (n.t) {
    case 'num': case 'str': case 'bool': return n.v;
    case 'err': return ERR[n.v] || eVAL;
    case 'paren': return ev(n.e, ctx);
    case 'ref': {
      const sh = resolveSheet(n, ctx);
      return new Rg(sh, n.r1, n.c1, n.r2, n.c2);
    }
    case 'arr': return new Arr(n.d);
    case 'bin': {
      const a = ev(n.l, ctx), b = ev(n.r, ctx);
      if (!isMulti(a) && !isMulti(b)) return binScalar(n.op, scalar(a), scalar(b));
      return bcast(a, b, (x, y) => binScalar(n.op, x, y));
    }
    case 'un': {
      const a = ev(n.e, ctx);
      const f = x => { if (x instanceof XlErr) return x; if (n.op === '+') return x; try { return -toNum(x); } catch (e) { return e; } };
      if (isMulti(a)) return new Arr(toArr(a).d.map(r => r.map(f)));
      return f(scalar(a));
    }
    case 'pct': {
      const a = ev(n.e, ctx);
      const f = x => { if (x instanceof XlErr) return x; try { return toNum(x) / 100; } catch (e) { return e; } };
      if (isMulti(a)) return new Arr(toArr(a).d.map(r => r.map(f)));
      return f(scalar(a));
    }
    case 'name': return evName(n, ctx);
    case 'struct': return evStruct(n, ctx);
    case 'spill': {
      const a = ev(n.e, ctx);
      if (!(a instanceof Rg)) throw eREF;
      const k = a.r1 * COLMAX + a.c1;
      const sr = a.sh.spillRanges.get(k);
      if (!sr) { const cell = a.sh.cells.get(k); if (cell && cell.f !== undefined) { calcCell(a.sh, k, cell, a.r1, a.c1); const s2 = a.sh.spillRanges.get(k); if (s2) return new Rg(a.sh, s2.r1, s2.c1, s2.r2, s2.c2); } return a; }
      return new Rg(a.sh, sr.r1, sr.c1, sr.r2, sr.c2);
    }
    case 'rangeop': {
      const a = ev(n.l, ctx), b = ev(n.r, ctx);
      if (!(a instanceof Rg) || !(b instanceof Rg)) throw eVAL;
      return new Rg(a.sh, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2));
    }
    case 'missing': return MISSING;
    case 'func': {
      const def = FN[n.name];
      if (!def) {
        // 사용자 정의 이름의 LAMBDA 등 미지원
        throw eNAME;
      }
      if (n.args.length < def.min || n.args.length > def.max) throw eVAL;
      if (def.lazy) return def.f(n.args, ctx);
      const args = n.args.map(a => ev(a, ctx));
      return def.f(args, ctx);
    }
  }
  throw eVAL;
}
function evName(n, ctx) {
  const wb = ctx.wb; const key = n.name.toUpperCase();
  if (ctx.lets && ctx.lets.has(key)) return ctx.lets.get(key);
  let def = null;
  const sIdx = n.sheet ? wb.sheets.findIndex(s => s.name.toLowerCase() === n.sheet.toLowerCase()) : wb.sheets.indexOf(ctx.sh);
  def = wb.names.get(sIdx + ':' + key) || wb.names.get('*:' + key);
  if (!def) throw eNAME;
  if (ctx.nameDepth > 20) throw eREF;
  const ast = parse(def.ref);
  return ev(ast, Object.assign({}, ctx, { nameDepth: (ctx.nameDepth || 0) + 1, sh: wb.sheets[def.scope] || ctx.sh }));
}
function evStruct(n, ctx) {
  const wb = ctx.wb;
  let tbl = null;
  if (n.table) { for (const s of wb.sheets) for (const t of s.tables) if (t.name.toLowerCase() === n.table.toLowerCase()) tbl = { t, s }; }
  else { for (const t of ctx.sh.tables) { const rg = t.rg; if (ctx.r >= rg.r1 && ctx.r <= rg.r2 && ctx.c >= rg.c1 && ctx.c <= rg.c2) tbl = { t, s: ctx.sh }; } }
  if (!tbl) throw eREF;
  const t = tbl.t, sh = tbl.s, rg = t.rg;
  const hdr = t.header !== false ? 1 : 0, tot = t.totals ? 1 : 0;
  const dr1 = rg.r1 + hdr, dr2 = rg.r2 - tot;
  // 항목 분해
  let body = n.text.slice(1, -1).trim();
  const items = [];
  if (body.startsWith('[')) { const re = /\[((?:[^\[\]']|'.)*)\]/g; let mm; while ((mm = re.exec(body))) items.push(mm[1].replace(/'(.)/g, '$1')); }
  else items.push(body.replace(/'(.)/g, '$1'));
  let colsSel = [], rowsMode = 'data';
  const colOf = nm => { const i = t.cols.findIndex(c => c.toLowerCase() === nm.toLowerCase()); if (i < 0) throw eREF; return rg.c1 + i; };
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    if (it.startsWith('#')) {
      const u = it.toUpperCase();
      if (u === '#ALL') rowsMode = 'all'; else if (u === '#HEADERS') rowsMode = 'hdr'; else if (u === '#TOTALS') rowsMode = 'tot'; else if (u === '#DATA') rowsMode = 'data'; else if (u === '#THIS ROW') rowsMode = 'this';
    } else if (it.startsWith('@')) { rowsMode = 'this'; if (it.length > 1) colsSel.push(colOf(it.slice(1))); }
    else if (it.includes(':') && /^\s*.+:.+$/.test(it) && t.cols.every(c => c !== it)) { const [a, b] = it.split(':'); colsSel.push(colOf(a.trim()), colOf(b.trim())); }
    else colsSel.push(colOf(it));
  }
  // 열 범위 (a:b) 처리: items 중 연속 두 개가 ':' 로 이어진 경우
  if (/\]\s*:\s*\[/.test(body) && colsSel.length >= 2) colsSel = [Math.min(...colsSel), Math.max(...colsSel)];
  let c1 = rg.c1, c2 = rg.c2;
  if (colsSel.length) { c1 = Math.min(...colsSel); c2 = Math.max(...colsSel); }
  let r1, r2;
  switch (rowsMode) {
    case 'all': r1 = rg.r1; r2 = rg.r2; break;
    case 'hdr': r1 = r2 = rg.r1; break;
    case 'tot': r1 = r2 = rg.r2; break;
    case 'this': r1 = r2 = ctx.r; break;
    default: r1 = dr1; r2 = dr2;
  }
  return new Rg(sh, r1, c1, r2, c2);
}

/* ---------- 범위 순회 ---------- */
// 값이 있는 셀만 순회 (희소). cb(v,r,c)
function sparse(rg, cb) {
  const sh = rg.sh; const area = rg.rows * rg.cols;
  if (area <= 4096 || area <= sh.cells.size * 2) {
    const ex = sh.extent();
    const rr2 = Math.min(rg.r2, ex.r), cc2 = Math.min(rg.c2, ex.c);
    for (let r = rg.r1; r <= rr2; r++) for (let c = rg.c1; c <= cc2; c++) {
      const v = getV(sh, r, c); if (v !== null) cb(v, r, c);
    }
    return;
  }
  const keys = [];
  for (const [k] of sh.cells) { const r = Math.floor(k / COLMAX), c = k % COLMAX; if (r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) keys.push(k); }
  for (const [k] of sh.spill) { const r = Math.floor(k / COLMAX), c = k % COLMAX; if (r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) keys.push(k); }
  keys.sort((a, b) => a - b);
  for (const k of keys) { const r = Math.floor(k / COLMAX), c = k % COLMAX; const v = getV(sh, r, c); if (v !== null) cb(v, r, c); }
}

XL.F = {
  XlErr, ERR, eDIV, eVAL, eREF, eNAME, eNUM, eNA, ParseErr, Rg, Arr, MISSING, isErr, COLMAX, ROWMAX,
  colIdx, colName, cellName, tokenize, parse, refToStr, rewrite, normalize, translate, adjust, renameSheet, refsIn, parseRef, sheetPrefix,
  getV, calcCell, rangeArr, toArr, scalar, isMulti, toNum, toStr, toBool, cmp, FN, ev, sparse, bcast, parseNumStr, extentClip, derefNull, binScalar
};
})(window.XL = window.XL || {});
