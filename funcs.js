/* 함수 라이브러리 */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt;
const { XlErr, ERR, eDIV, eVAL, eREF, eNAME, eNUM, eNA, Rg, Arr, MISSING, getV, rangeArr, toArr, scalar, toNum, toStr, toBool, cmp, FN, sparse, parse, ev, isMulti, COLMAX, ROWMAX } = F;

/* ---------- 등록 도우미 ---------- */
function S(name, min, max, fn, opt) {
  opt = opt || {};
  const call = sv => {
    if (!opt.errOk) for (const a of sv) if (a instanceof XlErr) return a;
    try { return fn(...sv.map(x => x === MISSING ? undefined : x)); } catch (e) { if (e instanceof XlErr) return e; throw e; }
  };
  FN[name] = {
    min, max, f: args => {
      let multi = false; const sv = new Array(args.length);
      for (let i = 0; i < args.length; i++) {
        const a = args[i];
        if (a instanceof Rg) { if (a.rows * a.cols === 1) sv[i] = getV(a.sh, a.r1, a.c1); else { multi = true; sv[i] = a; } }
        else if (a instanceof Arr) { if (a.rows * a.cols === 1) sv[i] = a.d[0][0]; else { multi = true; sv[i] = a; } }
        else sv[i] = a;
      }
      if (!multi) return call(sv);
      const arrs = sv.map(a => (a instanceof Rg) ? rangeArr(a) : (a instanceof Arr ? a : null));
      let rows = 1, cols = 1;
      arrs.forEach(a => { if (a) { rows = Math.max(rows, a.rows); cols = Math.max(cols, a.cols); } });
      const d = [];
      for (let i = 0; i < rows; i++) {
        const row = [];
        for (let j = 0; j < cols; j++) {
          const av = sv.map((x, k) => { const a = arrs[k]; if (!a) return x; const ii = a.rows === 1 ? 0 : i, jj = a.cols === 1 ? 0 : j; return (ii >= a.rows || jj >= a.cols) ? eNA : a.d[ii][jj]; });
          row.push(call(av));
        }
        d.push(row);
      }
      return new Arr(d);
    }
  };
}
function R(name, min, max, fn) {
  FN[name] = { min, max, f: (args, ctx) => { try { return fn(args.map(a => a === MISSING ? undefined : a), ctx); } catch (e) { if (e instanceof XlErr) return e; throw e; } } };
}
function L(name, min, max, fn) {
  FN[name] = { min, max, lazy: true, f: (args, ctx) => { try { return fn(args, ctx); } catch (e) { if (e instanceof XlErr) return e; throw e; } } };
}
function alias(n, o) { FN[n] = FN[o]; }
const E = v => { if (v instanceof XlErr) throw v; return v; };

/* ---------- 수집 ---------- */
function collect(args, opt) {
  opt = opt || {};
  const out = [];
  for (const a of args) {
    if (a === undefined) continue;
    if (a instanceof Rg) sparse(a, v => { if (v instanceof XlErr) throw v; if (typeof v === 'number') out.push(v); else if (opt.A) { if (typeof v === 'boolean') out.push(v ? 1 : 0); else if (typeof v === 'string') out.push(0); } });
    else if (a instanceof Arr) { for (const row of a.d) for (const v of row) { if (v instanceof XlErr) throw v; if (typeof v === 'number') out.push(v); else if (opt.A) { if (typeof v === 'boolean') out.push(v ? 1 : 0); else if (typeof v === 'string') out.push(0); } } }
    else { if (a instanceof XlErr) throw a; if (a === null) { if (opt.A) out.push(0); continue; } out.push(toNum(a)); }
  }
  return out;
}
function flat(a) { // 모든 값(빈 셀 포함) 1차원
  if (a === undefined || a === MISSING) return [];
  if (a instanceof Rg || a instanceof Arr) { const ar = toArr(a); const out = []; for (const row of ar.d) for (const v of row) out.push(v); return out; }
  return [a];
}
function flatRange(a) { // 범위는 희소하게 (빈 셀 제외)
  const out = [];
  if (a instanceof Rg) sparse(a, v => out.push(v));
  else if (a instanceof Arr) a.d.forEach(r => r.forEach(v => { if (v !== null) out.push(v); }));
  else if (a !== undefined) out.push(a);
  return out;
}
function dimsOf(a) { if (a instanceof Rg || a instanceof Arr) return [a.rows, a.cols]; return [1, 1]; }
function toRows(a) { return toArr(a).d; }
const sum = a => a.reduce((x, y) => x + y, 0);
const mean = a => sum(a) / a.length;
function shiftNum(x, n) { const s = String(x); if (/e/i.test(s)) return x * Math.pow(10, n); return Number(s + 'e' + n); }
function rnd(x, n, mode) {
  n = Math.trunc(n);
  const a = Math.abs(x), sg = x < 0 ? -1 : 1;
  const y = shiftNum(a, n);
  let r;
  if (mode === 'r') r = Math.round(y); else if (mode === 'u') r = Math.ceil(+y.toPrecision(14)); else r = Math.floor(+y.toPrecision(14));
  return sg * shiftNum(r, -n);
}

/* ---------- 조건 ---------- */
function wildRe(s) {
  let re = '';
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '~' && i + 1 < s.length) { re += s[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
    else if (ch === '*') re += '[\\s\\S]*'; else if (ch === '?') re += '[\\s\\S]';
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp('^' + re + '$', 'i');
}
function critFn(c) {
  c = scalar(c);
  if (c instanceof XlErr) return v => v instanceof XlErr && v.code === c.code;
  if (c === null || c === undefined || c === MISSING) return v => typeof v === 'number' && v === 0 || v === null && false;
  if (typeof c === 'number') return v => (typeof v === 'number' && cmp(v, c) === 0) || (typeof v === 'string' && F.parseNumStr(v) === c);
  if (typeof c === 'boolean') return v => v === c;
  let s = c, op = '=';
  const mm = s.match(/^(<=|>=|<>|<|>|=)/);
  if (mm) { op = mm[1]; s = s.slice(mm[0].length); }
  if (s === '') return op === '<>' ? v => v !== null && v !== '' : op === '=' ? v => v === null || v === '' : () => false;
  if (/^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!)$/i.test(s)) return v => v instanceof XlErr && v.code === s.toUpperCase();
  const up = s.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') { const b = up === 'TRUE'; return op === '<>' ? v => v !== b : v => v === b; }
  const num = F.parseNumStr(s);
  if (num !== null) {
    const eq = v => (typeof v === 'number' && cmp(v, num) === 0) || (typeof v === 'string' && F.parseNumStr(v) === num);
    switch (op) {
      case '=': return eq; case '<>': return v => !eq(v);
      case '<': return v => typeof v === 'number' && v < num; case '>': return v => typeof v === 'number' && v > num;
      case '<=': return v => typeof v === 'number' && v <= num; case '>=': return v => typeof v === 'number' && v >= num;
    }
  }
  if (op === '=' || op === '<>') {
    const re = wildRe(s);
    const t = v => typeof v === 'string' && re.test(v);
    return op === '=' ? t : v => !t(v);
  }
  const ls = s.toLowerCase();
  switch (op) {
    case '<': return v => typeof v === 'string' && v.toLowerCase() < ls; case '>': return v => typeof v === 'string' && v.toLowerCase() > ls;
    case '<=': return v => typeof v === 'string' && v.toLowerCase() <= ls; default: return v => typeof v === 'string' && v.toLowerCase() >= ls;
  }
}
function effRows(rg) { const ex = rg.sh.extent(); return Math.max(0, Math.min(rg.rows, ex.r - rg.r1 + 1)); }
function effCols(rg) { const ex = rg.sh.extent(); return Math.max(0, Math.min(rg.cols, ex.c - rg.c1 + 1)); }
function ifsIter(pairs, cb, sumRg) {
  // pairs: [[Rg, critFn]...]; 같은 크기 확인
  const base = pairs[0][0];
  for (const [rg] of pairs) { if (!(rg instanceof Rg)) throw eVAL; if (rg.rows !== base.rows || rg.cols !== base.cols) throw eVAL; }
  if (sumRg && (sumRg.rows !== base.rows || sumRg.cols !== base.cols)) throw eVAL;
  let nr = 0, nc = 0;
  for (const [rg] of pairs.concat(sumRg ? [[sumRg]] : [])) { nr = Math.max(nr, effRows(rg)); nc = Math.max(nc, effCols(rg)); }
  for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) {
    let ok = true;
    for (const [rg, fn] of pairs) { if (!fn(getV(rg.sh, rg.r1 + i, rg.c1 + j))) { ok = false; break; } }
    if (ok) cb(i, j);
  }
}
function mkPairs(args, from) { const p = []; for (let i = from; i < args.length; i += 2) { if (args[i + 1] === undefined) throw eVAL; p.push([args[i], critFn(args[i + 1])]); } return p; }

/* ---------- 수학 ---------- */
R('SUM', 1, 255, a => sum(collect(a)));
R('PRODUCT', 1, 255, a => collect(a).reduce((x, y) => x * y, 1));
R('SUMSQ', 1, 255, a => collect(a).reduce((x, y) => x + y * y, 0));
R('SUMPRODUCT', 1, 255, a => {
  const arrs = a.map(x => toArr(x)); const [r, c] = [arrs[0].rows, arrs[0].cols];
  for (const x of arrs) if (x.rows !== r || x.cols !== c) throw eVAL;
  let t = 0;
  for (let i = 0; i < r; i++) for (let j = 0; j < c; j++) { let p = 1; for (const x of arrs) { const v = x.d[i][j]; if (v instanceof XlErr) throw v; p *= typeof v === 'number' ? v : 0; } t += p; }
  return t;
});
R('SUMX2MY2', 2, 2, a => { const x = flat(a[0]), y = flat(a[1]); return sum(x.map((v, i) => (+v || 0) ** 2 - (+y[i] || 0) ** 2)); });
R('SUMX2PY2', 2, 2, a => { const x = flat(a[0]), y = flat(a[1]); return sum(x.map((v, i) => (+v || 0) ** 2 + (+y[i] || 0) ** 2)); });
R('SUMXMY2', 2, 2, a => { const x = flat(a[0]), y = flat(a[1]); return sum(x.map((v, i) => ((+v || 0) - (+y[i] || 0)) ** 2)); });
S('ABS', 1, 1, x => Math.abs(toNum(x)));
S('SIGN', 1, 1, x => Math.sign(toNum(x)));
S('SQRT', 1, 1, x => { x = toNum(x); if (x < 0) throw eNUM; return Math.sqrt(x); });
S('SQRTPI', 1, 1, x => { x = toNum(x); if (x < 0) throw eNUM; return Math.sqrt(x * Math.PI); });
S('POWER', 2, 2, (x, y) => { const r = F.binScalar('^', x, y); return r; });
S('EXP', 1, 1, x => Math.exp(toNum(x)));
S('LN', 1, 1, x => { x = toNum(x); if (x <= 0) throw eNUM; return Math.log(x); });
S('LOG10', 1, 1, x => { x = toNum(x); if (x <= 0) throw eNUM; return Math.log10(x); });
S('LOG', 1, 2, (x, b) => { x = toNum(x); b = b === undefined ? 10 : toNum(b); if (x <= 0 || b <= 0 || b === 1) throw eNUM; return Math.log(x) / Math.log(b); });
S('MOD', 2, 2, (n, d) => { n = toNum(n); d = toNum(d); if (d === 0) throw eDIV; const r = n - d * Math.floor(n / d); return Math.abs(r - d) < 1e-12 * Math.abs(d) ? 0 : r; });
S('QUOTIENT', 2, 2, (n, d) => { n = toNum(n); d = toNum(d); if (d === 0) throw eDIV; return Math.trunc(n / d); });
S('INT', 1, 1, x => Math.floor(toNum(x)));
S('TRUNC', 1, 2, (x, n) => rnd(toNum(x), n === undefined ? 0 : toNum(n), 'd'));
S('ROUND', 2, 2, (x, n) => rnd(toNum(x), toNum(n), 'r'));
S('ROUNDUP', 2, 2, (x, n) => rnd(toNum(x), toNum(n), 'u'));
S('ROUNDDOWN', 2, 2, (x, n) => rnd(toNum(x), toNum(n), 'd'));
S('MROUND', 2, 2, (x, m) => { x = toNum(x); m = toNum(m); if (m === 0) return 0; if (x * m < 0) throw eNUM; return Math.round(x / m) * m; });
S('CEILING', 1, 2, (x, s) => { x = toNum(x); s = s === undefined ? 1 : toNum(s); if (s === 0) return 0; if (x > 0 && s < 0) throw eNUM; return Math.ceil(+(x / s).toPrecision(14)) * s; });
S('CEILING.MATH', 1, 3, (x, s) => { x = toNum(x); s = s === undefined || toNum(s) === 0 ? 1 : Math.abs(toNum(s)); return Math.ceil(+(x / s).toPrecision(14)) * s; });
alias('CEILING.PRECISE', 'CEILING.MATH'); alias('ISO.CEILING', 'CEILING.MATH');
S('FLOOR', 1, 2, (x, s) => { x = toNum(x); s = s === undefined ? 1 : toNum(s); if (s === 0) throw eDIV; if (x > 0 && s < 0) throw eNUM; return Math.floor(+(x / s).toPrecision(14)) * s; });
S('FLOOR.MATH', 1, 3, (x, s) => { x = toNum(x); s = s === undefined || toNum(s) === 0 ? 1 : Math.abs(toNum(s)); return Math.floor(+(x / s).toPrecision(14)) * s; });
alias('FLOOR.PRECISE', 'FLOOR.MATH');
S('EVEN', 1, 1, x => { x = toNum(x); const a = Math.ceil(Math.abs(x) / 2) * 2; return x < 0 ? -a : a; });
S('ODD', 1, 1, x => { x = toNum(x); let a = Math.ceil(Math.abs(x)); if (a % 2 === 0) a += 1; return x < 0 ? -a : a; });
S('PI', 0, 0, () => Math.PI);
S('DEGREES', 1, 1, x => toNum(x) * 180 / Math.PI);
S('RADIANS', 1, 1, x => toNum(x) * Math.PI / 180);
['SIN', 'COS', 'TAN', 'ATAN', 'SINH', 'COSH', 'TANH', 'ASINH'].forEach(n => S(n, 1, 1, x => Math[n.toLowerCase()](toNum(x))));
S('ASIN', 1, 1, x => { x = toNum(x); if (Math.abs(x) > 1) throw eNUM; return Math.asin(x); });
S('ACOS', 1, 1, x => { x = toNum(x); if (Math.abs(x) > 1) throw eNUM; return Math.acos(x); });
S('ACOSH', 1, 1, x => { x = toNum(x); if (x < 1) throw eNUM; return Math.acosh(x); });
S('ATANH', 1, 1, x => { x = toNum(x); if (Math.abs(x) >= 1) throw eNUM; return Math.atanh(x); });
S('ATAN2', 2, 2, (x, y) => { x = toNum(x); y = toNum(y); if (x === 0 && y === 0) throw eDIV; return Math.atan2(y, x); });
S('COT', 1, 1, x => 1 / Math.tan(toNum(x)));
const fact = n => { n = Math.floor(n); if (n < 0) throw eNUM; if (n > 170) throw eNUM; let r = 1; for (let i = 2; i <= n; i++) r *= i; return r; };
S('FACT', 1, 1, x => fact(toNum(x)));
S('FACTDOUBLE', 1, 1, x => { x = Math.floor(toNum(x)); if (x < -1) throw eNUM; let r = 1; for (let i = x; i > 1; i -= 2) r *= i; return r; });
const comb = (n, k) => { n = Math.floor(n); k = Math.floor(k); if (n < 0 || k < 0 || k > n) throw eNUM; k = Math.min(k, n - k); let r = 1; for (let i = 1; i <= k; i++) r = r * (n - k + i) / i; return Math.round(r); };
S('COMBIN', 2, 2, (n, k) => comb(toNum(n), toNum(k)));
S('PERMUT', 2, 2, (n, k) => { n = Math.floor(toNum(n)); k = Math.floor(toNum(k)); if (n < 0 || k < 0 || k > n) throw eNUM; let r = 1; for (let i = 0; i < k; i++) r *= n - i; return r; });
const gcd = (a, b) => { a = Math.abs(a); b = Math.abs(b); while (b) { [a, b] = [b, a % b]; } return a; };
R('GCD', 1, 255, a => collect(a).map(Math.trunc).reduce(gcd, 0));
R('LCM', 1, 255, a => collect(a).map(Math.trunc).reduce((x, y) => x && y ? Math.abs(x * y) / gcd(x, y) : 0, 1));
S('RAND', 0, 0, () => Math.random());
S('RANDBETWEEN', 2, 2, (a, b) => { a = Math.ceil(toNum(a)); b = Math.floor(toNum(b)); if (a > b) throw eNUM; return a + Math.floor(Math.random() * (b - a + 1)); });
S('BASE', 2, 3, (n, r, m) => { let s = Math.floor(toNum(n)).toString(toNum(r)).toUpperCase(); return m ? s.padStart(toNum(m), '0') : s; });
S('DECIMAL', 2, 2, (t, r) => { const v = parseInt(toStr(t), toNum(r)); if (isNaN(v)) throw eNUM; return v; });
S('ROMAN', 1, 2, n => { n = Math.floor(toNum(n)); if (n < 0 || n > 3999) throw eVAL; const m = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]; let s = ''; for (const [v, t] of m) while (n >= v) { s += t; n -= v; } return s; });
S('DEC2BIN', 1, 2, (n, p) => conv(n, 2, p)); S('DEC2HEX', 1, 2, (n, p) => conv(n, 16, p)); S('DEC2OCT', 1, 2, (n, p) => conv(n, 8, p));
function conv(n, b, p) { n = Math.trunc(toNum(n)); let s = (n < 0 ? (Math.pow(b, 10) + n) : n).toString(b).toUpperCase(); return p ? s.padStart(toNum(p), '0') : s; }
S('BIN2DEC', 1, 1, s => parseInt(toStr(s), 2)); S('HEX2DEC', 1, 1, s => parseInt(toStr(s), 16)); S('OCT2DEC', 1, 1, s => parseInt(toStr(s), 8));
S('BITAND', 2, 2, (a, b) => toNum(a) & toNum(b)); S('BITOR', 2, 2, (a, b) => toNum(a) | toNum(b)); S('BITXOR', 2, 2, (a, b) => toNum(a) ^ toNum(b));
S('DELTA', 1, 2, (a, b) => toNum(a) === (b === undefined ? 0 : toNum(b)) ? 1 : 0);

/* ---------- 통계 ---------- */
R('AVERAGE', 1, 255, a => { const n = collect(a); if (!n.length) throw eDIV; return mean(n); });
R('AVERAGEA', 1, 255, a => { const n = collect(a, { A: 1 }); if (!n.length) throw eDIV; return mean(n); });
function cntNum(a) { let n = 0; for (const x of a) { if (x === undefined) continue; if (x instanceof Rg) sparse(x, v => { if (typeof v === 'number') n++; }); else if (x instanceof Arr) x.d.forEach(r => r.forEach(v => { if (typeof v === 'number') n++; })); else if (typeof x === 'number' || typeof x === 'boolean' || (typeof x === 'string' && F.parseNumStr(x) !== null)) n++; } return n; }
R('COUNT', 1, 255, a => cntNum(a));
R('COUNTA', 1, 255, a => { let n = 0; for (const x of a) { if (x === undefined) continue; if (x instanceof Rg) sparse(x, v => { if (v !== '' || true) n++; }); else if (x instanceof Arr) x.d.forEach(r => r.forEach(v => { if (v !== null) n++; })); else n++; } return n; });
R('COUNTBLANK', 1, 1, a => { const rg = a[0]; if (!(rg instanceof Rg)) { return flat(rg).filter(v => v === null || v === '').length; } let n = 0; sparse(rg, v => { if (v === '') n++; }); return rg.rows * rg.cols - (function () { let c = 0; sparse(rg, () => c++); return c; })() + n; });
R('MAX', 1, 255, a => { const n = collect(a); return n.length ? n.reduce((x, y) => x > y ? x : y) : 0; });
R('MIN', 1, 255, a => { const n = collect(a); return n.length ? n.reduce((x, y) => x < y ? x : y) : 0; });
R('MAXA', 1, 255, a => { const n = collect(a, { A: 1 }); return n.length ? Math.max(...n) : 0; });
R('MINA', 1, 255, a => { const n = collect(a, { A: 1 }); return n.length ? Math.min(...n) : 0; });
R('MEDIAN', 1, 255, a => { const n = collect(a).sort((x, y) => x - y); if (!n.length) throw eNUM; const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; });
R('MODE.SNGL', 1, 255, a => { const n = collect(a); const m = new Map(); let best = null, bc = 1; n.forEach(v => { const c = (m.get(v) || 0) + 1; m.set(v, c); if (c > bc) { bc = c; best = v; } }); if (best === null) throw eNA; return best; });
alias('MODE', 'MODE.SNGL');
const kth = (a, k, desc) => { const n = collect([a]).sort((x, y) => desc ? y - x : x - y); k = Math.ceil(toNum(k)); if (k < 1 || k > n.length) throw eNUM; return n[k - 1]; };
R('LARGE', 2, 2, a => kth(a[0], a[1], true)); R('SMALL', 2, 2, a => kth(a[0], a[1], false));
R('RANK.EQ', 2, 3, a => { const x = toNum(scalar(a[0])); const n = collect([a[1]]); if (!n.includes(x)) throw eNA; const asc = a[2] !== undefined && toNum(scalar(a[2])) !== 0; return 1 + n.filter(v => asc ? v < x : v > x).length; });
alias('RANK', 'RANK.EQ');
R('RANK.AVG', 2, 3, a => { const x = toNum(scalar(a[0])); const n = collect([a[1]]); if (!n.includes(x)) throw eNA; const asc = a[2] !== undefined && toNum(scalar(a[2])) !== 0; const lo = n.filter(v => asc ? v < x : v > x).length, eq = n.filter(v => v === x).length; return lo + 1 + (eq - 1) / 2; });
const pctl = (n, k, exc) => { n = n.slice().sort((x, y) => x - y); const N = n.length; if (!N) throw eNUM; if (exc) { if (k <= 0 || k >= 1) throw eNUM; const p = k * (N + 1); if (p < 1 || p > N) throw eNUM; const i = Math.floor(p); return n[i - 1] + (p - i) * ((n[i] === undefined ? n[i - 1] : n[i]) - n[i - 1]); } if (k < 0 || k > 1) throw eNUM; const p = k * (N - 1); const i = Math.floor(p); return n[i] + (p - i) * ((n[i + 1] === undefined ? n[i] : n[i + 1]) - n[i]); };
R('PERCENTILE.INC', 2, 2, a => pctl(collect([a[0]]), toNum(scalar(a[1])), false)); alias('PERCENTILE', 'PERCENTILE.INC');
R('PERCENTILE.EXC', 2, 2, a => pctl(collect([a[0]]), toNum(scalar(a[1])), true));
R('QUARTILE.INC', 2, 2, a => { const q = toNum(scalar(a[1])); if (q < 0 || q > 4) throw eNUM; return pctl(collect([a[0]]), Math.floor(q) / 4, false); }); alias('QUARTILE', 'QUARTILE.INC');
R('QUARTILE.EXC', 2, 2, a => pctl(collect([a[0]]), Math.floor(toNum(scalar(a[1]))) / 4, true));
R('PERCENTRANK.INC', 2, 3, a => { const n = collect([a[0]]).sort((x, y) => x - y); const x = toNum(scalar(a[1])); const N = n.length; if (x < n[0] || x > n[N - 1]) throw eNA; let i = 0; while (i < N - 1 && n[i + 1] <= x) i++; const v = n[i] === x ? i / (N - 1) : (i + (x - n[i]) / (n[i + 1] - n[i])) / (N - 1); return Math.floor(v * 1000) / 1000; }); alias('PERCENTRANK', 'PERCENTRANK.INC');
const vari = (n, p) => { if (n.length < (p ? 1 : 2)) throw eDIV; const m = mean(n); return sum(n.map(x => (x - m) ** 2)) / (n.length - (p ? 0 : 1)); };
R('VAR.S', 1, 255, a => vari(collect(a), false)); alias('VAR', 'VAR.S');
R('VAR.P', 1, 255, a => vari(collect(a), true)); alias('VARP', 'VAR.P');
R('STDEV.S', 1, 255, a => Math.sqrt(vari(collect(a), false))); alias('STDEV', 'STDEV.S');
R('STDEV.P', 1, 255, a => Math.sqrt(vari(collect(a), true))); alias('STDEVP', 'STDEV.P');
R('DEVSQ', 1, 255, a => { const n = collect(a); const m = mean(n); return sum(n.map(x => (x - m) ** 2)); });
R('AVEDEV', 1, 255, a => { const n = collect(a); const m = mean(n); return sum(n.map(x => Math.abs(x - m))) / n.length; });
R('GEOMEAN', 1, 255, a => { const n = collect(a); if (n.some(x => x <= 0)) throw eNUM; return Math.exp(mean(n.map(Math.log))); });
R('HARMEAN', 1, 255, a => { const n = collect(a); if (n.some(x => x <= 0)) throw eNUM; return n.length / sum(n.map(x => 1 / x)); });
R('SKEW', 1, 255, a => { const n = collect(a); const N = n.length; if (N < 3) throw eDIV; const m = mean(n), s = Math.sqrt(vari(n, false)); return N / ((N - 1) * (N - 2)) * sum(n.map(x => ((x - m) / s) ** 3)); });
R('KURT', 1, 255, a => { const n = collect(a); const N = n.length; if (N < 4) throw eDIV; const m = mean(n), s = Math.sqrt(vari(n, false)); return N * (N + 1) / ((N - 1) * (N - 2) * (N - 3)) * sum(n.map(x => ((x - m) / s) ** 4)) - 3 * (N - 1) ** 2 / ((N - 2) * (N - 3)); });
function pairs(a, b) { const x = flat(a), y = flat(b); if (x.length !== y.length) throw eNA; const X = [], Y = []; x.forEach((v, i) => { if (typeof v === 'number' && typeof y[i] === 'number') { X.push(v); Y.push(y[i]); } }); if (X.length < 2) throw eDIV; return [X, Y]; }
const cov = (X, Y, p) => { const mx = mean(X), my = mean(Y); return sum(X.map((x, i) => (x - mx) * (Y[i] - my))) / (X.length - (p ? 0 : 1)); };
R('CORREL', 2, 2, a => { const [X, Y] = pairs(a[0], a[1]); return cov(X, Y) / Math.sqrt(cov(X, X) * cov(Y, Y)); }); alias('PEARSON', 'CORREL');
R('COVARIANCE.P', 2, 2, a => { const [X, Y] = pairs(a[0], a[1]); return cov(X, Y, true); }); alias('COVAR', 'COVARIANCE.P');
R('COVARIANCE.S', 2, 2, a => { const [X, Y] = pairs(a[0], a[1]); return cov(X, Y, false); });
R('SLOPE', 2, 2, a => { const [Y, X] = pairs(a[0], a[1]); return cov(X, Y) / cov(X, X); });
R('INTERCEPT', 2, 2, a => { const [Y, X] = pairs(a[0], a[1]); return mean(Y) - cov(X, Y) / cov(X, X) * mean(X); });
R('RSQ', 2, 2, a => { const [Y, X] = pairs(a[0], a[1]); return Math.pow(cov(X, Y) / Math.sqrt(cov(X, X) * cov(Y, Y)), 2); });
R('FORECAST.LINEAR', 3, 3, a => { const x = toNum(scalar(a[0])); const [Y, X] = pairs(a[1], a[2]); const b = cov(X, Y) / cov(X, X); return mean(Y) + b * (x - mean(X)); }); alias('FORECAST', 'FORECAST.LINEAR');
R('STEYX', 2, 2, a => { const [Y, X] = pairs(a[0], a[1]); const b = cov(X, Y) / cov(X, X); const m = mean(Y) - b * mean(X); return Math.sqrt(sum(X.map((x, i) => (Y[i] - m - b * x) ** 2)) / (X.length - 2)); });
function erf(x) {
  const ax = Math.abs(x); let r;
  if (ax < 3) { let t = ax, s = ax; for (let n = 1; n < 100; n++) { t *= -ax * ax / n; const d = t / (2 * n + 1); s += d; if (Math.abs(d) < 1e-17) break; } r = 2 / Math.sqrt(Math.PI) * s; }
  else { let f = 0; for (let k = 60; k >= 1; k--) f = k / 2 / (ax + f); r = 1 - Math.exp(-ax * ax) / Math.sqrt(Math.PI) / (ax + f); }
  return x < 0 ? -r : r;
}
const ncdf = z => 0.5 * (1 + erf(z / Math.SQRT2));
function ninv(p) {
  if (p <= 0 || p >= 1) throw eNUM;
  const a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239], b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572],
    c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783], d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416];
  let x;
  if (p < 0.02425) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  else if (p > 1 - 0.02425) { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  else { const q = p - 0.5, r = q * q; x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1); }
  for (let i = 0; i < 2; i++) { const e = ncdf(x) - p; const u = e * Math.sqrt(2 * Math.PI) * Math.exp(x * x / 2); x = x - u / (1 + x * u / 2); }
  return x;
}
S('NORM.S.DIST', 1, 2, (z, c) => { z = toNum(z); return c === undefined || toBool(c) ? ncdf(z) : Math.exp(-z * z / 2) / Math.sqrt(2 * Math.PI); }); alias('NORMSDIST', 'NORM.S.DIST');
S('NORM.DIST', 4, 4, (x, m, s, c) => { x = toNum(x); m = toNum(m); s = toNum(s); if (s <= 0) throw eNUM; const z = (x - m) / s; return toBool(c) ? ncdf(z) : Math.exp(-z * z / 2) / (s * Math.sqrt(2 * Math.PI)); }); alias('NORMDIST', 'NORM.DIST');
S('NORM.S.INV', 1, 1, p => ninv(toNum(p))); alias('NORMSINV', 'NORM.S.INV');
S('NORM.INV', 3, 3, (p, m, s) => { s = toNum(s); if (s <= 0) throw eNUM; return toNum(m) + s * ninv(toNum(p)); }); alias('NORMINV', 'NORM.INV');
S('STANDARDIZE', 3, 3, (x, m, s) => { s = toNum(s); if (s <= 0) throw eNUM; return (toNum(x) - toNum(m)) / s; });
S('BINOM.DIST', 4, 4, (k, n, p, c) => { k = Math.floor(toNum(k)); n = Math.floor(toNum(n)); p = toNum(p); if (k < 0 || k > n || p < 0 || p > 1) throw eNUM; const pm = i => comb(n, i) * Math.pow(p, i) * Math.pow(1 - p, n - i); if (!toBool(c)) return pm(k); let t = 0; for (let i = 0; i <= k; i++) t += pm(i); return t; }); alias('BINOMDIST', 'BINOM.DIST');
S('POISSON.DIST', 3, 3, (k, m, c) => { k = Math.floor(toNum(k)); m = toNum(m); if (k < 0 || m < 0) throw eNUM; const pm = i => Math.exp(-m) * Math.pow(m, i) / fact(i); if (!toBool(c)) return pm(k); let t = 0; for (let i = 0; i <= k; i++) t += pm(i); return t; }); alias('POISSON', 'POISSON.DIST');
S('EXPON.DIST', 3, 3, (x, l, c) => { x = toNum(x); l = toNum(l); if (x < 0 || l <= 0) throw eNUM; return toBool(c) ? 1 - Math.exp(-l * x) : l * Math.exp(-l * x); });

/* ---------- 조건부 집계 ---------- */
R('COUNTIF', 2, 2, a => { if (!(a[0] instanceof Rg)) { const f = critFn(a[1]); return flat(a[0]).filter(f).length; } let n = 0; const f = critFn(a[1]); const rg = a[0]; if (f(null) || f('')) { const nr = rg.rows * rg.cols; let cnt = 0, hit = 0; sparse(rg, v => { cnt++; if (f(v)) hit++; }); return hit + (f(null) ? nr - cnt : 0); } sparse(rg, v => { if (f(v)) n++; }); return n; });
R('COUNTIFS', 2, 254, a => { let n = 0; ifsIter(mkPairs(a, 0), () => n++); return n; });
R('SUMIF', 2, 3, a => { const rg = a[0], f = critFn(a[1]); const sr = a[2] instanceof Rg ? new Rg(a[2].sh, a[2].r1, a[2].c1, a[2].r1 + rg.rows - 1, a[2].c1 + rg.cols - 1) : rg; let t = 0; ifsIter([[rg, f]], (i, j) => { const v = getV(sr.sh, sr.r1 + i, sr.c1 + j); if (v instanceof XlErr) throw v; if (typeof v === 'number') t += v; }); return t; });
R('SUMIFS', 3, 255, a => { let t = 0; const sr = a[0]; ifsIter(mkPairs(a, 1), (i, j) => { const v = getV(sr.sh, sr.r1 + i, sr.c1 + j); if (v instanceof XlErr) throw v; if (typeof v === 'number') t += v; }, sr); return t; });
R('AVERAGEIF', 2, 3, a => { const rg = a[0], f = critFn(a[1]); const sr = a[2] instanceof Rg ? new Rg(a[2].sh, a[2].r1, a[2].c1, a[2].r1 + rg.rows - 1, a[2].c1 + rg.cols - 1) : rg; let t = 0, n = 0; ifsIter([[rg, f]], (i, j) => { const v = getV(sr.sh, sr.r1 + i, sr.c1 + j); if (typeof v === 'number') { t += v; n++; } }); if (!n) throw eDIV; return t / n; });
R('AVERAGEIFS', 3, 255, a => { let t = 0, n = 0; const sr = a[0]; ifsIter(mkPairs(a, 1), (i, j) => { const v = getV(sr.sh, sr.r1 + i, sr.c1 + j); if (typeof v === 'number') { t += v; n++; } }, sr); if (!n) throw eDIV; return t / n; });
R('MAXIFS', 3, 255, a => { let m = null; const sr = a[0]; ifsIter(mkPairs(a, 1), (i, j) => { const v = getV(sr.sh, sr.r1 + i, sr.c1 + j); if (typeof v === 'number' && (m === null || v > m)) m = v; }, sr); return m === null ? 0 : m; });
R('MINIFS', 3, 255, a => { let m = null; const sr = a[0]; ifsIter(mkPairs(a, 1), (i, j) => { const v = getV(sr.sh, sr.r1 + i, sr.c1 + j); if (typeof v === 'number' && (m === null || v < m)) m = v; }, sr); return m === null ? 0 : m; });
function rowHidden(sh, r) { return sh.hiddenRows.has(r) || (sh.filterHidden && sh.filterHidden.has(r)); }
function subtotal(fn, args) {
  const n = Math.floor(toNum(scalar(fn))); const base = n > 100 ? n - 100 : n; const skipHidden = n > 100;
  if (base < 1 || base > 11) throw eVAL;
  const vals = [];
  for (const a of args) {
    if (a instanceof Rg) sparse(a, (v, r) => { if (skipHidden && rowHidden(a.sh, r) || (!skipHidden && a.sh.filterHidden && a.sh.filterHidden.has(r))) return; if (v instanceof XlErr) throw v; vals.push(v); });
    else flat(a).forEach(v => vals.push(v));
  }
  const nums = vals.filter(v => typeof v === 'number');
  switch (base) {
    case 1: if (!nums.length) throw eDIV; return mean(nums);
    case 2: return nums.length; case 3: return vals.length;
    case 4: return nums.length ? Math.max(...nums) : 0; case 5: return nums.length ? Math.min(...nums) : 0;
    case 6: return nums.reduce((x, y) => x * y, 1); case 7: return Math.sqrt(vari(nums, false)); case 8: return Math.sqrt(vari(nums, true));
    case 9: return sum(nums); case 10: return vari(nums, false); case 11: return vari(nums, true);
  }
}
R('SUBTOTAL', 2, 255, a => subtotal(a[0], a.slice(1)));
R('AGGREGATE', 3, 255, a => {
  const f = Math.floor(toNum(scalar(a[0]))); const opt = Math.floor(toNum(scalar(a[1])));
  const vals = []; for (const x of a.slice(2)) { if (x instanceof Rg) sparse(x, (v, r) => { if ((opt === 5 || opt === 7) && rowHidden(x.sh, r)) return; if (v instanceof XlErr) { if (opt >= 6) return; throw v; } if (typeof v === 'number') vals.push(v); }); else flat(x).forEach(v => { if (typeof v === 'number') vals.push(v); }); }
  const nm = ['AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'STDEV.S', 'STDEV.P', 'SUM', 'VAR.S', 'VAR.P', 'MEDIAN', 'MODE.SNGL', 'LARGE', 'SMALL', 'PERCENTILE.INC', 'QUARTILE.INC', 'PERCENTILE.EXC', 'QUARTILE.EXC'];
  const name = nm[f - 1]; if (!name) throw eVAL; const rest = f >= 14 ? [new Arr([vals]), a[a.length - 1]] : [new Arr([vals])];
  return FN[name].f(f >= 14 ? [new Arr([vals]), a[a.length - 1]] : [new Arr([vals])], {});
});

/* ---------- 논리 ---------- */
function bcast3(c, t, f) {
  const C = toArr(c), T = toArr(t), Fv = toArr(f);
  const rows = Math.max(C.rows, T.rows, Fv.rows), cols = Math.max(C.cols, T.cols, Fv.cols);
  const at = (A, i, j) => { const ii = A.rows === 1 ? 0 : i, jj = A.cols === 1 ? 0 : j; return ii < A.rows && jj < A.cols ? A.d[ii][jj] : eNA; };
  const d = [];
  for (let i = 0; i < rows; i++) { const row = []; for (let j = 0; j < cols; j++) { const cv = at(C, i, j); if (cv instanceof XlErr) row.push(cv); else { try { row.push(toBool(cv) ? at(T, i, j) : at(Fv, i, j)); } catch (e) { row.push(e instanceof XlErr ? e : eVAL); } } } d.push(row); }
  return new Arr(d);
}
L('IF', 2, 3, (args, ctx) => {
  const c = ev(args[0], ctx);
  if (isMulti(c)) { const t = ev(args[1], ctx); const f = args.length > 2 ? (args[2].t === 'missing' ? 0 : ev(args[2], ctx)) : false; return bcast3(c, t, f); }
  const cv = scalar(c); if (cv instanceof XlErr) return cv;
  if (toBool(cv)) { if (args[1].t === 'missing') return 0; const r = ev(args[1], ctx); return r; }
  if (args.length < 3) return false;
  if (args[2].t === 'missing') return 0; return ev(args[2], ctx);
});
L('IFS', 2, 254, (args, ctx) => { for (let i = 0; i + 1 < args.length; i += 2) { const c = scalar(ev(args[i], ctx)); if (c instanceof XlErr) return c; if (toBool(c)) return ev(args[i + 1], ctx); } throw eNA; });
L('IFERROR', 2, 2, (args, ctx) => { try { const v = ev(args[0], ctx); if (isMulti(v)) return new Arr(toArr(v).d.map(r => r.map(x => x instanceof XlErr ? scalar(ev(args[1], ctx)) : x))); const s = scalar(v); if (s instanceof XlErr) return ev(args[1], ctx); return v; } catch (e) { if (e instanceof XlErr) return ev(args[1], ctx); throw e; } });
L('IFNA', 2, 2, (args, ctx) => { try { const v = ev(args[0], ctx); const s = scalar(v); if (s instanceof XlErr && s.code === '#N/A') return ev(args[1], ctx); return v; } catch (e) { if (e instanceof XlErr && e.code === '#N/A') return ev(args[1], ctx); throw e; } });
L('SWITCH', 3, 254, (args, ctx) => { const x = scalar(ev(args[0], ctx)); if (x instanceof XlErr) return x; let i = 1; for (; i + 1 < args.length; i += 2) { const k = scalar(ev(args[i], ctx)); if (cmp(x, k) === 0) return ev(args[i + 1], ctx); } if (i < args.length) return ev(args[i], ctx); throw eNA; });
L('LET', 3, 255, (args, ctx) => { const lets = new Map(ctx.lets || []); const c2 = Object.assign({}, ctx, { lets }); for (let i = 0; i + 1 < args.length; i += 2) { if (args[i].t !== 'name') throw eNAME; lets.set(args[i].name.toUpperCase(), ev(args[i + 1], c2)); } return ev(args[args.length - 1], c2); });
L('CHOOSE', 2, 255, (args, ctx) => { const i = Math.floor(toNum(scalar(ev(args[0], ctx)))); if (i < 1 || i >= args.length) throw eVAL; return ev(args[i], ctx); });
const logicVals = a => { const out = []; for (const x of a) { if (x === undefined) continue; if (x instanceof Rg) sparse(x, v => { if (v instanceof XlErr) throw v; if (typeof v === 'boolean') out.push(v); else if (typeof v === 'number') out.push(v !== 0); }); else if (x instanceof Arr) x.d.forEach(r => r.forEach(v => { if (v instanceof XlErr) throw v; if (typeof v === 'boolean') out.push(v); else if (typeof v === 'number') out.push(v !== 0); })); else out.push(toBool(x)); } return out; };
R('AND', 1, 255, a => { const v = logicVals(a); if (!v.length) throw eVAL; return v.every(Boolean); });
R('OR', 1, 255, a => { const v = logicVals(a); if (!v.length) throw eVAL; return v.some(Boolean); });
R('XOR', 1, 255, a => logicVals(a).filter(Boolean).length % 2 === 1);
S('NOT', 1, 1, x => !toBool(x));
S('TRUE', 0, 0, () => true); S('FALSE', 0, 0, () => false);

/* ---------- 정보 ---------- */
S('ISBLANK', 1, 1, v => v === null || v === undefined, { errOk: true });
S('ISNUMBER', 1, 1, v => typeof v === 'number', { errOk: true });
S('ISTEXT', 1, 1, v => typeof v === 'string', { errOk: true });
S('ISNONTEXT', 1, 1, v => typeof v !== 'string', { errOk: true });
S('ISLOGICAL', 1, 1, v => typeof v === 'boolean', { errOk: true });
S('ISERROR', 1, 1, v => v instanceof XlErr, { errOk: true });
S('ISERR', 1, 1, v => v instanceof XlErr && v.code !== '#N/A', { errOk: true });
S('ISNA', 1, 1, v => v instanceof XlErr && v.code === '#N/A', { errOk: true });
S('ISEVEN', 1, 1, v => Math.floor(Math.abs(toNum(v))) % 2 === 0); S('ISODD', 1, 1, v => Math.floor(Math.abs(toNum(v))) % 2 === 1);
R('ISREF', 1, 1, a => a[0] instanceof Rg);
R('ISFORMULA', 1, 1, a => { const r = a[0]; if (!(r instanceof Rg)) throw eVAL; const c = r.sh.cells.get(r.r1 * COLMAX + r.c1); return !!(c && c.f !== undefined); });
R('FORMULATEXT', 1, 1, a => { const r = a[0]; if (!(r instanceof Rg)) throw eVAL; const c = r.sh.cells.get(r.r1 * COLMAX + r.c1); if (!c || c.f === undefined) throw eNA; return '=' + c.f; });
S('NA', 0, 0, () => eNA);
S('ERROR.TYPE', 1, 1, v => { if (!(v instanceof XlErr)) throw eNA; const i = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'].indexOf(v.code); if (i < 0) throw eNA; return i + 1; }, { errOk: true });
S('TYPE', 1, 1, v => v instanceof XlErr ? 16 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 1, { errOk: true });
S('N', 1, 1, v => typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0);
S('T', 1, 1, v => typeof v === 'string' ? v : '');
R('SHEET', 0, 1, (a, ctx) => { if (a[0] instanceof Rg) return ctx.wb.sheets.indexOf(a[0].sh) + 1; return ctx.wb.sheets.indexOf(ctx.sh) + 1; });
R('SHEETS', 0, 1, (a, ctx) => ctx.wb.sheets.length);
R('CELL', 1, 2, (a, ctx) => {
  const t = toStr(scalar(a[0])).toLowerCase(); const r = a[1] instanceof Rg ? a[1] : new Rg(ctx.sh, ctx.r, ctx.c, ctx.r, ctx.c);
  switch (t) {
    case 'row': return r.r1 + 1; case 'col': return r.c1 + 1;
    case 'address': return '$' + F.colName(r.c1) + '$' + (r.r1 + 1);
    case 'contents': return getV(r.sh, r.r1, r.c1);
    case 'type': { const v = getV(r.sh, r.r1, r.c1); return v === null ? 'b' : typeof v === 'string' ? 'l' : 'v'; }
    case 'filename': return r.sh.name; default: throw eVAL;
  }
});
S('INFO', 1, 1, () => 'Windows');

/* ---------- 텍스트 ---------- */
S('LEN', 1, 1, s => toStr(s).length);
S('LENB', 1, 1, s => [...toStr(s)].reduce((n, ch) => n + (ch.charCodeAt(0) > 0x7f ? 2 : 1), 0));
S('LEFT', 1, 2, (s, n) => { n = n === undefined ? 1 : toNum(n); if (n < 0) throw eVAL; return toStr(s).slice(0, n); });
S('RIGHT', 1, 2, (s, n) => { n = n === undefined ? 1 : toNum(n); if (n < 0) throw eVAL; s = toStr(s); return n === 0 ? '' : s.slice(-n); });
S('MID', 3, 3, (s, st, n) => { st = toNum(st); n = toNum(n); if (st < 1 || n < 0) throw eVAL; return toStr(s).substr(st - 1, n); });
S('UPPER', 1, 1, s => toStr(s).toUpperCase()); S('LOWER', 1, 1, s => toStr(s).toLowerCase());
S('PROPER', 1, 1, s => toStr(s).toLowerCase().replace(/(^|[^A-Za-zÀ-ɏ])([a-zà-ɏ])/g, (m, a, b) => a + b.toUpperCase()));
S('TRIM', 1, 1, s => toStr(s).replace(/^ +| +$/g, '').replace(/ {2,}/g, ' '));
S('CLEAN', 1, 1, s => toStr(s).replace(/[\x00-\x1f]/g, ''));
S('EXACT', 2, 2, (a, b) => toStr(a) === toStr(b));
S('REPT', 2, 2, (s, n) => { n = toNum(n); if (n < 0) throw eVAL; return toStr(s).repeat(n); });
S('CHAR', 1, 1, n => String.fromCharCode(toNum(n))); S('CODE', 1, 1, s => toStr(s).charCodeAt(0));
S('UNICHAR', 1, 1, n => String.fromCodePoint(toNum(n))); S('UNICODE', 1, 1, s => toStr(s).codePointAt(0));
S('FIND', 2, 3, (f, s, st) => { f = toStr(f); s = toStr(s); st = st === undefined ? 1 : toNum(st); if (st < 1 || st > s.length + 1) throw eVAL; const i = s.indexOf(f, st - 1); if (i < 0) throw eVAL; return i + 1; });
S('SEARCH', 2, 3, (f, s, st) => { f = toStr(f); s = toStr(s); st = st === undefined ? 1 : toNum(st); if (st < 1 || st > s.length + 1) throw eVAL; const re = new RegExp(wildRe(f).source.slice(1, -1), 'i'); const m = re.exec(s.slice(st - 1)); if (!m) throw eVAL; return m.index + st; });
S('SUBSTITUTE', 3, 4, (s, o, n, k) => { s = toStr(s); o = toStr(o); n = toStr(n); if (o === '') return s; if (k === undefined) return s.split(o).join(n); k = toNum(k); let idx = -1; for (let i = 0; i < k; i++) { idx = s.indexOf(o, idx + 1); if (idx < 0) return s; } return s.slice(0, idx) + n + s.slice(idx + o.length); });
S('REPLACE', 4, 4, (s, st, n, t) => { s = toStr(s); st = toNum(st); n = toNum(n); if (st < 1 || n < 0) throw eVAL; return s.slice(0, st - 1) + toStr(t) + s.slice(st - 1 + n); });
R('CONCATENATE', 1, 255, a => a.map(x => toStr(scalar(x))).join(''));
R('CONCAT', 1, 255, a => { let s = ''; for (const x of a) flat(x).forEach(v => { s += toStr(v); }); return s; });
R('TEXTJOIN', 3, 255, a => { const d = toStr(scalar(a[0])), ig = toBool(scalar(a[1])); const out = []; for (const x of a.slice(2)) flat(x).forEach(v => { if (v instanceof XlErr) throw v; if (ig && (v === null || v === '')) return; out.push(toStr(v)); }); return out.join(d); });
S('TEXT', 2, 2, (v, f) => { f = toStr(f); if (typeof v === 'string') { const n = F.parseNumStr(v); if (n === null) return v; v = n; } if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (v === null) v = 0; return fmt.format(v, f).text; });
S('VALUE', 1, 1, v => { if (typeof v === 'number') return v; const n = F.parseNumStr(toStr(v)); if (n === null) throw eVAL; return n; });
S('NUMBERVALUE', 1, 3, (t, d, g) => { let s = toStr(t).replace(/\s/g, ''); d = d === undefined ? '.' : toStr(d); g = g === undefined ? ',' : toStr(g); s = s.split(g).join('').replace(d, '.'); let pct = 0; while (s.endsWith('%')) { s = s.slice(0, -1); pct++; } const n = parseFloat(s); if (isNaN(n) || !/^[+-]?[\d.]+(e[+-]?\d+)?$/i.test(s)) { if (s === '') return 0; throw eVAL; } return n / Math.pow(100, pct); });
S('DOLLAR', 1, 2, (n, d) => { d = d === undefined ? 2 : toNum(d); return fmt.format(toNum(n), '"₩"#,##0' + (d > 0 ? '.' + '0'.repeat(d) : '')).text; });
S('FIXED', 1, 3, (n, d, nc) => { d = d === undefined ? 2 : toNum(d); return fmt.format(toNum(n), (nc !== undefined && toBool(nc) ? '0' : '#,##0') + (d > 0 ? '.' + '0'.repeat(d) : '')).text; });
S('TEXTBEFORE', 2, 6, (t, dl, n, mm, me, nf) => { t = toStr(t); dl = toStr(dl); n = n === undefined ? 1 : toNum(n); let idx = -1; if (n > 0) { for (let i = 0; i < n; i++) { idx = t.indexOf(dl, idx + 1); if (idx < 0) break; } } else { idx = t.length; for (let i = 0; i < -n; i++) { idx = t.lastIndexOf(dl, idx - 1); if (idx < 0) break; } } if (idx < 0 || dl === '') { if (nf !== undefined) return nf; throw eNA; } return t.slice(0, idx); });
S('TEXTAFTER', 2, 6, (t, dl, n, mm, me, nf) => { t = toStr(t); dl = toStr(dl); n = n === undefined ? 1 : toNum(n); let idx = -1; if (n > 0) { for (let i = 0; i < n; i++) { idx = t.indexOf(dl, idx + 1); if (idx < 0) break; } } else { idx = t.length; for (let i = 0; i < -n; i++) { idx = t.lastIndexOf(dl, idx - 1); if (idx < 0) break; } } if (idx < 0 || dl === '') { if (nf !== undefined) return nf; throw eNA; } return t.slice(idx + dl.length); });
R('TEXTSPLIT', 2, 6, a => {
  const t = toStr(scalar(a[0])); const cd = a[1] === undefined ? null : flat(a[1]).map(toStr).filter(x => x !== ''); const rd = a[2] === undefined ? null : flat(a[2]).map(toStr).filter(x => x !== '');
  const ign = a[3] !== undefined && toBool(scalar(a[3]));
  const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const rows = rd && rd.length ? t.split(new RegExp(rd.map(esc).join('|'))) : [t];
  const out = rows.map(r => cd && cd.length ? r.split(new RegExp(cd.map(esc).join('|'))) : [r]).map(r => ign ? r.filter(x => x !== '') : r);
  const w = Math.max(...out.map(r => r.length)); return new Arr(out.map(r => { while (r.length < w) r.push(eNA); return r; }));
});

/* ---------- 날짜/시간 ---------- */
const nowSerial = () => { const d = new Date(); return fmt.partsToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; };
S('NOW', 0, 0, () => nowSerial()); S('TODAY', 0, 0, () => Math.floor(nowSerial()));
S('DATE', 3, 3, (y, m, d) => { y = Math.trunc(toNum(y)); m = Math.trunc(toNum(m)); d = Math.trunc(toNum(d)); if (y < 0 || y > 9999) throw eNUM; if (y < 1900) y += 1900; const n = fmt.partsToSerial(y, m, d); if (n < 0) throw eNUM; return n; });
S('TIME', 3, 3, (h, m, s) => { const t = (Math.trunc(toNum(h)) * 3600 + Math.trunc(toNum(m)) * 60 + Math.trunc(toNum(s))) / 86400; if (t < 0) throw eNUM; return t - Math.floor(t); });
const dp = v => { const n = toNum(v); if (n < 0) throw eNUM; return fmt.serialToParts(n); };
S('YEAR', 1, 1, v => dp(v).y); S('MONTH', 1, 1, v => dp(v).m); S('DAY', 1, 1, v => dp(v).d);
S('HOUR', 1, 1, v => dp(v).H); S('MINUTE', 1, 1, v => dp(v).M); S('SECOND', 1, 1, v => dp(v).S);
S('WEEKDAY', 1, 2, (v, t) => { const w = dp(v).wd; t = t === undefined ? 1 : toNum(t); if (t === 1) return w + 1; if (t === 2) return (w + 6) % 7 + 1; if (t === 3) return (w + 6) % 7; if (t >= 11 && t <= 17) { const st = t - 10; return ((w - st % 7 + 7) % 7) + 1; } throw eNUM; });
S('WEEKNUM', 1, 2, (v, t) => {
  const p = dp(v); t = t === undefined ? 1 : toNum(t);
  if (t === 21) { const d = new Date(Date.UTC(p.y, p.m - 1, p.d)); const dn = d.getUTCDay() || 7; d.setUTCDate(d.getUTCDate() + 4 - dn); const ys = new Date(Date.UTC(d.getUTCFullYear(), 0, 1)); return Math.ceil(((d - ys) / 86400000 + 1) / 7); }
  const jan1 = fmt.partsToSerial(p.y, 1, 1); const j1wd = fmt.serialToParts(jan1).wd; const start = t === 2 || t === 12 ? 1 : 0;
  const off = (j1wd - start + 7) % 7; return Math.floor((Math.floor(toNum(v)) - jan1 + off) / 7) + 1;
});
S('ISOWEEKNUM', 1, 1, v => FN.WEEKNUM.f([toNum(v), 21]));
S('DATEVALUE', 1, 1, s => { const r = fmt.parseTyped(toStr(s)); if (!r || r.v === undefined) throw eVAL; return Math.floor(r.v); });
S('TIMEVALUE', 1, 1, s => { const r = fmt.parseTyped(toStr(s)); if (!r) throw eVAL; return r.v - Math.floor(r.v); });
S('DAYS', 2, 2, (e, s) => Math.floor(toNum(e)) - Math.floor(toNum(s)));
S('EDATE', 2, 2, (s, m) => { const p = dp(s); const t = p.m - 1 + Math.trunc(toNum(m)); const y = p.y + Math.floor(t / 12), mo = ((t % 12) + 12) % 12 + 1; const last = new Date(Date.UTC(y, mo, 0)).getUTCDate(); return fmt.partsToSerial(y, mo, Math.min(p.d, last)); });
S('EOMONTH', 2, 2, (s, m) => { const p = dp(s); const t = p.m - 1 + Math.trunc(toNum(m)); const y = p.y + Math.floor(t / 12), mo = ((t % 12) + 12) % 12 + 1; return fmt.partsToSerial(y, mo + 1, 0); });
S('DATEDIF', 3, 3, (s, e, u) => {
  s = Math.floor(toNum(s)); e = Math.floor(toNum(e)); if (s > e) throw eNUM; const a = fmt.serialToParts(s), b = fmt.serialToParts(e); u = toStr(u).toUpperCase();
  let y = b.y - a.y, m = b.m - a.m, d = b.d - a.d;
  if (d < 0) { m--; d += new Date(Date.UTC(b.y, b.m - 1, 0)).getUTCDate(); } if (m < 0) { y--; m += 12; }
  switch (u) { case 'Y': return y; case 'M': return y * 12 + m; case 'D': return e - s; case 'MD': return d; case 'YM': return m; case 'YD': { let t = fmt.partsToSerial(b.y, a.m, a.d); if (t > e) t = fmt.partsToSerial(b.y - 1, a.m, a.d); return e - t; } }
  throw eNUM;
});
const hol = a => new Set(flat(a).filter(v => typeof v === 'number').map(Math.floor));
function isWork(n, weekend, h) { const wd = fmt.serialToParts(n).wd; return !weekend[wd] && !h.has(n); }
function wkMask(w) { if (w === undefined) return [1, 0, 0, 0, 0, 0, 1]; if (typeof w === 'string' && w.length === 7) { const m = [0, 0, 0, 0, 0, 0, 0]; for (let i = 0; i < 7; i++) m[(i + 1) % 7] = w[i] === '1' ? 1 : 0; return m; } const t = toNum(w); const map = { 1: [6, 0], 2: [0, 1], 3: [1, 2], 4: [2, 3], 5: [3, 4], 6: [4, 5], 7: [5, 6], 11: [0], 12: [1], 13: [2], 14: [3], 15: [4], 16: [5], 17: [6] }; const m = [0, 0, 0, 0, 0, 0, 0]; (map[t] || [6, 0]).forEach(i => m[i] = 1); return m; }
R('NETWORKDAYS', 2, 3, a => { let s = Math.floor(toNum(scalar(a[0]))), e = Math.floor(toNum(scalar(a[1]))); const h = a[2] === undefined ? new Set() : hol(a[2]); const sg = s <= e ? 1 : -1; let n = 0; for (let d = s; sg > 0 ? d <= e : d >= e; d += sg) if (isWork(d, wkMask(), h)) n++; return n * sg; });
R('NETWORKDAYS.INTL', 2, 4, a => { let s = Math.floor(toNum(scalar(a[0]))), e = Math.floor(toNum(scalar(a[1]))); const w = wkMask(a[2] === undefined ? undefined : scalar(a[2])); const h = a[3] === undefined ? new Set() : hol(a[3]); const sg = s <= e ? 1 : -1; let n = 0; for (let d = s; sg > 0 ? d <= e : d >= e; d += sg) if (isWork(d, w, h)) n++; return n * sg; });
R('WORKDAY', 2, 3, a => { let d = Math.floor(toNum(scalar(a[0]))); let n = Math.trunc(toNum(scalar(a[1]))); const h = a[2] === undefined ? new Set() : hol(a[2]); const sg = n < 0 ? -1 : 1; while (n !== 0) { d += sg; if (isWork(d, wkMask(), h)) n -= sg; } return d; });
R('WORKDAY.INTL', 2, 4, a => { let d = Math.floor(toNum(scalar(a[0]))); let n = Math.trunc(toNum(scalar(a[1]))); const w = wkMask(a[2] === undefined ? undefined : scalar(a[2])); const h = a[3] === undefined ? new Set() : hol(a[3]); const sg = n < 0 ? -1 : 1; while (n !== 0) { d += sg; if (isWork(d, w, h)) n -= sg; } return d; });
S('DAYS360', 2, 3, (s, e, m) => { const a = dp(s), b = dp(e); let d1 = a.d, d2 = b.d; if (m !== undefined && toBool(m)) { if (d1 === 31) d1 = 30; if (d2 === 31) d2 = 30; } else { if (d1 === 31) d1 = 30; if (d2 === 31 && d1 >= 30) d2 = 30; } return (b.y - a.y) * 360 + (b.m - a.m) * 30 + d2 - d1; });
S('YEARFRAC', 2, 3, (s, e, b) => { s = Math.floor(toNum(s)); e = Math.floor(toNum(e)); if (s > e) [s, e] = [e, s]; b = b === undefined ? 0 : toNum(b); if (b === 0 || b === 4) { const A = fmt.serialToParts(s), B = fmt.serialToParts(e); let d1 = Math.min(A.d, 30), d2 = B.d; if (b === 0) { if (d2 === 31 && d1 >= 30) d2 = 30; } else d2 = Math.min(d2, 30); return ((B.y - A.y) * 360 + (B.m - A.m) * 30 + d2 - d1) / 360; } if (b === 2) return (e - s) / 360; if (b === 3) return (e - s) / 365; const A = fmt.serialToParts(s), B = fmt.serialToParts(e); if (A.y === B.y) return (e - s) / (A.y % 4 === 0 && (A.y % 100 !== 0 || A.y % 400 === 0) ? 366 : 365); const days = (B.y - A.y + 1); let tot = 0; for (let y = A.y; y <= B.y; y++) tot += (y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0)) ? 366 : 365; return (e - s) / (tot / days); });

/* ---------- 찾기/참조 ---------- */
function vec(a) { if (a instanceof Rg || a instanceof Arr) { const ar = toArr(a); if (ar.rows !== 1 && ar.cols !== 1) throw eVAL; return ar.rows === 1 ? ar.d[0] : ar.d.map(r => r[0]); } return [a]; }
function matchIdx(x, arr, mt) {
  if (mt === 0) {
    if (typeof x === 'string' && /[*?~]/.test(x)) { const re = wildRe(x); return arr.findIndex(v => typeof v === 'string' && re.test(v)); }
    return arr.findIndex(v => v !== null && typeRank(v) === typeRank(x) && cmp(v, x) === 0);
  }
  let best = -1;
  if (mt === 1) { for (let i = 0; i < arr.length; i++) { const v = arr[i]; if (v === null || typeRank(v) !== typeRank(x)) continue; if (cmp(v, x) <= 0) best = i; else break; } }
  else { for (let i = 0; i < arr.length; i++) { const v = arr[i]; if (v === null || typeRank(v) !== typeRank(x)) continue; if (cmp(v, x) >= 0) best = i; else break; } }
  return best;
}
const typeRank = v => typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 0;
R('MATCH', 2, 3, a => { const x = scalar(a[0]); E(x); const mt = a[2] === undefined ? 1 : Math.sign(toNum(scalar(a[2]))); const i = matchIdx(x, vec(a[1]), mt); if (i < 0) throw eNA; return i + 1; });
R('VLOOKUP', 3, 4, a => { const x = scalar(a[0]); E(x); const t = toArr(a[1]); const ci = Math.floor(toNum(scalar(a[2]))); if (ci < 1) throw eVAL; if (ci > t.cols) throw eREF; const ap = a[3] === undefined ? true : toBool(scalar(a[3])); const i = matchIdx(x, t.d.map(r => r[0]), ap ? 1 : 0); if (i < 0) throw eNA; return t.d[i][ci - 1] === null ? 0 : t.d[i][ci - 1]; });
R('HLOOKUP', 3, 4, a => { const x = scalar(a[0]); E(x); const t = toArr(a[1]); const ri = Math.floor(toNum(scalar(a[2]))); if (ri < 1) throw eVAL; if (ri > t.rows) throw eREF; const ap = a[3] === undefined ? true : toBool(scalar(a[3])); const i = matchIdx(x, t.d[0], ap ? 1 : 0); if (i < 0) throw eNA; return t.d[ri - 1][i] === null ? 0 : t.d[ri - 1][i]; });
R('LOOKUP', 2, 3, a => { const x = scalar(a[0]); E(x); let lv, rv; const t = a[1]; if (a[2] === undefined) { const ar = toArr(t); if (ar.cols >= ar.rows) { lv = ar.d[0]; rv = ar.d[ar.rows - 1]; } else { lv = ar.d.map(r => r[0]); rv = ar.d.map(r => r[ar.cols - 1]); } } else { lv = vec(t); rv = vec(a[2]); } const i = matchIdx(x, lv, 1); if (i < 0) throw eNA; return rv[i] === null ? 0 : rv[i]; });
R('XMATCH', 2, 4, a => { const x = scalar(a[0]); const arr = vec(a[1]); const mm = a[2] === undefined ? 0 : toNum(scalar(a[2])); const sm = a[3] === undefined ? 1 : toNum(scalar(a[3])); const i = xIdx(x, arr, mm, sm); if (i < 0) throw eNA; return i + 1; });
function xIdx(x, arr, mm, sm) {
  const idx = [...arr.keys()]; if (sm < 0) idx.reverse();
  if (mm === 0 || mm === 2) { const re = mm === 2 && typeof x === 'string' ? wildRe(x) : null; for (const i of idx) { const v = arr[i]; if (re ? (typeof v === 'string' && re.test(v)) : (v !== null && typeRank(v) === typeRank(x) && cmp(v, x) === 0)) return i; } return -1; }
  let best = -1;
  for (const i of idx) { const v = arr[i]; if (v === null || typeRank(v) !== typeRank(x)) continue; const c = cmp(v, x); if (c === 0) return i; if (mm === -1 && c < 0 && (best < 0 || cmp(v, arr[best]) > 0)) best = i; if (mm === 1 && c > 0 && (best < 0 || cmp(v, arr[best]) < 0)) best = i; }
  return best;
}
R('XLOOKUP', 3, 6, a => {
  const x = scalar(a[0]); E(x); const la = toArr(a[1]); const ra = toArr(a[2]);
  const byRow = la.cols === 1 || la.rows !== 1 ? true : false; const arr = la.cols === 1 ? la.d.map(r => r[0]) : la.d[0];
  const mm = a[4] === undefined ? 0 : toNum(scalar(a[4])); const sm = a[5] === undefined ? 1 : toNum(scalar(a[5]));
  const i = xIdx(x, arr, mm, sm);
  if (i < 0) { if (a[3] !== undefined) return a[3] instanceof Rg || a[3] instanceof Arr ? scalar(a[3]) : a[3]; throw eNA; }
  if (la.cols === 1) { const row = ra.d[i]; if (!row) throw eREF; return row.length === 1 ? row[0] : new Arr([row]); }
  const col = ra.d.map(r => r[i]); return col.length === 1 ? col[0] : new Arr(col.map(v => [v]));
});
R('INDEX', 2, 4, a => {
  const t = a[0]; let ri = a[1] === undefined ? 0 : Math.floor(toNum(scalar(a[1]))); let ci = a[2] === undefined ? 0 : Math.floor(toNum(scalar(a[2])));
  if (t instanceof Rg) {
    if (t.rows === 1 && a[2] === undefined && a[1] !== undefined) { ci = ri; ri = 0; }
    if (ri < 0 || ci < 0 || ri > t.rows || ci > t.cols) throw eREF;
    const r1 = ri === 0 ? t.r1 : t.r1 + ri - 1, r2 = ri === 0 ? t.r2 : r1, c1 = ci === 0 ? t.c1 : t.c1 + ci - 1, c2 = ci === 0 ? t.c2 : c1;
    return new Rg(t.sh, r1, c1, r2, c2);
  }
  const ar = toArr(t); if (ar.rows === 1 && a[2] === undefined && a[1] !== undefined) { ci = ri; ri = 0; }
  if (ri < 0 || ci < 0 || ri > ar.rows || ci > ar.cols) throw eREF;
  const rows = ri === 0 ? ar.d : [ar.d[ri - 1]]; const out = rows.map(r => ci === 0 ? r : [r[ci - 1]]);
  return out.length === 1 && out[0].length === 1 ? out[0][0] : new Arr(out);
});
R('OFFSET', 3, 5, (a, ctx) => { const b = a[0]; if (!(b instanceof Rg)) throw eVAL; const dr = Math.trunc(toNum(scalar(a[1]))), dc = Math.trunc(toNum(scalar(a[2]))); const h = a[3] === undefined ? b.rows : Math.trunc(toNum(scalar(a[3]))), w = a[4] === undefined ? b.cols : Math.trunc(toNum(scalar(a[4]))); if (h < 1 || w < 1) throw eREF; const r1 = b.r1 + dr, c1 = b.c1 + dc; if (r1 < 0 || c1 < 0 || r1 + h > ROWMAX || c1 + w > COLMAX) throw eREF; return new Rg(b.sh, r1, c1, r1 + h - 1, c1 + w - 1); });
R('INDIRECT', 1, 2, (a, ctx) => { const s = toStr(scalar(a[0])).trim(); const t = F.parseRef(s); if (t) { const sh = t.sheet ? ctx.wb.sheetByName(t.sheet) : ctx.sh; if (!sh) throw eREF; return new Rg(sh, t.r1, t.c1, t.r2, t.c2); } try { const n = parse(s); if (n.t === 'name') return ev(n, ctx); } catch (e) { } throw eREF; });
R('ROW', 0, 1, (a, ctx) => { if (a[0] === undefined) return ctx.r + 1; if (!(a[0] instanceof Rg)) throw eVAL; const g = a[0]; if (g.rows === 1) return g.r1 + 1; return new Arr(Array.from({ length: g.rows }, (_, i) => [g.r1 + i + 1])); });
R('COLUMN', 0, 1, (a, ctx) => { if (a[0] === undefined) return ctx.c + 1; if (!(a[0] instanceof Rg)) throw eVAL; const g = a[0]; if (g.cols === 1) return g.c1 + 1; return new Arr([Array.from({ length: g.cols }, (_, i) => g.c1 + i + 1)]); });
R('ROWS', 1, 1, a => dimsOf(a[0])[0]); R('COLUMNS', 1, 1, a => dimsOf(a[0])[1]);
R('ADDRESS', 2, 5, a => { const r = Math.floor(toNum(scalar(a[0]))), c = Math.floor(toNum(scalar(a[1]))); const ab = a[2] === undefined ? 1 : toNum(scalar(a[2])); const a1 = a[3] === undefined ? true : toBool(scalar(a[3])); let s; if (a1) s = (ab === 1 || ab === 3 ? '$' : '') + F.colName(c - 1) + (ab === 1 || ab === 2 ? '$' : '') + r; else s = 'R' + (ab === 1 || ab === 2 ? r : '[' + r + ']') + 'C' + (ab === 1 || ab === 3 ? c : '[' + c + ']'); if (a[4] !== undefined) s = F.sheetPrefix(toStr(scalar(a[4]))) + s; return s; });
R('HYPERLINK', 1, 2, a => a[1] !== undefined ? scalar(a[1]) : scalar(a[0]));
R('TRANSPOSE', 1, 1, a => { const ar = toArr(a[0]); const d = []; for (let j = 0; j < ar.cols; j++) d.push(ar.d.map(r => r[j])); return new Arr(d); });
R('SEQUENCE', 1, 4, a => { const r = Math.floor(toNum(scalar(a[0]))), c = a[1] === undefined ? 1 : Math.floor(toNum(scalar(a[1]))); const s = a[2] === undefined ? 1 : toNum(scalar(a[2])), st = a[3] === undefined ? 1 : toNum(scalar(a[3])); if (r < 1 || c < 1) throw eVAL; const d = []; let v = s; for (let i = 0; i < r; i++) { const row = []; for (let j = 0; j < c; j++) { row.push(v); v += st; } d.push(row); } return new Arr(d); });
R('RANDARRAY', 0, 5, a => { const r = a[0] === undefined ? 1 : Math.floor(toNum(scalar(a[0]))), c = a[1] === undefined ? 1 : Math.floor(toNum(scalar(a[1]))); const mn = a[2] === undefined ? 0 : toNum(scalar(a[2])), mx = a[3] === undefined ? 1 : toNum(scalar(a[3])); const wh = a[4] !== undefined && toBool(scalar(a[4])); const d = []; for (let i = 0; i < r; i++) { const row = []; for (let j = 0; j < c; j++) row.push(wh ? mn + Math.floor(Math.random() * (mx - mn + 1)) : mn + Math.random() * (mx - mn)); d.push(row); } return new Arr(d); });
function sortRows(rows, keys) { return rows.map((r, i) => [r, i]).sort((A, B) => { for (const k of keys) { const x = A[0][k.i], y = B[0][k.i]; let c; if (x instanceof XlErr || y instanceof XlErr) c = (x instanceof XlErr ? 1 : 0) - (y instanceof XlErr ? 1 : 0); else if (x === null || y === null) c = (x === null ? 1 : 0) - (y === null ? 1 : 0); else c = cmp(x, y); if (c) return c * k.o; } return A[1] - B[1]; }).map(x => x[0]); }
R('SORT', 1, 4, a => { const ar = toArr(a[0]); const idx = a[1] === undefined ? 1 : Math.floor(toNum(scalar(a[1]))); const o = a[2] === undefined ? 1 : (toNum(scalar(a[2])) === -1 ? -1 : 1); const byCol = a[3] !== undefined && toBool(scalar(a[3])); if (byCol) { const t = []; for (let j = 0; j < ar.cols; j++) t.push(ar.d.map(r => r[j])); const s = sortRows(t, [{ i: idx - 1, o }]); const d = []; for (let i = 0; i < ar.rows; i++) d.push(s.map(c => c[i])); return new Arr(d); } if (idx < 1 || idx > ar.cols) throw eVAL; return new Arr(sortRows(ar.d, [{ i: idx - 1, o }])); });
R('SORTBY', 2, 255, a => { const ar = toArr(a[0]); const keys = []; const cols = []; for (let i = 1; i < a.length; i += 2) { const k = toArr(a[i]); cols.push(k.cols === 1 ? k.d.map(r => r[0]) : k.d[0]); keys.push({ i: cols.length - 1, o: a[i + 1] !== undefined && toNum(scalar(a[i + 1])) === -1 ? -1 : 1 }); } const rows = ar.d.map((r, n) => r.concat(cols.map(c => c[n]))); const w = ar.cols; keys.forEach(k => k.i += w); return new Arr(sortRows(rows, keys).map(r => r.slice(0, w))); });
R('FILTER', 2, 3, a => { const ar = toArr(a[0]); const inc = toArr(a[1]); let out; if (inc.cols === 1 && inc.rows === ar.rows) out = ar.d.filter((r, i) => { const v = inc.d[i][0]; if (v instanceof XlErr) throw v; return toBool(v); }); else if (inc.rows === 1 && inc.cols === ar.cols) { const keep = inc.d[0].map(v => toBool(v)); out = ar.d.map(r => r.filter((c, j) => keep[j])); if (out[0].length === 0) out = []; } else throw eVAL; if (!out.length) { if (a[2] !== undefined) return a[2]; throw ERR['#CALC!']; } return new Arr(out); });
R('UNIQUE', 1, 3, a => { const ar = toArr(a[0]); const byCol = a[1] !== undefined && toBool(scalar(a[1])); const once = a[2] !== undefined && toBool(scalar(a[2])); let rows = byCol ? Array.from({ length: ar.cols }, (_, j) => ar.d.map(r => r[j])) : ar.d; const key = r => JSON.stringify(r.map(v => typeof v === 'string' ? v.toLowerCase() : v)); const cnt = new Map(); rows.forEach(r => cnt.set(key(r), (cnt.get(key(r)) || 0) + 1)); const seen = new Set(); let out = []; rows.forEach(r => { const k = key(r); if (once) { if (cnt.get(k) === 1) out.push(r); } else if (!seen.has(k)) { seen.add(k); out.push(r); } }); if (!out.length) throw ERR['#CALC!']; if (byCol) { const d = []; for (let i = 0; i < ar.rows; i++) d.push(out.map(c => c[i])); return new Arr(d); } return new Arr(out); });
R('VSTACK', 1, 255, a => { const arrs = a.map(toArr); const w = Math.max(...arrs.map(x => x.cols)); const d = []; arrs.forEach(x => x.d.forEach(r => { const rr = r.slice(); while (rr.length < w) rr.push(eNA); d.push(rr); })); return new Arr(d); });
R('HSTACK', 1, 255, a => { const arrs = a.map(toArr); const h = Math.max(...arrs.map(x => x.rows)); const d = []; for (let i = 0; i < h; i++) { let row = []; arrs.forEach(x => { for (let j = 0; j < x.cols; j++) row.push(i < x.rows ? x.d[i][j] : eNA); }); d.push(row); } return new Arr(d); });
R('TOCOL', 1, 3, a => { const ar = toArr(a[0]); const ig = a[1] === undefined ? 0 : toNum(scalar(a[1])); const out = []; ar.d.forEach(r => r.forEach(v => { if ((ig === 1 || ig === 3) && v === null) return; if ((ig === 2 || ig === 3) && v instanceof XlErr) return; out.push([v]); })); return new Arr(out); });
R('TOROW', 1, 3, a => { const ar = toArr(a[0]); const ig = a[1] === undefined ? 0 : toNum(scalar(a[1])); const out = []; ar.d.forEach(r => r.forEach(v => { if ((ig === 1 || ig === 3) && v === null) return; if ((ig === 2 || ig === 3) && v instanceof XlErr) return; out.push(v); })); return new Arr([out]); });
R('TAKE', 2, 3, a => { const ar = toArr(a[0]); let r = Math.trunc(toNum(scalar(a[1]))); let c = a[2] === undefined ? null : Math.trunc(toNum(scalar(a[2]))); let rows = r >= 0 ? ar.d.slice(0, r) : ar.d.slice(r); if (c !== null) rows = rows.map(x => c >= 0 ? x.slice(0, c) : x.slice(c)); if (!rows.length || !rows[0].length) throw ERR['#CALC!']; return new Arr(rows); });
R('DROP', 2, 3, a => { const ar = toArr(a[0]); let r = Math.trunc(toNum(scalar(a[1]))); let c = a[2] === undefined ? 0 : Math.trunc(toNum(scalar(a[2]))); let rows = r >= 0 ? ar.d.slice(r) : ar.d.slice(0, r); rows = rows.map(x => c >= 0 ? x.slice(c) : x.slice(0, c)); if (!rows.length || !rows[0].length) throw ERR['#CALC!']; return new Arr(rows); });
R('CHOOSECOLS', 2, 255, a => { const ar = toArr(a[0]); const cs = a.slice(1).flatMap(x => flat(x).map(v => Math.trunc(toNum(v)))); return new Arr(ar.d.map(r => cs.map(c => { const j = c < 0 ? ar.cols + c : c - 1; if (j < 0 || j >= ar.cols) throw eVAL; return r[j]; }))); });
R('CHOOSEROWS', 2, 255, a => { const ar = toArr(a[0]); const rs = a.slice(1).flatMap(x => flat(x).map(v => Math.trunc(toNum(v)))); return new Arr(rs.map(c => { const i = c < 0 ? ar.rows + c : c - 1; if (i < 0 || i >= ar.rows) throw eVAL; return ar.d[i]; })); });
R('EXPAND', 2, 4, a => { const ar = toArr(a[0]); const r = Math.trunc(toNum(scalar(a[1]))), c = a[2] === undefined ? ar.cols : Math.trunc(toNum(scalar(a[2]))); const pad = a[3] === undefined ? eNA : scalar(a[3]); const d = []; for (let i = 0; i < r; i++) { const row = []; for (let j = 0; j < c; j++) row.push(i < ar.rows && j < ar.cols ? ar.d[i][j] : pad); d.push(row); } return new Arr(d); });
R('MMULT', 2, 2, a => { const A = toArr(a[0]), B = toArr(a[1]); if (A.cols !== B.rows) throw eVAL; const d = []; for (let i = 0; i < A.rows; i++) { const row = []; for (let j = 0; j < B.cols; j++) { let t = 0; for (let k = 0; k < A.cols; k++) t += toNum(A.d[i][k]) * toNum(B.d[k][j]); row.push(t); } d.push(row); } return new Arr(d); });
function luDet(M) { const n = M.length; const m = M.map(r => r.slice()); let det = 1; for (let i = 0; i < n; i++) { let p = i; for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r; if (Math.abs(m[p][i]) < 1e-300) return 0; if (p !== i) { [m[p], m[i]] = [m[i], m[p]]; det = -det; } det *= m[i][i]; for (let r = i + 1; r < n; r++) { const f = m[r][i] / m[i][i]; for (let c = i; c < n; c++) m[r][c] -= f * m[i][c]; } } return det; }
R('MDETERM', 1, 1, a => { const A = toArr(a[0]); if (A.rows !== A.cols) throw eVAL; return luDet(A.d.map(r => r.map(toNum))); });
R('MINVERSE', 1, 1, a => { const A = toArr(a[0]); const n = A.rows; if (n !== A.cols) throw eVAL; const m = A.d.map((r, i) => r.map(toNum).concat(Array.from({ length: n }, (_, j) => i === j ? 1 : 0))); for (let i = 0; i < n; i++) { let p = i; for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r; if (Math.abs(m[p][i]) < 1e-12) throw eNUM; [m[p], m[i]] = [m[i], m[p]]; const d = m[i][i]; for (let c = 0; c < 2 * n; c++) m[i][c] /= d; for (let r = 0; r < n; r++) if (r !== i) { const f = m[r][i]; for (let c = 0; c < 2 * n; c++) m[r][c] -= f * m[i][c]; } } return new Arr(m.map(r => r.slice(n))); });
R('MUNIT', 1, 1, a => { const n = Math.floor(toNum(scalar(a[0]))); return new Arr(Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => i === j ? 1 : 0))); });
R('FREQUENCY', 2, 2, a => { const d = collect([a[0]]); const b = collect([a[1]]).sort((x, y) => x - y); const out = new Array(b.length + 1).fill(0); d.forEach(v => { let i = 0; while (i < b.length && v > b[i]) i++; out[i]++; }); return new Arr(out.map(x => [x])); });
R('TREND', 1, 3, a => { const Y = flat(a[0]).map(toNum); const X = a[1] === undefined ? Y.map((_, i) => i + 1) : flat(a[1]).map(toNum); const nx = a[2] === undefined ? X : flat(a[2]).map(toNum); const b = cov(X, Y) / cov(X, X); const m = mean(Y) - b * mean(X); return new Arr(nx.map(x => [m + b * x])); });

/* ---------- 재무 ---------- */
const pmtF = (r, n, pv, fv, t) => { if (r === 0) return -(pv + fv) / n; const f = Math.pow(1 + r, n); return -(pv * f + fv) * r / ((1 + r * t) * (f - 1)); };
S('PMT', 3, 5, (r, n, pv, fv, t) => pmtF(toNum(r), toNum(n), toNum(pv), fv === undefined ? 0 : toNum(fv), t === undefined ? 0 : toNum(t)));
S('FV', 3, 5, (r, n, p, pv, t) => { r = toNum(r); n = toNum(n); p = toNum(p); pv = pv === undefined ? 0 : toNum(pv); t = t === undefined ? 0 : toNum(t); if (r === 0) return -(pv + p * n); const f = Math.pow(1 + r, n); return -(pv * f + p * (1 + r * t) * (f - 1) / r); });
S('PV', 3, 5, (r, n, p, fv, t) => { r = toNum(r); n = toNum(n); p = toNum(p); fv = fv === undefined ? 0 : toNum(fv); t = t === undefined ? 0 : toNum(t); if (r === 0) return -(fv + p * n); const f = Math.pow(1 + r, n); return -(fv + p * (1 + r * t) * (f - 1) / r) / f; });
S('NPER', 3, 5, (r, p, pv, fv, t) => { r = toNum(r); p = toNum(p); pv = toNum(pv); fv = fv === undefined ? 0 : toNum(fv); t = t === undefined ? 0 : toNum(t); if (r === 0) return -(pv + fv) / p; const a = p * (1 + r * t) - fv * r, b = p * (1 + r * t) + pv * r; if (a / b <= 0) throw eNUM; return Math.log(a / b) / Math.log(1 + r); });
function ipmtF(r, per, n, pv, fv, t) { const pm = pmtF(r, n, pv, fv, t); let bal = pv; let ip = 0; for (let k = 1; k <= per; k++) { ip = t && k === 1 ? 0 : -bal * r; bal = bal + (-ip) * -1 + pm; if (t && k === 1) { bal = pv + pm; } else { bal = bal - 0; } } return ip; }
function ipmtSimple(r, per, n, pv, fv, t) { const pm = pmtF(r, n, pv, fv, t); let bal = pv, ip = 0; for (let k = 1; k <= per; k++) { if (t && k === 1) { ip = 0; bal += pm; continue; } ip = -bal * r; bal = bal - ip * -1 + pm; bal = bal + ip * -1 - ip * -1; bal = bal + (ip * -1) * 0; } return ip; }
function sched(r, per, n, pv, fv, t) { const pm = pmtF(r, n, pv, fv, t); let bal = pv, interest = 0, princ = 0; for (let k = 1; k <= per; k++) { interest = (t && k === 1) ? 0 : -bal * r; princ = pm - interest; bal = bal + princ; } return { interest, princ, pm }; }
S('IPMT', 4, 6, (r, per, n, pv, fv, t) => { const s = sched(toNum(r), toNum(per), toNum(n), toNum(pv), fv === undefined ? 0 : toNum(fv), t === undefined ? 0 : toNum(t)); return s.interest; });
S('PPMT', 4, 6, (r, per, n, pv, fv, t) => { const s = sched(toNum(r), toNum(per), toNum(n), toNum(pv), fv === undefined ? 0 : toNum(fv), t === undefined ? 0 : toNum(t)); return s.princ; });
S('SLN', 3, 3, (c, s, l) => (toNum(c) - toNum(s)) / toNum(l));
S('SYD', 4, 4, (c, s, l, p) => { c = toNum(c); s = toNum(s); l = toNum(l); p = toNum(p); return (c - s) * (l - p + 1) * 2 / (l * (l + 1)); });
S('DB', 4, 5, (c, s, l, p, m) => { c = toNum(c); s = toNum(s); l = toNum(l); p = toNum(p); m = m === undefined ? 12 : toNum(m); const rate = Math.round((1 - Math.pow(s / c, 1 / l)) * 1000) / 1000; let tot = 0, d = 0; for (let i = 1; i <= p; i++) { d = i === 1 ? c * rate * m / 12 : (c - tot) * rate; if (i === l + 1) d = (c - tot) * rate * (12 - m) / 12; tot += d; } return d; });
S('DDB', 4, 5, (c, s, l, p, f) => { c = toNum(c); s = toNum(s); l = toNum(l); p = toNum(p); f = f === undefined ? 2 : toNum(f); let bv = c, d = 0; for (let i = 1; i <= p; i++) { d = Math.min(bv * f / l, Math.max(0, bv - s)); bv -= d; } return d; });
R('NPV', 2, 255, a => { const r = toNum(scalar(a[0])); const v = collect(a.slice(1)); return v.reduce((t, x, i) => t + x / Math.pow(1 + r, i + 1), 0); });
function irr(v, g) { let r = g; for (let i = 0; i < 100; i++) { let f = 0, d = 0; v.forEach((x, k) => { f += x / Math.pow(1 + r, k); d -= k * x / Math.pow(1 + r, k + 1); }); if (d === 0) break; const nr = r - f / d; if (Math.abs(nr - r) < 1e-10) return nr; r = nr; } throw eNUM; }
R('IRR', 1, 2, a => irr(collect([a[0]]), a[1] === undefined ? 0.1 : toNum(scalar(a[1]))));
R('XNPV', 3, 3, a => { const r = toNum(scalar(a[0])); const v = collect([a[1]]), d = collect([a[2]]); return v.reduce((t, x, i) => t + x / Math.pow(1 + r, (d[i] - d[0]) / 365), 0); });
R('XIRR', 2, 3, a => { const v = collect([a[0]]), d = collect([a[1]]); let r = a[2] === undefined ? 0.1 : toNum(scalar(a[2])); for (let i = 0; i < 100; i++) { let f = 0, df = 0; v.forEach((x, k) => { const t = (d[k] - d[0]) / 365; f += x / Math.pow(1 + r, t); df -= t * x / Math.pow(1 + r, t + 1); }); const nr = r - f / df; if (Math.abs(nr - r) < 1e-10) return nr; r = nr; } throw eNUM; });
S('RATE', 3, 6, (n, p, pv, fv, t, g) => { n = toNum(n); p = toNum(p); pv = toNum(pv); fv = fv === undefined ? 0 : toNum(fv); t = t === undefined ? 0 : toNum(t); let r = g === undefined ? 0.1 : toNum(g); for (let i = 0; i < 100; i++) { const f = Math.pow(1 + r, n); const y = pv * f + p * (1 + r * t) * (f - 1) / r + fv; const dy = (y - (pv * Math.pow(1 + (r + 1e-7), n) + p * (1 + (r + 1e-7) * t) * (Math.pow(1 + r + 1e-7, n) - 1) / (r + 1e-7) + fv)) / -1e-7; const nr = r - y / dy; if (!isFinite(nr)) throw eNUM; if (Math.abs(nr - r) < 1e-10) return nr; r = nr; } throw eNUM; });
S('EFFECT', 2, 2, (r, n) => Math.pow(1 + toNum(r) / toNum(n), toNum(n)) - 1);
S('NOMINAL', 2, 2, (r, n) => toNum(n) * (Math.pow(1 + toNum(r), 1 / toNum(n)) - 1));
S('CUMIPMT', 6, 6, (r, n, pv, s, e, t) => { let tot = 0; for (let k = toNum(s); k <= toNum(e); k++) tot += sched(toNum(r), k, toNum(n), toNum(pv), 0, toNum(t)).interest; return tot; });
S('CUMPRINC', 6, 6, (r, n, pv, s, e, t) => { let tot = 0; for (let k = toNum(s); k <= toNum(e); k++) tot += sched(toNum(r), k, toNum(n), toNum(pv), 0, toNum(t)).princ; return tot; });

/* ---------- 함수 도움말 ---------- */
const HELP = `SUM|SUM(숫자1, [숫자2], …)|인수의 합계|수학
AVERAGE|AVERAGE(숫자1, [숫자2], …)|평균|통계
COUNT|COUNT(값1, [값2], …)|숫자가 있는 셀의 개수|통계
COUNTA|COUNTA(값1, …)|비어 있지 않은 셀의 개수|통계
COUNTBLANK|COUNTBLANK(범위)|빈 셀의 개수|통계
MAX|MAX(숫자1, …)|최대값|통계
MIN|MIN(숫자1, …)|최소값|통계
IF|IF(조건, 참일때, [거짓일때])|조건에 따라 값을 반환|논리
IFS|IFS(조건1, 값1, 조건2, 값2, …)|여러 조건을 차례로 검사|논리
IFERROR|IFERROR(값, 오류일때)|오류이면 대체값 반환|논리
IFNA|IFNA(값, #N/A일때)|#N/A이면 대체값 반환|논리
AND|AND(조건1, …)|모두 참이면 TRUE|논리
OR|OR(조건1, …)|하나라도 참이면 TRUE|논리
NOT|NOT(논리값)|논리값 반전|논리
SWITCH|SWITCH(식, 값1, 결과1, …, [기본값])|값 일치에 따라 결과 반환|논리
LET|LET(이름1, 값1, …, 계산식)|이름을 정의해 계산|논리
SUMIF|SUMIF(범위, 조건, [합계범위])|조건에 맞는 셀의 합계|수학
SUMIFS|SUMIFS(합계범위, 조건범위1, 조건1, …)|여러 조건의 합계|수학
COUNTIF|COUNTIF(범위, 조건)|조건에 맞는 셀의 개수|통계
COUNTIFS|COUNTIFS(범위1, 조건1, …)|여러 조건의 개수|통계
AVERAGEIF|AVERAGEIF(범위, 조건, [평균범위])|조건에 맞는 평균|통계
AVERAGEIFS|AVERAGEIFS(평균범위, 조건범위1, 조건1, …)|여러 조건의 평균|통계
MAXIFS|MAXIFS(최대범위, 조건범위1, 조건1, …)|조건에 맞는 최대값|통계
MINIFS|MINIFS(최소범위, 조건범위1, 조건1, …)|조건에 맞는 최소값|통계
SUMPRODUCT|SUMPRODUCT(배열1, [배열2], …)|배열 곱의 합|수학
ROUND|ROUND(숫자, 자릿수)|반올림|수학
ROUNDUP|ROUNDUP(숫자, 자릿수)|올림|수학
ROUNDDOWN|ROUNDDOWN(숫자, 자릿수)|내림|수학
INT|INT(숫자)|정수로 내림|수학
MOD|MOD(숫자, 나누는수)|나머지|수학
ABS|ABS(숫자)|절대값|수학
POWER|POWER(밑, 지수)|거듭제곱|수학
SQRT|SQRT(숫자)|제곱근|수학
CEILING|CEILING(숫자, 기준)|기준의 배수로 올림|수학
FLOOR|FLOOR(숫자, 기준)|기준의 배수로 내림|수학
RAND|RAND()|0과 1 사이 난수|수학
RANDBETWEEN|RANDBETWEEN(최소, 최대)|두 정수 사이 난수|수학
SUBTOTAL|SUBTOTAL(함수번호, 범위1, …)|부분합(필터 반영)|수학
MEDIAN|MEDIAN(숫자1, …)|중간값|통계
MODE.SNGL|MODE.SNGL(숫자1, …)|최빈값|통계
LARGE|LARGE(범위, k)|k번째로 큰 값|통계
SMALL|SMALL(범위, k)|k번째로 작은 값|통계
RANK.EQ|RANK.EQ(숫자, 범위, [순서])|순위|통계
STDEV.S|STDEV.S(숫자1, …)|표본 표준편차|통계
PERCENTILE.INC|PERCENTILE.INC(범위, k)|백분위수|통계
VLOOKUP|VLOOKUP(찾을값, 표, 열번호, [일치방식])|표의 첫 열에서 찾아 값 반환|찾기/참조
HLOOKUP|HLOOKUP(찾을값, 표, 행번호, [일치방식])|표의 첫 행에서 찾아 값 반환|찾기/참조
XLOOKUP|XLOOKUP(찾을값, 찾는범위, 반환범위, [없을때], [일치], [검색])|범위에서 찾아 반환|찾기/참조
XMATCH|XMATCH(찾을값, 범위, [일치], [검색])|위치 반환|찾기/참조
MATCH|MATCH(찾을값, 범위, [일치유형])|상대 위치|찾기/참조
INDEX|INDEX(범위, 행, [열])|위치의 값|찾기/참조
LOOKUP|LOOKUP(찾을값, 찾는벡터, [결과벡터])|벡터에서 찾기|찾기/참조
CHOOSE|CHOOSE(번호, 값1, 값2, …)|번호에 해당하는 값|찾기/참조
OFFSET|OFFSET(기준, 행, 열, [높이], [너비])|이동한 범위|찾기/참조
INDIRECT|INDIRECT(참조문자열)|문자열로 참조|찾기/참조
ROW|ROW([참조])|행 번호|찾기/참조
COLUMN|COLUMN([참조])|열 번호|찾기/참조
ROWS|ROWS(범위)|행 수|찾기/참조
COLUMNS|COLUMNS(범위)|열 수|찾기/참조
TRANSPOSE|TRANSPOSE(범위)|행/열 바꾸기|찾기/참조
SORT|SORT(범위, [열], [순서], [가로])|정렬된 배열|찾기/참조
SORTBY|SORTBY(범위, 기준1, [순서1], …)|기준으로 정렬|찾기/참조
FILTER|FILTER(범위, 조건, [없을때])|조건에 맞는 행|찾기/참조
UNIQUE|UNIQUE(범위, [가로], [한번만])|고유 값|찾기/참조
SEQUENCE|SEQUENCE(행, [열], [시작], [증가])|연속 숫자 배열|찾기/참조
VSTACK|VSTACK(배열1, …)|세로로 합치기|찾기/참조
HSTACK|HSTACK(배열1, …)|가로로 합치기|찾기/참조
TAKE|TAKE(배열, 행, [열])|앞/뒤 일부|찾기/참조
DROP|DROP(배열, 행, [열])|앞/뒤 제외|찾기/참조
TOCOL|TOCOL(배열)|한 열로|찾기/참조
LEFT|LEFT(텍스트, [개수])|왼쪽 글자|텍스트
RIGHT|RIGHT(텍스트, [개수])|오른쪽 글자|텍스트
MID|MID(텍스트, 시작, 개수)|가운데 글자|텍스트
LEN|LEN(텍스트)|글자 수|텍스트
LENB|LENB(텍스트)|바이트 수|텍스트
FIND|FIND(찾을텍스트, 텍스트, [시작])|대소문자 구분 위치|텍스트
SEARCH|SEARCH(찾을텍스트, 텍스트, [시작])|위치(와일드카드 가능)|텍스트
SUBSTITUTE|SUBSTITUTE(텍스트, 기존, 새것, [번째])|텍스트 바꾸기|텍스트
REPLACE|REPLACE(텍스트, 시작, 개수, 새텍스트)|위치로 바꾸기|텍스트
TRIM|TRIM(텍스트)|여분의 공백 제거|텍스트
UPPER|UPPER(텍스트)|대문자|텍스트
LOWER|LOWER(텍스트)|소문자|텍스트
PROPER|PROPER(텍스트)|단어 첫 글자 대문자|텍스트
CONCAT|CONCAT(텍스트1, …)|텍스트 연결|텍스트
CONCATENATE|CONCATENATE(텍스트1, …)|텍스트 연결|텍스트
TEXTJOIN|TEXTJOIN(구분자, 빈칸무시, 텍스트1, …)|구분자로 연결|텍스트
TEXT|TEXT(값, 서식)|서식을 적용한 텍스트|텍스트
VALUE|VALUE(텍스트)|텍스트를 숫자로|텍스트
REPT|REPT(텍스트, 횟수)|반복|텍스트
TEXTSPLIT|TEXTSPLIT(텍스트, 열구분, [행구분])|나누기|텍스트
TEXTBEFORE|TEXTBEFORE(텍스트, 구분자, [n번째])|구분자 앞|텍스트
TEXTAFTER|TEXTAFTER(텍스트, 구분자, [n번째])|구분자 뒤|텍스트
TODAY|TODAY()|오늘 날짜|날짜/시간
NOW|NOW()|현재 날짜와 시간|날짜/시간
DATE|DATE(년, 월, 일)|날짜 만들기|날짜/시간
YEAR|YEAR(날짜)|연도|날짜/시간
MONTH|MONTH(날짜)|월|날짜/시간
DAY|DAY(날짜)|일|날짜/시간
WEEKDAY|WEEKDAY(날짜, [유형])|요일 번호|날짜/시간
WEEKNUM|WEEKNUM(날짜, [유형])|주 번호|날짜/시간
EDATE|EDATE(시작일, 개월)|개월 이동|날짜/시간
EOMONTH|EOMONTH(시작일, 개월)|월말|날짜/시간
DATEDIF|DATEDIF(시작, 끝, "Y"/"M"/"D")|기간 계산|날짜/시간
NETWORKDAYS|NETWORKDAYS(시작, 끝, [휴일])|근무일수|날짜/시간
WORKDAY|WORKDAY(시작, 일수, [휴일])|근무일 이동|날짜/시간
DAYS|DAYS(끝, 시작)|일수|날짜/시간
HOUR|HOUR(시간)|시|날짜/시간
MINUTE|MINUTE(시간)|분|날짜/시간
PMT|PMT(이율, 기간, 현재가치, [미래가치], [유형])|대출 상환액|재무
FV|FV(이율, 기간, 납입액, [현재가치], [유형])|미래 가치|재무
PV|PV(이율, 기간, 납입액, [미래가치], [유형])|현재 가치|재무
NPV|NPV(할인율, 값1, …)|순현재가치|재무
IRR|IRR(범위, [추정])|내부수익률|재무
NPER|NPER(이율, 납입액, 현재가치)|기간 수|재무
RATE|RATE(기간, 납입액, 현재가치)|이율|재무
ISBLANK|ISBLANK(값)|빈 셀이면 TRUE|정보
ISNUMBER|ISNUMBER(값)|숫자이면 TRUE|정보
ISTEXT|ISTEXT(값)|텍스트이면 TRUE|정보
ISERROR|ISERROR(값)|오류이면 TRUE|정보
NA|NA()|#N/A 오류|정보
CORREL|CORREL(범위1, 범위2)|상관계수|통계
SLOPE|SLOPE(y범위, x범위)|기울기|통계
INTERCEPT|INTERCEPT(y범위, x범위)|절편|통계
FORECAST.LINEAR|FORECAST.LINEAR(x, y범위, x범위)|선형 예측|통계
NORM.DIST|NORM.DIST(x, 평균, 표준편차, 누적)|정규분포|통계
HYPERLINK|HYPERLINK(주소, [표시텍스트])|하이퍼링크|찾기/참조`;
const FNHELP = {};
HELP.split('\n').forEach(l => { const p = l.split('|'); FNHELP[p[0]] = { syntax: p[1], desc: p[2], cat: p[3] }; });
XL.fnHelp = FNHELP;
XL.fnNames = () => Object.keys(FN).sort();
XL.F.collect = collect; XL.F.flat = flat; XL.F.critFn = critFn;
})(window.XL = window.XL || {});
