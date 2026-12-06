/* 표시 형식(셀 서식) 엔진 + 날짜 변환 + 입력값 해석 */
(function (XL) {
'use strict';
const KO_DAYS = ['일', '월', '화', '수', '목', '금', '토'];
const BUILTIN = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
  22: 'yyyy-mm-dd h:mm', 27: 'yyyy"년" m"월"', 28: 'm"월" d"일"', 29: 'm"월" d"일"', 30: 'yyyy-mm-dd', 31: 'yyyy"년" m"월" d"일"',
  32: 'h"시" mm"분"', 33: 'h"시" mm"분" ss"초"', 34: 'AM/PM h"시" mm"분"', 35: 'AM/PM h"시" mm"분" ss"초"', 36: 'yyyy"년" m"월" d"일"',
  37: '#,##0_);(#,##0)', 38: '#,##0_);[Red](#,##0)', 39: '#,##0.00_);(#,##0.00)', 40: '#,##0.00_);[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_("₩"* #,##0_);_("₩"* (#,##0);_("₩"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', 44: '_("₩"* #,##0.00_);_("₩"* (#,##0.00);_("₩"* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
  50: 'yyyy"년" m"월" d"일"', 51: 'm"월" d"일"', 52: 'yyyy"년" m"월"', 53: 'm"월" d"일"', 54: 'm"월" d"일"',
  55: 'AM/PM h"시" mm"분"', 56: 'AM/PM h"시" mm"분" ss"초"', 57: 'yyyy"년" m"월"', 58: 'm"월" d"일"'
};
const COLORS = { red: '#FF0000', blue: '#0000FF', green: '#00A000', black: '#000000', white: '#FFFFFF', yellow: '#C8A000', cyan: '#00A0A0', magenta: '#FF00FF' };

/* ---------- 날짜 ---------- */
function serialToParts(s, d1904) {
  let days = Math.floor(s);
  let secs = Math.round((s - days) * 86400);
  if (secs >= 86400) { days++; secs -= 86400; }
  let y, m, d;
  if (d1904) days += 1462;
  if (days === 60) { y = 1900; m = 2; d = 29; }
  else if (days < 60) {
    const dt = new Date(Date.UTC(1899, 11, 31 + days));
    y = dt.getUTCFullYear(); m = dt.getUTCMonth() + 1; d = dt.getUTCDate();
    if (days === 0) { y = 1900; m = 1; d = 0; }
  } else {
    const dt = new Date(Date.UTC(1899, 11, 30 + days));
    y = dt.getUTCFullYear(); m = dt.getUTCMonth() + 1; d = dt.getUTCDate();
  }
  return { y, m, d, wd: ((days + 6) % 7 + 7) % 7, H: Math.floor(secs / 3600), M: Math.floor(secs % 3600 / 60), S: secs % 60, days };
}
function partsToSerial(y, m, d, d1904) {
  // 월/일 넘침 허용
  y = Math.floor(y); m = Math.floor(m); d = Math.floor(d);
  const t = Date.UTC(2000, 0, 1); // dummy
  const dt = new Date(Date.UTC(y < 100 ? (y < 30 ? 2000 + y : 1900 + y) : y, m - 1, d));
  if (y >= 0 && y < 100) dt.setUTCFullYear(y < 30 ? 2000 + y : 1900 + y);
  let n = Math.round((dt.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
  if (n < 61) n -= 1; // 1900 윤년 버그 보정
  if (y === 1900 && m === 2 && d === 29) n = 60;
  if (d1904) n -= 1462;
  return n;
}

/* ---------- 숫자 → 문자 (General) ---------- */
function numToStr(n) {
  if (n === 0) return '0';
  let s = String(+n.toPrecision(15));
  if (/e/i.test(s)) s = fixExp(s);
  return s;
}
function fixExp(s) {
  return s.replace(/e([+-])(\d+)$/i, (m, sg, d) => 'E' + sg + (d.length < 2 ? '0' + d : d));
}
function general(n) {
  if (!isFinite(n)) return '#NUM!';
  if (n === 0) return '0';
  const a = Math.abs(n);
  if (a >= 1e11 || a < 1e-9) {
    let s = n.toExponential(5).replace(/\.?0+e/, 'e');
    return fixExp(s);
  }
  let s = String(+n.toPrecision(15));
  if (s.length <= 11) return /e/i.test(s) ? fixExp(s) : s;
  for (let p = 10; p >= 1; p--) {
    s = String(+n.toPrecision(p));
    if (/e/i.test(s)) continue;
    if (s.length <= 11) return s;
  }
  return fixExp(n.toExponential(4));
}
function roundTo(x, nd) {
  if (nd > 15) nd = 15;
  const sign = x < 0 ? -1 : 1; x = Math.abs(x);
  const r = Number(Math.round(Number(x + 'e' + nd)) + 'e-' + nd);
  return isNaN(r) ? sign * x : sign * r;
}

/* ---------- 서식 코드 컴파일 ---------- */
const cache = new Map();
function compile(code) {
  let c = cache.get(code);
  if (c) return c;
  const parts = []; let cur = '', q = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') { q = !q; cur += ch; }
    else if (ch === '\\' && !q) { cur += ch + (code[++i] || ''); }
    else if (ch === ';' && !q) { parts.push(cur); cur = ''; }
    else cur += ch;
  }
  parts.push(cur);
  c = { secs: parts.map(parseSection), code };
  cache.set(code, c);
  return c;
}
function parseSection(s) {
  const sec = { toks: [], color: null, cond: null, isDate: false, hasAt: false, pct: 0, scale: 0, thou: false, sci: false, frac: null, gen: false, hasDig: false, ampm: false };
  let i = 0;
  const T = sec.toks;
  const isPh = ch => ch === '0' || ch === '#' || ch === '?';
  while (i < s.length) {
    const ch = s[i];
    if (ch === '"') { let j = s.indexOf('"', i + 1); if (j < 0) j = s.length; T.push({ k: 'lit', v: s.slice(i + 1, j) }); i = j + 1; continue; }
    if (ch === '\\') { T.push({ k: 'lit', v: s[i + 1] || '' }); i += 2; continue; }
    if (ch === '_') { T.push({ k: 'lit', v: ' ' }); i += 2; continue; }
    if (ch === '*') { i += 2; continue; }
    if (ch === '[') {
      let j = s.indexOf(']', i); if (j < 0) j = s.length;
      const b = s.slice(i + 1, j); i = j + 1; const lb = b.toLowerCase();
      if (COLORS[lb]) { sec.color = COLORS[lb]; continue; }
      if (/^color\d+$/.test(lb)) { sec.color = '#0000FF'; continue; }
      const m = b.match(/^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/);
      if (m) { sec.cond = { op: m[1], val: parseFloat(m[2]) }; continue; }
      if (b[0] === '$') { const sym = b.slice(1).split('-')[0]; if (sym) T.push({ k: 'lit', v: sym }); continue; }
      if (/^(h+|m+|s+)$/i.test(b)) { T.push({ k: 'date', v: lb, el: true }); sec.isDate = true; continue; }
      continue;
    }
    if (/^general/i.test(s.slice(i, i + 7))) { T.push({ k: 'gen' }); sec.gen = true; i += 7; continue; }
    if (/^(AM\/PM|A\/P)/i.test(s.slice(i, i + 5))) {
      const m = s.slice(i).match(/^(AM\/PM|A\/P)/i)[0]; T.push({ k: 'ampm', v: m }); sec.ampm = true; sec.isDate = true; i += m.length; continue;
    }
    if (isPh(ch)) { T.push({ k: 'dig', v: ch }); sec.hasDig = true; i++; continue; }
    if (ch === '.') {
      if (isPh(s[i + 1] || '') || (T.length && T[T.length - 1].k === 'dig')) { T.push({ k: 'dec' }); } else T.push({ k: 'lit', v: '.' });
      i++; continue;
    }
    if (ch === ',') {
      const prev = T[T.length - 1];
      if (prev && (prev.k === 'dig' || prev.k === 'comma')) {
        let j = i + 1; while (s[j] === ',') j++;
        if (isPh(s[j] || '') && prev.k === 'dig') { sec.thou = true; T.push({ k: 'thou' }); }
        else { sec.scale += (j - i); }
        i = j; continue;
      }
      T.push({ k: 'lit', v: ',' }); i++; continue;
    }
    if (ch === '%') { sec.pct++; T.push({ k: 'lit', v: '%' }); i++; continue; }
    if ((ch === 'E' || ch === 'e') && (s[i + 1] === '+' || s[i + 1] === '-') && sec.hasDig) {
      let j = i + 2; while (s[j] === '0') j++;
      T.push({ k: 'exp', sign: s[i + 1], n: j - i - 2, up: ch }); sec.sci = true; i = j; continue;
    }
    if (ch === '/' && sec.hasDig) {
      let j = i + 1; let d = '';
      while (isPh(s[j] || '')) { d += s[j]; j++; }
      const dm = s.slice(i + 1, j).match(/^\d+$/);
      if (d || dm) { sec.frac = { dn: d.length || 0, fixed: /^\d+$/.test(s.slice(i + 1, j)) ? parseInt(s.slice(i + 1, j)) : 0 }; T.push({ k: 'fslash' }); i = j; continue; }
    }
    if (ch === '@') { T.push({ k: 'at' }); sec.hasAt = true; i++; continue; }
    if (/[ymdhsMYDHS]/.test(ch)) {
      let j = i; while (s[j] && s[j].toLowerCase() === ch.toLowerCase()) j++;
      T.push({ k: 'date', v: ch.toLowerCase().repeat(j - i) }); sec.isDate = true; i = j; continue;
    }
    if (ch === 'a' || ch === 'A') {
      let j = i; while (s[j] && s[j].toLowerCase() === 'a') j++;
      if (j - i >= 3) { T.push({ k: 'date', v: 'a'.repeat(j - i) }); sec.isDate = true; i = j; continue; }
    }
    if (ch === 'e' || ch === 'E') { /* 연도(e) */ T.push({ k: 'date', v: 'yyyy' }); sec.isDate = true; i++; continue; }
    T.push({ k: 'lit', v: ch }); i++;
  }
  // 날짜 서식에서 m 구분: 분 vs 월
  const dts = T.filter(t => t.k === 'date' && !t.el);
  for (let n = 0; n < T.length; n++) {
    const t = T[n];
    if (t.k === 'date' && t.v[0] === 'm' && !t.el) {
      let prev = null, next = null;
      for (let j = n - 1; j >= 0; j--) { if (T[j].k === 'date' || T[j].k === 'ampm') { prev = T[j]; break; } if (T[j].k === 'lit' && /[^\s:.]/.test(T[j].v) && T[j].v.length) { /* 리터럴 문자 */ } }
      for (let j = n + 1; j < T.length; j++) { if (T[j].k === 'date') { next = T[j]; break; } }
      if ((prev && prev.k === 'date' && prev.v[0] === 'h') || (next && next.v[0] === 's')) t.minute = true;
    }
  }
  return sec;
}

function inCond(c, x) {
  switch (c.op) { case '<': return x < c.val; case '>': return x > c.val; case '<=': return x <= c.val; case '>=': return x >= c.val; case '=': return x === c.val; case '<>': return x !== c.val; }
  return false;
}
function addThou(s) { return s.replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

function fmtNumber(x, sec, opts) {
  // x >= 0
  const T = sec.toks;
  if (sec.gen) {
    const gs = general(x);
    return T.map(t => t.k === 'gen' ? gs : t.k === 'lit' ? t.v : '').join('');
  }
  if (sec.pct) x *= Math.pow(100, sec.pct);
  if (sec.scale) x /= Math.pow(1000, sec.scale);
  if (sec.frac) return fmtFraction(x, sec);
  const decIdx = T.findIndex(t => t.k === 'dec');
  const intToks = [], fracToks = [];
  T.forEach((t, i) => { if (t.k === 'dig') (decIdx >= 0 && i > decIdx ? fracToks : intToks).push(t); });
  const nd = fracToks.length;
  let expStr = '', mant = x;
  const ex = T.find(t => t.k === 'exp');
  if (ex) {
    const n = Math.max(1, intToks.length);
    let e = x === 0 ? 0 : Math.floor(Math.log10(x));
    if (n > 1) e = e - (((e % n) + n) % n);
    mant = x / Math.pow(10, e);
    if (roundTo(mant, nd) >= Math.pow(10, n)) { mant /= 10; e += 1; }
    const eabs = String(Math.abs(e)).padStart(ex.n, '0');
    expStr = ex.up + (e < 0 ? '-' : (ex.sign === '+' ? '+' : '')) + eabs;
  }
  const r = roundTo(mant, nd);
  let s = r.toFixed(nd);
  let [ip, fp = ''] = s.split('.');
  if (/e/i.test(ip)) ip = BigInt(Math.round(r)).toString();
  const zeroMin = intToks.filter(t => t.v === '0').length;
  const qMin = intToks.filter(t => t.v === '?').length;
  if (ip === '0' && zeroMin === 0) ip = '';
  const out = [];
  // 정수부 배치
  const intIdx = [];
  T.forEach((t, i) => { if (t.k === 'dig' && !(decIdx >= 0 && i > decIdx)) intIdx.push(i); });
  const litBetween = intIdx.length > 1 && T.slice(intIdx[0], intIdx[intIdx.length - 1] + 1).some(t => t.k === 'lit');
  const intMap = {};
  if (!litBetween) {
    let d = ip;
    if (d.length < zeroMin) d = d.padStart(zeroMin, '0');
    if (d.length < zeroMin + qMin && qMin) d = d.padStart(zeroMin + qMin, ' ');
    if (sec.thou && d.trim()) { const lead = d.match(/^ */)[0]; d = lead + addThou(d.trim()); }
    if (intIdx.length) intMap[intIdx[0]] = d; else if (d && decIdx < 0 && !ex) intMap[-1] = d;
  } else {
    let d = ip; let pos = d.length;
    for (let j = intIdx.length - 1; j >= 0; j--) {
      const t = T[intIdx[j]]; let ch = '';
      if (j === 0) { ch = d.slice(0, pos); pos = 0; if (!ch) ch = t.v === '0' ? '0' : t.v === '?' ? ' ' : ''; }
      else if (pos > 0) { ch = d[pos - 1]; pos--; } else ch = t.v === '0' ? '0' : t.v === '?' ? ' ' : '';
      intMap[intIdx[j]] = ch;
    }
  }
  // 소수부 배치
  const fracMap = {};
  let fd = fp.split('');
  let fi = 0;
  const lastNZ = (() => { let k = fd.length - 1; while (k >= 0 && fd[k] === '0') k--; return k; })();
  T.forEach((t, i) => {
    if (t.k === 'dig' && decIdx >= 0 && i > decIdx) {
      const d = fd[fi] || '0';
      if (t.v === '0') fracMap[i] = d;
      else if (fi > lastNZ) fracMap[i] = t.v === '?' ? ' ' : '';
      else fracMap[i] = d;
      fi++;
    }
  });
  const prefixDone = {};
  T.forEach((t, i) => {
    switch (t.k) {
      case 'lit': out.push(t.v); break;
      case 'dig': out.push(i in intMap ? intMap[i] : (i in fracMap ? fracMap[i] : '')); break;
      case 'dec': out.push('.'); break;
      case 'exp': out.push(expStr); break;
      case 'at': break;
      default: break;
    }
  });
  if (-1 in intMap) out.unshift(intMap[-1]);
  return out.join('');
}
function fmtFraction(x, sec) {
  const T = sec.toks; const ip = Math.floor(x); let fr = x - ip;
  const hasInt = T.some((t, i) => t.k === 'dig' && i < T.findIndex(u => u.k === 'fslash') - 0) && T.filter(t => t.k === 'dig').length > 0;
  const fs = T.findIndex(t => t.k === 'fslash');
  const numCount = T.slice(0, fs).filter(t => t.k === 'dig').length;
  const hasWhole = T.slice(0, fs).some(t => t.k === 'lit' && t.v === ' ') && numCount >= 2;
  const maxD = sec.frac.fixed || Math.pow(10, sec.frac.dn || 1) - 1;
  let bestN = 0, bestD = 1, bestE = 1;
  const val = hasWhole ? fr : x;
  for (let d = 1; d <= maxD; d++) { const n = Math.round(val * d); const e = Math.abs(val - n / d); if (e < bestE - 1e-12) { bestE = e; bestN = n; bestD = d; } if (sec.frac.fixed) break; }
  if (sec.frac.fixed) { bestD = sec.frac.fixed; bestN = Math.round(val * bestD); }
  let whole = hasWhole ? ip : 0;
  if (hasWhole && bestN === bestD) { whole++; bestN = 0; }
  if (hasWhole) { if (bestN === 0) return String(whole); return (whole ? whole + ' ' : '') + bestN + '/' + bestD; }
  return bestN + '/' + bestD;
}
function fmtDate(x, sec, d1904) {
  if (x < 0) return '########';
  const T = sec.toks;
  const hasElapsed = T.some(t => t.el);
  const p = serialToParts(x, d1904);
  const ampm = T.some(t => t.k === 'ampm');
  let out = '';
  for (const t of T) {
    if (t.k === 'lit') { out += t.v; continue; }
    if (t.k === 'ampm') { out += p.H < 12 ? '오전' : '오후'; continue; }
    if (t.k === 'dig' || t.k === 'dec') { out += t.k === 'dec' ? '.' : ''; continue; }
    if (t.k !== 'date') continue;
    const v = t.v;
    if (t.el) {
      const tot = Math.round(x * 86400);
      if (v[0] === 'h') out += String(Math.floor(tot / 3600)).padStart(v.length, '0');
      else if (v[0] === 'm') out += String(Math.floor(tot / 60)).padStart(v.length, '0');
      else out += String(tot).padStart(v.length, '0');
      continue;
    }
    switch (v[0]) {
      case 'y': out += v.length <= 2 ? String(p.y % 100).padStart(2, '0') : String(p.y); break;
      case 'm':
        if (t.minute) out += v.length === 1 ? p.M : String(p.M).padStart(2, '0');
        else if (v.length === 1) out += p.m; else if (v.length === 2) out += String(p.m).padStart(2, '0');
        else if (v.length === 3) out += p.m + '월'; else if (v.length === 4) out += p.m + '월'; else out += p.m;
        break;
      case 'd':
        if (v.length === 1) out += p.d; else if (v.length === 2) out += String(p.d).padStart(2, '0');
        else if (v.length === 3) out += KO_DAYS[p.wd]; else out += KO_DAYS[p.wd] + '요일';
        break;
      case 'a': out += v.length === 3 ? KO_DAYS[p.wd] : KO_DAYS[p.wd] + '요일'; break;
      case 'h': { let h = p.H; if (ampm) { h = h % 12; if (h === 0) h = 12; } out += v.length === 1 ? h : String(h).padStart(2, '0'); break; }
      case 's': out += v.length === 1 ? p.S : String(p.S).padStart(2, '0'); break;
    }
  }
  return out;
}

/* 값 → {text,color} */
function format(v, code, d1904) {
  if (!code || code === 'General') {
    if (typeof v === 'number') return { text: general(v), color: null };
    return { text: String(v), color: null };
  }
  const c = compile(code);
  const secs = c.secs;
  if (typeof v === 'string') {
    const sec = secs.length >= 4 ? secs[3] : (secs.find(s => s.hasAt) || null);
    if (!sec) return { text: v, color: null };
    return { text: sec.toks.map(t => t.k === 'at' ? v : t.k === 'lit' ? t.v : '').join(''), color: sec.color };
  }
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', color: null };
  if (typeof v !== 'number') return { text: '', color: null };
  let sec, neg = v < 0;
  const hasCond = secs.some(s => s.cond);
  if (hasCond) {
    sec = secs.find(s => s.cond && inCond(s.cond, v));
    if (!sec) sec = secs.find(s => !s.cond) || secs[secs.length - 1];
    if (sec !== secs[0] || !secs[0].cond) { /* 조건 구간에서는 부호를 표시하지 않음 */ }
    if (neg && (!sec.cond || sec.cond.op === '<' || sec.cond.op === '<=')) neg = secs.length < 2 ? true : false;
    if (neg && sec === secs[0] && secs.length === 1) neg = true;
  } else if (secs.length === 1) { sec = secs[0]; }
  else if (secs.length === 2) { if (neg) { sec = secs[1]; neg = false; } else sec = secs[0]; }
  else { if (v > 0) sec = secs[0]; else if (v < 0) { sec = secs[1]; neg = false; } else sec = secs[2]; }
  if (v === 0) neg = false;
  let x = Math.abs(v);
  let text;
  if (sec.isDate) text = fmtDate(v, sec, d1904);
  else if (sec.hasAt && !sec.hasDig && !sec.gen) text = sec.toks.map(t => t.k === 'at' ? general(x) : t.k === 'lit' ? t.v : '').join('');
  else text = fmtNumber(x, sec);
  if (neg && !sec.isDate) text = '-' + text;
  if (text.length > 0 && /^-?0?\.?$/.test(text) && sec.hasDig && text === '-') text = '-';
  return { text, color: sec.color };
}
function isDateFmt(code) {
  if (!code || code === 'General') return false;
  const c = compile(code); return c.secs.some(s => s.isDate);
}
function getBuiltin(id) { return BUILTIN[id]; }

/* 소수 자릿수 늘이기/줄이기 */
function changeDecimals(code, delta) {
  if (!code || code === 'General') code = delta > 0 ? '0.0' : '0';
  const parts = code.split(';');
  const fix = p => {
    if (/[ymdhs]/i.test(p.replace(/"[^"]*"/g, '')) && !/0/.test(p)) return p;
    const m = p.match(/^(.*?)(0|#|\?)(?:\.(0+|#+))?([^0#?.]*)$/);
    if (!m) { return p; }
    const dec = m[3] ? m[3].length : 0;
    let nd = Math.max(0, dec + delta);
    const intPart = p.replace(/\.[0#?]+/, '');
    if (m[3] === undefined) {
      const idx = intPart.search(/[0#?][^0#?]*$/);
      let lastDig = -1; for (let i = 0; i < p.length; i++) if (/[0#?]/.test(p[i])) lastDig = i;
      if (lastDig < 0) return p;
      return nd ? p.slice(0, lastDig + 1) + '.' + '0'.repeat(nd) + p.slice(lastDig + 1) : p;
    }
    return p.replace(/\.[0#?]+/, nd ? '.' + '0'.repeat(nd) : '');
  };
  return parts.map(fix).join(';');
}

/* ---------- 입력 문자열 해석 ---------- */
function parseTyped(s0) {
  const s = s0.trim();
  if (s === '') return null;
  let m;
  if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(s)) return { v: parseFloat(s) };
  if ((m = s.match(/^([+-]?\d{1,3}(?:,\d{3})+)(\.\d+)?$/))) return { v: parseFloat((m[1] + (m[2] || '')).replace(/,/g, '')), nf: m[2] ? '#,##0.' + '0'.repeat(m[2].length - 1) : '#,##0' };
  if ((m = s.match(/^([+-]?(?:\d+\.?\d*|\.\d+))%$/))) { const dec = (m[1].split('.')[1] || '').length; return { v: parseFloat(m[1]) / 100, nf: dec ? '0.' + '0'.repeat(dec) + '%' : '0%' }; }
  if ((m = s.match(/^(-?)([₩$€£¥])\s?(-?)(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?$/))) {
    const neg = m[1] || m[3]; const num = parseFloat(m[4].replace(/,/g, '') + (m[5] || ''));
    const sym = m[2] === '₩' ? '"₩"' : '"' + m[2] + '"';
    return { v: neg ? -num : num, nf: sym + (m[5] ? '#,##0.' + '0'.repeat(m[5].length - 1) : '#,##0') };
  }
  if ((m = s.match(/^\((\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?\)$/))) return { v: -parseFloat(m[1].replace(/,/g, '') + (m[2] || '')), nf: '#,##0_);(#,##0)' };
  // 날짜
  const dateRe = [
    [/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/, a => [+a[1], +a[2], +a[3]]],
    [/^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일$/, a => [+a[1], +a[2], +a[3]]],
    [/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/, a => [+a[3], +a[1], +a[2]]],
    [/^(\d{1,2})\/(\d{1,2})$/, a => [new Date().getFullYear(), +a[1], +a[2]]],
    [/^(\d{1,2})-(\d{1,2})$/, a => [new Date().getFullYear(), +a[1], +a[2]]],
    [/^(\d{1,2})월\s*(\d{1,2})일$/, a => [new Date().getFullYear(), +a[1], +a[2]]]
  ];
  const tm = /\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|am|pm)?$/;
  let tpart = null, dstr = s;
  const tmm = s.match(tm);
  if (tmm) { tpart = tmm; dstr = s.slice(0, tmm.index); }
  for (const [re, fn] of dateRe) {
    const a = dstr.match(re);
    if (a) {
      const [y, mo, d] = fn(a);
      if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
      const dt = new Date(Date.UTC(y, mo - 1, d));
      if (dt.getUTCMonth() !== mo - 1 && !(y === 1900)) return null;
      let v = partsToSerial(y, mo, d), nf = /월/.test(s) && !/년/.test(s) ? 'm"월" d"일"' : 'yyyy-mm-dd';
      if (/년/.test(s)) nf = 'yyyy"년" m"월" d"일"';
      if (tpart) {
        let h = +tpart[1]; const mi = +tpart[2], se = tpart[3] ? +tpart[3] : 0;
        if (tpart[4]) { const pm = /pm/i.test(tpart[4]); if (pm && h < 12) h += 12; if (!pm && h === 12) h = 0; }
        v += (h * 3600 + mi * 60 + se) / 86400; nf = 'yyyy-mm-dd h:mm' + (tpart[3] ? ':ss' : '');
      }
      return { v, nf };
    }
  }
  if ((m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|am|pm)?$/))) {
    let h = +m[1]; const mi = +m[2], se = m[3] ? +m[3] : 0;
    if (m[4]) { const pm = /pm/i.test(m[4]); if (pm && h < 12) h += 12; if (!pm && h === 12) h = 0; }
    if (mi > 59 || se > 59) return null;
    return { v: (h * 3600 + mi * 60 + se) / 86400, nf: m[3] ? 'h:mm:ss' : 'h:mm' };
  }
  return null;
}

XL.fmt = { format, general, numToStr, roundTo, compile, isDateFmt, getBuiltin, BUILTIN, changeDecimals, parseTyped, serialToParts, partsToSerial, KO_DAYS };
})(window.XL = window.XL || {});
