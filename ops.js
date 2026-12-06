/* 필터 / 조건부 서식 / 데이터 유효성 논리 */
(function (XL) {
'use strict';
const F = XL.F;
const COLMAX = F.COLMAX;

XL.evalAt = function (sh, f, r, c) {
  try {
    const ast = F.parse(f.replace(/^=/, ''));
    return F.scalar(F.ev(ast, { wb: sh.wb, sh, r, c }));
  } catch (e) { return e instanceof F.XlErr ? e : F.eVAL; }
};

/* ---- 자동 필터 ---- */
function matchCustom(c, v, text) {
  const op = c.op; const val = c.val;
  const n = F.parseNumStr(String(val));
  let a = v, b = val;
  if (n !== null && typeof v === 'number') { b = n; }
  else { a = text.toLowerCase(); b = String(val).toLowerCase(); }
  if (typeof a === 'string' && /[*?]/.test(b) && (op === 'equal' || op === 'notEqual')) { const re = new RegExp('^' + b.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i'); return op === 'equal' ? re.test(a) : !re.test(a); }
  switch (op) {
    case 'equal': return a === b; case 'notEqual': return a !== b;
    case 'greaterThan': return a > b; case 'greaterThanOrEqual': return a >= b;
    case 'lessThan': return a < b; case 'lessThanOrEqual': return a <= b;
    case 'contains': return String(a).includes(String(b)); case 'notContains': return !String(a).includes(String(b));
    case 'beginsWith': return String(a).startsWith(String(b)); case 'endsWith': return String(a).endsWith(String(b));
  }
  return true;
}
XL.applyFilter = function (sh, fromLoad) {
  const hid = new Set();
  const f = sh.filter;
  if (f) {
    const rg = f.ref;
    const entries = Object.entries(f.cols || {}).filter(([, cr]) => cr && (cr.vals || cr.custom));
    if (entries.length) {
      for (let r = rg.r1 + 1; r <= rg.r2; r++) {
        let ok = true;
        for (const [idx, cr] of entries) {
          const c = rg.c1 + (+idx);
          const d = sh.wb.display(sh, r, c);
          if (cr.vals) { if (!(cr.vals.includes(d.text) || (typeof d.v === 'number' && cr.vals.includes(String(d.v))) || (cr.blank && d.text === ''))) { ok = false; break; } }
          else if (cr.custom) {
            const res = cr.custom.map(x => matchCustom(x, d.v, d.text));
            const pass = cr.and ? res.every(Boolean) : res.some(Boolean);
            if (!pass) { ok = false; break; }
          }
        }
        if (!ok) hid.add(r);
      }
    }
  }
  sh.filterHidden = hid;
  if (fromLoad) for (const r of hid) sh.hiddenRows.delete(r);
  sh.dirty();
};

/* ---- 조건부 서식 ---- */
function inRanges(rs, r, c) { for (const g of rs) if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) return true; return false; }
function ruleStats(sh, rule) {
  if (rule._for === sh.calc && rule._st) return rule._st;
  const vals = []; const keys = new Map();
  for (const g of rule.ranges) {
    const ex = sh.extent();
    for (let r = g.r1; r <= Math.min(g.r2, ex.r); r++) for (let c = g.c1; c <= Math.min(g.c2, ex.c); c++) {
      const v = F.getV(sh, r, c);
      if (typeof v === 'number') vals.push(v);
      if (v !== null && !(v instanceof F.XlErr)) { const k = typeof v === 'string' ? v.toLowerCase() : v; keys.set(k, (keys.get(k) || 0) + 1); }
    }
  }
  const sorted = vals.slice().sort((a, b) => a - b);
  const st = { vals, sorted, keys, min: sorted[0], max: sorted[sorted.length - 1], avg: vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : 0 };
  rule._for = sh.calc; rule._st = st; return st;
}
function voVal(sh, vo, st, ctxRC) {
  switch (vo.t) {
    case 'min': return st.min; case 'max': return st.max;
    case 'num': { const n = parseFloat(vo.v); return isNaN(n) ? st.min : n; }
    case 'percent': return st.min + (st.max - st.min) * parseFloat(vo.v) / 100;
    case 'percentile': { const p = parseFloat(vo.v) / 100; const a = st.sorted; if (!a.length) return 0; const i = p * (a.length - 1), lo = Math.floor(i); return a[lo] + (i - lo) * ((a[lo + 1] === undefined ? a[lo] : a[lo + 1]) - a[lo]); }
    case 'formula': { const v = XL.evalAt(sh, '=' + vo.v, ctxRC.r, ctxRC.c); return typeof v === 'number' ? v : st.min; }
  }
  return st.min;
}
function mix(c1, c2, t) {
  const p = c => [parseInt(c.slice(1, 3), 16), parseInt(c.slice(3, 5), 16), parseInt(c.slice(5, 7), 16)];
  const a = p(c1), b = p(c2);
  return '#' + a.map((x, i) => Math.round(x + (b[i] - x) * t).toString(16).padStart(2, '0')).join('').toUpperCase();
}
XL.cfStyle = function (sh, r, c) {
  if (!sh.cf.length) return null;
  let out = null;
  for (const rule of sh.cf) {
    if (!inRanges(rule.ranges, r, c)) continue;
    let hit = false; let extra = null;
    const v = F.getV(sh, r, c);
    switch (rule.type) {
      case 'cellIs': {
        const a = XL.evalAt(sh, rule.f1 || '0', r, c); const b = rule.f2 != null ? XL.evalAt(sh, rule.f2, r, c) : null;
        if (a instanceof F.XlErr) break;
        const cmpf = (x, y) => F.cmp(x, y);
        switch (rule.op) {
          case 'greaterThan': hit = typeof v === typeof a && cmpf(v, a) > 0; break; case 'greaterThanOrEqual': hit = typeof v === typeof a && cmpf(v, a) >= 0; break;
          case 'lessThan': hit = typeof v === typeof a && v !== null && cmpf(v, a) < 0; break; case 'lessThanOrEqual': hit = typeof v === typeof a && v !== null && cmpf(v, a) <= 0; break;
          case 'equal': hit = cmpf(v, a) === 0; break; case 'notEqual': hit = cmpf(v, a) !== 0; break;
          case 'between': hit = typeof v === 'number' && cmpf(v, a) >= 0 && cmpf(v, b) <= 0; break; case 'notBetween': hit = typeof v === 'number' && (cmpf(v, a) < 0 || cmpf(v, b) > 0); break;
        }
        break;
      }
      case 'text': {
        const t = sh.wb.display(sh, r, c).text.toLowerCase(), k = (rule.text || '').toLowerCase();
        hit = rule.op === 'containsText' ? t.includes(k) : rule.op === 'notContainsText' ? !t.includes(k) : rule.op === 'beginsWith' ? t.startsWith(k) : t.endsWith(k);
        if (k === '') hit = false; break;
      }
      case 'expr': { const g = rule.ranges[0]; const f = F.translate((rule.f1 || '').replace(/^=/, ''), r - g.r1, c - g.c1); const x = XL.evalAt(sh, f, r, c); try { hit = !(x instanceof F.XlErr) && F.toBool(x); } catch (e) { hit = false; } break; }
      case 'top': { if (typeof v !== 'number') break; const st = ruleStats(sh, rule); const n = rule.pct ? Math.max(1, Math.floor(st.sorted.length * rule.rank / 100)) : rule.rank; const a = st.sorted; if (rule.bottom) hit = v <= a[Math.min(n, a.length) - 1]; else hit = v >= a[Math.max(0, a.length - n)]; break; }
      case 'avg': { if (typeof v !== 'number') break; const st = ruleStats(sh, rule); hit = rule.above ? (rule.eq ? v >= st.avg : v > st.avg) : (rule.eq ? v <= st.avg : v < st.avg); break; }
      case 'dup': { if (v === null) break; const st = ruleStats(sh, rule); hit = (st.keys.get(typeof v === 'string' ? v.toLowerCase() : v) || 0) > 1; break; }
      case 'uniq': { if (v === null) break; const st = ruleStats(sh, rule); hit = (st.keys.get(typeof v === 'string' ? v.toLowerCase() : v) || 0) === 1; break; }
      case 'blank': hit = v === null || v === ''; break; case 'notblank': hit = !(v === null || v === ''); break;
      case 'err': hit = v instanceof F.XlErr; break; case 'noerr': hit = !(v instanceof F.XlErr); break;
      case 'scale': {
        if (typeof v !== 'number') break; const st = ruleStats(sh, rule); const vo = rule.vo.map(x => voVal(sh, x, st, { r, c }));
        const cols = rule.colors; let col;
        if (cols.length === 2) { const t = vo[1] === vo[0] ? 0 : Math.min(1, Math.max(0, (v - vo[0]) / (vo[1] - vo[0]))); col = mix(cols[0], cols[1], t); }
        else { if (v <= vo[1]) { const t = vo[1] === vo[0] ? 0 : Math.max(0, (v - vo[0]) / (vo[1] - vo[0])); col = mix(cols[0], cols[1], t); } else { const t = vo[2] === vo[1] ? 1 : Math.min(1, (v - vo[1]) / (vo[2] - vo[1])); col = mix(cols[1], cols[2], t); } }
        extra = { fill: col }; hit = true; break;
      }
      case 'bar': {
        if (typeof v !== 'number') break; const st = ruleStats(sh, rule); const lo = voVal(sh, rule.vo[0], st, { r, c }), hi = voVal(sh, rule.vo[1], st, { r, c });
        const pct = hi === lo ? 0.5 : Math.min(1, Math.max(0.02, (v - lo) / (hi - lo))); extra = { bar: { pct, color: rule.color } }; hit = true; break;
      }
    }
    if (!hit) continue;
    if (!out) out = {};
    const s = extra || rule.style || {};
    for (const k in s) if (!(k in out)) out[k] = s[k];
    if (rule.stop) break;
  }
  return out;
};

/* ---- 데이터 유효성 ---- */
XL.dvAt = function (sh, r, c) {
  for (const d of sh.dv) if (inRanges(d.ranges, r, c)) return d;
  return null;
};
XL.dvList = function (sh, dv, r, c) {
  const f = dv.f1 || '';
  if (/^".*"$/.test(f.trim())) return f.trim().slice(1, -1).split(',').map(x => x.trim());
  if (/^[^"]*,[^"]*$/.test(f) && !/[A-Za-z]+!?\$?[A-Z]+\$?\d/.test(f) && !F.parseRef(f)) return f.split(',').map(x => x.trim());
  try {
    const v = F.ev(F.parse(f.replace(/^=/, '')), { wb: sh.wb, sh, r, c });
    const out = [];
    if (v instanceof F.Rg || v instanceof F.Arr) { const a = F.toArr(v); for (const row of a.d) for (const x of row) if (x !== null) out.push(x instanceof F.XlErr ? x.code : typeof x === 'number' ? XL.fmt.numToStr(x) : String(x)); }
    else if (v !== null && v !== undefined) out.push(String(v));
    return out;
  } catch (e) { return []; }
};
XL.dvCheck = function (sh, dv, r, c, val) {
  if (val === null || val === undefined || val === '') return dv.allowBlank !== false;
  const ev = f => XL.evalAt(sh, f == null || f === '' ? '0' : f, r, c);
  const cmpOp = (x, a, b) => {
    switch (dv.op || 'between') {
      case 'between': return x >= a && x <= b; case 'notBetween': return x < a || x > b; case 'equal': return x === a; case 'notEqual': return x !== a;
      case 'greaterThan': return x > a; case 'lessThan': return x < a; case 'greaterThanOrEqual': return x >= a; case 'lessThanOrEqual': return x <= a;
    }
    return true;
  };
  switch (dv.type) {
    case 'list': { const list = XL.dvList(sh, dv, r, c); const s = typeof val === 'number' ? XL.fmt.numToStr(val) : String(val); return list.some(x => x === s || x.toLowerCase() === s.toLowerCase()); }
    case 'whole': if (typeof val !== 'number' || Math.floor(val) !== val) return false; return cmpOp(val, F.toNum(ev(dv.f1)), dv.f2 != null ? F.toNum(ev(dv.f2)) : 0);
    case 'decimal': case 'date': case 'time': if (typeof val !== 'number') return false; return cmpOp(val, F.toNum(ev(dv.f1)), dv.f2 != null ? F.toNum(ev(dv.f2)) : 0);
    case 'textLength': return cmpOp(String(val).length, F.toNum(ev(dv.f1)), dv.f2 != null ? F.toNum(ev(dv.f2)) : 0);
    case 'custom': { const x = XL.evalAt(sh, dv.f1 || 'TRUE', r, c); try { return F.toBool(x); } catch (e) { return false; } }
  }
  return true;
};
})(window.XL = window.XL || {});
