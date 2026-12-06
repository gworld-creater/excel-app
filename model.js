/* 데이터 모델: 통합 문서, 시트, 스타일, 편집 연산 */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt;
const { COLMAX, ROWMAX, colName, cellName } = F;
const K = (r, c) => r * COLMAX + c;
const KR = k => Math.floor(k / COLMAX), KC = k => k % COLMAX;
const clone = o => o === undefined ? undefined : JSON.parse(JSON.stringify(o));

const SHEET_PROPS = ['colW', 'rowH', 'hiddenCols', 'hiddenRows', 'merges', 'freeze', 'tabColor', 'cf', 'dv', 'filter', 'charts', 'images', 'links', 'notes', 'tables', 'defColW', 'defRowH', 'showGrid', 'zoom', 'print', 'rowAuto', 'showHeadings'];

class Sheet {
  constructor(wb, name) {
    this.wb = wb; this.name = name;
    this.cells = new Map();
    this.colW = new Map(); this.rowH = new Map(); this.rowAuto = new Set();
    this.hiddenCols = new Set(); this.hiddenRows = new Set(); this.filterHidden = new Set();
    this.merges = []; this.freeze = { r: 0, c: 0 };
    this.defColW = 64; this.defRowH = 20; this.tabColor = null; this.showGrid = true; this.showHeadings = true; this.zoom = 100;
    this.cf = []; this.dv = []; this.filter = null; this.charts = []; this.images = []; this.links = new Map(); this.notes = new Map(); this.tables = [];
    this.print = { orient: 'portrait', fitW: 0, area: null, grid: false, margins: null, paper: 9 };
    this.calc = new Map(); this.spill = new Map(); this.spillOwner = new Map(); this.spillRanges = new Map(); this.anchors = new Set();
    this._ext = null; this.view = { r: 0, c: 0, sx: 0, sy: 0, sel: null };
    this.rev = 0;
  }
  get(r, c) { return this.cells.get(r * COLMAX + c); }
  set(r, c, cell) {
    const k = r * COLMAX + c;
    if (cell == null) this.cells.delete(k); else this.cells.set(k, cell);
    this._ext = null; this.rev++;
  }
  dirty() { this._ext = null; this.rev++; }
  extent() {
    if (this._ext) return this._ext;
    let mr = -1, mc = -1;
    for (const k of this.cells.keys()) { const r = KR(k), c = KC(k); if (r > mr) mr = r; if (c > mc) mc = c; }
    for (const k of this.spill.keys()) { const r = KR(k), c = KC(k); if (r > mr) mr = r; if (c > mc) mc = c; }
    return (this._ext = { r: mr, c: mc });
  }
  colWidth(c) { if (this.hiddenCols.has(c)) return 0; const w = this.colW.get(c); return w === undefined ? this.defColW : w; }
  rowHeight(r) { if (this.hiddenRows.has(r) || this.filterHidden.has(r)) return 0; const h = this.rowH.get(r); return h === undefined ? this.defRowH : h; }
  mergeAt(r, c) { for (const m of this.merges) if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m; return null; }
}

class Workbook {
  constructor() {
    this.sheets = []; this.names = new Map(); this.d1904 = false; this.circ = false;
    this.defFont = { n: '맑은 고딕', sz: 11 };
    this.styles = []; this.styleKey = new Map();
    this.fileName = null; this.dirty = false; this.warnings = [];
    this.initStyles();
  }
  initStyles() {
    this.styles = []; this.styleKey = new Map();
    this.styleId({ font: { n: this.defFont.n, sz: this.defFont.sz, b: 0, i: 0, u: 0, st: 0, c: null }, fill: null, bd: { l: null, r: null, t: null, b: null }, nf: 'General', al: { h: null, v: null, w: 0, ind: 0, rot: 0 }, qp: 0 });
  }
  styleId(o) {
    const key = JSON.stringify(o);
    let id = this.styleKey.get(key);
    if (id === undefined) { id = this.styles.length; this.styles.push(o); this.styleKey.set(key, id); }
    return id;
  }
  style(id) { return this.styles[id] || this.styles[0]; }
  patch(sid, p) {
    const s = clone(this.style(sid));
    if (p.font) Object.assign(s.font, p.font);
    if ('fill' in p) s.fill = p.fill;
    if (p.bd) for (const k in p.bd) s.bd[k] = p.bd[k];
    if (p.nf !== undefined) s.nf = p.nf;
    if (p.al) Object.assign(s.al, p.al);
    if ('qp' in p) s.qp = p.qp;
    return this.styleId(s);
  }
  sheetByName(n) { const l = String(n).toLowerCase(); return this.sheets.find(s => s.name.toLowerCase() === l) || null; }
  uniqueName(base) { let n = base, i = 2; while (this.sheetByName(n)) n = base.replace(/\d+$/, '') + (i++); return n; }
  addSheet(name, idx) { const s = new Sheet(this, name || this.uniqueName('Sheet1')); if (idx === undefined) this.sheets.push(s); else this.sheets.splice(idx, 0, s); return s; }
  recalc() {
    this.circ = false;
    for (const s of this.sheets) { s.calc = new Map(); s.spill = new Map(); s.spillOwner = new Map(); s.spillRanges = new Map(); s._ext = null; }
    let any = false;
    for (const s of this.sheets) if (s.anchors.size) any = true;
    if (!any) return;
    const pass = () => { for (const s of this.sheets) for (const k of s.anchors) { const cell = s.cells.get(k); if (cell && cell.f !== undefined) F.calcCell(s, k, cell, KR(k), KC(k)); } };
    pass();
    for (const s of this.sheets) { s.calc = new Map(); s._ext = null; }
    pass();
  }
  snapshot() {
    return {
      active: this.active, names: new Map(this.names), sheets: this.sheets.map(s => {
        const o = { sh: s, name: s.name, cells: new Map(s.cells), anchors: new Set(s.anchors) };
        for (const p of SHEET_PROPS) { const v = s[p]; o[p] = v instanceof Map ? new Map(v) : v instanceof Set ? new Set(v) : (v && typeof v === 'object') ? structuredClone(v) : v; }
        return o;
      })
    };
  }
  restore(snap) {
    this.sheets = snap.sheets.map(o => {
      const s = o.sh; s.name = o.name; s.cells = new Map(o.cells); s.anchors = new Set(o.anchors);
      for (const p of SHEET_PROPS) { const v = o[p]; s[p] = v instanceof Map ? new Map(v) : v instanceof Set ? new Set(v) : (v && typeof v === 'object') ? structuredClone(v) : v; }
      s.filterHidden = new Set(); s._ext = null; s.rev++;
      return s;
    });
    this.names = new Map(snap.names);
  }

  /* ---- 입력 해석 ---- */
  parseInput(text) {
    if (text === '' || text == null) return null;
    if (text[0] === '=' && text.length > 1) {
      const f = F.normalize(text.slice(1));
      F.parse(f); // 오류 시 예외
      return { f };
    }
    if (text[0] === "'") return { v: text.slice(1), qp: 1 };
    const u = text.trim().toUpperCase();
    if (u === 'TRUE') return { v: true }; if (u === 'FALSE') return { v: false };
    const t = fmt.parseTyped(text);
    if (t) return { v: t.v, nf: t.nf };
    return { v: text };
  }
  /* 셀에 입력(스타일 유지) */
  setInput(sh, r, c, text) {
    const old = sh.get(r, c);
    const p = this.parseInput(text);
    const k = K(r, c);
    sh.anchors.delete(k);
    if (!p) { if (old && old.s) sh.set(r, c, { v: null, s: old.s }); else sh.set(r, c, null); return; }
    let s = old ? old.s || 0 : 0;
    if (p.nf && this.style(s).nf === 'General') s = this.patch(s, { nf: p.nf });
    if (p.qp) s = this.patch(s, { qp: 1 }); else if (this.style(s).qp) s = this.patch(s, { qp: 0 });
    if (p.f !== undefined) {
      const cell = { f: p.f, s };
      if (mayArray(p.f)) sh.anchors.add(k);
      sh.set(r, c, cell);
    } else sh.set(r, c, { v: p.v, s });
  }
  display(sh, r, c) {
    const cell = sh.cells.get(K(r, c));
    let v = F.getV(sh, r, c);
    const sid = cell ? cell.s || 0 : 0;
    const st = this.style(sid);
    if (v === null) return { text: '', v: null, st, color: null, kind: 'blank' };
    if (v instanceof F.XlErr) return { text: v.code, v, st, color: null, kind: 'err' };
    if (typeof v === 'string') {
      if (st.nf !== 'General' && st.nf !== '@') { const o = fmt.format(v, st.nf); return { text: o.text, v, st, color: o.color, kind: 'str' }; }
      return { text: v, v, st, color: null, kind: 'str' };
    }
    if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', v, st, color: null, kind: 'bool' };
    const o = fmt.format(v, st.nf, this.d1904);
    return { text: o.text, v, st, color: o.color, kind: 'num' };
  }
  /* 범위 직렬화(복사) */
  copyRect(sh, rc) {
    const cells = [];
    for (let r = rc.r1; r <= rc.r2; r++) { const row = []; for (let c = rc.c1; c <= rc.c2; c++) { const ce = sh.get(r, c); row.push(ce ? Object.assign({}, ce) : null); } cells.push(row); }
    const merges = sh.merges.filter(m => m.r1 >= rc.r1 && m.r2 <= rc.r2 && m.c1 >= rc.c1 && m.c2 <= rc.c2).map(m => ({ r1: m.r1 - rc.r1, c1: m.c1 - rc.c1, r2: m.r2 - rc.r1, c2: m.c2 - rc.c1 }));
    const colW = []; for (let c = rc.c1; c <= rc.c2; c++) colW.push(sh.colW.get(c));
    return { rows: rc.r2 - rc.r1 + 1, cols: rc.c2 - rc.c1 + 1, cells, merges, colW, sheetName: sh.name, origin: { r: rc.r1, c: rc.c1 }, styles: cells.map(row => row.map(ce => ce ? this.style(ce.s || 0) : null)), wbId: this.id };
  }
  rectText(sh, rc) {
    const lines = [];
    for (let r = rc.r1; r <= rc.r2; r++) {
      const row = [];
      for (let c = rc.c1; c <= rc.c2; c++) {
        let t = this.display(sh, r, c).text;
        if (/[\t\n\r"]/.test(t)) t = '"' + t.replace(/"/g, '""') + '"';
        row.push(t);
      }
      lines.push(row.join('\t'));
    }
    return lines.join('\r\n');
  }
  /* 붙여넣기 (clip: copyRect 결과). mode: all|values|formulas|formats|widths|transpose */
  pasteClip(sh, r0, c0, clip, mode, srcWb) {
    mode = mode || 'all';
    const dr = r0 - clip.origin.r, dc = c0 - clip.origin.c;
    const same = clip.sheetName;
    const tr = mode === 'transpose';
    const rows = tr ? clip.cols : clip.rows, cols = tr ? clip.rows : clip.cols;
    if (r0 + rows > ROWMAX || c0 + cols > COLMAX) throw new Error('붙여넣기 범위가 시트를 벗어납니다.');
    const wbSrc = srcWb || this;
    // 병합 정리
    sh.merges = sh.merges.filter(m => !(m.r1 <= r0 + rows - 1 && m.r2 >= r0 && m.c1 <= c0 + cols - 1 && m.c2 >= c0)) ;
    for (let i = 0; i < clip.rows; i++) for (let j = 0; j < clip.cols; j++) {
      const src = clip.cells[i][j];
      const tr_ = tr ? j : i, tc_ = tr ? i : j;
      const r = r0 + tr_, c = c0 + tc_;
      const old = sh.get(r, c);
      let cell;
      const srcStyle = src ? (src.s || 0) : 0;
      let sid = srcStyle;
      if (wbSrc !== this) sid = this.styleId(clone(clip.styles[i][j] || wbSrc.style(0)));
      if (mode === 'formats') { sh.set(r, c, (old && (old.v !== undefined || old.f !== undefined)) ? Object.assign({}, old, { s: sid }) : (sid ? { v: null, s: sid } : null)); continue; }
      if (mode === 'widths') continue;
      if (!src) { if (mode === 'values' || mode === 'formulas') continue; sh.set(r, c, null); sh.anchors.delete(K(r, c)); continue; }
      cell = {};
      if (src.f !== undefined && mode !== 'values') {
        cell.f = (tr || (clip.cut && 0)) ? src.f : F.translate(src.f, dr, dc);
        if (tr && (dr || dc)) cell.f = F.translate(src.f, dr, dc);
        if (src.ii) cell.ii = 1;
      } else {
        cell.v = src.f !== undefined ? clip.values ? clip.values[i][j] : F.getV(wbSrc.sheetByName(clip.sheetName) || sh, clip.origin.r + i, clip.origin.c + j) : src.v;
        if (cell.v instanceof F.XlErr) cell.v = cell.v; if (cell.v === undefined) cell.v = null;
      }
      if (mode === 'all' || mode === 'transpose') cell.s = sid; else cell.s = old ? old.s || 0 : 0;
      if (mode === 'values' || mode === 'formulas') { cell.s = old ? old.s || 0 : 0; if (fmt.isDateFmt && src.s && mode === 'values' && this.style(cell.s).nf === 'General' && typeof cell.v === 'number') cell.s = this.patch(cell.s, { nf: wbSrc.style(src.s).nf }); }
      sh.set(r, c, cell);
      sh.anchors.delete(K(r, c));
      if (cell.f !== undefined && mayArray(cell.f) && !cell.ii) sh.anchors.add(K(r, c));
    }
    if (mode === 'all' || mode === 'transpose') {
      for (const m of clip.merges) { const mm = tr ? { r1: m.c1, c1: m.r1, r2: m.c2, c2: m.r2 } : m; sh.merges.push({ r1: r0 + mm.r1, c1: c0 + mm.c1, r2: r0 + mm.r2, c2: c0 + mm.c2 }); }
    }
    if (mode === 'all' || mode === 'widths') { for (let j = 0; j < clip.cols; j++) if (clip.colW[j] !== undefined && !tr) sh.colW.set(c0 + j, clip.colW[j]); }
    return { r1: r0, c1: c0, r2: r0 + rows - 1, c2: c0 + cols - 1 };
  }

  /* ---- 행/열 삽입 삭제 ---- */
  structChange(sh, dim, at, n) {
    const row = dim === 'row'; const op = { dim, at, n };
    const del = n < 0, k = Math.abs(n);
    const mapIdx = i => { if (n > 0) return i >= at ? i + n : i; if (i < at) return i; if (i >= at + k) return i - k; return -1; };
    const nc = new Map();
    for (const [key, cell] of sh.cells) {
      let r = KR(key), c = KC(key); const idx = row ? r : c; const ni = mapIdx(idx);
      if (ni < 0) continue;
      if (row) r = ni; else c = ni;
      if (r >= ROWMAX || c >= COLMAX) continue;
      nc.set(K(r, c), cell);
    }
    sh.cells = nc;
    const na = new Set();
    for (const key of sh.anchors) { let r = KR(key), c = KC(key); const ni = mapIdx(row ? r : c); if (ni < 0) continue; if (row) r = ni; else c = ni; na.add(K(r, c)); }
    sh.anchors = na;
    const shiftMap = (m, isRow) => { if (isRow !== row) return m; const o = new Map(); for (const [i, v] of m) { const ni = mapIdx(i); if (ni >= 0) o.set(ni, v); } return o; };
    const shiftSet = (s, isRow) => { if (isRow !== row) return s; const o = new Set(); for (const i of s) { const ni = mapIdx(i); if (ni >= 0) o.add(ni); } return o; };
    sh.colW = shiftMap(sh.colW, false); sh.rowH = shiftMap(sh.rowH, true);
    sh.hiddenCols = shiftSet(sh.hiddenCols, false); sh.hiddenRows = shiftSet(sh.hiddenRows, true); sh.rowAuto = shiftSet(sh.rowAuto, true);
    const shiftRect = rc => {
      if (!rc) return rc;
      let a = row ? rc.r1 : rc.c1, b = row ? rc.r2 : rc.c2;
      if (n > 0) { if (a >= at) a += n; if (b >= at) b += n; }
      else { if (b < at) { } else if (a >= at + k) { a -= k; b -= k; } else { const na_ = a < at ? a : at; const nb = b >= at + k ? b - k : at - 1; if (nb < na_) return null; a = na_; b = nb; } }
      return row ? Object.assign({}, rc, { r1: a, r2: b }) : Object.assign({}, rc, { c1: a, c2: b });
    };
    sh.merges = sh.merges.map(shiftRect).filter(m => m && (m.r2 > m.r1 || m.c2 > m.c1));
    if (row) { if (sh.freeze.r > at) sh.freeze.r = Math.max(at, sh.freeze.r + (n > 0 ? n : -Math.min(k, sh.freeze.r - at))); }
    else { if (sh.freeze.c > at) sh.freeze.c = Math.max(at, sh.freeze.c + (n > 0 ? n : -Math.min(k, sh.freeze.c - at))); }
    sh.cf.forEach(r => { r.ranges = r.ranges.map(shiftRect).filter(Boolean); }); sh.cf = sh.cf.filter(r => r.ranges.length);
    sh.dv.forEach(r => { r.ranges = r.ranges.map(shiftRect).filter(Boolean); }); sh.dv = sh.dv.filter(r => r.ranges.length);
    if (sh.filter) { sh.filter.ref = shiftRect(sh.filter.ref); if (!sh.filter.ref) sh.filter = null; }
    sh.tables = sh.tables.map(t => { const rg = shiftRect(t.rg); if (!rg) return null; t.rg = rg; return t; }).filter(Boolean);
    const shiftLinkMap = m => { const o = new Map(); for (const [key, v] of m) { let r = KR(key), c = KC(key); const ni = mapIdx(row ? r : c); if (ni < 0) continue; if (row) r = ni; else c = ni; o.set(K(r, c), v); } return o; };
    sh.links = shiftLinkMap(sh.links); sh.notes = shiftLinkMap(sh.notes);
    // 개체 위치
    const geo = XL.geom;
    for (const o of sh.charts.concat(sh.images)) { const a = o.anchor; if (row) { if (a.r >= at) a.r = n > 0 ? a.r + n : Math.max(at, a.r - k); } else if (a.c >= at) a.c = n > 0 ? a.c + n : Math.max(at, a.c - k); }
    // 수식 조정
    for (const s of this.sheets) {
      for (const [key, cell] of s.cells) {
        if (cell.f === undefined) continue;
        const nf = F.adjust(cell.f, s.name, sh.name, op);
        if (nf !== cell.f) s.cells.set(key, Object.assign({}, cell, { f: nf }));
      }
      s.cf.forEach(r => { ['f1', 'f2'].forEach(p => { if (r[p] && typeof r[p] === 'string' && r[p][0] === '=') r[p] = '=' + F.adjust(r[p].slice(1), s.name, sh.name, op); }); });
      s.dv.forEach(r => { ['f1', 'f2'].forEach(p => { if (r[p] && typeof r[p] === 'string' && /[A-Za-z$]/.test(r[p]) && !r[p].includes(',')) r[p] = F.adjust(r[p], s.name, sh.name, op); }); });
      s.charts.forEach(ch => ch.series.forEach(se => ['name', 'cat', 'val', 'x', 'y'].forEach(p => { if (se[p] && se[p].ref) se[p].ref = F.adjust(se[p].ref, s.name, sh.name, op); })));
      s._ext = null; s.rev++;
    }
    for (const [key, d] of this.names) d.ref = F.adjust(d.ref, '', sh.name, op);
  }
  insertRows(sh, at, n) { this.structChange(sh, 'row', at, n); }
  deleteRows(sh, at, n) { this.structChange(sh, 'row', at, -n); }
  insertCols(sh, at, n) { this.structChange(sh, 'col', at, n); }
  deleteCols(sh, at, n) { this.structChange(sh, 'col', at, -n); }

  renameSheet(sh, nn) {
    const old = sh.name; sh.name = nn;
    for (const s of this.sheets) {
      for (const [key, cell] of s.cells) { if (cell.f === undefined) continue; const f = F.renameSheet(cell.f, old, nn); if (f !== cell.f) s.cells.set(key, Object.assign({}, cell, { f })); }
      s.charts.forEach(ch => ch.series.forEach(se => ['name', 'cat', 'val', 'x', 'y'].forEach(p => { if (se[p] && se[p].ref) se[p].ref = F.renameSheet(se[p].ref, old, nn); })));
    }
    for (const [key, d] of this.names) d.ref = F.renameSheet(d.ref, old, nn);
  }
  addName(name, ref, scopeIdx) {
    const key = (scopeIdx == null ? '*' : scopeIdx) + ':' + name.toUpperCase();
    this.names.set(key, { name, ref, scope: scopeIdx == null ? null : scopeIdx });
  }

  /* ---- 병합 ---- */
  merge(sh, rc, mode) {
    sh.merges = sh.merges.filter(m => !(m.r1 <= rc.r2 && m.r2 >= rc.r1 && m.c1 <= rc.c2 && m.c2 >= rc.c1));
    if (rc.r1 === rc.r2 && rc.c1 === rc.c2) return;
    const ops = mode === 'across' ? Array.from({ length: rc.r2 - rc.r1 + 1 }, (_, i) => ({ r1: rc.r1 + i, r2: rc.r1 + i, c1: rc.c1, c2: rc.c2 })) : [rc];
    for (const m of ops) {
      if (m.c1 === m.c2 && m.r1 === m.r2) continue;
      const tl = sh.get(m.r1, m.c1);
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) { if (r === m.r1 && c === m.c1) continue; const ce = sh.get(r, c); sh.set(r, c, ce && ce.s ? { v: null, s: ce.s } : null); }
      sh.merges.push({ r1: m.r1, c1: m.c1, r2: m.r2, c2: m.c2 });
    }
    sh.dirty();
  }
  unmerge(sh, rc) { sh.merges = sh.merges.filter(m => !(m.r1 <= rc.r2 && m.r2 >= rc.r1 && m.c1 <= rc.c2 && m.c2 >= rc.c1)); sh.dirty(); }

  /* ---- 정렬 ---- */
  sortRange(sh, rc, keys, hasHeader) {
    const r1 = rc.r1 + (hasHeader ? 1 : 0);
    if (r1 >= rc.r2) return;
    const rows = [];
    for (let r = r1; r <= rc.r2; r++) rows.push({ r, vals: keys.map(k => F.getV(sh, r, k.c)) });
    const rank = v => v === null ? 4 : v instanceof F.XlErr ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
    rows.sort((a, b) => {
      for (let i = 0; i < keys.length; i++) {
        const x = a.vals[i], y = b.vals[i], k = keys[i];
        if (x === null && y === null) continue;
        if (x === null) return 1; if (y === null) return -1;
        let c;
        const rx = rank(x), ry = rank(y);
        if (rx !== ry) c = rx - ry; else if (rx === 3) c = 0; else if (k.by === 'color') c = 0; else c = F.cmp(x, y);
        if (c) return k.desc ? -c : c;
      }
      return a.r - b.r;
    });
    const hidden = sh.merges.some(m => m.r1 >= r1 && m.r2 <= rc.r2);
    if (hidden) throw new Error('병합된 셀이 있어 정렬할 수 없습니다.');
    const snap = []; for (const x of rows) { const row = []; for (let c = rc.c1; c <= rc.c2; c++) row.push(sh.get(x.r, c)); snap.push({ from: x.r, row }); }
    snap.forEach((x, i) => {
      const nr = r1 + i;
      for (let c = rc.c1; c <= rc.c2; c++) {
        let cell = x.row[c - rc.c1];
        if (cell && cell.f !== undefined && x.from !== nr) cell = Object.assign({}, cell, { f: F.translate(cell.f, nr - x.from, 0) });
        sh.cells.delete(K(nr, c)); if (cell) sh.cells.set(K(nr, c), cell);
      }
    });
    sh.dirty();
  }
}

/* 수식이 배열을 반환할 가능성이 있는지 정적 분석 */
const ARRAY_FN = new Set(['FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'TRANSPOSE', 'TEXTSPLIT', 'VSTACK', 'HSTACK', 'TOCOL', 'TOROW', 'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS', 'EXPAND', 'MMULT', 'MINVERSE', 'MUNIT', 'FREQUENCY', 'TREND', 'XLOOKUP', 'INDEX', 'OFFSET', 'ROW', 'COLUMN', 'LET', 'IF', 'IFERROR', 'CHOOSE', 'INDIRECT']);
const REDUCERS = new Set(['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MAXIFS', 'MINIFS', 'SUMPRODUCT', 'MEDIAN', 'STDEV', 'STDEV.S', 'STDEV.P', 'VAR', 'VAR.S', 'VAR.P', 'LARGE', 'SMALL', 'RANK', 'MATCH', 'VLOOKUP', 'HLOOKUP', 'LOOKUP', 'TEXTJOIN', 'CONCAT', 'AND', 'OR', 'ROWS', 'COLUMNS', 'PRODUCT', 'SUMSQ', 'SUBTOTAL', 'COUNTBLANK', 'XMATCH', 'MODE', 'PERCENTILE', 'QUARTILE', 'CORREL', 'SLOPE', 'INTERCEPT', 'NPV', 'IRR', 'AGGREGATE', 'MDETERM', 'ISREF', 'ISFORMULA']);
function mayArray(f) {
  let ast; try { ast = F.parse(f); } catch (e) { return false; }
  const walk = n => {
    switch (n.t) {
      case 'ref': return n.r2 > n.r1 || n.c2 > n.c1;
      case 'arr': return n.d.length > 1 || (n.d[0] && n.d[0].length > 1);
      case 'bin': return walk(n.l) || walk(n.r);
      case 'un': case 'pct': case 'paren': return walk(n.e);
      case 'spill': return true;
      case 'struct': return true;
      case 'rangeop': return true;
      case 'name': return false;
      case 'func':
        if (REDUCERS.has(n.name)) return false;
        if (ARRAY_FN.has(n.name) && !['IF', 'IFERROR', 'CHOOSE', 'LET', 'INDEX', 'OFFSET', 'INDIRECT', 'ROW', 'COLUMN', 'XLOOKUP'].includes(n.name)) return true;
        return n.args.some(walk);
    }
    return false;
  };
  return walk(ast);
}

/* 간단한 날짜 반복 계열 및 자동 채우기 */
const SERIES_LISTS = [
  ['일', '월', '화', '수', '목', '금', '토'], ['일요일', '월요일', '화요일', '수요일', '목요일', '금요일', '토요일'],
  ['1월', '2월', '3월', '4월', '5월', '6월', '7월', '8월', '9월', '10월', '11월', '12월'],
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  ['갑', '을', '병', '정', '무', '기', '경', '신', '임', '계'], ['제1분기', '제2분기', '제3분기', '제4분기'], ['1분기', '2분기', '3분기', '4분기']
];
Workbook.prototype.autoFill = function (sh, src, dst, dir, copyOnly) {
  // dir: 'down'|'up'|'right'|'left'. src/dst: 확장된 범위(dst 는 src를 제외한 새 영역)
  const vertical = dir === 'down' || dir === 'up';
  const forward = dir === 'down' || dir === 'right';
  const lines = vertical ? src.c2 - src.c1 + 1 : src.r2 - src.r1 + 1;
  const len = vertical ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
  const outLen = vertical ? dst.r2 - dst.r1 + 1 : dst.c2 - dst.c1 + 1;
  for (let ln = 0; ln < lines; ln++) {
    const at = i => vertical ? sh.get(src.r1 + i, src.c1 + ln) : sh.get(src.r1 + ln, src.c1 + i);
    const items = []; for (let i = 0; i < len; i++) items.push(at(i) || null);
    // 계열 추정
    const vals = items.map(x => x && x.f === undefined ? x.v : undefined);
    let gen = null;
    if (!copyOnly) {
      const nums = vals.every(v => typeof v === 'number');
      if (nums && len >= 2) { const step = vals[1] - vals[0]; const lin = vals.every((v, i) => i === 0 || Math.abs((v - vals[i - 1]) - step) < 1e-9 * Math.max(1, Math.abs(step))); if (lin) gen = (k) => vals[0] + step * (forward ? len + k : -(k + 1)); else { const ys = vals; const n = ys.length, xs = ys.map((_, i) => i); const mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n; const b = xs.reduce((s, x, i) => s + (x - mx) * (ys[i] - my), 0) / xs.reduce((s, x) => s + (x - mx) ** 2, 0); gen = k => my + b * ((forward ? len + k : -(k + 1)) - mx); } }
      else if (nums && len === 1 && false) { gen = null; }
      else if (len >= 1 && vals.every(v => typeof v === 'string')) {
        // 요일/월 리스트
        for (const lst of SERIES_LISTS) { const idx = vals.map(v => lst.indexOf(v)); if (idx.every(i => i >= 0)) { const step = len >= 2 ? idx[1] - idx[0] : 1; const ok = idx.every((v, i) => i === 0 || (v - idx[i - 1] + lst.length) % lst.length === ((step % lst.length) + lst.length) % lst.length); if (ok) { gen = k => lst[(((idx[0] + step * (forward ? len + k : -(k + 1))) % lst.length) + lst.length) % lst.length]; break; } } }
        if (!gen) { const m = vals.map(v => v.match(/^(.*?)(\d+)(\D*)$/)); if (m.every(Boolean) && m.every(x => x[1] === m[0][1] && x[3] === m[0][3])) { const nn = m.map(x => parseInt(x[2])); const step = len >= 2 ? nn[1] - nn[0] : 1; if (nn.every((v, i) => i === 0 || v - nn[i - 1] === step)) { const w = m[0][2].length; gen = k => { const v = nn[0] + step * (forward ? len + k : -(k + 1)); return m[0][1] + (m[0][2][0] === '0' ? String(v).padStart(w, '0') : String(v)) + m[0][3]; }; } } }
      } else if (len === 1 && typeof vals[0] === 'number' && items[0] && isDateCell(this, items[0])) gen = null;
    }
    for (let k = 0; k < outLen; k++) {
      const pos = forward ? k : outLen - 1 - k;     // dst 안에서의 위치(겉으로 표시되는 순서)
      const kk = forward ? k : k;                      // 생성 순서 (원본에서 멀어질수록 증가)
      const dr = vertical ? (forward ? dst.r1 + k : dst.r2 - k) : src.r1 + ln;
      const dc = vertical ? src.c1 + ln : (forward ? dst.c1 + k : dst.c2 - k);
      const srcIdx = forward ? (len + k) % len : ((len - 1 - (k % len)) % len + len) % len;
      const srcItem = items[forward ? k % len : (len - 1 - (k % len))];
      const base = srcItem;
      const sr = vertical ? src.r1 + (forward ? k % len : (len - 1 - (k % len))) : src.r1 + ln;
      const sc = vertical ? src.c1 + ln : src.c1 + (forward ? k % len : (len - 1 - (k % len)));
      if (!base) { sh.set(dr, dc, null); sh.anchors.delete(K(dr, dc)); continue; }
      let cell;
      if (base.f !== undefined) { cell = Object.assign({}, base, { f: F.translate(base.f, dr - sr, dc - sc) }); delete cell.cv; }
      else if (gen) { const v = gen(k); cell = { v, s: base.s }; }
      else cell = Object.assign({}, base);
      sh.set(dr, dc, cell); sh.anchors.delete(K(dr, dc));
      if (cell.f !== undefined && mayArray(cell.f) && !cell.ii) sh.anchors.add(K(dr, dc));
    }
  }
  sh.dirty();
};
function isDateCell(wb, cell) { return fmt.isDateFmt(wb.style(cell.s || 0).nf); }

XL.K = K; XL.KR = KR; XL.KC = KC; XL.clone = clone;
XL.Sheet = Sheet; XL.Workbook = Workbook; XL.mayArray = mayArray;
XL.newWorkbook = function (nSheets) {
  const wb = new Workbook();
  for (let i = 1; i <= (nSheets || 1); i++) wb.addSheet('Sheet' + i);
  wb.active = 0;
  return wb;
};
})(window.XL = window.XL || {});
