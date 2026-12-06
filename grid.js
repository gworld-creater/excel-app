/* 캔버스 그리드: 가상 스크롤, 틀 고정, 확대/축소, 마우스 선택 */
(function (XL) {
'use strict';
const F = XL.F, COLMAX = F.COLMAX, ROWMAX = F.ROWMAX, K = XL.K;
const HW0 = 46, HH0 = 22, PAD = 3;
const COLOR_MAP = { Red: '#FF0000', Blue: '#0000FF', Green: '#00A000' };
const SEL_COL = '#217346';

class Grid {
  constructor(A, wrap, cv, scroller, spacer) {
    this.A = A; this.wrap = wrap; this.cv = cv; this.ctx = cv.getContext('2d'); this.sc = scroller; this.sp = spacer;
    this.scrollX = 0; this.scrollY = 0; this.nCols = 60; this.nRows = 1000; this.geoDirty = true; this.pending = false;
    this.colL = null; this.rowT = null; this.mode = null; this.mt = new Map();
    scroller.addEventListener('scroll', () => this.onScroll());
    new ResizeObserver(() => { this.resize(); }).observe(wrap);
    this.bindMouse();
    this.resize();
  }
  get sh() { return this.A.sh; }
  get z() { return this.sh ? this.sh.zoom / 100 : 1; }
  get HW() { return Math.round(HW0 * this.z); } get HH() { return Math.round(HH0 * this.z); }
  /* ---------- 지오메트리 ---------- */
  invalidate() { this.geoDirty = true; this.request(); }
  rebuild() {
    const sh = this.sh; if (!sh) return;
    const ex = sh.extent(); const A = this.A;
    this.nCols = Math.min(COLMAX, Math.max(this.nCols, ex.c + 30, A.ac + 20, 40));
    this.nRows = Math.min(ROWMAX, Math.max(this.nRows, ex.r + 100, A.ar + 50, 200));
    const cl = new Float64Array(this.nCols + 1), rt = new Float64Array(this.nRows + 1);
    for (let c = 0; c < this.nCols; c++) cl[c + 1] = cl[c] + sh.colWidth(c);
    for (let r = 0; r < this.nRows; r++) rt[r + 1] = rt[r] + sh.rowHeight(r);
    this.colL = cl; this.rowT = rt; this.geoDirty = false;
    this.fw = cl[Math.min(sh.freeze.c, this.nCols)]; this.fh = rt[Math.min(sh.freeze.r, this.nRows)];
    const z = this.z;
    this.sp.style.width = (this.HW + cl[this.nCols] * z) + 'px'; this.sp.style.height = (this.HH + rt[this.nRows] * z) + 'px';
  }
  colLeft(c) { if (this.geoDirty) this.rebuild(); if (c <= this.nCols) return this.colL[c]; return this.colL[this.nCols] + (c - this.nCols) * this.sh.defColW; }
  rowTop(r) { if (this.geoDirty) this.rebuild(); if (r <= this.nRows) return this.rowT[r]; return this.rowT[this.nRows] + (r - this.nRows) * this.sh.defRowH; }
  bs(arr, n, x) { let lo = 0, hi = n - 1; while (lo < hi) { const m = (lo + hi + 1) >> 1; if (arr[m] <= x) lo = m; else hi = m - 1; } return lo; }
  colAt(x) { if (this.geoDirty) this.rebuild(); if (x >= this.colL[this.nCols]) return Math.min(COLMAX - 1, this.nCols - 1 + Math.floor((x - this.colL[this.nCols]) / this.sh.defColW) + 1); return this.bs(this.colL, this.nCols, x); }
  rowAt(y) { if (this.geoDirty) this.rebuild(); if (y >= this.rowT[this.nRows]) return Math.min(ROWMAX - 1, this.nRows - 1 + Math.floor((y - this.rowT[this.nRows]) / this.sh.defRowH) + 1); return this.bs(this.rowT, this.nRows, y); }
  resize() { const r = this.wrap.getBoundingClientRect(); this.W = r.width; this.H = r.height; const d = window.devicePixelRatio || 1; this.dpr = d; this.cv.width = Math.max(1, Math.round(r.width * d)); this.cv.height = Math.max(1, Math.round(r.height * d)); this.request(); }
  onScroll() {
    const z = this.z; if (this.geoDirty) this.rebuild();
    this.scrollX = this.fw + this.sc.scrollLeft / z; this.scrollY = this.fh + this.sc.scrollTop / z;
    const maxL = this.sc.scrollWidth - this.sc.clientWidth, maxT = this.sc.scrollHeight - this.sc.clientHeight;
    let grow = false;
    if (this.sc.scrollTop > maxT - 60 && this.nRows < ROWMAX) { this.nRows = Math.min(ROWMAX, this.nRows + 100); grow = true; }
    if (this.sc.scrollLeft > maxL - 60 && this.nCols < COLMAX) { this.nCols = Math.min(COLMAX, this.nCols + 20); grow = true; }
    if (grow) this.rebuild();
    this.A.onViewChange && this.A.onViewChange();
    this.request();
  }
  setScroll(x, y) { // 시트 좌표(비고정 영역 기준)
    const z = this.z; if (this.geoDirty) this.rebuild();
    this.sc.scrollLeft = Math.max(0, (x - this.fw) * z); this.sc.scrollTop = Math.max(0, (y - this.fh) * z);
    this.scrollX = this.fw + this.sc.scrollLeft / z; this.scrollY = this.fh + this.sc.scrollTop / z;
    this.request();
  }
  viewSize() { return { w: (this.sc.clientWidth - this.HW) / this.z, h: (this.sc.clientHeight - this.HH) / this.z }; }
  ensureVisible(r, c) {
    const sh = this.sh; if (this.geoDirty) this.rebuild();
    let m = sh.mergeAt(r, c); if (m) { r = m.r1; c = m.c1; }
    const z = this.z, v = this.viewSize(); let sx = this.scrollX, sy = this.scrollY;
    if (c >= sh.freeze.c) {
      const x0 = this.colLeft(c), x1 = this.colLeft(c + 1);
      if (x0 < sx) sx = x0; else if (x1 > sx + v.w - this.fw) sx = x1 - (v.w - this.fw);
      if (x1 - x0 > v.w - this.fw) sx = x0;
    }
    if (r >= sh.freeze.r) {
      const y0 = this.rowTop(r), y1 = this.rowTop(r + 1);
      if (y0 < sy) sy = y0; else if (y1 > sy + v.h - this.fh) sy = y1 - (v.h - this.fh);
      if (y1 - y0 > v.h - this.fh) sy = y0;
    }
    if (sx !== this.scrollX || sy !== this.scrollY) { this.rebuild(); this.setScroll(Math.max(this.fw, sx), Math.max(this.fh, sy)); }
  }
  /* 화면 좌표 변환: 세그먼트 */
  segs() {
    const sh = this.sh, z = this.z, HW = this.HW, HH = this.HH; if (this.geoDirty) this.rebuild();
    const fc = Math.min(sh.freeze.c, this.nCols), fr = Math.min(sh.freeze.r, this.nRows);
    const c0 = Math.max(fc, this.colAt(this.scrollX)), r0 = Math.max(fr, this.rowAt(this.scrollY));
    let c1 = c0; const maxX = this.scrollX + (this.W - HW) / z; while (c1 < COLMAX - 1 && this.colLeft(c1 + 1) < maxX) c1++;
    let r1 = r0; const maxY = this.scrollY + (this.H - HH) / z; while (r1 < ROWMAX - 1 && this.rowTop(r1 + 1) < maxY) r1++;
    const xf = HW + this.fw * z, yf = HH + this.fh * z;
    const cs = [], rs = [];
    if (fc) cs.push({ a: 0, b: fc - 1, x: c => HW + this.colLeft(c) * z, clip: [HW, xf] });
    cs.push({ a: c0, b: c1, x: c => xf + (this.colLeft(c) - this.scrollX) * z, clip: [xf, this.W] });
    if (fr) rs.push({ a: 0, b: fr - 1, y: r => HH + this.rowTop(r) * z, clip: [HH, yf] });
    rs.push({ a: r0, b: r1, y: r => yf + (this.rowTop(r) - this.scrollY) * z, clip: [yf, this.H] });
    return { cs, rs };
  }
  cellRect(r, c) { // gridwrap 기준
    const sh = this.sh, z = this.z; if (this.geoDirty) this.rebuild();
    const m = sh.mergeAt(r, c); let r2 = r, c2 = c; if (m) { r = m.r1; c = m.c1; r2 = m.r2; c2 = m.c2; }
    const xf = this.HW + this.fw * z, yf = this.HH + this.fh * z;
    const x = c < sh.freeze.c ? this.HW + this.colLeft(c) * z : xf + (this.colLeft(c) - this.scrollX) * z;
    const y = r < sh.freeze.r ? this.HH + this.rowTop(r) * z : yf + (this.rowTop(r) - this.scrollY) * z;
    return { x, y, w: (this.colLeft(c2 + 1) - this.colLeft(c)) * z, h: (this.rowTop(r2 + 1) - this.rowTop(r)) * z };
  }
  hit(cx, cy) {
    const rc = this.wrap.getBoundingClientRect(); const x = cx - rc.left, y = cy - rc.top; const sh = this.sh, z = this.z, HW = this.HW, HH = this.HH;
    if (this.geoDirty) this.rebuild();
    if (x > this.sc.clientWidth || y > this.sc.clientHeight) return { area: 'bar' };
    const xf = HW + this.fw * z, yf = HH + this.fh * z;
    const sx = x < HW ? -1 : x < xf ? (x - HW) / z : (x - xf) / z + this.scrollX;
    const sy = y < HH ? -1 : y < yf ? (y - HH) / z : (y - yf) / z + this.scrollY;
    const c = sx < 0 ? -1 : this.colAt(sx), r = sy < 0 ? -1 : this.rowAt(sy);
    const o = { x, y, r, c, sx, sy };
    if (x < HW && y < HH) { o.area = 'corner'; return o; }
    if (y < HH) { o.area = 'colhdr'; const L = this.colLeft(c), R = this.colLeft(c + 1); const tol = 4 / z; if (sx - L < tol && c > 0) { o.edge = c - 1; } else if (R - sx < tol) { o.edge = c; } return o; }
    if (x < HW) { o.area = 'rowhdr'; const T = this.rowTop(r), B = this.rowTop(r + 1); const tol = 3 / z; if (sy - T < tol && r > 0) { o.edge = r - 1; } else if (B - sy < tol) { o.edge = r; } return o; }
    o.area = 'cell'; return o;
  }
  /* ---------- 렌더 ---------- */
  request() { if (this.pending) return; this.pending = true; requestAnimationFrame(() => { this.pending = false; this.draw(); }); }
  font(st, z, ov) {
    const f = st.font; const b = ov && ov.b !== undefined ? ov.b : f.b, i = ov && ov.i !== undefined ? ov.i : f.i;
    return (i ? 'italic ' : '') + (b ? 'bold ' : '') + Math.max(4, f.sz * 4 / 3 * z).toFixed(2) + 'px "' + f.n + '", "맑은 고딕", "Malgun Gothic", sans-serif';
  }
  wrapLines(ctx, text, maxW) {
    const out = [];
    for (const para of String(text).split(/\r?\n/)) {
      let line = '';
      for (const ch of para) { const t = line + ch; if (line && ctx.measureText(t).width > maxW) { const sp = line.lastIndexOf(' '); if (sp > 0 && ch !== ' ') { out.push(line.slice(0, sp)); line = line.slice(sp + 1) + ch; } else { out.push(line); line = ch; } } else line = t; }
      out.push(line);
    }
    return out;
  }
  draw() {
    const sh = this.sh; if (!sh) return; const A = this.A, ctx = this.ctx, z = this.z, wb = A.wb;
    if (this.geoDirty) this.rebuild();
    const d = this.dpr; ctx.setTransform(d, 0, 0, d, 0, 0); ctx.clearRect(0, 0, this.W, this.H);
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, this.W, this.H);
    const { cs, rs } = this.segs(); this.lastSegs = { cs, rs };
    const HW = this.HW, HH = this.HH;
    const merges = sh.merges; this.mt = new Map();
    for (const rseg of rs) for (const cseg of cs) this.drawRegion(ctx, sh, wb, z, rseg, cseg);
    // 개체(선택 영역 등)
    for (const rseg of rs) for (const cseg of cs) this.drawOverlay(ctx, sh, z, rseg, cseg);
    // 틀 고정선
    ctx.strokeStyle = '#777'; ctx.lineWidth = 1;
    if (sh.freeze.c) { const x = Math.round(HW + this.fw * z) + .5; ctx.beginPath(); ctx.moveTo(x, HH); ctx.lineTo(x, this.H); ctx.stroke(); }
    if (sh.freeze.r) { const y = Math.round(HH + this.fh * z) + .5; ctx.beginPath(); ctx.moveTo(HW, y); ctx.lineTo(this.W, y); ctx.stroke(); }
    if (sh.showHeadings !== false) this.drawHeaders(ctx, sh, z, rs, cs);
    this.A.onDrawn && this.A.onDrawn();
  }
  drawHeaders(ctx, sh, z, rs, cs) {
    const A = this.A, HW = this.HW, HH = this.HH;
    ctx.save(); ctx.font = Math.round(11 * z * 4 / 3 * 0.9) + 'px "맑은 고딕", sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    const selCols = new Set(), selRows = new Set(); let fullCols = [], fullRows = [];
    for (const g of A.ranges) { fullCols.push([g.c1, g.c2, g.r1 === 0 && g.r2 >= ROWMAX - 1]); fullRows.push([g.r1, g.r2, g.c1 === 0 && g.c2 >= COLMAX - 1]); }
    const inSel = (list, i) => { let s = 0; for (const [a, b, full] of list) if (i >= a && i <= b) s = Math.max(s, full ? 2 : 1); return s; };
    ctx.fillStyle = '#f3f3f3'; ctx.fillRect(0, 0, this.W, HH); ctx.fillRect(0, 0, HW, this.H);
    for (const cseg of cs) {
      ctx.save(); ctx.beginPath(); ctx.rect(cseg.clip[0], 0, cseg.clip[1] - cseg.clip[0], HH); ctx.clip();
      for (let c = cseg.a; c <= cseg.b; c++) {
        const w = sh.colWidth(c) * z; const x = cseg.x(c); const s = inSel(fullCols, c);
        if (w <= 0) { ctx.fillStyle = '#999'; ctx.fillRect(x - 1, 0, 2, HH); continue; }
        if (s) { ctx.fillStyle = s === 2 ? SEL_COL : '#d3e8da'; ctx.fillRect(x, 0, w, HH); }
        ctx.fillStyle = s === 2 ? '#fff' : s ? '#0e5a2f' : '#444'; ctx.fillText(F.colName(c), x + w / 2, HH / 2 + 1);
        ctx.fillStyle = '#c8c8c8'; ctx.fillRect(x + w - 1, 0, 1, HH);
        if (s === 1) { ctx.fillStyle = SEL_COL; ctx.fillRect(x, HH - 2, w, 2); }
      }
      ctx.restore();
    }
    for (const rseg of rs) {
      ctx.save(); ctx.beginPath(); ctx.rect(0, rseg.clip[0], HW, rseg.clip[1] - rseg.clip[0]); ctx.clip();
      for (let r = rseg.a; r <= rseg.b; r++) {
        const h = sh.rowHeight(r) * z; const y = rseg.y(r); const s = inSel(fullRows, r);
        if (h <= 0) { ctx.fillStyle = '#999'; ctx.fillRect(0, y - 1, HW, 2); continue; }
        if (s) { ctx.fillStyle = s === 2 ? SEL_COL : '#d3e8da'; ctx.fillRect(0, y, HW, h); }
        ctx.fillStyle = s === 2 ? '#fff' : s ? '#0e5a2f' : '#444'; ctx.fillText(String(r + 1), HW / 2, y + h / 2 + 1);
        ctx.fillStyle = '#c8c8c8'; ctx.fillRect(0, y + h - 1, HW, 1);
        if (s === 1) { ctx.fillStyle = SEL_COL; ctx.fillRect(HW - 2, y, 2, h); }
      }
      ctx.restore();
    }
    ctx.fillStyle = '#f3f3f3'; ctx.fillRect(0, 0, HW, HH); ctx.fillStyle = '#c8c8c8'; ctx.fillRect(HW - 1, 0, 1, this.H); ctx.fillRect(0, HH - 1, this.W, 1);
    ctx.fillStyle = '#bbb'; ctx.beginPath(); ctx.moveTo(HW - 4, HH - 4); ctx.lineTo(HW - 4, HH - 14 * z); ctx.lineTo(HW - 14 * z, HH - 4); ctx.closePath(); ctx.fill();
    ctx.restore();
  }
  drawRegion(ctx, sh, wb, z, rseg, cseg) {
    const A = this.A; const x0 = cseg.clip[0], x1 = cseg.clip[1], y0 = rseg.clip[0], y1 = rseg.clip[1];
    ctx.save(); ctx.beginPath(); ctx.rect(x0, y0, x1 - x0, y1 - y0); ctx.clip();
    const rowsY = [], colsX = [];
    for (let r = rseg.a; r <= rseg.b; r++) { const h = sh.rowHeight(r) * z; if (h > 0) rowsY.push({ r, y: rseg.y(r), h }); }
    for (let c = cseg.a; c <= cseg.b; c++) { const w = sh.colWidth(c) * z; if (w > 0) colsX.push({ c, x: cseg.x(c), w }); }
    if (!rowsY.length || !colsX.length) { ctx.restore(); return; }
    const gx0 = colsX[0].x, gx1 = colsX[colsX.length - 1].x + colsX[colsX.length - 1].w, gy0 = rowsY[0].y, gy1 = rowsY[rowsY.length - 1].y + rowsY[rowsY.length - 1].h;
    // 눈금선
    if (sh.showGrid !== false && !A.showFormulas_hideGrid) {
      ctx.strokeStyle = '#e1e1e1'; ctx.lineWidth = 1; ctx.beginPath();
      for (const cx of colsX) { const x = Math.round(cx.x + cx.w) - .5; ctx.moveTo(x, gy0); ctx.lineTo(x, gy1); }
      for (const ry of rowsY) { const y = Math.round(ry.y + ry.h) - .5; ctx.moveTo(gx0, y); ctx.lineTo(gx1, y); }
      ctx.stroke();
    }
    const done = new Set(); const cells = []; const showF = A.showFormulas;
    const cellInfo = (r, c) => {
      const cell = sh.cells.get(r * COLMAX + c);
      const sp = !cell && sh.spill.size ? sh.spill.get(r * COLMAX + c) : undefined;
      return { cell, sp };
    };
    // 1패스: 배경, 2패스: 테두리+텍스트
    const items = [];
    for (const ry of rowsY) for (const cx of colsX) {
      const r = ry.r, c = cx.c; let rr = r, cc = c, X = cx.x, Y = ry.y, W = cx.w, Hh = ry.h;
      const m = sh.merges.length ? sh.mergeAt(r, c) : null;
      if (m) {
        if (done.has(m)) continue; done.add(m); rr = m.r1; cc = m.c1;
        const gx = this.cellRectIn(cseg, rseg, m, z); X = gx.x; Y = gx.y; W = gx.w; Hh = gx.h;
      }
      const cell = sh.cells.get(rr * COLMAX + cc);
      const hasSpill = !cell && sh.spill.size && sh.spill.has(rr * COLMAX + cc);
      const cf = sh.cf.length ? XL.cfStyle(sh, rr, cc) : null;
      if (!cell && !hasSpill && !cf && !m) continue;
      const dsp = wb.display(sh, rr, cc); let st = dsp.st;
      items.push({ r: rr, c: cc, X, Y, W, Hh, cell, dsp, st, cf, m });
    }
    for (const it of items) {
      let fill = it.st.fill; if (it.cf && it.cf.fill) fill = it.cf.fill;
      if (fill) { ctx.fillStyle = fill; ctx.fillRect(it.X, it.Y, it.W, it.Hh); }
      if (it.cf && it.cf.bar) { const b = it.cf.bar; ctx.fillStyle = b.color || '#638EC6'; ctx.fillRect(it.X + 2, it.Y + 2, Math.max(2, (it.W - 4) * b.pct), it.Hh - 4); }
    }
    for (const it of items) this.drawCellContent(ctx, sh, wb, z, it, cseg, rseg, showF);
    ctx.restore();
  }
  cellRectIn(cseg, rseg, m, z) {
    const x = cseg.x(m.c1), y = rseg.y(m.r1);
    return { x, y, w: (this.colLeft(m.c2 + 1) - this.colLeft(m.c1)) * z, h: (this.rowTop(m.r2 + 1) - this.rowTop(m.r1)) * z };
  }
  drawCellContent(ctx, sh, wb, z, it, cseg, rseg, showF) {
    const { X, Y, W, Hh, st, dsp, cf } = it; const A = this.A;
    // 테두리
    const bd = st.bd;
    if (bd.l || bd.r || bd.t || bd.b) {
      const side = (b, x1, y1, x2, y2) => {
        if (!b) return; ctx.strokeStyle = b.c || '#000'; const th = /thick/.test(b.s) ? 3 : /medium/.test(b.s) ? 2 : 1; ctx.lineWidth = th;
        ctx.setLineDash(/dash|Dash/.test(b.s) ? [4, 3] : /dot|hair/.test(b.s) ? [1.5, 1.5] : []);
        const o = th % 2 ? .5 : 0; ctx.beginPath();
        if (b.s === 'double') { ctx.lineWidth = 1; ctx.moveTo(x1 - (y1 === y2 ? 0 : 1) + o, y1 + (y1 === y2 ? -1 : 0) + o); ctx.lineTo(x2 - (y1 === y2 ? 0 : 1) + o, y2 + (y1 === y2 ? -1 : 0) + o); ctx.moveTo(x1 + (y1 === y2 ? 0 : 1) + o, y1 + (y1 === y2 ? 1 : 0) + o); ctx.lineTo(x2 + (y1 === y2 ? 0 : 1) + o, y2 + (y1 === y2 ? 1 : 0) + o); }
        else { ctx.moveTo(Math.round(x1) + o, Math.round(y1) + o); ctx.lineTo(Math.round(x2) + o, Math.round(y2) + o); }
        ctx.stroke(); ctx.setLineDash([]);
      };
      side(bd.l, X, Y, X, Y + Hh); side(bd.r, X + W - 1, Y, X + W - 1, Y + Hh); side(bd.t, X, Y, X + W, Y); side(bd.b, X, Y + Hh - 1, X + W, Y + Hh - 1);
    }
    let text = dsp.text; const cell = it.cell;
    if (showF && cell && cell.f !== undefined) text = '=' + cell.f;
    // 필터 버튼 / 메모 표시기는 아래
    this.drawExtras(ctx, sh, it, z);
    if (text === '' || text == null) return;
    const al = st.al; let h = al.h;
    const kind = showF && cell && cell.f !== undefined ? 'str' : dsp.kind;
    if (!h || h === 'general') h = kind === 'num' ? 'right' : (kind === 'bool' || kind === 'err') ? 'center' : 'left';
    if (h === 'fill') h = 'left';
    ctx.font = this.font(st, z, cf);
    let color = (cf && cf.color) || (dsp.color ? (COLOR_MAP[dsp.color] || dsp.color) : (st.font.c || '#000'));
    if (kind === 'err' && false) color = '#c00';
    ctx.fillStyle = color; ctx.textBaseline = 'alphabetic';
    const pad = PAD * z + (al.ind && h === 'left' ? al.ind * 9 * z : 0), padR = PAD * z + (al.ind && h === 'right' ? al.ind * 9 * z : 0);
    const availW = W - pad - padR; const fs = st.font.sz * 4 / 3 * z;
    const underline = (cf && cf.u !== undefined ? cf.u : st.font.u), strike = (cf && cf.st !== undefined ? cf.st : st.font.st);
    let lines, tw;
    const wrap = al.w && kind !== 'num';
    if (wrap) { lines = this.wrapLines(ctx, text, availW); }
    else { lines = [text.replace(/[\r\n]+/g, ' ')]; }
    tw = Math.max(...lines.map(l => ctx.measureText(l).width));
    if (kind === 'num' && tw > availW + 0.5 && !showF) {
      // 일반 서식이면 소수 자릿수를 줄여 표시
      let t2 = text;
      if (st.nf === 'General' && typeof dsp.v === 'number') { for (let p = 10; p >= 0; p--) { const s = XL.fmt.general(+dsp.v.toPrecision(Math.max(1, p))); t2 = s; if (ctx.measureText(s).width <= availW) break; } lines = [t2]; tw = ctx.measureText(t2).width; }
      if (tw > availW + 0.5) { const ch = ctx.measureText('#').width || 6; lines = ['#'.repeat(Math.max(1, Math.floor(availW / ch)))]; tw = ctx.measureText(lines[0]).width; }
    }
    const lh = fs * 1.25; const th = lines.length * lh;
    let v = al.v || 'bottom'; if (v === 'justify' || v === 'distributed') v = 'top';
    let ty = v === 'top' ? Y + 1 * z + fs : v === 'center' ? Y + (Hh - th) / 2 + fs : Y + Hh - th - 2 * z + fs;
    // 가로 영역 및 넘침
    let cx0 = X, cx1 = X + W;
    if (!wrap && tw > availW && kind === 'str') {
      const mm = it.m; const rr = it.r;
      const empty = c => { const k = rr * COLMAX + c; const ce = sh.cells.get(k); return !(ce && (ce.v !== null && ce.v !== undefined || ce.f !== undefined)) && !(sh.spill.size && sh.spill.has(k)) && !sh.merges.some(q => rr >= q.r1 && rr <= q.r2 && c >= q.c1 && c <= q.c2); };
      const lim = this.W; let need = tw + pad + padR - W;
      if (h === 'left' || h === 'center') { let c = (mm ? mm.c2 : it.c) + 1, acc = 0; while (acc < (h === 'center' ? need / 2 : need) && c < COLMAX && cx1 < lim + 200 && empty(c)) { const w = sh.colWidth(c) * z; cx1 += w; acc += w; c++; } }
      if (h === 'right' || h === 'center') { let c = it.c - 1, acc = 0; while (acc < (h === 'center' ? need / 2 : need) && c >= 0 && cx0 > -200 && empty(c)) { const w = sh.colWidth(c) * z; cx0 -= w; acc += w; c--; } }
    }
    ctx.save(); ctx.beginPath(); ctx.rect(Math.max(cx0, cseg.clip[0]), Math.max(Y, rseg.clip[0]), Math.min(cx1, cseg.clip[1]) - Math.max(cx0, cseg.clip[0]), Math.min(Y + Hh, rseg.clip[1]) - Math.max(Y, rseg.clip[0])); ctx.clip();
    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i]; const w = ctx.measureText(ln).width; let x;
      if (h === 'left') x = X + pad; else if (h === 'right') x = X + W - padR - w; else if (h === 'center') x = X + (W - w) / 2 + (pad - padR) / 2; else x = X + pad;
      if (h === 'justify') x = X + pad;
      const y = ty + i * lh;
      ctx.fillText(ln, x, y);
      if (underline) { const uy = y + fs * 0.12 + (underline === 2 ? 1 : 0); ctx.fillRect(x, uy, w, Math.max(1, z)); if (underline === 2) ctx.fillRect(x, uy + 2 * z, w, Math.max(1, z)); }
      if (strike) ctx.fillRect(x, y - fs * 0.3, w, Math.max(1, z));
    }
    ctx.restore();
  }
  drawExtras(ctx, sh, it, z) {
    const { X, Y, W, Hh } = it; const k = it.r * COLMAX + it.c;
    if (sh.notes.size && sh.notes.has(k)) { ctx.fillStyle = '#d00'; ctx.beginPath(); ctx.moveTo(X + W - 6 * z, Y); ctx.lineTo(X + W, Y); ctx.lineTo(X + W, Y + 6 * z); ctx.fill(); }
    const f = sh.filter; if (f && it.r === f.ref.r1 && it.c >= f.ref.c1 && it.c <= f.ref.c2) {
      const s = Math.min(16 * z, Hh - 2); const bx = X + W - s - 1, by = Y + Hh - s - 1;
      ctx.fillStyle = '#f4f4f4'; ctx.fillRect(bx, by, s, s); ctx.strokeStyle = '#999'; ctx.lineWidth = 1; ctx.strokeRect(bx + .5, by + .5, s - 1, s - 1);
      const active = f.cols && f.cols[it.c - f.ref.c1];
      ctx.fillStyle = active ? '#217346' : '#444'; ctx.beginPath(); ctx.moveTo(bx + s * .28, by + s * .4); ctx.lineTo(bx + s * .72, by + s * .4); ctx.lineTo(bx + s * .5, by + s * .66); ctx.fill();
    }
  }
  /* 선택/오버레이 */
  rectFor(rc, rseg, cseg, z) {
    const x = cseg.x(rc.c1), y = rseg.y(rc.r1);
    return { x, y, w: (this.colLeft(Math.min(rc.c2 + 1, COLMAX)) - this.colLeft(rc.c1)) * z, h: (this.rowTop(Math.min(rc.r2 + 1, ROWMAX)) - this.rowTop(rc.r1)) * z };
  }
  expand(rc) { const sh = this.sh; let g = { r1: rc.r1, c1: rc.c1, r2: rc.r2, c2: rc.c2 }, ch = true; while (ch) { ch = false; for (const m of sh.merges) if (m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1) { if (m.r1 < g.r1) { g.r1 = m.r1; ch = true; } if (m.r2 > g.r2) { g.r2 = m.r2; ch = true; } if (m.c1 < g.c1) { g.c1 = m.c1; ch = true; } if (m.c2 > g.c2) { g.c2 = m.c2; ch = true; } } } return g; }
  drawOverlay(ctx, sh, z, rseg, cseg) {
    const A = this.A; const x0 = cseg.clip[0], x1 = cseg.clip[1], y0 = rseg.clip[0], y1 = rseg.clip[1];
    ctx.save(); ctx.beginPath(); ctx.rect(x0, y0, x1 - x0, y1 - y0); ctx.clip();
    // 수식 참조 강조
    if (A.refHl && A.refHl.length) { A.refHl.forEach((h, i) => { const rc = this.expand(h.rc); const q = this.rectFor(rc, rseg, cseg, z); ctx.strokeStyle = h.color; ctx.lineWidth = 2; ctx.strokeRect(q.x + 1, q.y + 1, q.w - 2, q.h - 2); ctx.fillStyle = h.color + '22'; ctx.fillRect(q.x, q.y, q.w, q.h); }); }
    // 복사 점선
    if (A.copyRange && A.copyRange.sheet === sh) { const q = this.rectFor(this.expand(A.copyRange.rc), rseg, cseg, z); ctx.strokeStyle = '#217346'; ctx.lineWidth = 2; ctx.setLineDash([5, 4]); ctx.lineDashOffset = -(A.antsOff || 0); ctx.strokeRect(q.x + 1, q.y + 1, q.w - 2, q.h - 2); ctx.setLineDash([]); }
    // 선택
    const act = A.active(); const am = sh.mergeAt(A.ar, A.ac);
    for (let i = 0; i < A.ranges.length; i++) {
      const rc = this.expand(A.ranges[i]); const q = this.rectFor(rc, rseg, cseg, z);
      const single = rc.r1 === rc.r2 && rc.c1 === rc.c2;
      if (!single && !(am && am.r1 === rc.r1 && am.c1 === rc.c1 && am.r2 === rc.r2 && am.c2 === rc.c2)) {
        ctx.fillStyle = 'rgba(33,115,70,0.13)'; ctx.fillRect(q.x, q.y, q.w, q.h);
      }
      ctx.strokeStyle = SEL_COL; ctx.lineWidth = 2; ctx.strokeRect(q.x + 1, q.y + 1, q.w - 2, q.h - 2);
      if (i === A.ranges.length - 1 && !A.editing) { // 채우기 핸들
        const hx = q.x + q.w - 4, hy = q.y + q.h - 4; ctx.fillStyle = SEL_COL; ctx.fillRect(hx - 1, hy - 1, 6, 6); ctx.strokeStyle = '#fff'; ctx.lineWidth = 1; ctx.strokeRect(hx - .5, hy - .5, 7, 7);
        this._handle = { rseg, cseg, x: hx, y: hy };
      }
    }
    // 활성 셀 흰색 덮기
    if (!A.editing && A.ranges.some(r => r.r1 !== r.r2 || r.c1 !== r.c2)) {
      const q = this.rectFor({ r1: am ? am.r1 : A.ar, c1: am ? am.c1 : A.ac, r2: am ? am.r2 : A.ar, c2: am ? am.c2 : A.ac }, rseg, cseg, z);
      // 활성 셀 내용은 선택 틴트를 받지 않도록 테두리만 강조
      ctx.strokeStyle = '#fff'; ctx.lineWidth = 1; ctx.strokeRect(q.x + 2.5, q.y + 2.5, q.w - 5, q.h - 5);
    }
    if (A.fillPreview) { const q = this.rectFor(A.fillPreview, rseg, cseg, z); ctx.strokeStyle = '#555'; ctx.lineWidth = 1; ctx.setLineDash([3, 3]); ctx.strokeRect(q.x + .5, q.y + .5, q.w - 1, q.h - 1); ctx.setLineDash([]); }
    ctx.restore();
  }
  /* ---------- 마우스 ---------- */
  bindMouse() {
    const sc = this.sc, A = this.A; let dragging = null, timer = null, last = null;
    const stopAuto = () => { if (timer) { clearInterval(timer); timer = null; } };
    const hoverCursor = (h) => {
      let cur = 'cell';
      if (h.area === 'colhdr') cur = h.edge !== undefined ? 'col-resize' : 'default'; else if (h.area === 'rowhdr') cur = h.edge !== undefined ? 'row-resize' : 'default'; else if (h.area === 'corner' || h.area === 'bar') cur = 'default';
      else if (this.onHandle(h)) cur = 'crosshair';
      sc.style.cursor = cur;
    };
    sc.addEventListener('mousemove', e => {
      if (dragging) return; const h = this.hit(e.clientX, e.clientY); hoverCursor(h);
      A.onHover && A.onHover(h, e);
    });
    sc.addEventListener('mouseleave', () => A.onHover && A.onHover(null));
    sc.addEventListener('mousedown', e => {
      if (e.button === 2 && false) return;
      const h = this.hit(e.clientX, e.clientY); if (h.area === 'bar') return;
      A.closeMenus && A.closeMenus();
      if (e.button === 2) { A.onContext(h, e); e.preventDefault(); return; }
      if (e.button !== 0) return;
      if (A.objDeselect) A.objDeselect();
      // 편집 중이면 포인트 모드 확인
      if (A.editing && h.area === 'cell') { if (A.pointClick(h.r, h.c, e)) { dragging = { type: 'point', r0: h.r, c0: h.c }; this.startAuto(dragging, e); e.preventDefault(); return; } A.commitEdit(); }
      else if (A.editing) A.commitEdit();
      // 필터 버튼
      if (h.area === 'cell' && sh_filterBtn(this, h, e)) { return; }
      if (h.area === 'corner') { A.select({ r1: 0, c1: 0, r2: ROWMAX - 1, c2: COLMAX - 1 }, e.ctrlKey || e.metaKey); A.ar = 0; A.ac = 0; A.afterSelect(); return; }
      if (h.area === 'colhdr') {
        if (h.edge !== undefined) { dragging = { type: 'colresize', c: h.edge, x0: e.clientX, w0: this.sh.colWidth(h.edge) }; A.beginUndoGroup && A.beginUndoGroup(); this.startAuto(dragging, e); return; }
        const c = h.c; const a = e.shiftKey ? A.ac : c; A.select({ r1: 0, c1: Math.min(a, c), r2: ROWMAX - 1, c2: Math.max(a, c) }, e.ctrlKey || e.metaKey); if (!e.shiftKey) { A.ar = 0; A.ac = c; } A.afterSelect(); dragging = { type: 'colsel', c0: a }; return;
      }
      if (h.area === 'rowhdr') {
        if (h.edge !== undefined) { dragging = { type: 'rowresize', r: h.edge, y0: e.clientY, h0: this.sh.rowHeight(h.edge) }; return; }
        const r = h.r; const a = e.shiftKey ? A.ar : r; A.select({ r1: Math.min(a, r), c1: 0, r2: Math.max(a, r), c2: COLMAX - 1 }, e.ctrlKey || e.metaKey); if (!e.shiftKey) { A.ar = r; A.ac = 0; } A.afterSelect(); dragging = { type: 'rowsel', r0: a }; return;
      }
      // 셀 영역
      if (this.onHandle(h)) { dragging = { type: 'fill', src: { ...A.ranges[A.ranges.length - 1] } }; return; }
      const add = e.ctrlKey || e.metaKey;
      if (e.shiftKey) { const a = this.expand({ r1: A.ar, c1: A.ac, r2: A.ar, c2: A.ac }); A.select({ r1: Math.min(A.ar, h.r), c1: Math.min(A.ac, h.c), r2: Math.max(A.ar, h.r), c2: Math.max(A.ac, h.c) }, false, true); dragging = { type: 'cell', anchor: true }; A.afterSelect(); return; }
      A.ar = h.r; A.ac = h.c; const m = this.sh.mergeAt(h.r, h.c); A.select(m ? { ...m } : { r1: h.r, c1: h.c, r2: h.r, c2: h.c }, add); A.afterSelect();
      dragging = { type: 'cell' }; this.startAuto(dragging, e);
    });
    const sh_filterBtn = (g, h, e) => {
      const sh = g.sh; const f = sh.filter; if (!f || h.r !== f.ref.r1 || h.c < f.ref.c1 || h.c > f.ref.c2) return false;
      const q = g.cellRect(h.r, h.c); const s = Math.min(16 * g.z, q.h - 2); const bx = q.x + q.w - s - 1, by = q.y + q.h - s - 1;
      if (h.x >= bx && h.x <= bx + s && h.y >= by && h.y <= by + s) { A.openFilterMenu(h.c, { x: e.clientX, y: e.clientY }); return true; } return false;
    };
    this.startAuto = (d, e) => { last = e; stopAuto(); timer = setInterval(() => this.autoScroll(last), 40); };
    this.autoScroll = (e) => {
      if (!dragging || !e) return; const rc = this.wrap.getBoundingClientRect(); const z = this.z; let dx = 0, dy = 0;
      if (e.clientX > rc.right - 30) dx = (e.clientX - rc.right + 30) * .8; else if (e.clientX < rc.left + this.HW + this.fw * z + 4 && dragging.type !== 'colresize') dx = -(rc.left + this.HW + this.fw * z + 4 - e.clientX) * .8;
      if (e.clientY > rc.bottom - 30) dy = (e.clientY - rc.bottom + 30) * .8; else if (e.clientY < rc.top + this.HH + this.fh * z + 4) dy = -(rc.top + this.HH + this.fh * z + 4 - e.clientY) * .8;
      if (dragging.type === 'colresize' || dragging.type === 'rowresize') return;
      if (dx || dy) { sc.scrollLeft += dx; sc.scrollTop += dy; this.moveTo(e); }
    };
    this.moveTo = (e) => {
      if (!dragging) return; const h = this.hit(e.clientX, e.clientY); const sh = this.sh;
      const cl = (v, a, b) => Math.max(a, Math.min(b, v));
      const rc = this.wrap.getBoundingClientRect(); const z = this.z;
      const xf = this.HW + this.fw * z, yf = this.HH + this.fh * z;
      // 헤더 위에서도 가장 가까운 셀로 간주
      const px = Math.max(e.clientX - rc.left, this.HW + 1), py = Math.max(e.clientY - rc.top, this.HH + 1);
      const sx = px < xf ? (px - this.HW) / z : (px - xf) / z + this.scrollX, sy = py < yf ? (py - this.HH) / z : (py - yf) / z + this.scrollY;
      const c = this.colAt(sx), r = this.rowAt(sy);
      switch (dragging.type) {
        case 'cell': A.select({ r1: Math.min(A.ar, r), c1: Math.min(A.ac, c), r2: Math.max(A.ar, r), c2: Math.max(A.ac, c) }, false, true); A.afterSelect(true); break;
        case 'point': A.pointDrag(r, c); break;
        case 'colsel': A.select({ r1: 0, c1: Math.min(dragging.c0, c), r2: ROWMAX - 1, c2: Math.max(dragging.c0, c) }, false, true); A.afterSelect(true); break;
        case 'rowsel': A.select({ r1: Math.min(dragging.r0, r), c1: 0, r2: Math.max(dragging.r0, r), c2: COLMAX - 1 }, false, true); A.afterSelect(true); break;
        case 'colresize': { const w = Math.max(0, Math.round(dragging.w0 + (e.clientX - dragging.x0) / z)); sh.colW.set(dragging.c, w); if (w === 0) sh.hiddenCols.add(dragging.c); else sh.hiddenCols.delete(dragging.c); this.invalidate(); A.showTip(`너비: ${(w / 7).toFixed(2)} (${w} 픽셀)`, e); dragging.moved = true; break; }
        case 'rowresize': { const hh = Math.max(0, Math.round((dragging.h0 + (e.clientY - dragging.y0) / z) * 4) / 4); sh.rowH.set(dragging.r, hh); this.invalidate(); A.showTip(`높이: ${(hh * 0.75).toFixed(2)} (${Math.round(hh)} 픽셀)`, e); dragging.moved = true; break; }
        case 'fill': {
          const s = dragging.src; let dst = null;
          const dr = r < s.r1 ? r - s.r1 : r > s.r2 ? r - s.r2 : 0, dc = c < s.c1 ? c - s.c1 : c > s.c2 ? c - s.c2 : 0;
          if (Math.abs(dr) >= Math.abs(dc) && dr) { dst = dr > 0 ? { r1: s.r2 + 1, r2: r, c1: s.c1, c2: s.c2, dir: 'down' } : { r1: r, r2: s.r1 - 1, c1: s.c1, c2: s.c2, dir: 'up' }; }
          else if (dc) { dst = dc > 0 ? { r1: s.r1, r2: s.r2, c1: s.c2 + 1, c2: c, dir: 'right' } : { r1: s.r1, r2: s.r2, c1: c, c2: s.c1 - 1, dir: 'left' }; }
          dragging.dst = dst; A.fillPreview = dst ? { r1: Math.min(s.r1, dst.r1), c1: Math.min(s.c1, dst.c1), r2: Math.max(s.r2, dst.r2), c2: Math.max(s.c2, dst.c2) } : null; this.request(); break;
        }
      }
    };
    window.addEventListener('mousemove', e => { if (!dragging) return; last = e; this.moveTo(e); });
    window.addEventListener('mouseup', e => {
      if (!dragging) return; stopAuto(); const d = dragging; dragging = null; A.showTip(null);
      if (d.type === 'fill') { const dst = d.dst; A.fillPreview = null; if (dst) A.doFill(d.src, dst, dst.dir, e.ctrlKey); this.request(); }
      if (d.type === 'colresize' || d.type === 'rowresize') { if (d.moved) A.markDirty(); }
      if (d.type === 'point') A.pointEnd();
      if (d.type === 'cell' || d.type === 'colsel' || d.type === 'rowsel') A.onSelectEnd && A.onSelectEnd();
    });
    sc.addEventListener('dblclick', e => {
      const h = this.hit(e.clientX, e.clientY);
      if (h.area === 'colhdr' && h.edge !== undefined) { A.autoFitCol(h.edge); return; }
      if (h.area === 'rowhdr' && h.edge !== undefined) { A.autoFitRow(h.edge); return; }
      if (h.area === 'cell') { if (this.onHandle(h)) { A.fillDownAuto(); return; } A.beginEdit(true); }
    });
    sc.addEventListener('wheel', e => { if (e.ctrlKey) { e.preventDefault(); A.setZoom(this.sh.zoom + (e.deltaY < 0 ? 10 : -10)); } }, { passive: false });
  }
  onHandle(h) {
    if (!this._handle || h.area !== 'cell') return false; const H = this._handle; const dx = h.x - (H.x + 2), dy = h.y - (H.y + 2);
    return Math.abs(dx) <= 5 && Math.abs(dy) <= 5;
  }
}
XL.Grid = Grid;
})(window.XL = window.XL || {});
