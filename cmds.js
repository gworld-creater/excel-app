/* 명령: 서식, 편집, 클립보드, 행/열, 정렬/필터, 시트 */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt, K = XL.K, KR = XL.KR, KC = XL.KC, COLMAX = F.COLMAX, ROWMAX = F.ROWMAX;
const { $, $$, esc, toast, dialog, menu } = XL.ui;
const C = XL.cmds = {};
const has = (sh, r, c) => { const k = r * COLMAX + c; const ce = sh.cells.get(k); return !!(ce && (ce.f !== undefined || (ce.v !== null && ce.v !== undefined))) || (sh.spill.size > 0 && sh.spill.has(k)); };

/* 선택 범위를 실제 처리 가능한 범위로 조정 */
C.eff = (app, rc) => {
  const ex = app.sh.extent(); let { r1, c1, r2, c2 } = rc;
  const fullR = r1 === 0 && r2 >= ROWMAX - 1, fullC = c1 === 0 && c2 >= COLMAX - 1;
  if (r2 >= ROWMAX - 1) r2 = Math.max(ex.r, fullC ? 0 : 99); if (c2 >= COLMAX - 1) c2 = Math.max(ex.c, fullR ? 0 : 25);
  if (fullR && fullC) { r2 = Math.max(ex.r, 0); c2 = Math.max(ex.c, 0); }
  return { r1, c1, r2, c2 };
};
C.each = (app, fn, ranges) => { for (const g of (ranges || app.ranges)) { const e = C.eff(app, g); for (let r = e.r1; r <= e.r2; r++) for (let c = e.c1; c <= e.c2; c++) fn(r, c); } };
C.styleOf = (app, r, c) => { const ce = app.sh.get(r, c); return app.wb.style(ce ? ce.s || 0 : 0); };
C.setStyle = (app, patchFn) => app.commit(() => {
  const sh = app.sh, wb = app.wb; let n = 0;
  C.each(app, (r, c) => { const ce = sh.get(r, c); const sid = ce ? ce.s || 0 : 0; const p = typeof patchFn === 'function' ? patchFn(r, c, wb.style(sid)) : patchFn; if (!p) return; const nid = wb.patch(sid, p); if (nid !== sid) { sh.set(r, c, ce ? Object.assign({}, ce, { s: nid }) : { v: null, s: nid }); } if (++n > 3e6) throw new Error('범위가 너무 큽니다.'); });
  if (JSON.stringify(patchFn).includes('"w"') || typeof patchFn === 'function') { const rows = new Set(); C.each(app, (r) => rows.add(r)); if (rows.size < 5000) rows.forEach(r => app.autoRow(sh, r)); }
});
C.toggleFont = (app, key) => { const st = C.styleOf(app, app.ar, app.ac); const cur = st.font[key]; const nv = key === 'u' ? (cur ? 0 : 1) : (cur ? 0 : 1); C.setStyle(app, { font: { [key]: nv } }); };
C.setAlign = (app, a) => { app.sh && C.setStyle(app, { al: a }); };
C.indent = (app, d) => { const st = C.styleOf(app, app.ar, app.ac); const v = Math.max(0, (st.al.ind || 0) + d); C.setStyle(app, { al: { ind: v, h: st.al.h && st.al.h !== 'general' ? st.al.h : 'left' } }); };
C.numFmt = (app, nf) => C.setStyle(app, { nf });
C.decimals = (app, d) => { const st = C.styleOf(app, app.ar, app.ac); let nf = st.nf; const v = F.getV(app.sh, app.ar, app.ac); if (nf === 'General') nf = typeof v === 'number' && v % 1 !== 0 ? '0.' + '0'.repeat(Math.min(10, (String(v).split('.')[1] || '').length)) : '0'; C.setStyle(app, { nf: fmt.changeDecimals(nf, d) }); };
C.borders = (app, kind, color, style) => {
  const rc = app.rc(); const e = C.eff(app, rc); const S = style || 'thin', col = color || '#000000'; const line = { s: S, c: col };
  app.commit(() => {
    const sh = app.sh, wb = app.wb; const setB = (r, c, sides) => { const ce = sh.get(r, c); const sid = ce ? ce.s || 0 : 0; const nid = wb.patch(sid, { bd: sides }); sh.set(r, c, ce ? Object.assign({}, ce, { s: nid }) : { v: null, s: nid }); };
    for (let r = e.r1; r <= e.r2; r++) for (let c = e.c1; c <= e.c2; c++) {
      const s = {}; const top = r === e.r1, bot = r === e.r2, lf = c === e.c1, rt = c === e.c2;
      switch (kind) {
        case 'none': s.l = s.r = s.t = s.b = null; break;
        case 'all': s.l = s.r = s.t = s.b = line; break;
        case 'outer': if (top) s.t = line; if (bot) s.b = line; if (lf) s.l = line; if (rt) s.r = line; break;
        case 'thick': if (top) s.t = { s: 'thick', c: col }; if (bot) s.b = { s: 'thick', c: col }; if (lf) s.l = { s: 'thick', c: col }; if (rt) s.r = { s: 'thick', c: col }; break;
        case 'top': if (top) s.t = line; break; case 'bottom': if (bot) s.b = line; break; case 'left': if (lf) s.l = line; break; case 'right': if (rt) s.r = line; break;
        case 'inner': if (!top) s.t = line; if (!lf) s.l = line; break;
        case 'dblbottom': if (bot) s.b = { s: 'double', c: col }; break;
        case 'thickbottom': if (bot) s.b = { s: 'thick', c: col }; break;
        case 'topbottom': if (top) s.t = line; if (bot) s.b = { s: 'double', c: col }; break;
      }
      if (Object.keys(s).length) setB(r, c, s);
    }
  });
};
C.clear = (app, what) => app.commit(() => {
  const sh = app.sh, wb = app.wb;
  C.each(app, (r, c) => {
    const ce = sh.get(r, c); if (!ce) return; const k = K(r, c);
    if (what === 'all') { sh.set(r, c, null); sh.anchors.delete(k); sh.links.delete(k); sh.notes.delete(k); }
    else if (what === 'formats') { if (ce.f !== undefined || (ce.v !== null && ce.v !== undefined)) sh.set(r, c, Object.assign({}, ce, { s: 0 })); else sh.set(r, c, null); }
    else if (what === 'contents') { sh.anchors.delete(k); if (ce.s) sh.set(r, c, { v: null, s: ce.s }); else sh.set(r, c, null); }
  });
  if (what === 'all') for (const g of app.ranges) { sh.merges = sh.merges.filter(m => !(m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2)); }
  if (what === 'comments') { for (const g of app.ranges) for (const k of [...sh.notes.keys()]) { const r = KR(k), c = KC(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) sh.notes.delete(k); } }
  if (what === 'links') { for (const g of app.ranges) for (const k of [...sh.links.keys()]) { const r = KR(k), c = KC(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) sh.links.delete(k); } }
});
C.currentRegion = (app, r, c) => {
  const sh = app.sh; const ex = sh.extent(); let g = { r1: r, c1: c, r2: r, c2: c }; if (!has(sh, r, c)) { /* 비어 있으면 단일 셀 */ }
  const m = sh.mergeAt(r, c); if (m) g = { ...m };
  let ch = true, guard = 0;
  const any = (r1, c1, r2, c2) => { for (let rr = Math.max(0, r1); rr <= Math.min(r2, ex.r); rr++) for (let cc = Math.max(0, c1); cc <= Math.min(c2, ex.c); cc++) if (has(sh, rr, cc)) return true; return false; };
  while (ch && guard++ < 2000) {
    ch = false;
    if (g.r1 > 0 && any(g.r1 - 1, g.c1 - 1, g.r1 - 1, g.c2 + 1)) { g.r1--; ch = true; }
    if (g.r2 < ex.r && any(g.r2 + 1, g.c1 - 1, g.r2 + 1, g.c2 + 1)) { g.r2++; ch = true; }
    if (g.c1 > 0 && any(g.r1 - 1, g.c1 - 1, g.r2 + 1, g.c1 - 1)) { g.c1--; ch = true; }
    if (g.c2 < ex.c && any(g.r1 - 1, g.c2 + 1, g.r2 + 1, g.c2 + 1)) { g.c2++; ch = true; }
  }
  return g;
};
C.jump = (app, r, c, dr, dc) => {
  const sh = app.sh, ex = sh.extent(); const inb = (rr, cc) => rr >= 0 && cc >= 0 && rr < ROWMAX && cc < COLMAX;
  const nr = r + dr, nc = c + dc; if (!inb(nr, nc)) return { r, c };
  const pastData = (rr, cc) => dr > 0 ? rr > ex.r : dr < 0 ? false : dc > 0 ? cc > ex.c : false;
  let rr = r, cc = c;
  if (has(sh, r, c) && has(sh, nr, nc)) { while (inb(rr + dr, cc + dc) && has(sh, rr + dr, cc + dc)) { rr += dr; cc += dc; } return { r: rr, c: cc }; }
  rr = nr; cc = nc;
  while (inb(rr, cc) && !has(sh, rr, cc)) { if (pastData(rr, cc)) { return dr > 0 ? { r: ROWMAX - 1, c } : { r, c: COLMAX - 1 }; } rr += dr; cc += dc; }
  if (!inb(rr, cc)) return { r: Math.max(0, Math.min(ROWMAX - 1, rr - dr)), c: Math.max(0, Math.min(COLMAX - 1, cc - dc)) };
  return { r: rr, c: cc };
};
/* ---------- 클립보드 ---------- */
C.copy = (app, cut, e) => {
  if (app.ranges.length > 1) { toast('여러 범위를 선택한 상태에서는 복사할 수 없습니다.', true); return; }
  const sh = app.sh, wb = app.wb; const rc = app.rc(); const ee = C.eff(app, rc); if (ee.r2 < ee.r1) return;
  const clip = wb.copyRect(sh, ee); clip.values = []; for (let r = ee.r1; r <= ee.r2; r++) { const row = []; for (let c = ee.c1; c <= ee.c2; c++) row.push(F.getV(sh, r, c)); clip.values.push(row); }
  clip.cut = !!cut; clip.text = wb.rectText(sh, ee); clip.wbId = wb.id;
  // HTML 표
  let html = '<table>'; for (let r = ee.r1; r <= ee.r2; r++) { html += '<tr>'; for (let c = ee.c1; c <= ee.c2; c++) { const d = wb.display(sh, r, c); const st = d.st; let css = ''; if (st.font.b) css += 'font-weight:bold;'; if (st.font.i) css += 'font-style:italic;'; if (st.fill) css += 'background:' + st.fill + ';'; if (st.font.c) css += 'color:' + st.font.c + ';'; html += `<td style="${css}">${esc(d.text)}</td>`; } html += '</tr>'; } html += '</table>';
  app.clip = clip; app.copyRange = { sheet: sh, rc: ee, cut: !!cut }; app.grid.request();
  if (e && e.clipboardData) { e.clipboardData.setData('text/plain', clip.text); e.clipboardData.setData('text/html', html); }
  else if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(clip.text).catch(() => { });
  toast(cut ? '잘라냈습니다. 붙여넣을 위치를 선택하세요.' : '복사했습니다.', false, 1200);
};
C.paste = async (app, e, mode, op) => {
  let text = null;
  if (e && e.clipboardData) {
    const files = e.clipboardData.files; if (files && files.length && /^image\//.test(files[0].type) && !e.clipboardData.getData('text/plain')) { C.addImageFile(app, files[0]); return; }
    text = e.clipboardData.getData('text/plain');
  } else { try { text = await navigator.clipboard.readText(); } catch (x) { text = null; } }
  const norm = s => (s || '').replace(/\r\n/g, '\n').replace(/\n$/, '');
  if (app.clip && (text === null || norm(text) === norm(app.clip.text))) return C.pasteClip(app, mode || 'all', op);
  if (text === null || text === '') { if (app.clip) return C.pasteClip(app, mode || 'all', op); toast('붙여넣을 내용이 없습니다.', true); return; }
  C.pasteText(app, text, mode);
};
C.pasteText = (app, text, mode) => {
  const rows = XL.io.parseCsv(text.replace(/\r\n/g, '\n').replace(/\n$/, ''), '\t'); const rc = app.rc(); const r0 = rc.r1, c0 = rc.c1;
  app.commit(() => {
    const sh = app.sh, wb = app.wb; const maxC = Math.max(...rows.map(r => r.length));
    if (r0 + rows.length > ROWMAX || c0 + maxC > COLMAX) throw new Error('붙여넣기 범위가 시트를 벗어납니다.');
    rows.forEach((row, i) => row.forEach((v, j) => { if (mode === 'values' && false) return; wb.setInput(sh, r0 + i, c0 + j, v); if (j === 0) app.autoRow(sh, r0 + i); }));
    app.ranges = [{ r1: r0, c1: c0, r2: r0 + rows.length - 1, c2: c0 + maxC - 1 }]; app.ar = r0; app.ac = c0;
  });
};
C.pasteClip = (app, mode, op) => {
  const clip = app.clip; if (!clip) return; const sh = app.sh, wb = app.wb; const rc = app.rc();
  let r0 = rc.r1, c0 = rc.c1; const tr = mode === 'transpose'; const rows = tr ? clip.cols : clip.rows, cols = tr ? clip.rows : clip.cols;
  const srcSheet = wb.sheetByName(clip.sheetName) || sh;
  app.commit(() => {
    // 선택 범위가 복사 영역의 배수이면 타일링
    const dh = rc.r2 - rc.r1 + 1, dw = rc.c2 - rc.c1 + 1; let ty = 1, tx = 1; if (!clip.cut && !tr && dh >= rows && dw >= cols && (dh > rows || dw > cols) && dh % rows === 0 && dw % cols === 0 && dh * dw < 2e6) { ty = dh / rows; tx = dw / cols; }
    const isCut = clip.cut && (mode === 'all' || !mode);
    if (isCut) {
      const sr = app.copyRange && app.copyRange.rc ? app.copyRange.rc : null; const o = clip.origin;
      const g = { r1: o.r, c1: o.c, r2: o.r + clip.rows - 1, c2: o.c + clip.cols - 1 };
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { srcSheet.set(r, c, null); srcSheet.anchors.delete(K(r, c)); }
      srcSheet.merges = srcSheet.merges.filter(m => !(m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2));
      const out = wb.pasteClip(sh, r0, c0, clip, 'all', wb);
      for (let i = 0; i < clip.rows; i++) for (let j = 0; j < clip.cols; j++) { const src = clip.cells[i][j]; if (src && src.f !== undefined) { const d = sh.get(r0 + i, c0 + j); if (d) { sh.set(r0 + i, c0 + j, Object.assign({}, d, { f: src.f })); } } }
      C.moveRefs(app, srcSheet, g, sh, r0 - o.r, c0 - o.c);
      app.copyRange = null; app.clip = null; app.ranges = [out]; app.ar = out.r1; app.ac = out.c1;
      return;
    }
    let out;
    for (let a = 0; a < ty; a++) for (let b = 0; b < tx; b++) {
      if (op && op !== 'none') {
        for (let i = 0; i < clip.rows; i++) for (let j = 0; j < clip.cols; j++) { const dr = r0 + a * rows + (tr ? j : i), dc = c0 + b * cols + (tr ? i : j); const x = F.getV(sh, dr, dc); let y = clip.values ? clip.values[i][j] : null; if (typeof y !== 'number') continue; const xx = typeof x === 'number' ? x : 0; let res; switch (op) { case 'add': res = xx + y; break; case 'sub': res = xx - y; break; case 'mul': res = xx * y; break; case 'div': res = y === 0 ? F.eDIV : xx / y; break; } const old = sh.get(dr, dc); sh.set(dr, dc, { v: res, s: old ? old.s || 0 : 0 }); }
        out = { r1: r0, c1: c0, r2: r0 + rows - 1, c2: c0 + cols - 1 };
      } else out = wb.pasteClip(sh, r0 + a * rows, c0 + b * cols, clip, mode || 'all', wb);
    }
    if (ty > 1 || tx > 1) out = { r1: r0, c1: c0, r2: r0 + rows * ty - 1, c2: c0 + cols * tx - 1 };
    app.ranges = [out]; app.ar = out.r1; app.ac = out.c1;
    for (let r = out.r1; r <= Math.min(out.r2, out.r1 + 500); r++) app.autoRow(sh, r);
  });
};
/* 이동한 셀을 가리키는 수식 갱신 */
C.moveRefs = (app, srcSheet, g, dstSheet, dr, dc) => {
  const wb = app.wb;
  for (const s of wb.sheets) for (const [k, cell] of s.cells) {
    if (cell.f === undefined) continue;
    const nf = F.rewrite(cell.f, t => {
      if (t.t !== 'ref' || t.kind === 'bad') return null; const ts = t.sheet ? wb.sheetByName(t.sheet) : s; if (ts !== srcSheet) return null;
      if (t.kind === 'row' || t.kind === 'col') return null;
      if (t.r1 >= g.r1 && t.r2 <= g.r2 && t.c1 >= g.c1 && t.c2 <= g.c2) { const n = Object.assign({}, t, { r1: t.r1 + dr, r2: t.r2 + dr, c1: t.c1 + dc, c2: t.c2 + dc }); if (dstSheet !== srcSheet) n.sheet = dstSheet.name; return F.refToStr(n); }
      return null;
    });
    if (nf !== cell.f) s.cells.set(k, Object.assign({}, cell, { f: nf }));
  }
};
/* ---------- 채우기 ---------- */
C.doFill = (app, src, dst, dir, copyOnly) => {
  app.commit(() => { app.wb.autoFill(app.sh, src, dst, dir, copyOnly); const all = { r1: Math.min(src.r1, dst.r1), c1: Math.min(src.c1, dst.c1), r2: Math.max(src.r2, dst.r2), c2: Math.max(src.c2, dst.c2) }; app.ranges = [all]; });
};
C.fillDir = (app, dir) => {
  const rc = C.eff(app, app.rc()); const sh = app.sh;
  if (dir === 'down' || dir === 'up') {
    if (rc.r2 > rc.r1) { const src = dir === 'down' ? { r1: rc.r1, r2: rc.r1, c1: rc.c1, c2: rc.c2 } : { r1: rc.r2, r2: rc.r2, c1: rc.c1, c2: rc.c2 }; const dst = dir === 'down' ? { r1: rc.r1 + 1, r2: rc.r2, c1: rc.c1, c2: rc.c2 } : { r1: rc.r1, r2: rc.r2 - 1, c1: rc.c1, c2: rc.c2 }; app.commit(() => { app.wb.autoFill(sh, src, dst, dir, true); }); }
    else if (dir === 'down' && rc.r1 > 0) { const src = { r1: rc.r1 - 1, r2: rc.r1 - 1, c1: rc.c1, c2: rc.c2 }; app.commit(() => app.wb.autoFill(sh, src, { r1: rc.r1, r2: rc.r1, c1: rc.c1, c2: rc.c2 }, 'down', true)); }
  } else {
    if (rc.c2 > rc.c1) { const src = dir === 'right' ? { c1: rc.c1, c2: rc.c1, r1: rc.r1, r2: rc.r2 } : { c1: rc.c2, c2: rc.c2, r1: rc.r1, r2: rc.r2 }; const dst = dir === 'right' ? { c1: rc.c1 + 1, c2: rc.c2, r1: rc.r1, r2: rc.r2 } : { c1: rc.c1, c2: rc.c2 - 1, r1: rc.r1, r2: rc.r2 }; app.commit(() => app.wb.autoFill(sh, src, dst, dir, true)); }
    else if (dir === 'right' && rc.c1 > 0) { const src = { c1: rc.c1 - 1, c2: rc.c1 - 1, r1: rc.r1, r2: rc.r2 }; app.commit(() => app.wb.autoFill(sh, src, { c1: rc.c1, c2: rc.c1, r1: rc.r1, r2: rc.r2 }, 'right', true)); }
  }
};
C.fillDownAuto = (app) => { // 채우기 핸들 더블클릭: 인접 열의 데이터 끝까지
  const g = app.rc(); const sh = app.sh; let end = g.r2; const probe = c => { let r = g.r2; while (has(sh, r + 1, c)) r++; return r; };
  const cols = [g.c1 - 1, g.c2 + 1].filter(c => c >= 0 && c < COLMAX); for (const c of cols) { if (has(sh, g.r2, c) || has(sh, g.r2 + 1, c)) end = Math.max(end, probe(c)); }
  if (end > g.r2) C.doFill(app, g, { r1: g.r2 + 1, r2: end, c1: g.c1, c2: g.c2 }, 'down', false);
};
C.series = (app) => { };
/* ---------- 행/열 ---------- */
C.rowsOf = (app) => { const g = app.rc(); return { a: g.r1, n: g.r2 - g.r1 + 1 }; };
C.colsOf = (app) => { const g = app.rc(); return { a: g.c1, n: g.c2 - g.c1 + 1 }; };
C.insertRows = (app, at, n) => app.commit(() => { app.wb.insertRows(app.sh, at, n); app.ranges = [{ r1: at, c1: 0, r2: at + n - 1, c2: COLMAX - 1 }]; app.ar = at; app.ac = 0; });
C.insertCols = (app, at, n) => app.commit(() => { app.wb.insertCols(app.sh, at, n); app.ranges = [{ r1: 0, c1: at, r2: ROWMAX - 1, c2: at + n - 1 }]; app.ar = 0; app.ac = at; });
C.deleteRows = (app, at, n) => app.commit(() => { app.wb.deleteRows(app.sh, at, n); app.ranges = [{ r1: at, c1: 0, r2: at, c2: COLMAX - 1 }]; app.ar = at; app.ac = 0; });
C.deleteCols = (app, at, n) => app.commit(() => { app.wb.deleteCols(app.sh, at, n); app.ranges = [{ r1: 0, c1: at, r2: ROWMAX - 1, c2: at }]; app.ar = 0; app.ac = at; });
C.shiftCells = (app, rc, dir, del) => { // 셀 삽입/삭제 (참조 갱신 없음)
  app.commit(() => {
    const sh = app.sh; const ex = sh.extent(); const h = rc.r2 - rc.r1 + 1, w = rc.c2 - rc.c1 + 1; const moves = [];
    if (dir === 'down') { for (let c = rc.c1; c <= rc.c2; c++) for (let r = ex.r; r >= rc.r1; r--) { const ce = sh.get(r, c); if (del) { if (r >= rc.r1 && r <= rc.r2) continue; if (r > rc.r2) moves.push([r, c, r - h, c, ce]); } else if (ce) moves.push([r, c, r + h, c, ce]); } }
    else { for (let r = rc.r1; r <= rc.r2; r++) for (let c = ex.c; c >= rc.c1; c--) { const ce = sh.get(r, c); if (del) { if (c >= rc.c1 && c <= rc.c2) continue; if (c > rc.c2) moves.push([r, c, r, c - w, ce]); } else if (ce) moves.push([r, c, r, c + w, ce]); } }
    if (del) { for (let r = rc.r1; r <= rc.r2; r++) for (let c = rc.c1; c <= rc.c2; c++) sh.set(r, c, null); }
    else { for (let r = rc.r1; r <= rc.r2; r++) for (let c = rc.c1; c <= rc.c2; c++) sh.set(r, c, null); }
    const src = []; for (const m of moves) { src.push(m); sh.set(m[0], m[1], null); } for (const m of src) if (m[4]) sh.set(m[2], m[3], m[4]);
    if (!del) { for (const m of moves) { } }
    // 이동한 칸 정리(삽입: 원래 위치 비움)
    sh.dirty();
  });
};
C.insertCells = (app) => {
  const g = app.rc(); const full = g.c1 === 0 && g.c2 >= COLMAX - 1, fullC = g.r1 === 0 && g.r2 >= ROWMAX - 1;
  if (full) return C.insertRows(app, g.r1, g.r2 - g.r1 + 1); if (fullC) return C.insertCols(app, g.c1, g.c2 - g.c1 + 1);
  dialog({ title: '삽입', html: `<label><input type="radio" name="d" value="right"> 셀을 오른쪽으로 밀기</label><label><input type="radio" name="d" value="down" checked> 셀을 아래로 밀기</label><label><input type="radio" name="d" value="row"> 행 전체</label><label><input type="radio" name="d" value="col"> 열 전체</label>`, buttons: [{ text: '확인', ok: true, cb: d => { const v = $('input:checked', d).value; if (v === 'row') C.insertRows(app, g.r1, g.r2 - g.r1 + 1); else if (v === 'col') C.insertCols(app, g.c1, g.c2 - g.c1 + 1); else C.shiftCells(app, g, v, false); } }, { text: '취소' }] });
};
C.deleteCells = (app) => {
  const g = app.rc(); const full = g.c1 === 0 && g.c2 >= COLMAX - 1, fullC = g.r1 === 0 && g.r2 >= ROWMAX - 1;
  if (full) return C.deleteRows(app, g.r1, g.r2 - g.r1 + 1); if (fullC) return C.deleteCols(app, g.c1, g.c2 - g.c1 + 1);
  dialog({ title: '삭제', html: `<label><input type="radio" name="d" value="left"> 셀을 왼쪽으로 밀기</label><label><input type="radio" name="d" value="up" checked> 셀을 위로 밀기</label><label><input type="radio" name="d" value="row"> 행 전체</label><label><input type="radio" name="d" value="col"> 열 전체</label>`, buttons: [{ text: '확인', ok: true, cb: d => { const v = $('input:checked', d).value; if (v === 'row') C.deleteRows(app, g.r1, g.r2 - g.r1 + 1); else if (v === 'col') C.deleteCols(app, g.c1, g.c2 - g.c1 + 1); else C.shiftCells(app, g, v === 'up' ? 'down' : 'right', true); } }, { text: '취소' }] });
};
C.hide = (app, dim) => app.commit(() => { for (const g of app.ranges) { if (dim === 'row') for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 100000); r++) app.sh.hiddenRows.add(r); else for (let c = g.c1; c <= g.c2; c++) app.sh.hiddenCols.add(c); } });
C.unhide = (app, dim) => app.commit(() => { for (const g of app.ranges) { if (dim === 'row') for (let r = Math.max(0, g.r1 - 1); r <= g.r2 + 1; r++) { app.sh.hiddenRows.delete(r); if (app.sh.rowH.get(r) === 0) app.sh.rowH.delete(r); } else for (let c = Math.max(0, g.c1 - 1); c <= g.c2 + 1; c++) { app.sh.hiddenCols.delete(c); if (app.sh.colW.get(c) === 0) app.sh.colW.delete(c); } } });
C.setColW = (app, w) => app.commit(() => { for (const g of app.ranges) for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 3000); c++) { app.sh.colW.set(c, w); app.sh.hiddenCols.delete(c); } });
C.setRowH = (app, h) => app.commit(() => { for (const g of app.ranges) for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 100000); r++) { app.sh.rowH.set(r, h); app.sh.rowAuto.delete(r); app.sh.hiddenRows.delete(r); } });
C.autoFit = (app, dim, idx) => {
  const sh = app.sh, wb = app.wb; const ctx = document.createElement('canvas').getContext('2d'); const ex = sh.extent();
  const sel = app.ranges.find(g => dim === 'col' ? (idx >= g.c1 && idx <= g.c2 && g.r1 === 0 && g.r2 >= ROWMAX - 1) : (idx >= g.r1 && idx <= g.r2 && g.c1 === 0 && g.c2 >= COLMAX - 1)); const list = sel ? (dim === 'col' ? Array.from({ length: sel.c2 - sel.c1 + 1 }, (_, i) => sel.c1 + i) : Array.from({ length: Math.min(5000, sel.r2 - sel.r1 + 1) }, (_, i) => sel.r1 + i)) : [idx];
  app.commit(() => {
    for (const i of list) {
      if (dim === 'col') { let mw = 0; for (let r = 0; r <= ex.r; r++) { const ce = sh.get(r, i); if (!ce && !(sh.spill.size && sh.spill.has(K(r, i)))) continue; const d = wb.display(sh, r, i); if (d.text === '' || sh.mergeAt(r, i)) continue; ctx.font = app.grid.font(d.st, 1); const lines = d.text.split('\n'); let w = Math.max(...lines.map(l => ctx.measureText(l).width)) + 10 + (d.st.al.ind || 0) * 9; if (sh.filter && r === sh.filter.ref.r1 && i >= sh.filter.ref.c1 && i <= sh.filter.ref.c2) w += 18; if (w > mw) mw = w; } if (mw) sh.colW.set(i, Math.min(Math.ceil(mw), 600)); else sh.colW.delete(i); sh.hiddenCols.delete(i); }
      else { sh.rowH.delete(i); sh.rowAuto.delete(i); sh.hiddenRows.delete(i); let mh = 0; for (let c = 0; c <= ex.c; c++) { const ce = sh.get(i, c); if (!ce) continue; const st = wb.style(ce.s || 0); const hh = st.font.sz * 4 / 3 * 1.25 + 4; let n = 1; if (st.al.w) { const d = wb.display(sh, i, c); ctx.font = app.grid.font(st, 1); n = app.grid.wrapLines(ctx, d.text, sh.colWidth(c) - 6).length; } mh = Math.max(mh, hh * n - (n - 1) * 4 + (n - 1) * 0); mh = Math.max(mh, (st.font.sz * 4 / 3 * 1.25) * n + 4); } if (mh > sh.defRowH) { sh.rowH.set(i, Math.ceil(mh)); sh.rowAuto.add(i); } }
    }
  });
};
C.freeze = (app, kind) => app.commit(() => { const sh = app.sh; const g = app.grid; if (kind === 'none') sh.freeze = { r: 0, c: 0 }; else if (kind === 'row') sh.freeze = { r: 1, c: sh.freeze.c }; else if (kind === 'col') sh.freeze = { r: sh.freeze.r, c: 1 }; else { sh.freeze = { r: Math.max(g.rowAt(g.scrollY), app.ar === g.rowAt(g.scrollY) ? app.ar : app.ar) , c: app.ac }; sh.freeze.r = app.ar; sh.freeze.c = app.ac; } g.invalidate(); g.rebuild(); g.setScroll(g.fw, g.fh); });
C.merge = (app, mode) => app.commit(() => { const sh = app.sh; for (const g of app.ranges) { if (mode === 'un') app.wb.unmerge(sh, g); else { if (mode === 'center' || mode === 'merge') { const hasData = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if ((r !== g.r1 || c !== g.c1) && has(sh, r, c)) hasData.push(1); } app.wb.merge(sh, g, mode === 'across' ? 'across' : 'all'); if (mode === 'center') { const ce = sh.get(g.r1, g.c1); const sid = ce ? ce.s || 0 : 0; const nid = app.wb.patch(sid, { al: { h: 'center' } }); sh.set(g.r1, g.c1, ce ? Object.assign({}, ce, { s: nid }) : { v: null, s: nid }); } } } });
/* ---------- 자동 합계 ---------- */
C.autoSum = (app, fn) => {
  fn = fn || 'SUM'; const sh = app.sh, g = app.rc(); const single = g.r1 === g.r2 && g.c1 === g.c2;
  app.commit(() => {
    const wb = app.wb;
    if (!single) { // 선택 영역의 아래/오른쪽에 합계 입력
      const rowsSel = g.r2 - g.r1 + 1, colsSel = g.c2 - g.c1 + 1;
      for (let c = g.c1; c <= g.c2; c++) wb.setInput(sh, g.r2 + 1, c, `=${fn}(${F.cellName(g.r1, c)}:${F.cellName(g.r2, c)})`);
      if (rowsSel > 0 && false) { }
      return;
    }
    const r = app.ar, c = app.ac; let r1 = r - 1; const numAt = (rr, cc) => rr >= 0 && cc >= 0 && typeof F.getV(sh, rr, cc) === 'number';
    if (numAt(r - 1, c)) { let s = r - 1; while (s - 1 >= 0 && numAt(s - 1, c)) s--; wb.setInput(sh, r, c, `=${fn}(${F.cellName(s, c)}:${F.cellName(r - 1, c)})`); }
    else if (numAt(r, c - 1)) { let s = c - 1; while (s - 1 >= 0 && numAt(r, s - 1)) s--; wb.setInput(sh, r, c, `=${fn}(${F.cellName(r, s)}:${F.cellName(r, c - 1)})`); }
    else wb.setInput(sh, r, c, `=${fn}()`);
  });
  if (single) { app.beginEdit(true); }
};
/* ---------- 정렬 / 필터 ---------- */
C.sortRegion = (app) => { const g = app.rc(); if (g.r1 === g.r2 && g.c1 === g.c2) return C.currentRegion(app, app.ar, app.ac); return C.eff(app, g); };
C.guessHeader = (app, rc) => { const sh = app.sh; if (rc.r2 <= rc.r1) return false; let strHead = 0, numBelow = 0; for (let c = rc.c1; c <= rc.c2; c++) { const a = F.getV(sh, rc.r1, c), b = F.getV(sh, rc.r1 + 1, c); if (typeof a === 'string') strHead++; if (typeof b === 'number' && typeof a !== 'number') numBelow++; } return strHead > 0 && (numBelow > 0 || strHead === rc.c2 - rc.c1 + 1); };
C.quickSort = (app, desc) => { const rc = C.sortRegion(app); const hdr = (app.sh.filter && app.sh.filter.ref.r1 === rc.r1) || C.guessHeader(app, rc); const col = Math.min(Math.max(app.ac, rc.c1), rc.c2); app.commit(() => { app.wb.sortRange(app.sh, rc, [{ c: col, desc }], hdr); if (rc.r1 !== rc.r2 || rc.c1 !== rc.c2) app.ranges = [rc]; }); };
C.toggleFilter = (app) => {
  const sh = app.sh;
  app.commit(() => { if (sh.filter) { sh.filter = null; sh.filterHidden = new Set(); sh.dirty(); } else { const g = app.rc(); let rc = g.r1 === g.r2 && g.c1 === g.c2 ? C.currentRegion(app, app.ar, app.ac) : C.eff(app, g); if (rc.r1 === rc.r2 && rc.c1 === rc.c2 && !has(sh, rc.r1, rc.c1)) throw new Error('필터를 적용할 데이터가 없습니다.'); sh.filter = { ref: { r1: rc.r1, c1: rc.c1, r2: rc.r2, c2: rc.c2 }, cols: {} }; } });
};
C.reapplyFilter = (app) => app.commit(() => { XL.applyFilter(app.sh); });
C.clearFilter = (app) => app.commit(() => { if (app.sh.filter) { app.sh.filter.cols = {}; XL.applyFilter(app.sh); } });
C.filterMenu = (app, c, pos) => {
  const sh = app.sh, f = sh.filter, idx = c - f.ref.c1; const cur = (f.cols || {})[idx];
  const vals = new Map(); let blanks = false; for (let r = f.ref.r1 + 1; r <= f.ref.r2; r++) { const d = app.wb.display(sh, r, c); if (d.text === '') blanks = true; else vals.set(d.text, (vals.get(d.text) || 0) + 1); }
  const sorted = [...vals.keys()].sort((a, b) => { const na = parseFloat(a), nb = parseFloat(b); if (!isNaN(na) && !isNaN(nb)) return na - nb; return a.localeCompare(b, 'ko'); });
  const html = `<div class="fl-pop" style="padding:8px;min-width:230px"><div style="margin-bottom:6px"><input type="text" id="fsearch" placeholder="검색" style="width:100%;height:24px"></div><label><input type="checkbox" id="fall"> (모두 선택)</label><div id="flist" style="max-height:220px;overflow:auto;border:1px solid #ddd;padding:2px 4px;margin:4px 0"></div><div style="text-align:right"><button id="fok" style="padding:3px 14px;height:26px;background:#217346;color:#fff;border:1px solid #185c37">확인</button> <button id="fcancel" style="height:26px">취소</button></div></div>`;
  const items = [
    { t: '오름차순 정렬', fn: () => app.commit(() => app.wb.sortRange(sh, f.ref, [{ c, desc: false }], true)) }, { t: '내림차순 정렬', fn: () => app.commit(() => app.wb.sortRange(sh, f.ref, [{ c, desc: true }], true)) }, '-',
    { t: '텍스트/숫자 필터...', fn: () => C.customFilterDialog(app, c) }, { t: '필터 해제', dis: !cur, fn: () => app.commit(() => { delete f.cols[idx]; XL.applyFilter(sh); }) }, '-',
    { html, onMount: d => {
      const list = $('#flist', d), all = $('#fall', d); const sel = new Set(cur && cur.vals ? cur.vals : sorted); let blankSel = cur && cur.vals ? !!cur.blank : true;
      const draw = (q) => { list.innerHTML = ''; const shown = sorted.filter(v => !q || v.toLowerCase().includes(q.toLowerCase())).slice(0, 1000); shown.forEach(v => { const l = document.createElement('label'); l.innerHTML = `<input type="checkbox" ${sel.has(v) ? 'checked' : ''}> ${esc(v)} <span style="color:#999">(${vals.get(v)})</span>`; l.firstChild.onchange = e => { e.target.checked ? sel.add(v) : sel.delete(v); all.checked = sel.size === sorted.length && blankSel; }; list.appendChild(l); }); if (blanks && !q) { const l = document.createElement('label'); l.innerHTML = `<input type="checkbox" ${blankSel ? 'checked' : ''}> (비어 있음)`; l.firstChild.onchange = e => { blankSel = e.target.checked; }; list.appendChild(l); } all.checked = sel.size === sorted.length && (!blanks || blankSel); };
      draw(''); $('#fsearch', d).oninput = e => draw(e.target.value); all.onchange = () => { if (all.checked) { sorted.forEach(v => sel.add(v)); blankSel = true; } else { sel.clear(); blankSel = false; } draw($('#fsearch', d).value); };
      $('#fok', d).onclick = () => { XL.ui.closeMenus(); app.commit(() => { if (sel.size === sorted.length && (!blanks || blankSel)) delete f.cols[idx]; else f.cols[idx] = { vals: [...sel], blank: blankSel }; XL.applyFilter(sh); }); }; $('#fcancel', d).onclick = () => XL.ui.closeMenus();
    } }
  ];
  menu(items, pos.x, pos.y);
};
/* ---------- 시트 ---------- */
C.addSheet = (app) => app.commit(() => { const wb = app.wb; let n = wb.sheets.length + 1; let name = 'Sheet' + n; while (wb.sheetByName(name)) name = 'Sheet' + (++n); const idx = wb.sheets.indexOf(app.sh) + 1; const s = wb.addSheet(name, idx); app.sh = s; wb.active = idx; app.ar = app.ac = 0; app.ranges = [{ r1: 0, c1: 0, r2: 0, c2: 0 }]; });
C.renameSheet = async (app, i) => { const sh = app.wb.sheets[i]; const v = await XL.ui.promptBox('시트 이름 바꾸기', '새 이름', sh.name); if (v == null || v === sh.name) return; const nn = v.trim(); if (!nn || /[\\/?*\[\]:]/.test(nn) || nn.length > 31) { toast('시트 이름이 올바르지 않습니다. (31자 이내, \\ / ? * [ ] : 사용 불가)', true); return; } if (app.wb.sheetByName(nn) && app.wb.sheetByName(nn) !== sh) { toast('이미 같은 이름의 시트가 있습니다.', true); return; } app.commit(() => app.wb.renameSheet(sh, nn)); };
C.deleteSheet = async (app, i) => { const wb = app.wb; if (wb.sheets.filter(s => !s.state || s.state === 'visible').length <= 1) { toast('통합 문서에는 최소 한 개의 시트가 있어야 합니다.', true); return; } const sh = wb.sheets[i]; if (sh.cells.size && !(await XL.ui.confirmBox(`'${sh.name}' 시트를 삭제하시겠습니까?\n삭제한 후에도 실행 취소(Ctrl+Z)로 되돌릴 수 있습니다.`, '삭제', '취소'))) return; app.commit(() => { wb.sheets.splice(i, 1); // 참조 #REF!
  for (const s of wb.sheets) for (const [k, cell] of s.cells) { if (cell.f && cell.f.toLowerCase().includes(sh.name.toLowerCase())) { const nf = F.rewrite(cell.f, t => t.t === 'ref' && t.sheet && t.sheet.toLowerCase() === sh.name.toLowerCase() ? '#REF!' : null); if (nf !== cell.f) s.cells.set(k, Object.assign({}, cell, { f: nf })); } }
  const ni = Math.min(i, wb.sheets.length - 1); app.sh = wb.sheets[ni]; wb.active = ni; app.sh.view = app.sh.view || {}; app.ar = app.ac = 0; app.ranges = [{ r1: 0, c1: 0, r2: 0, c2: 0 }]; }); };
C.copySheet = (app, i) => app.commit(() => { const wb = app.wb; const src = wb.sheets[i]; const ns = wb.addSheet(wb.uniqueName(src.name.replace(/\s*\(\d+\)$/, '') + ' (2)'), i + 1); ns.cells = new Map(src.cells); ns.anchors = new Set(src.anchors); for (const p of ['colW', 'rowH', 'rowAuto', 'hiddenCols', 'hiddenRows', 'links', 'notes']) ns[p] = src[p] instanceof Map ? new Map(src[p]) : new Set(src[p]); for (const p of ['merges', 'freeze', 'cf', 'dv', 'charts', 'images', 'print']) ns[p] = structuredClone(src[p]); ns.tables = []; ns.filter = src.filter ? structuredClone(src.filter) : null; ns.defColW = src.defColW; ns.defRowH = src.defRowH; ns.tabColor = src.tabColor; ns.showGrid = src.showGrid; ns.zoom = src.zoom; app.sh = ns; wb.active = i + 1; });
C.moveSheet = (app, from, to) => app.commit(() => { const wb = app.wb; const [s] = wb.sheets.splice(from, 1); wb.sheets.splice(to, 0, s); wb.active = wb.sheets.indexOf(app.sh); });
C.sheetMenu = (app, i, e) => {
  const wb = app.wb, sh = wb.sheets[i];
  const hiddenList = wb.sheets.filter(s => s.state && s.state !== 'visible');
  menu([{ t: '삽입', fn: () => C.addSheet(app) }, { t: '삭제', fn: () => C.deleteSheet(app, i) }, { t: '이름 바꾸기', fn: () => C.renameSheet(app, i) }, { t: '이동/복사 (복사본 만들기)', fn: () => C.copySheet(app, i) }, '-',
  { t: '탭 색', fn: () => XL.ui.colorMenu(e.clientX, e.clientY - 200, c => app.commit(() => { sh.tabColor = c; }), { none: '색 없음' }) }, { t: '숨기기', fn: () => { if (wb.sheets.filter(s => !s.state || s.state === 'visible').length <= 1) return toast('마지막 시트는 숨길 수 없습니다.', true); app.commit(() => { sh.state = 'hidden'; if (sh === app.sh) { const j = wb.sheets.findIndex(s => !s.state || s.state === 'visible'); app.sh = wb.sheets[j]; wb.active = j; } }); } },
  { t: '숨기기 취소...', dis: !hiddenList.length, fn: () => { dialog({ title: '숨기기 취소', html: `<div class="list" id="hl">${hiddenList.map((s, k) => `<div data-k="${k}" class="${k ? '' : 'on'}">${esc(s.name)}</div>`).join('')}</div>`, onOpen: d => { $$('#hl div', d).forEach(x => x.onclick = () => { $$('#hl div', d).forEach(y => y.classList.remove('on')); x.classList.add('on'); }); }, buttons: [{ text: '확인', ok: true, cb: d => { const k = +$('#hl .on', d).dataset.k; app.commit(() => { hiddenList[k].state = 'visible'; }); } }, { text: '취소' }] }); } }], e.clientX, e.clientY - 150);
};
/* ---------- 이미지 / 하이퍼링크 / 메모 ---------- */
C.addImageFile = (app, file) => {
  const rd = new FileReader(); rd.onload = () => { const url = rd.result; const m = /^data:([^;]+);base64,(.*)$/.exec(url); if (!m) return; const img = new Image(); img.onload = () => { let w = img.naturalWidth, h = img.naturalHeight; const mx = 480; if (w > mx) { h = h * mx / w; w = mx; } app.commit(() => { app.sh.images.push({ id: 'i' + Math.random().toString(36).slice(2, 8), data: m[2], mime: m[1], anchor: { r: app.ar, c: app.ac, dx: 4, dy: 4, w, h } }); }); }; img.src = url; }; rd.readAsDataURL(file);
};
C.pickImage = (app) => { const i = $('#imgIn'); i.onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) C.addImageFile(app, f); }; i.click(); };
C.followLink = (app, lk) => { if (lk.url) { if (/^https?:|^mailto:|^tel:/i.test(lk.url)) window.open(lk.url, '_blank', 'noopener'); else toast('외부 파일 링크는 열 수 없습니다: ' + lk.url, true); } else if (lk.loc) app.gotoText(lk.loc.replace(/'/g, '')); };
C.currentLink = (app) => app.sh.links.get(K(app.ar, app.ac));
C.linkDialog = (app) => {
  const cur = C.currentLink(app) || {}; const sh = app.sh; const txt = app.wb.display(sh, app.ar, app.ac).text;
  dialog({ title: '하이퍼링크 삽입', html: `<div class="f"><span>표시할 텍스트</span><input type="text" id="lt" class="w" value="${esc(txt)}"></div><div class="f"><span>연결 대상</span><select id="lk"><option value="url">웹 주소 / 메일</option><option value="loc">현재 문서의 위치</option></select></div><div class="f"><span>주소</span><input type="text" id="lu" class="w" value="${esc(cur.url || cur.loc || 'https://')}"></div><div class="f"><span>설명</span><input type="text" id="ltip" class="w" value="${esc(cur.tip || '')}"></div>`,
    onOpen: d => { if (cur.loc) { $('#lk', d).value = 'loc'; } },
    buttons: [{ text: '확인', ok: true, cb: d => { const u = $('#lu', d).value.trim(); const t = $('#lt', d).value; const kind = $('#lk', d).value; if (!u) return false; app.commit(() => { for (const g of app.ranges) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { sh.links.set(K(r, c), kind === 'url' ? { url: /^[a-z]+:/i.test(u) ? u : (/@/.test(u) ? 'mailto:' + u : 'https://' + u), tip: $('#ltip', d).value } : { loc: u, tip: $('#ltip', d).value }); } const ce = sh.get(app.ar, app.ac); if (!ce || ce.f === undefined) { if (t) app.wb.setInput(sh, app.ar, app.ac, t); } const c2 = sh.get(app.ar, app.ac); const sid = c2 ? c2.s || 0 : 0; const nid = app.wb.patch(sid, { font: { c: '#0563C1', u: 1 } }); sh.set(app.ar, app.ac, Object.assign({}, c2 || { v: null }, { s: nid })); }); } }, { text: '링크 제거', cb: () => { C.clear(app, 'links'); } }, { text: '취소' }] });
};
C.noteDialog = (app) => {
  const k = K(app.ar, app.ac); const cur = app.sh.notes.get(k);
  dialog({ title: '메모 ' + F.cellName(app.ar, app.ac), html: `<textarea id="nt" rows="6" style="width:340px">${esc(cur ? cur.text : '')}</textarea>`, buttons: [{ text: '확인', ok: true, cb: d => { const t = $('#nt', d).value; app.commit(() => { if (t) app.sh.notes.set(k, { text: t, author: cur ? cur.author : '' }); else app.sh.notes.delete(k); }); } }, { text: '메모 삭제', cb: () => { app.commit(() => app.sh.notes.delete(k)); } }, { text: '취소' }] });
};
C.showWarnings = (app, list) => dialog({ title: '파일을 열 때 알림', html: `<div style="max-width:520px"><p>파일을 읽는 동안 지원하지 않는 항목이 있어 일부는 변경되거나 제외되었습니다.</p><ul style="padding-left:18px;max-height:260px;overflow:auto">${list.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`, buttons: [{ text: '확인', ok: true }] });
C.applyPainter = (app) => { const p = app.painter; if (!p) return; app.painter = null; const sid = p.sid; C.setStyle(app, () => ({ font: { ...app.wb.style(sid).font }, fill: app.wb.style(sid).fill, bd: { ...app.wb.style(sid).bd }, nf: app.wb.style(sid).nf, al: { ...app.wb.style(sid).al } })); XL.ribbon.sync(); };
C.cellMenu = (app, x, y) => {
  const g = app.rc(); const hasLink = !!C.currentLink(app);
  menu([{ t: '잘라내기', k: 'Ctrl+X', fn: () => document.execCommand('cut') || C.copy(app, true) }, { t: '복사', k: 'Ctrl+C', fn: () => C.copy(app, false) }, { t: '붙여넣기', k: 'Ctrl+V', fn: () => C.paste(app, null) }, { t: '선택하여 붙여넣기...', fn: () => XL.dlg.pasteSpecial(app) }, '-',
  { t: '삽입...', k: 'Ctrl++', fn: () => C.insertCells(app) }, { t: '삭제...', k: 'Ctrl+-', fn: () => C.deleteCells(app) }, { t: '내용 지우기', k: 'Del', fn: () => C.clear(app, 'contents') }, '-',
  { t: '정렬 ▸ 오름차순', fn: () => C.quickSort(app, false) }, { t: '정렬 ▸ 내림차순', fn: () => C.quickSort(app, true) }, { t: app.sh.filter ? '필터 해제' : '필터', fn: () => C.toggleFilter(app) }, '-',
  { t: '메모 삽입/편집...', fn: () => C.noteDialog(app) }, { t: '링크...', k: 'Ctrl+K', fn: () => C.linkDialog(app) }, hasLink ? { t: '링크 열기', fn: () => C.followLink(app, C.currentLink(app)) } : { t: '링크 열기', dis: true }, '-', { t: '셀 서식...', k: 'Ctrl+1', fn: () => XL.dlg.formatCells(app) }, { t: '드롭다운 목록에서 선택...', dis: true }].filter(x => !x.dis || x.t !== '드롭다운 목록에서 선택...'), x, y);
};
C.contextMenu = (app, h, e) => {
  if (h.area === 'cell') { const g = app.rc(); const inSel = app.ranges.some(r => h.r >= r.r1 && h.r <= r.r2 && h.c >= r.c1 && h.c <= r.c2); if (!inSel) app.setActive(h.r, h.c); C.cellMenu(app, e.clientX, e.clientY); }
  else if (h.area === 'colhdr') { const inSel = app.ranges.some(r => h.c >= r.c1 && h.c <= r.c2 && r.r1 === 0 && r.r2 >= ROWMAX - 1); if (!inSel) { app.select({ r1: 0, c1: h.c, r2: ROWMAX - 1, c2: h.c }); app.ar = 0; app.ac = h.c; app.afterSelect(); }
    menu([{ t: '잘라내기', fn: () => C.copy(app, true) }, { t: '복사', fn: () => C.copy(app, false) }, { t: '붙여넣기', fn: () => C.paste(app, null) }, '-', { t: '삽입', fn: () => C.insertCols(app, app.rc().c1, app.rc().c2 - app.rc().c1 + 1) }, { t: '삭제', fn: () => C.deleteCols(app, app.rc().c1, app.rc().c2 - app.rc().c1 + 1) }, { t: '내용 지우기', fn: () => C.clear(app, 'contents') }, '-', { t: '열 너비...', fn: () => XL.dlg.sizeDialog(app, 'col') }, { t: '열 너비 자동 맞춤', fn: () => C.autoFit(app, 'col', h.c) }, { t: '숨기기', fn: () => C.hide(app, 'col') }, { t: '숨기기 취소', fn: () => C.unhide(app, 'col') }, '-', { t: '셀 서식...', fn: () => XL.dlg.formatCells(app) }], e.clientX, e.clientY); }
  else if (h.area === 'rowhdr') { const inSel = app.ranges.some(r => h.r >= r.r1 && h.r <= r.r2 && r.c1 === 0 && r.c2 >= COLMAX - 1); if (!inSel) { app.select({ r1: h.r, c1: 0, r2: h.r, c2: COLMAX - 1 }); app.ar = h.r; app.ac = 0; app.afterSelect(); }
    menu([{ t: '잘라내기', fn: () => C.copy(app, true) }, { t: '복사', fn: () => C.copy(app, false) }, { t: '붙여넣기', fn: () => C.paste(app, null) }, '-', { t: '삽입', fn: () => C.insertRows(app, app.rc().r1, app.rc().r2 - app.rc().r1 + 1) }, { t: '삭제', fn: () => C.deleteRows(app, app.rc().r1, app.rc().r2 - app.rc().r1 + 1) }, { t: '내용 지우기', fn: () => C.clear(app, 'contents') }, '-', { t: '행 높이...', fn: () => XL.dlg.sizeDialog(app, 'row') }, { t: '행 높이 자동 맞춤', fn: () => C.autoFit(app, 'row', h.r) }, { t: '숨기기', fn: () => C.hide(app, 'row') }, { t: '숨기기 취소', fn: () => C.unhide(app, 'row') }, '-', { t: '셀 서식...', fn: () => XL.dlg.formatCells(app) }], e.clientX, e.clientY); }
};
/* 인쇄 */
C.print = (app) => {
  const sh = app.sh, wb = app.wb; const ex = sh.extent(); const pa = sh.print.area || { r1: 0, c1: 0, r2: Math.max(0, ex.r), c2: Math.max(0, ex.c) };
  let h = `<html><head><meta charset="utf-8"><title>${esc(wb.fileName || '')}</title><style>@page{size:${sh.print.orient === 'landscape' ? 'A4 landscape' : 'A4'};margin:12mm}body{font-family:'맑은 고딕',sans-serif;margin:0}table{border-collapse:collapse;table-layout:fixed}td{overflow:hidden;white-space:nowrap;padding:0 3px;font-size:11pt;${sh.print.grid ? 'border:1px solid #bbb;' : ''}height:20px}</style></head><body><table>`;
  h += '<colgroup>' + Array.from({ length: pa.c2 - pa.c1 + 1 }, (_, i) => `<col style="width:${sh.colWidth(pa.c1 + i)}px">`).join('') + '</colgroup>';
  const skip = new Set();
  for (let r = pa.r1; r <= pa.r2; r++) { if (sh.rowHeight(r) === 0) continue; h += `<tr style="height:${sh.rowHeight(r)}px">`; for (let c = pa.c1; c <= pa.c2; c++) { if (sh.colWidth(c) === 0 || skip.has(r + ',' + c)) continue; const m = sh.mergeAt(r, c); if (m && (m.r1 !== r || m.c1 !== c)) continue; const d = wb.display(sh, r, c); const st = d.st; let css = ''; const al = st.al.h; css += `text-align:${al && al !== 'general' ? al : d.kind === 'num' ? 'right' : d.kind === 'bool' || d.kind === 'err' ? 'center' : 'left'};`; if (st.font.b) css += 'font-weight:bold;'; if (st.font.i) css += 'font-style:italic;'; if (st.font.u) css += 'text-decoration:underline;'; if (st.fill) css += `background:${st.fill};`; const col = d.color ? ({ Red: '#f00', Blue: '#00f', Green: '#0a0' }[d.color] || d.color) : st.font.c; if (col) css += `color:${col};`; css += `font-size:${st.font.sz}pt;font-family:'${st.font.n}';`; for (const [k, n] of [['l', 'left'], ['r', 'right'], ['t', 'top'], ['b', 'bottom']]) if (st.bd[k]) css += `border-${n}:${/thick|medium/.test(st.bd[k].s) ? 2 : 1}px solid ${st.bd[k].c};`; if (st.al.w) css += 'white-space:normal;'; const span = m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : ''; h += `<td${span} style="${css}">${esc(d.text)}</td>`; } h += '</tr>'; }
  h += '</table></body></html>';
  const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0'; document.body.appendChild(f); f.contentDocument.open(); f.contentDocument.write(h); f.contentDocument.close();
  setTimeout(() => { f.contentWindow.focus(); f.contentWindow.print(); setTimeout(() => f.remove(), 3000); }, 300);
};
})(window.XL = window.XL || {});
