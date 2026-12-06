/* 애플리케이션 핵심: 상태, 선택, 편집, 되돌리기, 파일 */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt, K = XL.K, KR = XL.KR, KC = XL.KC, COLMAX = F.COLMAX, ROWMAX = F.ROWMAX;
const { $, $$, esc, toast } = XL.ui;
const REFCOLORS = ['#4472C4', '#ED7D31', '#70AD47', '#7030A0', '#C00000', '#00B0F0', '#BF8F00'];

class App {
  constructor() {
    this.wb = null; this.sh = null; this.ranges = [{ r1: 0, c1: 0, r2: 0, c2: 0 }]; this.ar = 0; this.ac = 0; this.fr = 0; this.fc = 0;
    this.undoS = []; this.redoS = []; this.editing = false; this.copyRange = null; this.clip = null; this.refHl = []; this.showFormulas = false;
    this.fileHandle = null; this.dirty = false; this.pt = null; this.selObj = null; this.painter = null; this.antsOff = 0;
    this.grid = new XL.Grid(this, $('#gridwrap'), $('#cv'), $('#scroller'), $('#spacer'));
    this.ed = $('#editor'); this.fx = $('#fx'); this.nb = $('#namebox');
    this.bindEditor(); this.bindKeys(); this.bindMisc();
    setInterval(() => { if (this.copyRange) { this.antsOff = (this.antsOff + 1) % 9; this.grid.request(); } }, 120);
  }
  focusGrid() { if (!document.activeElement || !/INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName) || document.activeElement === this.ed) { } $('#scroller').focus({ preventScroll: true }); }
  active() { return { r: this.ar, c: this.ac }; }
  rc() { return this.ranges[this.ranges.length - 1]; }
  /* ---------- 문서 ---------- */
  load(wb, name, handle) {
    this.wb = wb; wb.id = Math.random(); this.fileHandle = handle || null; this.undoS = []; this.redoS = []; this.dirty = false; this.copyRange = null; this.clip = null;
    wb.fileName = name || wb.fileName || '통합 문서1.xlsx';
    $('#welcome').style.display = 'none';
    this.setSheet(wb.active || 0, true); this.updateTitle(); this.updateUndoBtns();
    if (wb.warnings && wb.warnings.length) XL.cmds.showWarnings(this, wb.warnings);
  }
  newDoc() { const wb = XL.newWorkbook(1); wb.fileName = '통합 문서1.xlsx'; this.load(wb, wb.fileName, null); this.fileHandle = null; }
  setSheet(i, noCommit) {
    if (this.editing && !this.canPointNow()) this.commitEdit();
    const wb = this.wb; if (i < 0 || i >= wb.sheets.length) return; if (this.sh && !noCommit) { this.sh.view = { ar: this.ar, ac: this.ac, ranges: this.ranges.map(r => ({ ...r })), sx: this.grid.scrollX, sy: this.grid.scrollY }; }
    this.sh = wb.sheets[i]; wb.active = i; this.selObj = null;
    if (this.editing) { this.grid.invalidate(); } 
    const v = this.sh.view || {}; this.ar = v.ar || 0; this.ac = v.ac || 0; this.fr = this.ar; this.fc = this.ac; this.ranges = v.ranges && v.ranges.length ? v.ranges.map(r => ({ ...r })) : [{ r1: this.ar, c1: this.ac, r2: this.ar, c2: this.ac }];
    this.grid.nCols = 40; this.grid.nRows = 200; this.grid.geoDirty = true; this.grid.rebuild();
    $('#zoom').value = this.sh.zoom; $('#st-zoomval').textContent = this.sh.zoom + '%';
    this.grid.setScroll(v.sx || 0, v.sy || 0); this.grid.onScroll();
    this.renderTabs(); this.renderObjects(); this.afterSelect(); XL.ribbon && XL.ribbon.sync();
  }
  updateTitle() { const n = this.wb ? this.wb.fileName : ''; $('#doctitle').textContent = (n || '') + (this.dirty ? ' •' : '') + ' - 엑셀 도우미'; document.title = (n || '엑셀 도우미') + (this.dirty ? ' *' : ''); }
  markDirty() { this.dirty = true; this.updateTitle(); this.autosaveSoon && this.autosaveSoon(); }
  /* ---------- 되돌리기 ---------- */
  snap() { const s = this.wb.snapshot(); s.sel = { ar: this.ar, ac: this.ac, ranges: this.ranges.map(r => ({ ...r })), si: this.wb.sheets.indexOf(this.sh) }; return s; }
  commit(fn, label) {
    if (this.editing && label !== 'edit') this.commitEdit();
    const s = this.snap();
    try { const r = fn(); this.undoS.push(s); if (this.undoS.length > 60) this.undoS.shift(); this.redoS = []; this.afterChange(); return r === undefined ? true : r; }
    catch (e) { this.wb.restore(s); this.wb.recalc(); this.afterChange(true); if (e && e.message !== 'abort') toast(e.message || String(e), true); return false; }
  }
  afterChange(noDirty) {
    this.wb.recalc(); this.grid.invalidate(); if (!this.wb.sheets.includes(this.sh)) this.sh = this.wb.sheets[Math.min(this.wb.active, this.wb.sheets.length - 1)];
    if (this.sh.filter) XL.applyFilter(this.sh, true);
    this.renderTabs(); this.renderObjects(true); this.afterSelect(true); this.updateUndoBtns(); if (!noDirty) this.markDirty();
  }
  undo() { if (this.editing) { this.cancelEdit(); return; } const s = this.undoS.pop(); if (!s) return; this.redoS.push(this.snap()); this.applySnap(s); }
  redo() { const s = this.redoS.pop(); if (!s) return; this.undoS.push(this.snap()); this.applySnap(s); }
  applySnap(s) {
    this.wb.restore(s); this.wb.recalc(); const si = Math.min(s.sel.si, this.wb.sheets.length - 1); this.sh = this.wb.sheets[si]; this.wb.active = si;
    this.ar = s.sel.ar; this.ac = s.sel.ac; this.ranges = s.sel.ranges; this.fr = this.ar; this.fc = this.ac;
    for (const sh of this.wb.sheets) if (sh.filter) XL.applyFilter(sh, true);
    this.grid.invalidate(); this.renderTabs(); this.renderObjects(true); this.afterSelect(); this.updateUndoBtns(); this.markDirty();
  }
  updateUndoBtns() { $('#qa-undo').disabled = !this.undoS.length; $('#qa-redo').disabled = !this.redoS.length; }
  /* ---------- 선택 ---------- */
  select(rc, add, keepAnchor) {
    const r = { r1: Math.max(0, rc.r1), c1: Math.max(0, rc.c1), r2: Math.min(ROWMAX - 1, rc.r2), c2: Math.min(COLMAX - 1, rc.c2) };
    if (!keepAnchor) { this.ar = rc.r1 === rc.r2 || !add ? Math.min(rc.r1, ROWMAX - 1) : this.ar; }
    if (add) this.ranges.push(r); else if (keepAnchor && this.ranges.length) this.ranges[this.ranges.length - 1] = r; else this.ranges = [r];
    if (!keepAnchor) { this.ar = r.r1; this.ac = r.c1; this.fr = r.r2; this.fc = r.c2; }
  }
  setActive(r, c, extend) {
    r = Math.max(0, Math.min(ROWMAX - 1, r)); c = Math.max(0, Math.min(COLMAX - 1, c));
    if (extend) { this.fr = r; this.fc = c; const g = this.grid.expand({ r1: Math.min(this.ar, r), c1: Math.min(this.ac, c), r2: Math.max(this.ar, r), c2: Math.max(this.ac, c) }); this.ranges[this.ranges.length - 1] = g; }
    else { this.ar = r; this.ac = c; this.fr = r; this.fc = c; const m = this.sh.mergeAt(r, c); this.ranges = [m ? { ...m } : { r1: r, c1: c, r2: r, c2: c }]; }
    this.grid.ensureVisible(extend ? r : r, extend ? c : c); this.afterSelect();
  }
  afterSelect(keepObj) {
    if (!keepObj && typeof keepObj !== 'boolean') { } 
    this.updateNameBox(); this.updateFx(); this.updateStatus(); this.grid.request(); this.updateDvBtn(); XL.ribbon && XL.ribbon.sync && XL.ribbon.sync();
  }
  updateNameBox() {
    if (document.activeElement === this.nb) return;
    const g = this.rc(); const sh = this.sh; let t;
    if (g.r1 === g.r2 && g.c1 === g.c2 || (sh.mergeAt(this.ar, this.ac) && sh.mergeAt(this.ar, this.ac).r1 === g.r1 && sh.mergeAt(this.ar, this.ac).c2 === g.c2 && sh.mergeAt(this.ar, this.ac).r2 === g.r2 && sh.mergeAt(this.ar, this.ac).c1 === g.c1)) t = F.cellName(this.ar, this.ac);
    else if (g.r1 === 0 && g.r2 >= ROWMAX - 1) t = F.colName(g.c1) + ':' + F.colName(g.c2); else if (g.c1 === 0 && g.c2 >= COLMAX - 1) t = (g.r1 + 1) + ':' + (g.r2 + 1); else t = (g.r2 - g.r1 + 1) + 'R × ' + (g.c2 - g.c1 + 1) + 'C';
    this.nb.value = t;
  }
  cellInputText(r, c) {
    const cell = this.sh.get(r, c); if (!cell) return '';
    if (cell.f !== undefined) { const sp = this.sh.spillRanges.get(K(r, c)); return '=' + cell.f; }
    let v = cell.v; if (v === null || v === undefined) return '';
    const st = this.wb.style(cell.s || 0);
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (v instanceof F.XlErr) return v.code;
    if (typeof v === 'number') {
      if (fmt.isDateFmt(st.nf)) { const frac = v % 1 !== 0; const p = fmt.serialToParts(v, this.wb.d1904); if (p) { const d = `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`; return (Math.floor(v) === 0 && frac || (frac && /[hH]/.test(st.nf))) ? ((Math.floor(v) === 0) ? '' : d + ' ') + fmt.format(v, 'hh:mm:ss').text : d; } }
      if (/%/.test(st.nf)) return fmt.numToStr(+(v * 100).toPrecision(12)) + '%';
      return fmt.numToStr(v);
    }
    let s = String(v); if (st.qp || (typeof v === 'string' && (/^[=']/.test(s) || (fmt.parseTyped(s) && st.nf === 'General' && !st.qp && false)))) s = "'" + s; return s;
  }
  updateFx() { if (this.editing) return; const t = this.cellInputText(this.ar, this.ac); this.fx.value = t; this.fxAuto(); }
  fxAuto() { }
  updateStatus() {
    const sh = this.sh, g = this.rc(); const el = $('#st-sum');
    if (g.r1 === g.r2 && g.c1 === g.c2) { el.textContent = ''; return; }
    let n = 0, cnt = 0, sum = 0, mn = Infinity, mx = -Infinity; const r2 = Math.min(g.r2, sh.extent().r), c2 = Math.min(g.c2, sh.extent().c);
    const seen = new Set();
    for (const g2 of this.ranges) for (let r = g2.r1; r <= Math.min(g2.r2, sh.extent().r); r++) { if (sh.hiddenRows.has(r) || sh.filterHidden.has(r)) continue; for (let c = g2.c1; c <= Math.min(g2.c2, sh.extent().c); c++) { const k = K(r, c); if (seen.has(k)) continue; seen.add(k); if (sh.hiddenCols.has(c)) continue; const v = F.getV(sh, r, c); if (v === null) continue; cnt++; if (typeof v === 'number') { n++; sum += v; if (v < mn) mn = v; if (v > mx) mx = v; } } }
    const f = x => fmt.general(+x.toPrecision(12));
    el.textContent = `개수: ${cnt}` + (n ? `    평균: ${f(sum / n)}    합계: ${f(sum)}    최소: ${f(mn)}    최대: ${f(mx)}` : '');
  }
  /* ---------- 시트 탭 ---------- */
  renderTabs() {
    const box = $('#sheettabs'); box.innerHTML = ''; const wb = this.wb; if (!wb) return;
    wb.sheets.forEach((s, i) => {
      const d = document.createElement('div'); d.className = 'stab' + (s === this.sh ? ' on' : '') + (s.state && s.state !== 'visible' ? ' hid' : ''); d.textContent = s.name; d.draggable = true; d.dataset.i = i;
      if (s.tabColor) { const t = document.createElement('i'); t.className = 'tc'; t.style.background = s.tabColor; d.appendChild(t); }
      d.onclick = () => { if (s !== this.sh) this.setSheet(i); };
      d.ondblclick = () => XL.cmds.renameSheet(this, i);
      d.oncontextmenu = e => { e.preventDefault(); XL.cmds.sheetMenu(this, i, e); };
      d.ondragstart = e => { e.dataTransfer.setData('text/x-sheet', String(i)); };
      d.ondragover = e => { e.preventDefault(); d.classList.add('drop'); }; d.ondragleave = () => d.classList.remove('drop');
      d.ondrop = e => { e.preventDefault(); d.classList.remove('drop'); const from = +e.dataTransfer.getData('text/x-sheet'); if (!isNaN(from) && from !== i) XL.cmds.moveSheet(this, from, i); };
      box.appendChild(d);
    });
    const on = $('.stab.on', box); if (on) on.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
  /* ---------- 편집 ---------- */
  beginEdit(keep, ch, fromFx) {
    if (!this.wb || this.editing) return;
    const sh = this.sh; if (sh.protected) { }
    const r = this.ar, c = this.ac; const m = sh.mergeAt(r, c); const rr = m ? m.r1 : r, cc = m ? m.c1 : c;
    this.editSheet = sh; this.editR = rr; this.editC = cc; this.editing = true; this.editSrc = fromFx ? 'fx' : 'cell'; this.pt = null; this.editMode = keep || fromFx ? 'edit' : 'enter';
    let text = ch !== undefined ? ch : (keep || fromFx ? this.cellInputText(rr, cc) : '');
    if (ch === undefined && !keep && !fromFx) text = '';
    this.grid.ensureVisible(rr, cc);
    const ed = this.ed; ed.value = text; this.fx.value = text; ed.style.display = 'block'; this.placeEditor();
    const st = this.wb.style((sh.get(rr, cc) || {}).s || 0);
    if (fromFx) { this.fx.focus(); } else { ed.focus(); }
    const L = text.length; (fromFx ? this.fx : ed).setSelectionRange(L, L);
    this.updateEditAux(); this.grid.request();
  }
  placeEditor() {
    const ed = this.ed; const sh = this.editSheet; if (!this.editing) return; const z = this.grid.z; const q = this.grid.cellRect(this.editR, this.editC);
    const cell = sh.get(this.editR, this.editC); const st = this.wb.style(cell ? cell.s || 0 : 0);
    ed.style.font = this.grid.font(st, z); ed.style.color = st.font.c || '#000';
    ed.classList.toggle('wrap', !!st.al.w);
    const g = this.grid; let w = Math.max(q.w, 20), h = Math.max(q.h, 18);
    // 내용 길이에 맞춰 너비/높이 확장
    const cv = document.createElement('canvas').getContext('2d'); cv.font = ed.style.font; const lines = ed.value.split('\n'); const tw = Math.max(...lines.map(l => cv.measureText(l).width)) + 18;
    const wrapW = g.W - q.x - 4; if (st.al.w) { w = q.w; const need = this.grid.wrapLines(cv, ed.value, w - 8).length * (st.font.sz * 4 / 3 * z * 1.25) + 4; h = Math.max(h, need); } else { w = Math.min(Math.max(w, tw), Math.max(q.w, wrapW)); h = Math.max(h, lines.length * st.font.sz * 4 / 3 * z * 1.25 + 4); }
    ed.style.left = q.x + 'px'; ed.style.top = q.y + 'px'; ed.style.width = w + 'px'; ed.style.height = h + 'px';
    const al = st.al.h; ed.style.textAlign = al === 'center' ? 'center' : al === 'right' ? 'right' : 'left';
  }
  editText() { return this.editSrc === 'fx' ? this.fx.value : this.ed.value; }
  setEditText(t, caret) { this.ed.value = t; this.fx.value = t; const el = this.editSrc === 'fx' ? this.fx : this.ed; if (caret !== undefined) el.setSelectionRange(caret, caret); this.placeEditor(); this.updateEditAux(); }
  bindEditor() {
    const onInput = src => () => {
      if (!this.editing) { if (src === 'fx') this.beginEdit(true, undefined, true); return; }
      const v = src === 'fx' ? this.fx.value : this.ed.value; this.editSrc = src; if (src === 'fx') this.ed.value = v; else this.fx.value = v; this.pt = null;
      this.placeEditor(); this.updateEditAux(); this.editMode = this.editMode;
    };
    this.ed.addEventListener('input', onInput('cell')); this.fx.addEventListener('input', onInput('fx'));
    this.fx.addEventListener('focus', () => { if (!this.editing) this.beginEdit(true, undefined, true); });
    this.fx.addEventListener('mousedown', () => { if (this.editing && this.editSrc !== 'fx') { this.editSrc = 'fx'; } });
    this.ed.addEventListener('mousedown', () => { this.editSrc = 'cell'; this.editMode = 'edit'; });
    for (const el of [this.ed, this.fx]) {
      el.addEventListener('keydown', e => this.editKey(e, el));
      el.addEventListener('keyup', e => { if (this.editing) this.updateEditAux(true); });
      el.addEventListener('click', () => { if (this.editing) this.updateEditAux(true); });
    }
    $('#fx-expand').onclick = () => { this.fx.classList.toggle('big'); $('#fx-expand').textContent = this.fx.classList.contains('big') ? '⌃' : '⌄'; };
    $('#fx-btn').onclick = () => XL.cmds.insertFunction(this);
    this.nb.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); this.gotoText(this.nb.value); this.nb.blur(); this.focusGrid(); } else if (e.key === 'Escape') { this.nb.blur(); this.updateNameBox(); this.focusGrid(); } });
    this.nb.addEventListener('focus', () => this.nb.select()); this.nb.addEventListener('blur', () => this.updateNameBox());
  }
  gotoText(t) {
    t = t.trim(); if (!t) return; const wb = this.wb;
    const nm = [...wb.names.values()].find(n => n.name.toLowerCase() === t.toLowerCase());
    let p = F.parseRef(nm ? nm.ref : t);
    if (!p) { toast('참조가 올바르지 않습니다: ' + t, true); return; }
    if (p.sheet) { const s = wb.sheetByName(p.sheet); if (s && s !== this.sh) this.setSheet(wb.sheets.indexOf(s)); }
    const rc = { r1: p.kind === 'col' ? 0 : p.r1, c1: p.kind === 'row' ? 0 : p.c1, r2: p.kind === 'col' ? ROWMAX - 1 : p.r2, c2: p.kind === 'row' ? COLMAX - 1 : p.c2 };
    this.ar = rc.r1; this.ac = rc.c1; this.fr = rc.r2; this.fc = rc.c2; this.ranges = [rc]; this.grid.ensureVisible(rc.r1, rc.c1); this.afterSelect();
  }
  canPointNow() {
    if (!this.editing) return false; const t = this.editText(); if (t[0] !== '=') return false;
    const el = this.editSrc === 'fx' ? this.fx : this.ed; if (el.selectionStart !== el.selectionEnd) return false;
    const pos = el.selectionStart; if (this.pt && this.pt.end === pos) return true;
    const before = t.slice(0, pos).replace(/\s+$/, ''); if (!before) return false;
    return /[=(,+\-*/^&<>;{:%@ ]$/.test(before) && !/%$/.test(before) || /^=$/.test(before);
  }
  pointRefText(rc) {
    const sh = this.sh; let s = (sh !== this.editSheet ? F.sheetPrefix(sh.name) : '');
    const a = F.cellName(rc.r1, rc.c1); if (rc.r1 === rc.r2 && rc.c1 === rc.c2) return s + a; return s + a + ':' + F.cellName(rc.r2, rc.c2);
  }
  pointSet(rc) {
    const el = this.editSrc === 'fx' ? this.fx : this.ed; const t = this.editText(); let st, en;
    if (this.pt && this.pt.end === el.selectionStart) { st = this.pt.start; en = this.pt.end; } else { st = en = el.selectionStart; }
    const ref = this.pointRefText(rc); const nt = t.slice(0, st) + ref + t.slice(en);
    this.setEditText(nt, st + ref.length); this.pt = { start: st, end: st + ref.length, r0: rc.r1, c0: rc.c1, cur: { r: rc.r2, c: rc.c2 }, sheet: this.sh };
    this.updateEditAux(true);
  }
  pointClick(r, c, e) {
    if (!this.canPointNow()) return false; const m = this.sh.mergeAt(r, c);
    if (this.pt && this.pt.end === (this.editSrc === 'fx' ? this.fx : this.ed).selectionStart && e.shiftKey) { const p = this.pt; this.pointSet({ r1: Math.min(p.r0, r), c1: Math.min(p.c0, c), r2: Math.max(p.r0, r), c2: Math.max(p.c0, c) }); return true; }
    this.pt = null; this.pointSet(m || { r1: r, c1: c, r2: r, c2: c }); return true;
  }
  pointDrag(r, c) { const p = this.pt; if (!p) return; this.pointSet({ r1: Math.min(p.r0, r), c1: Math.min(p.c0, c), r2: Math.max(p.r0, r), c2: Math.max(p.c0, c) }); }
  pointEnd() { (this.editSrc === 'fx' ? this.fx : this.ed).focus(); }
  pointMove(dr, dc, shift) {
    let p = this.pt; const g = this.grid;
    if (!p) { const r0 = this.ar + dr, c0 = this.ac + dc; this.pt = null; this.pointSet({ r1: Math.max(0, r0), c1: Math.max(0, c0), r2: Math.max(0, r0), c2: Math.max(0, c0) }); this.pt.r0 = Math.max(0, r0); this.pt.c0 = Math.max(0, c0); g.ensureVisible(this.pt.r0, this.pt.c0); return; }
    if (shift) { p.cur = { r: Math.max(0, p.cur.r + dr), c: Math.max(0, p.cur.c + dc) }; } else { p.r0 = Math.max(0, p.cur.r + dr); p.c0 = Math.max(0, p.cur.c + dc); p.cur = { r: p.r0, c: p.c0 }; }
    const rc = { r1: Math.min(p.r0, p.cur.r), c1: Math.min(p.c0, p.cur.c), r2: Math.max(p.r0, p.cur.r), c2: Math.max(p.c0, p.cur.c) };
    const keep = { r0: p.r0, c0: p.c0, cur: p.cur }; this.pointSet(rc); Object.assign(this.pt, keep); g.ensureVisible(p.cur.r, p.cur.c);
  }
  editKey(e, el) {
    if (!this.editing) { if (el === this.fx && (e.key === 'Escape')) { el.blur(); this.focusGrid(); } return; }
    const k = e.key;
    // 자동완성 목록
    if (this.fnListOpen()) { if (k === 'ArrowDown' || k === 'ArrowUp') { e.preventDefault(); this.fnListMove(k === 'ArrowDown' ? 1 : -1); return; } if (k === 'Tab' || (k === 'Enter' && this.fnSel >= 0)) { e.preventDefault(); this.fnAccept(); return; } if (k === 'Escape') { this.fnListHide(); e.preventDefault(); return; } }
    if (k === 'Enter') { e.preventDefault(); if (e.altKey) { const s = el.selectionStart; el.setRangeText('\n', s, el.selectionEnd, 'end'); el.dispatchEvent(new Event('input')); return; } const fill = e.ctrlKey || e.metaKey; this.commitEdit(fill ? 'stay' : e.shiftKey ? 'up' : 'down', fill); return; }
    if (k === 'Tab') { e.preventDefault(); this.commitEdit(e.shiftKey ? 'left' : 'right'); return; }
    if (k === 'Escape') { e.preventDefault(); this.cancelEdit(); return; }
    if (k === 'F2') { e.preventDefault(); this.editMode = this.editMode === 'edit' ? 'enter' : 'edit'; this.ed.focus(); this.updateEditAux(); return; }
    if (k === 'F4') { e.preventDefault(); this.toggleAbs(el); return; }
    if (/^Arrow/.test(k) && !e.altKey) {
      const isFx = el === this.fx;
      const point = this.editMode === 'enter' && this.editText()[0] === '=' && (this.pt && this.pt.end === el.selectionStart || this.canPointNow());
      if (point && !e.ctrlKey) { e.preventDefault(); this.pointMove(k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : 0, k === 'ArrowRight' ? 1 : k === 'ArrowLeft' ? -1 : 0, e.shiftKey); return; }
      if (this.editMode === 'enter' && !isFx && this.editText()[0] !== '=' && (k === 'ArrowUp' || k === 'ArrowDown' || k === 'ArrowLeft' || k === 'ArrowRight') && !e.ctrlKey) { e.preventDefault(); this.commitEdit({ ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right' }[k]); return; }
      if (this.editMode === 'enter' && this.editText()[0] === '=' && !point && !isFx) { this.editMode = 'edit'; }
    }
    if (k === 'PageUp' || k === 'PageDown') { e.preventDefault(); this.commitEdit(k === 'PageUp' ? 'pgup' : 'pgdn'); return; }
    if (e.ctrlKey && k === ' ') e.preventDefault();
    if (e.ctrlKey && (k === 'z' || k === 'Z')) { e.preventDefault(); this.cancelEdit(); return; }
  }
  toggleAbs(el) {
    const t = this.editText(); const pos = el.selectionStart; const refs = F.refsIn(t.slice(1)).map(x => ({ s: x.s + 1, e: x.e + 1, t: x })); let hit = refs.find(x => pos >= x.s && pos <= x.e); if (!hit) return;
    const tk = hit.t; const a = tk.a ? tk.a.slice() : [0, 0, 0, 0]; const [ar1, ac1] = [a[0], a[1]]; const nxt = (ar1 && ac1) ? [0, 1] : (!ar1 && ac1) ? [0, 0] : (!ar1 && !ac1) ? [1, 0] : [1, 1];
    const n = Object.assign({}, tk); n.a = [nxt[0], nxt[1], nxt[0], nxt[1]];
    const nt = t.slice(0, hit.s) + F.refToStr(n) + t.slice(hit.e); this.setEditText(nt, hit.s + F.refToStr(n).length);
  }
  cancelEdit() { if (!this.editing) return; this.editing = false; this.pt = null; this.ed.style.display = 'none'; this.refHl = []; this.fnListHide(); $('#fnhint').style.display = 'none'; if (this.editSheet !== this.sh) { this.setSheet(this.wb.sheets.indexOf(this.editSheet)); } this.updateFx(); this.grid.request(); this.focusGrid(); }
  commitEdit(move, fillAll) {
    if (!this.editing) return true;
    let text = this.editText(); const sh = this.editSheet, r = this.editR, c = this.editC;
    if (text[0] === '=' && text.length > 1) { let d = 0, q = false; for (const ch of text) { if (ch === '"') q = !q; else if (!q) { if (ch === '(') d++; else if (ch === ')') d--; } } if (d > 0 && !q) text += ')'.repeat(d); }
    if (this.editSheet !== this.sh) this.setSheet(this.wb.sheets.indexOf(this.editSheet), true);
    this.editing = false; this.pt = null; this.ed.style.display = 'none'; this.refHl = []; this.fnListHide(); $('#fnhint').style.display = 'none';
    const old = this.cellInputText(r, c); let ok = true;
    if (text !== old) ok = this.applyInput(sh, r, c, text, fillAll);
    else if (fillAll) ok = this.applyInput(sh, r, c, text, true);
    this.updateFx(); this.grid.request(); this.focusGrid();
    if (move) this.moveAfterEnter(move);
    return ok;
  }
  applyInput(sh, r, c, text, fillAll) {
    // 데이터 유효성
    const dv = XL.dvAt(sh, r, c);
    if (dv && text !== '' && text[0] !== '=') {
      const p = this.wb.parseInput(text); const val = p ? p.v : null;
      if (!XL.dvCheck(sh, dv, r, c, val)) {
        const msg = dv.err || '입력한 값이 잘못되었습니다.\n이 셀에 입력할 수 있는 값은 제한되어 있습니다.';
        if (dv.errStyle === 'stop' || !dv.errStyle) { XL.ui.dialog({ title: dv.errTitle || 'Microsoft Excel', html: `<div style="white-space:pre-wrap;max-width:380px">${esc(msg)}</div>`, buttons: [{ text: '다시 시도', ok: true, cb: () => { setTimeout(() => { this.ar = r; this.ac = c; this.beginEdit(false, text); }, 0); } }, { text: '취소' }] }); return false; }
        else { XL.ui.dialog({ title: dv.errTitle || 'Microsoft Excel', html: `<div style="white-space:pre-wrap;max-width:380px">${esc(msg)}<br><br>계속하시겠습니까?</div>`, buttons: [{ text: '예', ok: true, cb: () => { this.commit(() => this.writeInput(sh, r, c, text, fillAll), 'edit'); } }, { text: '아니요' }] }); return false; }
      }
    }
    return this.commit(() => this.writeInput(sh, r, c, text, fillAll), 'edit');
  }
  writeInput(sh, r, c, text, fillAll) {
    const wb = this.wb; const cells = [{ r, c }];
    if (fillAll) { cells.length = 0; for (const g of this.ranges) for (let rr = g.r1; rr <= g.r2; rr++) for (let cc = g.c1; cc <= g.c2; cc++) cells.push({ r: rr, c: cc }); }
    for (const x of cells.slice(0, 200000)) { const m = sh.mergeAt(x.r, x.c); if (m && (m.r1 !== x.r || m.c1 !== x.c)) continue; try { const t = (fillAll && text[0] === '=' && (x.r !== r || x.c !== c)) ? '=' + F.translate(text.slice(1), x.r - r, x.c - c) : text; wb.setInput(sh, x.r, x.c, t); } catch (e) { if (e instanceof F.ParseErr || /Parse|수식|syntax/i.test(e.message)) throw new Error('입력한 수식에 오류가 있습니다.\n' + (e.message || '')); throw e; } this.autoRow(sh, x.r); }
  }
  autoRow(sh, r) {
    if (sh.rowH.has(r) && !sh.rowAuto.has(r)) return; let maxL = 1; const ex = sh.extent(); const z = 1;
    let any = false; const ctx = (this._mc || (this._mc = document.createElement('canvas').getContext('2d')));
    for (let c = 0; c <= ex.c; c++) { const cell = sh.get(r, c); if (!cell) continue; const st = this.wb.style(cell.s || 0); if (!st.al.w && !(typeof cell.v === 'string' && /\n/.test(cell.v) && false)) continue; any = true; const d = this.wb.display(sh, r, c); ctx.font = this.grid.font(st, 1); const m = sh.mergeAt(r, c); const w = (m ? (this.grid.colLeft(m.c2 + 1) - this.grid.colLeft(m.c1)) : sh.colWidth(c)) - 6; const n = this.grid.wrapLines(ctx, d.text, w).length; const hh = n * st.font.sz * 4 / 3 * 1.25 + 4; if (hh > maxL) maxL = hh; }
    if (any) { const h = Math.max(sh.defRowH, Math.ceil(maxL)); if (h !== sh.rowHeight(r)) { sh.rowH.set(r, h); sh.rowAuto.add(r); } }
    else if (sh.rowAuto.has(r)) { sh.rowH.delete(r); sh.rowAuto.delete(r); }
  }
  moveAfterEnter(dir) {
    const g = this.rc(); let r = this.ar, c = this.ac; const multi = this.ranges.length === 1 && (g.r1 !== g.r2 || g.c1 !== g.c2) && !this.sh.mergeAt(this.ar, this.ac);
    const m = this.sh.mergeAt(r, c); if (m) { if (dir === 'down') r = m.r2; if (dir === 'right') c = m.c2; }
    if (dir === 'stay') { this.afterSelect(); return; }
    if (multi && (dir === 'down' || dir === 'up' || dir === 'right' || dir === 'left')) { // 선택 범위 안에서 이동
      let nr = r, nc = c; if (dir === 'down') nr++; if (dir === 'up') nr--; if (dir === 'right') nc++; if (dir === 'left') nc--;
      if (dir === 'down' || dir === 'up') { if (nr > g.r2) { nr = g.r1; nc = c + 1; if (nc > g.c2) nc = g.c1; } if (nr < g.r1) { nr = g.r2; nc = c - 1; if (nc < g.c1) nc = g.c2; } }
      else { if (nc > g.c2) { nc = g.c1; nr = r + 1; if (nr > g.r2) nr = g.r1; } if (nc < g.c1) { nc = g.c2; nr = r - 1; if (nr < g.r1) nr = g.r2; } }
      this.ar = nr; this.ac = nc; this.fr = nr; this.fc = nc; this.grid.ensureVisible(nr, nc); this.afterSelect(); return;
    }
    if (dir === 'down') r++; else if (dir === 'up') r--; else if (dir === 'right') c++; else if (dir === 'left') c--; else if (dir === 'pgdn') r += 20; else if (dir === 'pgup') r -= 20;
    if (this.tabStart !== undefined && (dir === 'down') && this.tabStart !== null) { c = this.tabStart; this.tabStart = null; }
    if (dir === 'right') { if (this.tabStart === undefined || this.tabStart === null) this.tabStart = this.ac; } else if (dir !== 'down') this.tabStart = null;
    this.setActive(r, c);
  }
  /* 수식 편집 보조: 참조 강조, 함수 힌트, 자동완성 */
  updateEditAux(fromCaret) {
    const t = this.editText(); const hl = [];
    if (t[0] === '=') {
      let i = 0; F.refsIn(t.slice(1)).forEach(tk => { const sh = tk.sheet ? this.wb.sheetByName(tk.sheet) : this.editSheet; if (sh !== this.sh) return; if (tk.kind === 'bad') return; const rc = { r1: tk.kind === 'col' ? 0 : tk.r1, c1: tk.kind === 'row' ? 0 : tk.c1, r2: tk.kind === 'col' ? ROWMAX - 1 : tk.r2, c2: tk.kind === 'row' ? COLMAX - 1 : tk.c2 }; hl.push({ rc, color: REFCOLORS[i++ % REFCOLORS.length] }); });
    }
    this.refHl = hl; this.grid.request();
    this.updateFnHelp(t);
  }
  tokenAtCaret(t, pos) { const m = /[A-Za-z_][A-Za-z0-9_.]*$/.exec(t.slice(0, pos)); return m ? { s: pos - m[0].length, w: m[0] } : null; }
  updateFnHelp(t) {
    const hint = $('#fnhint'); const el = this.editSrc === 'fx' ? this.fx : this.ed; const pos = el.selectionStart;
    if (t[0] !== '=') { hint.style.display = 'none'; this.fnListHide(); return; }
    // 가장 안쪽의 열린 함수 찾기
    let depth = 0, inStr = false, stack = []; for (let i = 1; i < pos; i++) { const ch = t[i]; if (ch === '"') inStr = !inStr; if (inStr) continue; if (ch === '(') { const m = /([A-Za-z_][A-Za-z0-9_.]*)$/.exec(t.slice(0, i)); stack.push({ name: m ? m[1].toUpperCase() : '', args: 0 }); } else if (ch === ')') stack.pop(); else if (ch === ',' && stack.length) stack[stack.length - 1].args++; }
    const top = stack[stack.length - 1]; const tk = this.tokenAtCaret(t, pos);
    const q = this.grid.cellRect(this.editR, this.editC);
    if (top && XL.fnHelp[top.name]) { const h = XL.fnHelp[top.name]; let syn = esc(h.syntax || top.name + '(...)'); const open = syn.indexOf('('); const parts = syn.slice(open + 1, syn.lastIndexOf(')')).split(/[,;]/); if (parts.length > 1 || parts[0]) { syn = syn.slice(0, open + 1) + parts.map((p, i) => i === Math.min(top.args, parts.length - 1) ? `<b>${p}</b>` : p).join(', ') + ')'; } hint.innerHTML = syn; hint.style.display = 'block'; hint.style.left = q.x + 'px'; hint.style.top = (q.y + q.h + 24 > this.grid.H ? q.y - 26 : q.y + q.h + (this.ed.offsetHeight - q.h) + 2) + 'px'; } else hint.style.display = 'none';
    if (tk && tk.w.length >= 1 && this.editMode !== 'nolist' && /[=(,+\-*/^&<>;{ ]$/.test(t.slice(0, tk.s)) || (tk && tk.s === 1)) {
      const w = tk.w.toUpperCase(); const names = XL.fnNames().filter(n => n.startsWith(w) && !n.startsWith('_')).slice(0, 40);
      if (names.length && !(names.length === 1 && names[0] === w && t[pos] === '(')) { this.fnShow(names, q, tk); return; }
    }
    this.fnListHide();
  }
  fnListOpen() { return $('#fnlist').style.display === 'block'; }
  fnShow(names, q, tk) {
    const l = $('#fnlist'); l.innerHTML = names.map((n, i) => `<div data-n="${n}" title="${esc((XL.fnHelp[n] || {}).desc || '')}">${esc(n)}</div>`).join(''); this.fnSel = -1; this.fnTok = tk;
    l.style.display = 'block'; l.style.left = q.x + 'px'; l.style.top = (q.y + q.h + 26) + 'px'; if (parseInt(l.style.top) + 200 > this.grid.H) l.style.top = Math.max(0, q.y - 200) + 'px';
    l.onmousedown = e => { e.preventDefault(); const n = e.target.dataset && e.target.dataset.n; if (n) { this.fnSel = names.indexOf(n); this.fnAccept(); } };
  }
  fnListHide() { const l = $('#fnlist'); l.style.display = 'none'; this.fnSel = -1; }
  fnListMove(d) { const items = $$('#fnlist div'); if (!items.length) return; this.fnSel = (this.fnSel + d + items.length) % items.length; items.forEach((x, i) => x.classList.toggle('on', i === this.fnSel)); items[this.fnSel].scrollIntoView({ block: 'nearest' }); }
  fnAccept() { const items = $$('#fnlist div'); const it = items[Math.max(0, this.fnSel)]; if (!it) return; const n = it.dataset.n; const t = this.editText(); const tk = this.fnTok; const el = this.editSrc === 'fx' ? this.fx : this.ed; const pos = el.selectionStart; const nt = t.slice(0, tk.s) + n + '(' + t.slice(pos); this.fnListHide(); this.setEditText(nt, tk.s + n.length + 1); this.pt = null; }
  /* ---------- 객체(차트/그림) ---------- */
  objPos(o) {
    const sh = this.sh, g = this.grid, z = g.z, a = o.anchor; const x0 = g.colLeft(a.c) + (a.dx || 0), y0 = g.rowTop(a.r) + (a.dy || 0);
    const xf = this.sh.freeze.c ? g.fw : 0, yf = g.fh;
    const x = a.c < sh.freeze.c ? x0 * z : (g.fw * z) + (x0 - g.scrollX) * z, y = a.r < sh.freeze.r ? y0 * z : (g.fh * z) + (y0 - g.scrollY) * z;
    return { x, y, w: a.w * z, h: a.h * z };
  }
  onViewChange() { this.renderObjects(false); if (this.editing) this.placeEditor(); this.updateDvBtn(); }
  renderObjects(full) {
    const ov = $('#ov'); const sh = this.sh; if (!sh) return; const g = this.grid;
    ov.style.left = g.HW + 'px'; ov.style.top = g.HH + 'px';
    const objs = sh.charts.map(o => ({ o, t: 'chart' })).concat(sh.images.map(o => ({ o, t: 'img' })));
    if (!this._objEls) this._objEls = new Map();
    const keep = new Set();
    for (const { o, t } of objs) {
      let el = this._objEls.get(o);
      if (!el || el.parentNode !== ov) {
        el = document.createElement('div'); el.className = 'obj'; this._objEls.set(o, el); const rz = document.createElement('i'); rz.className = 'rz'; el.appendChild(rz); const body = document.createElement('div'); body.style.cssText = 'position:absolute;inset:0;overflow:hidden'; el.insertBefore(body, rz); el._body = body;
        this.bindObj(el, o, t); ov.appendChild(el); full = true; el._dirty = true;
      }
      keep.add(o); const p = this.objPos(o); el.style.left = p.x + 'px'; el.style.top = p.y + 'px'; el.style.width = p.w + 'px'; el.style.height = p.h + 'px'; el.style.zIndex = 1;
      el.classList.toggle('sel', this.selObj === o);
      if (t === 'chart' && (full || el._dirty || el._w !== Math.round(o.anchor.w) || el._h !== Math.round(o.anchor.h))) { el._body.innerHTML = XL.chart.render(o, sh, Math.round(o.anchor.w), Math.round(o.anchor.h)); el._w = Math.round(o.anchor.w); el._h = Math.round(o.anchor.h); el._dirty = false; const sv = el._body.firstChild; if (sv && sv.setAttribute) { sv.setAttribute('width', '100%'); sv.setAttribute('height', '100%'); sv.setAttribute('preserveAspectRatio', 'none'); } }
      if (t === 'img' && el._src !== o.data) { el._body.innerHTML = `<img src="data:${o.mime};base64,${o.data}" draggable="false">`; el._src = o.data; }
    }
    for (const [o, el] of this._objEls) if (!keep.has(o)) { el.remove(); this._objEls.delete(o); }
  }
  bindObj(el, o, t) {
    el.addEventListener('mousedown', e => {
      if (e.button === 2) { this.selObj = o; this.renderObjects(); return; }
      e.stopPropagation(); if (this.editing) this.commitEdit(); this.selObj = o; this.renderObjects(); const resize = e.target.classList.contains('rz');
      const sx = e.clientX, sy = e.clientY, a0 = { ...o.anchor }; const g = this.grid; const z = g.z; const abs0 = { x: g.colLeft(a0.c) + a0.dx, y: g.rowTop(a0.r) + a0.dy }; let moved = false; const snap = this.snap();
      const mv = ev => { const dx = (ev.clientX - sx) / z, dy = (ev.clientY - sy) / z; if (Math.abs(ev.clientX - sx) + Math.abs(ev.clientY - sy) > 3) moved = true; if (!moved) return;
        if (resize) { o.anchor.w = Math.max(40, a0.w + dx); o.anchor.h = Math.max(30, a0.h + dy); }
        else { const nx = Math.max(0, abs0.x + dx), ny = Math.max(0, abs0.y + dy); const c = g.colAt(nx), r = g.rowAt(ny); o.anchor.c = c; o.anchor.r = r; o.anchor.dx = nx - g.colLeft(c); o.anchor.dy = ny - g.rowTop(r); }
        this.renderObjects(); };
      const up = () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); if (moved) { this.undoS.push(snap); this.redoS = []; this.updateUndoBtns(); this.markDirty(); } };
      window.addEventListener('mousemove', mv); window.addEventListener('mouseup', up);
    });
    el.addEventListener('dblclick', () => { if (t === 'chart') XL.cmds.chartDialog(this, o); });
    el.addEventListener('contextmenu', e => { e.preventDefault(); e.stopPropagation(); this.selObj = o; this.renderObjects(); XL.ui.menu([t === 'chart' ? { t: '차트 편집...', fn: () => XL.cmds.chartDialog(this, o) } : { t: '(그림)', dis: true }, '-', { t: '삭제', k: 'Del', fn: () => this.deleteObj() }], e.clientX, e.clientY); });
  }
  objDeselect() { if (this.selObj) { this.selObj = null; this.renderObjects(); } }
  deleteObj() { const o = this.selObj; if (!o) return; this.commit(() => { this.sh.charts = this.sh.charts.filter(x => x !== o); this.sh.images = this.sh.images.filter(x => x !== o); this.selObj = null; }); }
  /* ---------- DV 목록 버튼 / 툴팁 ---------- */
  updateDvBtn() {
    const b = $('#dvbtn'); if (this.editing) { b.style.display = 'none'; return; } const dv = this.sh && XL.dvAt(this.sh, this.ar, this.ac);
    if (!dv || dv.type !== 'list' || dv.noDrop || dv.showDrop === false) { b.style.display = 'none'; return; }
    const q = this.grid.cellRect(this.ar, this.ac); if (q.x + q.w < this.grid.HW || q.y + q.h < this.grid.HH || q.x > this.grid.W || q.y > this.grid.H) { b.style.display = 'none'; return; }
    b.style.display = 'block'; b.style.left = (q.x + q.w - 19) + 'px'; b.style.top = (q.y + Math.max(0, (q.h - 18) / 2)) + 'px';
    b.onmousedown = e => { e.preventDefault(); e.stopPropagation(); const items = XL.dvList(this.sh, dv, this.ar, this.ac); const rc = b.getBoundingClientRect(); XL.ui.menu(items.slice(0, 300).map(t => ({ t, fn: () => this.applyInput(this.sh, this.ar, this.ac, t) })), rc.left - 100, rc.bottom, { minWidth: 120 }); };
  }
  showTip(msg, e) { const t = $('#tip'); if (!msg) { t.style.display = 'none'; return; } const r = $('#gridwrap').getBoundingClientRect(); t.textContent = msg; t.style.display = 'block'; t.style.left = (e.clientX - r.left + 14) + 'px'; t.style.top = (e.clientY - r.top + 14) + 'px'; }
  onHover(h, e) {
    if (!h || h.area !== 'cell') { if (!this.dragTip) $('#tip').style.display = 'none'; return; }
    const sh = this.sh; const k = K(h.r, h.c); let msg = null;
    const note = sh.notes.get(k); if (note) msg = (note.author ? note.author + ':\n' : '') + note.text;
    const lk = sh.links.get(k); if (!msg && lk) msg = (lk.tip || lk.url || ('#' + lk.loc)) + '\nCtrl+클릭하여 이동';
    if (msg) this.showTip(msg, e); else if (!this.grid.mode) $('#tip').style.display = 'none';
    this._hover = h;
  }
  setZoom(z) { z = Math.max(25, Math.min(300, Math.round(z / 5) * 5)); this.sh.zoom = z; $('#zoom').value = z; $('#st-zoomval').textContent = z + '%'; const g = this.grid; g.invalidate(); g.rebuild(); g.onScroll(); this.renderObjects(true); if (this.editing) this.placeEditor(); this.updateDvBtn(); }
  /* ---------- 파일 ---------- */
  async openBuffer(buf, name, handle) {
    const ext = (name.match(/\.([^.]+)$/) || [])[1] || ''; let wb;
    try {
      const e = ext.toLowerCase();
      if (e === 'xls') wb = await XL.io.readXls(buf, name);
      else if (e === 'csv' || e === 'tsv' || e === 'txt') wb = XL.io.readCsv(buf, name);
      else { const u8 = new Uint8Array(buf); if (u8[0] === 0xD0 && u8[1] === 0xCF) wb = await XL.io.readXls(buf, name); else wb = await XL.io.readXlsx(buf, name); }
    } catch (err) { console.error(err); XL.ui.alertBox('파일을 열 수 없습니다.\n\n' + (err.message || err), '열기 오류'); return false; }
    const e = ext.toLowerCase(); if (e === 'csv' || e === 'tsv' || e === 'txt') { wb.sourceCsv = true; }
    if (e === 'xls') { wb.fileName = name.replace(/\.xls$/i, '.xlsx'); handle = null; }
    this.load(wb, wb.fileName || name, (e === 'xlsx' || e === 'xlsm') ? handle : null); if (e === 'xlsm') toast('매크로(VBA)는 유지되지 않으며 .xlsx로 저장됩니다.'); return true;
  }
  async openFile() {
    if (!(await this.confirmDiscard())) return;
    if (window.showOpenFilePicker) {
      try { const [h] = await showOpenFilePicker({ types: [{ description: '스프레드시트', accept: { 'application/vnd.ms-excel': ['.xls', '.xlsx', '.xlsm', '.csv', '.tsv', '.txt'] } }] }); const f = await h.getFile(); await this.openBuffer(await f.arrayBuffer(), f.name, h); } catch (e) { if (e.name !== 'AbortError') toast('열기 실패: ' + e.message, true); }
    } else $('#fileIn').click();
  }
  async confirmDiscard() { if (!this.dirty) return true; return await XL.ui.confirmBox('저장하지 않은 변경 내용이 있습니다.\n저장하지 않고 계속하시겠습니까?', '저장 안 함', '취소'); }
  async buildBlob() { return XL.io.writeXlsx(this.wb); }
  async save(as) {
    if (this.editing) this.commitEdit();
    let blob; try { blob = await this.buildBlob(); } catch (e) { console.error(e); XL.ui.alertBox('저장 중 오류가 발생했습니다.\n' + e.message); return false; }
    let name = this.wb.fileName || '통합 문서1.xlsx'; if (!/\.xlsx$/i.test(name)) name = name.replace(/\.[^.]+$/, '') + '.xlsx';
    if (!as && this.fileHandle) { try { const w = await this.fileHandle.createWritable(); await w.write(blob); await w.close(); this.afterSaved(name); return true; } catch (e) { if (e.name === 'AbortError') return false; toast('원래 위치에 저장하지 못해 다른 이름으로 저장합니다.', true); } }
    if (window.showSaveFilePicker) {
      try { const h = await showSaveFilePicker({ suggestedName: name, types: [{ description: 'Excel 통합 문서 (*.xlsx)', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }] }); const w = await h.createWritable(); await w.write(blob); await w.close(); this.fileHandle = h; this.afterSaved(h.name); return true; } catch (e) { if (e.name === 'AbortError') return false; console.error(e); }
    }
    this.download(blob, name); this.afterSaved(name); return true;
  }
  afterSaved(name) { this.wb.fileName = name; this.dirty = false; this.wb.sourceXls = false; this.updateTitle(); $('#saveinfo').textContent = '저장됨 ' + new Date().toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' }); toast('저장했습니다: ' + name); this.clearAutosave && this.clearAutosave(); }
  download(blob, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }
  /* ---------- 키보드 ---------- */
  bindKeys() {
    document.addEventListener('keydown', e => {
      if (!this.wb) return; const t = e.target; const inInput = t === this.nb || (t.closest && t.closest('.dlg')) || (t.tagName === 'INPUT' && t.type !== 'range' && t !== this.ed) || t.tagName === 'SELECT' || (t.tagName === 'TEXTAREA' && t !== this.ed && t !== this.fx);
      if (inInput) return; if (t === this.ed || t === this.fx) { this.globalWhileEditing(e); return; }
      this.gridKey(e);
    });
  }
  globalWhileEditing(e) { const k = e.key.toLowerCase(); if ((e.ctrlKey || e.metaKey) && k === 's') { e.preventDefault(); this.commitEdit(); this.save(); } }
  gridKey(e) {
    const k = e.key, ctrl = e.ctrlKey || e.metaKey, sh = e.shiftKey, kl = k.toLowerCase();
    if (document.querySelector('#dlg-root .ov:not(.modeless)')) return;
    if (this.selObj && (k === 'Delete' || k === 'Backspace')) { e.preventDefault(); this.deleteObj(); return; }
    if (ctrl) {
      switch (kl) {
        case 's': e.preventDefault(); this.save(sh); return; case 'o': e.preventDefault(); this.openFile(); return; case 'n': e.preventDefault(); this.confirmDiscard().then(ok => ok && this.newDoc()); return;
        case 'z': e.preventDefault(); this.undo(); return; case 'y': e.preventDefault(); this.redo(); return;
        case 'a': e.preventDefault(); { const g = this.rc(); const cur = XL.cmds.currentRegion(this, this.ar, this.ac); if (g.r1 === cur.r1 && g.r2 === cur.r2 && g.c1 === cur.c1 && g.c2 === cur.c2 || (g.r1 === g.r2 && g.c1 === g.c2 && !this.sh.get(this.ar, this.ac))) this.select({ r1: 0, c1: 0, r2: ROWMAX - 1, c2: COLMAX - 1 }); else { this.ranges = [cur]; } this.afterSelect(); } return;
        case 'b': e.preventDefault(); XL.cmds.toggleFont(this, 'b'); return; case 'i': e.preventDefault(); XL.cmds.toggleFont(this, 'i'); return; case 'u': e.preventDefault(); XL.cmds.toggleFont(this, 'u'); return; case '5': e.preventDefault(); XL.cmds.toggleFont(this, 'st'); return;
        case 'f': e.preventDefault(); XL.cmds.findDialog(this, false); return; case 'h': e.preventDefault(); XL.cmds.findDialog(this, true); return; case 'g': e.preventDefault(); XL.cmds.gotoDialog(this); return;
        case 'd': e.preventDefault(); XL.cmds.fillDir(this, 'down'); return; case 'r': e.preventDefault(); XL.cmds.fillDir(this, 'right'); return;
        case 'k': e.preventDefault(); XL.cmds.linkDialog(this); return; case 'p': e.preventDefault(); XL.cmds.print(this); return; case '1': e.preventDefault(); XL.cmds.formatCells(this); return;
        case 'l': case 't': e.preventDefault(); XL.cmds.toggleFilter(this); return;
        case 'c': case 'x': case 'v': return; // 클립보드 이벤트에서 처리
        case ' ': e.preventDefault(); { const g = this.rc(); this.select({ r1: 0, c1: g.c1, r2: ROWMAX - 1, c2: g.c2 }); this.afterSelect(); } return;
        case ';': e.preventDefault(); { const d = new Date(); this.commit(() => this.wb.setInput(this.sh, this.ar, this.ac, `${d.getFullYear()}-${d.getMonth() + 1}-${d.getDate()}`)); } return;
        case ':': e.preventDefault(); { const d = new Date(); this.commit(() => this.wb.setInput(this.sh, this.ar, this.ac, `${d.getHours()}:${String(d.getMinutes()).padStart(2, '0')}`)); } return;
        case '`': e.preventDefault(); this.showFormulas = !this.showFormulas; this.grid.request(); XL.ribbon.sync(); return;
        case '+': case '=': e.preventDefault(); XL.cmds.insertCells(this); return; case '-': e.preventDefault(); XL.cmds.deleteCells(this); return;
        case 'pageup': e.preventDefault(); this.setSheet(this.wb.sheets.indexOf(this.sh) - 1); return; case 'pagedown': e.preventDefault(); this.setSheet(this.wb.sheets.indexOf(this.sh) + 1); return;
      }
    }
    if (ctrl && sh && k === ':') return;
    const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (arrows[k]) {
      e.preventDefault(); let [dr, dc] = arrows[k]; const sx = this.sh;
      let r = sh ? this.fr : this.ar, c = sh ? this.fc : this.ac;
      if (!sh) { const m = sx.mergeAt(this.ar, this.ac); if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; if (dr < 0) r = m.r1; if (dc < 0) c = m.c1; } }
      if (ctrl) { const o = XL.cmds.jump(this, r, c, dr, dc); r = o.r; c = o.c; } else { r += dr; c += dc; if (sh) { const m = sx.mergeAt(r, c); if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; } } }
      // 숨은 행/열 건너뛰기
      while (r > 0 && r < ROWMAX - 1 && sx.rowHeight(r) === 0 && dr) r += dr; while (c > 0 && c < COLMAX - 1 && sx.colWidth(c) === 0 && dc) c += dc;
      this.setActive(r, c, sh); this.tabStart = null; return;
    }
    switch (k) {
      case 'Enter': e.preventDefault(); this.moveAfterEnter(sh ? 'up' : 'down'); return;
      case 'Tab': e.preventDefault(); this.moveAfterEnter(sh ? 'left' : 'right'); return;
      case 'Home': e.preventDefault(); if (ctrl) this.setActive(0, 0, sh); else this.setActive(sh ? this.fr : this.ar, 0, sh); return;
      case 'End': e.preventDefault(); if (ctrl) { const ex = this.sh.extent(); this.setActive(Math.max(0, ex.r), Math.max(0, ex.c), sh); } return;
      case 'PageDown': case 'PageUp': { e.preventDefault(); const v = this.grid.viewSize(); const rows = Math.max(1, Math.floor(v.h / this.sh.defRowH) - 1); const d = k === 'PageDown' ? 1 : -1; if (e.altKey) { const cols = Math.max(1, Math.floor(v.w / this.sh.defColW) - 1); this.setActive(this.ar, this.ac + d * cols); } else { const nr = this.ar + d * rows; this.setActive(nr, this.ac, sh); } return; }
      case 'Delete': case 'Backspace': e.preventDefault(); XL.cmds.clear(this, 'contents'); return;
      case 'F2': e.preventDefault(); this.beginEdit(true); return;
      case 'F4': e.preventDefault(); XL.cmds.repeat && XL.cmds.repeat(this); return;
      case 'F5': e.preventDefault(); XL.cmds.gotoDialog(this); return;
      case 'F9': e.preventDefault(); this.afterChange(true); return;
      case 'Escape': if (this.copyRange) { this.copyRange = null; this.clip = null; this.grid.request(); } if (this.painter) { this.painter = null; XL.ribbon.sync(); } return;
      case ' ': if (sh) { e.preventDefault(); const g = this.rc(); this.select({ r1: g.r1, c1: 0, r2: g.r2, c2: COLMAX - 1 }); this.afterSelect(); return; } break;
      case 'ContextMenu': e.preventDefault(); { const q = this.grid.cellRect(this.ar, this.ac); const r = $('#gridwrap').getBoundingClientRect(); XL.cmds.cellMenu(this, r.left + q.x + 10, r.top + q.y + q.h); } return;
    }
    if (e.altKey && (k === 'ArrowDown')) return;
    if (k.length === 1 && !ctrl && !e.altKey) { e.preventDefault(); this.beginEdit(false, k); return; }
    if (k === 'Process' || k === 'Unidentified') { /* IME */ }
  }
  bindMisc() {
    const sc = $('#scroller'); sc.tabIndex = 0;
    // 한글 등 IME 입력: 키 이벤트가 'Process'로 올 때 편집기로 포커스 이동
    document.addEventListener('keydown', e => {
      if (!this.wb || this.editing) return; if (document.querySelector('#dlg-root .ov:not(.modeless)')) return; const t = e.target; if (t !== sc && t !== document.body && t !== $('#gridwrap')) return;
      if ((e.key === 'Process' || e.key === 'Unidentified' || e.isComposing || e.keyCode === 229) && !e.ctrlKey) { this.beginEdit(false, ''); this.ed.focus(); }
    }, true);
    // 클립보드
    document.addEventListener('copy', e => { if (!this.wb || this.editing || this.isFieldFocus(e)) return; e.preventDefault(); XL.cmds.copy(this, false, e); });
    document.addEventListener('cut', e => { if (!this.wb || this.editing || this.isFieldFocus(e)) return; e.preventDefault(); XL.cmds.copy(this, true, e); });
    document.addEventListener('paste', e => { if (!this.wb || this.editing || this.isFieldFocus(e)) return; e.preventDefault(); XL.cmds.paste(this, e); });
    $('#zoom').oninput = e => this.setZoom(+e.target.value); $('#zoom-in').onclick = () => this.setZoom(this.sh.zoom + 10); $('#zoom-out').onclick = () => this.setZoom(this.sh.zoom - 10);
    $('#qa-save').onclick = () => this.save(); $('#qa-undo').onclick = () => this.undo(); $('#qa-redo').onclick = () => this.redo();
    $('#sh-add').onclick = () => XL.cmds.addSheet(this); $('#sh-prev').onclick = () => this.setSheet(this.wb.sheets.indexOf(this.sh) - 1); $('#sh-next').onclick = () => this.setSheet(this.wb.sheets.indexOf(this.sh) + 1);
    $('#fileIn').onchange = async e => { const f = e.target.files[0]; e.target.value = ''; if (f && await this.confirmDiscard()) this.openBuffer(await f.arrayBuffer(), f.name, null); };
    $('#w-open').onclick = () => { if (window.showOpenFilePicker) this.openFile(); else $('#fileIn').click(); }; $('#w-new').onclick = () => this.newDoc();
    window.addEventListener('beforeunload', e => { if (this.dirty) { e.preventDefault(); e.returnValue = ''; } });
    window.addEventListener('dragover', e => { e.preventDefault(); });
    window.addEventListener('drop', async e => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (!f) return; if (/\.(xlsx|xlsm|xls|csv|tsv|txt)$/i.test(f.name)) { if (await this.confirmDiscard()) { let h = null; try { if (e.dataTransfer.items[0].getAsFileSystemHandle) h = await e.dataTransfer.items[0].getAsFileSystemHandle(); } catch (x) { } this.openBuffer(await f.arrayBuffer(), f.name, h && h.kind === 'file' ? h : null); } } else if (/^image\//.test(f.type) && this.wb) XL.cmds.addImageFile(this, f); });
    if ('launchQueue' in window) launchQueue.setConsumer(async p => { if (!p.files || !p.files.length) return; const h = p.files[0]; const f = await h.getFile(); this.openBuffer(await f.arrayBuffer(), f.name, h); });
    window.addEventListener('resize', () => { this.renderObjects(); });
    sc.addEventListener('click', e => { const h = this.grid.hit(e.clientX, e.clientY); if (h.area === 'cell' && (e.ctrlKey || e.metaKey)) { const lk = this.sh.links.get(K(h.r, h.c)); if (lk) XL.cmds.followLink(this, lk); } });
  }
  isFieldFocus(e) { const t = e.target; return t && (t === this.fx || t === this.nb || (t.tagName === 'INPUT') || (t.tagName === 'TEXTAREA' && t !== this.ed) || (t.closest && t.closest('.dlg'))); }
  autoFitCol(c) { XL.cmds.autoFit(this, 'col', c); } autoFitRow(r) { XL.cmds.autoFit(this, 'row', r); }
  doFill(src, dst, dir, copyOnly) { XL.cmds.doFill(this, src, dst, dir, copyOnly); }
  fillDownAuto() { XL.cmds.fillDownAuto(this); }
  onContext(h, e) { XL.cmds.contextMenu(this, h, e); }
  openFilterMenu(c, pos) { XL.cmds.filterMenu(this, c, pos); }
  onSelectEnd() { if (this.painter) XL.cmds.applyPainter(this); }
  onDrawn() { }
}
XL.App = App;
})(window.XL = window.XL || {});
