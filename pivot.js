/* 피벗 테이블(집계표 만들기) - 1단계: 원본 표를 요약해 새 시트에 SUMIFS 등의 수식으로 작성 */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt, C = XL.cmds, D = XL.dlg;
const { $, $$, esc, toast, dialog } = XL.ui;
const AGG = { sum: ['합계', 'SUMIFS'], count: ['개수', 'COUNTIFS'], avg: ['평균', 'AVERAGEIFS'], max: ['최대', 'MAXIFS'], min: ['최소', 'MINIFS'] };
const P = XL.pivot = {};
const absCol = (sh, c, r1, r2) => F.sheetPrefix(sh.name) + '$' + F.colName(c) + '$' + (r1 + 1) + ':$' + F.colName(c) + '$' + (r2 + 1);
const keyOf = v => v === null || v === undefined || v === '' ? '\u0000blank' : typeof v === 'string' ? 's' + v.toLowerCase() : v instanceof F.XlErr ? 'e' + v.code : typeof v === 'boolean' ? 'b' + v : 'n' + v;
const rank = v => v === null || v === '' ? 4 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
const cmpItem = (a, b) => { const ra = rank(a), rb = rank(b); if (ra !== rb) return ra - rb; if (ra === 0) return a - b; if (ra === 1) return a.localeCompare(b, 'ko'); return 0; };
const txt = v => v instanceof F.XlErr ? v.code : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : v;

/* cfg: {src:{r1,c1,r2,c2}(머리글 포함), rows:[열], col:열|-1, val:열, agg, totals} */
P.build = (app, cfg) => {
  const wb = app.wb, sh = app.sh, rc = cfg.src, d1 = rc.r1 + 1, d2 = rc.r2;
  if (d2 < d1) throw new Error('데이터 행이 없습니다.');
  const hname = c => { const v = F.getV(sh, rc.r1, c); return v === null || v === '' ? F.colName(c) + '열' : String(txt(v)); };
  const rowsF = cfg.rows, hasCol = cfg.col >= 0, agg = cfg.agg;
  const collect = c => { const m = new Map(); for (let r = d1; r <= d2; r++) { const v = F.getV(sh, r, c); const k = keyOf(v); if (!m.has(k)) m.set(k, v === undefined ? null : v); } return [...m.values()].sort(cmpItem); };
  const nfOf = c => { for (let r = d1; r <= d2; r++) { const ce = sh.get(r, c); if (ce && ce.s) { const nf = wb.style(ce.s).nf; if (nf && nf !== 'General') return nf; } } return 'General'; };
  const outer = collect(rowsF[0]);
  let tree = outer.map(o => ({ o, inner: rowsF.length > 1 ? null : [null] }));
  if (rowsF.length > 1) {
    const m = new Map(); for (let r = d1; r <= d2; r++) { const ko = keyOf(F.getV(sh, r, rowsF[0])); if (!m.has(ko)) m.set(ko, new Map()); const v = F.getV(sh, r, rowsF[1]); const ki = keyOf(v); if (!m.get(ko).has(ki)) m.get(ko).set(ki, v); }
    tree = outer.map(o => ({ o, inner: [...m.get(keyOf(o)).values()].sort(cmpItem) }));
  }
  const colItems = hasCol ? collect(cfg.col) : [];
  const nOut = tree.reduce((a, t) => a + (rowsF.length > 1 ? t.inner.length + 1 : 1), 0);
  const nCols = (hasCol ? colItems.length + (cfg.totals ? 1 : 0) : 1);
  if (nOut * nCols > 100000) throw new Error('결과 표가 너무 큽니다. (항목 수 × 열 수 > 100,000) 필드를 바꿔 보세요.');
  const useF = nOut * nCols * (d2 - d1 + 1) <= 3e7; // 수식으로 쓰기에 너무 무거우면 값으로 기록

  /* 새 시트 */
  const nm = wb.uniqueName('피벗'); const idx = wb.sheets.indexOf(sh) + 1; const ns = wb.addSheet(nm, idx);
  const S = (o) => wb.styleId(Object.assign(JSON.parse(JSON.stringify(wb.style(0))), o));
  const base = JSON.parse(JSON.stringify(wb.style(0)));
  const mk = (p) => wb.patch(0, p);
  const bd = (c) => ({ l: { s: 'thin', c }, r: { s: 'thin', c }, t: { s: 'thin', c }, b: { s: 'thin', c } });
  const stHead = mk({ font: { b: 1, c: '#FFFFFF' }, fill: '#217346', bd: bd('#A9D08E'), al: { h: 'center' } });
  const stLab = nf => mk({ bd: bd('#D9D9D9'), nf: nf || 'General', al: { h: 'left' } });
  const stOuter = nf => mk({ font: { b: 1 }, bd: bd('#D9D9D9'), nf: nf || 'General', al: { h: 'left' } });
  const vnf = agg === 'count' ? '#,##0' : agg === 'avg' ? '#,##0.00' : (() => { const n = nfOf(cfg.val); if (n !== 'General') return n; for (let r = d1; r <= d2; r++) { const v = F.getV(sh, r, cfg.val); if (typeof v === 'number' && v % 1 !== 0) return '#,##0.00'; } return '#,##0'; })();
  const stVal = mk({ bd: bd('#D9D9D9'), nf: vnf });
  const stSub = mk({ font: { b: 1 }, fill: '#E2EFDA', bd: bd('#D9D9D9'), nf: vnf });
  const stSubLab = mk({ font: { b: 1 }, fill: '#E2EFDA', bd: bd('#D9D9D9'), al: { h: 'left' } });
  const stTot = mk({ font: { b: 1 }, fill: '#C6E0B4', bd: bd('#A9D08E'), nf: vnf });
  const stTotLab = mk({ font: { b: 1 }, fill: '#C6E0B4', bd: bd('#A9D08E'), al: { h: 'left' } });
  const put = (r, c, v, s) => ns.set(r, c, { v, s });
  const labNf = (c, v) => typeof v === 'number' ? nfOf(c) : 'General';
  const setLab = (r, c, v, srcCol, st) => { if (v === null || v === '') put(r, c, '(비어 있음)', st(null)); else put(r, c, txt(v), st(labNf(srcCol, v))); };

  const valR = absCol(sh, cfg.val, d1, d2);
  const rngOf = c => absCol(sh, c, d1, d2);
  /* 수식 생성: crit = [[열, 셀참조 또는 null(빈값), 값]] */
  const critStr = (c, ref, v) => {
    if (v === null || v === '') return rngOf(c) + ',"="';
    let e = ref; if (typeof v === 'string' && /[*?~]/.test(v)) e = `SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(${ref},"~","~~"),"*","~*"),"?","~?")`;
    return rngOf(c) + ',"="&' + e;
  };
  const mkF = (crits) => {
    const cs = crits.map(x => critStr(x[0], x[1], x[2]));
    if (!cs.length) return { sum: `SUM(${valR})`, count: `COUNTA(${valR})`, avg: `IFERROR(AVERAGE(${valR}),"")`, max: `MAX(${valR})`, min: `MIN(${valR})` }[agg];
    const cnt = `COUNTIFS(${cs.join(',')},${valR},"<>")`;
    switch (agg) {
      case 'sum': return `SUMIFS(${valR},${cs.join(',')})`;
      case 'count': return cnt;
      case 'avg': return `IFERROR(AVERAGEIFS(${valR},${cs.join(',')}),"")`;
      default: return `IF(${cnt}=0,"",${AGG[agg][1]}(${valR},${cs.join(',')}))`;
    }
  };
  /* 값으로 기록할 때 쓰는 집계 */
  const matchRows = (crits) => { const out = []; for (let r = d1; r <= d2; r++) { let ok = true; for (const [c, , v] of crits) { if (keyOf(F.getV(sh, r, c)) !== keyOf(v)) { ok = false; break; } } if (ok) out.push(r); } return out; };
  const calc = (crits) => { const rows = matchRows(crits); let n = 0, t = 0, mx = null, mn = null, na = 0; for (const r of rows) { const v = F.getV(sh, r, cfg.val); if (v !== null && v !== '') na++; if (typeof v === 'number') { n++; t += v; if (mx === null || v > mx) mx = v; if (mn === null || v < mn) mn = v; } } switch (agg) { case 'sum': return t; case 'count': return na; case 'avg': return n ? t / n : ''; case 'max': return mx === null ? '' : mx; default: return mn === null ? '' : mn; } };
  const cell = (r, c, crits, st) => { if (useF) { const f = mkF(crits); ns.set(r, c, { f, s: st }); } else put(r, c, calc(crits), st); };

  const valName = hname(cfg.val), aggLabel = AGG[agg][0];
  const nRowF = rowsF.length; const c0 = nRowF; // 값 시작 열
  let r = 0;
  if (hasCol) {
    put(0, 0, aggLabel + ': ' + valName, stHead); for (let k = 1; k < nRowF; k++) put(0, k, '', stHead);
    put(0, c0, hname(cfg.col), stHead); for (let j = 1; j < nCols; j++) put(0, c0 + j, '', stHead);
    if (nCols > 1) ns.merges.push({ r1: 0, c1: c0, r2: 0, c2: c0 + nCols - 1 });
    rowsF.forEach((f, k) => put(1, k, hname(f), stHead));
    colItems.forEach((v, j) => { if (v === null || v === '') put(1, c0 + j, '(비어 있음)', stHead); else put(1, c0 + j, txt(v), mk({ font: { b: 1, c: '#FFFFFF' }, fill: '#217346', bd: bd('#A9D08E'), al: { h: 'center' }, nf: labNf(cfg.col, v) })); });
    if (cfg.totals) put(1, c0 + colItems.length, '총합계', stHead);
    r = 2;
  } else {
    rowsF.forEach((f, k) => put(0, k, hname(f), stHead)); put(0, c0, aggLabel + ': ' + valName, stHead); r = 1;
  }
  const hdrRow = hasCol ? 1 : 0; const firstData = r;
  const colRef = j => F.colName(c0 + j) + '$' + (hdrRow + 1); // 열 항목 머리글 참조
  const writeRow = (rowCrits, st, stl) => {
    if (hasCol) { colItems.forEach((v, j) => cell(r, c0 + j, rowCrits.concat([[cfg.col, colRef(j), v]]), st)); if (cfg.totals) cell(r, c0 + colItems.length, rowCrits, stl); }
    else cell(r, c0, rowCrits, st);
  };
  const subRows = [];
  for (const t of tree) {
    const oRow = r;
    if (nRowF === 1) {
      setLab(r, 0, t.o, rowsF[0], stLab);
      writeRow([[rowsF[0], '$A' + (r + 1), t.o]], stVal, stSub); r++;
    } else {
      t.inner.forEach((iv, i) => {
        if (i === 0) setLab(r, 0, t.o, rowsF[0], stOuter); else put(r, 0, '', stLab());
        setLab(r, 1, iv, rowsF[1], stLab);
        writeRow([[rowsF[0], '$A$' + (oRow + 1), t.o], [rowsF[1], '$B' + (r + 1), iv]], stVal, stSub); r++;
      });
      put(r, 0, (t.o === null || t.o === '' ? '(비어 있음)' : txt(t.o)) + ' 요약', stSubLab); put(r, 1, '', stSubLab);
      writeRow([[rowsF[0], '$A$' + (oRow + 1), t.o]], stSub, stSub); r++;
    }
  }
  if (cfg.totals) {
    put(r, 0, '총합계', stTotLab); for (let k = 1; k < nRowF; k++) put(r, k, '', stTotLab);
    if (hasCol) { colItems.forEach((v, j) => cell(r, c0 + j, [[cfg.col, colRef(j), v]], stTot)); cell(r, c0 + colItems.length, [], stTot); }
    else cell(r, c0, [], stTot);
    r++;
  }
  /* 열 너비, 틀 고정 */
  for (let k = 0; k < nRowF; k++) ns.colW.set(k, 130);
  for (let j = 0; j < nCols; j++) ns.colW.set(c0 + j, 120);
  ns.freeze = { r: hasCol ? 2 : 1, c: nRowF };
  ns.showGrid = false;
  app.setSheet(idx, true); app.ar = firstData; app.ac = 0; app.ranges = [{ r1: firstData, c1: 0, r2: firstData, c2: 0 }];
  return { sheet: ns.name, rows: r - firstData, useF };
};

P.dialog = (app) => {
  let rc = app.rc(); if (rc.r1 === rc.r2 && rc.c1 === rc.c2) rc = C.currentRegion(app, app.ar, app.ac); rc = C.eff(app, rc);
  if (rc.r2 - rc.r1 < 1) return toast('머리글과 데이터가 있는 표 안의 셀을 선택하세요.', true);
  const sh = app.sh; const refTxt = r => F.cellName(r.r1, r.c1) + ':' + F.cellName(r.r2, r.c2);
  const hcol = c => { const v = F.getV(sh, rc.r1, c); return v === null || v === '' ? F.colName(c) + '열' : String(txt(v)); };
  const isNum = c => { let n = 0, t = 0; for (let r = rc.r1 + 1; r <= Math.min(rc.r2, rc.r1 + 200); r++) { const v = F.getV(sh, r, c); if (v !== null && v !== '') { t++; if (typeof v === 'number') n++; } } return t > 0 && n / t > 0.8; };
  const opts = (none) => (none ? '<option value="-1">(선택 안 함)</option>' : '') + Array.from({ length: rc.c2 - rc.c1 + 1 }, (_, i) => `<option value="${rc.c1 + i}">${esc(hcol(rc.c1 + i))}</option>`).join('');
  const distinct = c => { const m = new Set(); for (let r = rc.r1 + 1; r <= rc.r2 && m.size < 500; r++) m.add(keyOf(F.getV(sh, r, c))); return m.size; };
  const firstText = (() => { let best = -1, bn = 1e9; for (let c = rc.c1; c <= rc.c2; c++) { if (isNum(c)) continue; const n = distinct(c); if (n > 1 && n < bn) { bn = n; best = c; } } return best >= 0 ? best : rc.c1; })();
  const firstNum = (() => { let first = -1; for (let c = rc.c1; c <= rc.c2; c++) { if (!isNum(c)) continue; if (c === rc.c1 && rc.c2 > rc.c1 && distinct(c) >= 500) continue; if (first < 0) first = c; } return first >= 0 ? first : rc.c2; })();
  const html = `<div class="f"><span>원본 범위</span><b id="pvref">${refTxt(rc)}</b><span style="color:#666">(첫 행은 머리글)</span></div>
  <div class="grid2" style="margin-top:10px"><div><label>행 필드 1</label><select id="pvr1" class="w">${opts(false)}</select></div><div><label>행 필드 2 (선택)</label><select id="pvr2" class="w">${opts(true)}</select></div>
  <div><label>열 필드 (선택)</label><select id="pvc" class="w">${opts(true)}</select></div><div><label>값 필드</label><select id="pvv" class="w">${opts(false)}</select></div>
  <div><label>집계 방식</label><select id="pva" class="w">${Object.entries(AGG).map(([k, v]) => `<option value="${k}">${v[0]}</option>`).join('')}</select></div></div>
  <label style="margin-top:10px"><input type="checkbox" id="pvt" checked> 총합계 표시</label>
  <div style="color:#666;margin-top:8px;line-height:1.5">결과는 새 시트에 만들어지며 SUMIFS 등의 수식으로 채워집니다. 원본 값을 고치면 결과도 따라 바뀝니다. 새 행이나 새 항목이 생기면 피벗을 다시 만드세요.</div>`;
  dialog({ title: '피벗 테이블 만들기', html, width: 520, onOpen: d => { $('#pvr1', d).value = firstText; $('#pvv', d).value = firstNum; const upd = () => { $('#pva', d).value = isNum(+$('#pvv', d).value) ? 'sum' : 'count'; }; $('#pvv', d).onchange = upd; upd(); },
    buttons: [{ text: '확인', ok: true, cb: d => {
      const rows = [+$('#pvr1', d).value]; const r2 = +$('#pvr2', d).value; if (r2 >= 0) rows.push(r2); const col = +$('#pvc', d).value; const val = +$('#pvv', d).value;
      if (new Set([...rows, col].filter(x => x >= 0)).size !== rows.length + (col >= 0 ? 1 : 0)) { toast('행/열 필드는 서로 다른 열을 선택하세요.', true); return false; }
      let res; try { app.commit(() => { res = P.build(app, { src: rc, rows, col, val, agg: $('#pva', d).value, totals: $('#pvt', d).checked }); }); } catch (e) { toast(e.message, true); return false; }
      toast(`'${res.sheet}' 시트에 피벗 테이블을 만들었습니다.` + (res.useF ? '' : ' (데이터가 많아 값으로 기록했습니다)'));
    } }, { text: '취소' }] });
};
D.pivot = P.dialog;
})(window.XL);
