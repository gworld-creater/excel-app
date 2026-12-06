/* XLSX 읽기/쓰기 + CSV */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt;
const { COLMAX, ROWMAX, colName, colIdx } = F;
const K = (r, c) => r * COLMAX + c;
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/* ---------- XML 도우미 ---------- */
function parseXml(s) {
  const d = new DOMParser().parseFromString(s, 'application/xml');
  if (d.getElementsByTagName('parsererror').length) throw new Error('XML 구문 오류');
  return d;
}
const kids = (el, n) => { const o = []; if (!el) return o; for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === n) o.push(c); return o; };
const kid = (el, n) => { if (!el) return null; for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === n) return c; return null; };
const desc = (el, n) => el ? Array.from(el.getElementsByTagNameNS('*', n)) : [];
const at = (el, n) => (el && el.hasAttribute(n)) ? el.getAttribute(n) : null;
const atr = (el, n) => el.getAttributeNS(NS_R, n) || el.getAttribute('r:' + n);
const num = (v, d) => { if (v == null) return d; const x = parseFloat(v); return isNaN(x) ? d : x; };
const esc = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const dirOf = p => p.slice(0, p.lastIndexOf('/') + 1);
function resolvePath(base, target) {
  if (target[0] === '/') return target.slice(1);
  const parts = (dirOf(base) + target).split('/'); const out = [];
  for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.' && p !== '') out.push(p); }
  return out.join('/');
}

const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
const DEF_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

function rgb2hsl(r, g, b) { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); switch (mx) { case r: h = (g - b) / d + (g < b ? 6 : 0); break; case g: h = (b - r) / d + 2; break; default: h = (r - g) / d + 4; } h /= 6; } return [h, s, l]; }
function hsl2rgb(h, s, l) { const f = (p, q, t) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; }; if (s === 0) { const v = Math.round(l * 255); return [v, v, v]; } const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; return [Math.round(f(p, q, h + 1 / 3) * 255), Math.round(f(p, q, h) * 255), Math.round(f(p, q, h - 1 / 3) * 255)]; }
function applyTint(hex, tint) {
  if (!tint) return '#' + hex;
  const r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
  let [h, s, l] = rgb2hsl(r, g, b);
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const o = hsl2rgb(h, s, Math.min(1, Math.max(0, l)));
  return '#' + o.map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase();
}

/* =====================================================================
   읽기
   ===================================================================== */
async function readXlsx(buf, fileName) {
  const zip = await JSZip.loadAsync(buf);
  const txt = async p => { const f = zip.file(p); return f ? f.async('string') : null; };
  const xml = async p => { const s = await txt(p); return s ? parseXml(s) : null; };
  const relsOf = async p => {
    const rp = dirOf(p) + '_rels/' + p.slice(p.lastIndexOf('/') + 1) + '.rels';
    const d = await xml(rp); const m = new Map();
    if (d) for (const r of desc(d, 'Relationship')) m.set(r.getAttribute('Id'), { type: r.getAttribute('Type'), target: r.getAttribute('Target'), ext: r.getAttribute('TargetMode') === 'External', path: r.getAttribute('TargetMode') === 'External' ? r.getAttribute('Target') : resolvePath(p, r.getAttribute('Target')) });
    return m;
  };
  const wb = new XL.Workbook();
  wb.warnings = [];
  const warn = m => { if (!wb.warnings.includes(m)) wb.warnings.push(m); };
  const names = Object.keys(zip.files);
  if (names.some(n => /^xl\/pivotTables\//.test(n))) warn('기존 피벗 테이블 기능은 유지되지 않고 결과 값만 남습니다. (삽입 > 피벗 테이블로 새로 만들 수 있습니다)');
  if (names.some(n => /vbaProject/.test(n))) warn('매크로(VBA)는 지원하지 않아 저장 시 제거됩니다.');
  if (names.some(n => /^xl\/slicers\//.test(n))) warn('슬라이서는 지원하지 않아 저장 시 사라집니다.');
  if (names.some(n => /^xl\/externalLinks\//.test(n))) warn('외부 통합 문서 연결은 지원하지 않습니다. (저장된 값만 유지)');

  const wbDoc = await xml('xl/workbook.xml');
  if (!wbDoc) throw new Error('올바른 xlsx 파일이 아닙니다.');
  const wbRels = await relsOf('xl/workbook.xml');
  const wbPr = desc(wbDoc, 'workbookPr')[0]; wb.d1904 = !!(wbPr && at(wbPr, 'date1904') === '1');

  // 테마
  let theme = DEF_THEME.slice();
  const themeRel = [...wbRels.values()].find(r => /theme$/.test(r.type));
  if (themeRel) {
    const td = await xml(themeRel.path);
    if (td) {
      const cs = desc(td, 'clrScheme')[0];
      if (cs) {
        const o = {}; for (const c of cs.children) { const v = c.firstElementChild; if (!v) continue; o[c.localName] = at(v, 'val') && v.localName === 'srgbClr' ? at(v, 'val') : (at(v, 'lastClr') || '000000'); }
        theme = [o.lt1, o.dk1, o.lt2, o.dk2, o.accent1, o.accent2, o.accent3, o.accent4, o.accent5, o.accent6, o.hlink, o.folHlink].map((x, i) => (x || DEF_THEME[i]).toUpperCase());
      }
    }
  }
  const color = el => {
    if (!el) return null;
    if (at(el, 'auto') === '1') return null;
    const rg = at(el, 'rgb'); if (rg) return '#' + rg.slice(-6).toUpperCase();
    const th = at(el, 'theme'); if (th != null) return applyTint(theme[+th] || '000000', num(at(el, 'tint'), 0));
    const ix = at(el, 'indexed'); if (ix != null) { const i = +ix; if (i === 64) return null; return '#' + (INDEXED[i] || '000000'); }
    return null;
  };

  // 스타일
  const stDoc = await xml('xl/styles.xml');
  const numFmts = new Map();
  const xfStyle = [];
  const dxfs = [];
  if (stDoc) {
    for (const nf of desc(stDoc, 'numFmt')) numFmts.set(+at(nf, 'numFmtId'), at(nf, 'formatCode'));
    const fontsEl = desc(stDoc, 'fonts')[0];
    const fonts = kids(fontsEl, 'font').map(f => ({
      n: at(kid(f, 'name'), 'val') || wb.defFont.n, sz: num(at(kid(f, 'sz'), 'val'), 11),
      b: kid(f, 'b') && at(kid(f, 'b'), 'val') !== '0' ? 1 : 0, i: kid(f, 'i') && at(kid(f, 'i'), 'val') !== '0' ? 1 : 0,
      u: kid(f, 'u') ? (at(kid(f, 'u'), 'val') === 'double' ? 2 : 1) : 0, st: kid(f, 'strike') && at(kid(f, 'strike'), 'val') !== '0' ? 1 : 0, c: color(kid(f, 'color'))
    }));
    if (fonts[0]) { wb.defFont = { n: fonts[0].n, sz: fonts[0].sz }; }
    const fills = kids(desc(stDoc, 'fills')[0], 'fill').map(f => {
      const p = kid(f, 'patternFill');
      if (p) { const t = at(p, 'patternType'); if (!t || t === 'none' || t === 'gray125') return null; return color(kid(p, 'fgColor')) || (t === 'solid' ? null : null); }
      const g = kid(f, 'gradientFill'); if (g) { const st = desc(g, 'color')[0]; return color(st); }
      return null;
    });
    const bside = (b, n) => { const e = kid(b, n); if (!e) return null; const s = at(e, 'style'); if (!s) return null; return { s, c: color(kid(e, 'color')) || '#000000' }; };
    const borders = kids(desc(stDoc, 'borders')[0], 'border').map(b => ({ l: bside(b, 'left') || bside(b, 'start'), r: bside(b, 'right') || bside(b, 'end'), t: bside(b, 'top'), b: bside(b, 'bottom') }));
    wb.initStyles();
    const cx = desc(stDoc, 'cellXfs')[0];
    for (const xf of kids(cx, 'xf')) {
      const nid = +(at(xf, 'numFmtId') || 0);
      const nf = numFmts.has(nid) ? numFmts.get(nid) : (fmt.getBuiltin(nid) || 'General');
      const al = kid(xf, 'alignment');
      const font = Object.assign({}, fonts[+(at(xf, 'fontId') || 0)] || wb.style(0).font);
      const h = al ? at(al, 'horizontal') : null, v = al ? at(al, 'vertical') : null;
      const o = {
        font, fill: fills[+(at(xf, 'fillId') || 0)] || null, bd: Object.assign({ l: null, r: null, t: null, b: null }, borders[+(at(xf, 'borderId') || 0)] || {}), nf,
        al: { h: h && h !== 'general' ? (h === 'centerContinuous' ? 'center' : h) : null, v: v && v !== 'bottom' ? v : null, w: al && at(al, 'wrapText') === '1' ? 1 : 0, ind: al ? num(at(al, 'indent'), 0) : 0, rot: al ? num(at(al, 'textRotation'), 0) : 0 },
        qp: at(xf, 'quotePrefix') === '1' ? 1 : 0
      };
      xfStyle.push(wb.styleId(o));
    }
    for (const d of desc(desc(stDoc, 'dxfs')[0] || stDoc, 'dxf')) {
      if (d.parentElement.localName !== 'dxfs') continue;
      const f = kid(d, 'font'), fl = kid(d, 'fill');
      const o = {};
      if (f) { if (kid(f, 'b') && at(kid(f, 'b'), 'val') !== '0') o.b = 1; if (kid(f, 'i') && at(kid(f, 'i'), 'val') !== '0') o.i = 1; if (kid(f, 'strike')) o.st = 1; if (kid(f, 'u')) o.u = 1; const c = color(kid(f, 'color')); if (c) o.color = c; }
      if (fl) { const p = kid(fl, 'patternFill'); if (p) { const c = color(kid(p, 'bgColor')) || color(kid(p, 'fgColor')); if (c) o.fill = c; } }
      const nf = kid(d, 'numFmt'); if (nf) o.nf = at(nf, 'formatCode');
      const bd = kid(d, 'border'); if (bd) { o.bd = {}; for (const [n, k] of [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b']]) { const b = bside(bd, n); if (b) o.bd[k] = b; } }
      dxfs.push(o);
    }
  }
  if (!xfStyle.length) xfStyle.push(0);

  // 공유 문자열
  const sst = [];
  const sstDoc = await xml('xl/sharedStrings.xml');
  if (sstDoc) for (const si of desc(sstDoc, 'si')) {
    if (si.parentElement.localName !== 'sst') continue;
    let s = ''; for (const t of si.children) { if (t.localName === 't') s += t.textContent; else if (t.localName === 'r') { const tt = kid(t, 't'); if (tt) s += tt.textContent; } }
    sst.push(s);
  }

  // 시트 목록
  const sheetEls = desc(desc(wbDoc, 'sheets')[0], 'sheet');
  const sheetInfos = [];
  for (const se of sheetEls) {
    const rel = wbRels.get(atr(se, 'id'));
    if (!rel) continue;
    const sh = wb.addSheet(at(se, 'name'));
    sh.state = at(se, 'state') || 'visible';
    sheetInfos.push({ sh, path: rel.path, rel });
  }
  const bv = desc(wbDoc, 'workbookView')[0];
  wb.active = bv ? Math.min(sheetInfos.length - 1, num(at(bv, 'activeTab'), 0)) : 0;
  // 정의된 이름
  for (const dn of desc(wbDoc, 'definedName')) {
    const name = at(dn, 'name'); const loc = at(dn, 'localSheetId'); const ref = dn.textContent;
    if (/^_xlnm\./.test(name)) {
      if (name === '_xlnm.Print_Area' && loc != null && wb.sheets[+loc]) { const p = F.parseRef(ref.split(',')[0]); if (p) wb.sheets[+loc].print.area = { r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }; }
      continue;
    }
    if (at(dn, 'hidden') === '1' && /^_/.test(name)) continue;
    wb.addName(name, cleanFormula(ref), loc != null ? +loc : null);
  }

  const readSheet = async info => {
    const { sh, path } = info;
    const doc = await xml(path); if (!doc) return;
    const rels = await relsOf(path);
    const root = doc.documentElement;
    // 시트 속성
    const tc = desc(doc, 'tabColor')[0]; if (tc) sh.tabColor = color(tc);
    const fp = desc(doc, 'sheetFormatPr')[0];
    if (fp) {
      const dcw = num(at(fp, 'defaultColWidth'), null), bcw = num(at(fp, 'baseColWidth'), 8);
      if (dcw != null) sh.defColW = Math.round(dcw * 7 + 5); else sh.defColW = Math.round((bcw + 0.43) * 7 + 5);
      const drh = num(at(fp, 'defaultRowHeight'), null); if (drh != null) sh.defRowH = Math.round(drh * 4 / 3);
    }
    const sv = desc(doc, 'sheetView')[0];
    if (sv) {
      if (at(sv, 'showGridLines') === '0') sh.showGrid = false;
      if (at(sv, 'showRowColHeaders') === '0') sh.showHeadings = false;
      const z = num(at(sv, 'zoomScale'), 100); sh.zoom = z;
      const pane = kid(sv, 'pane');
      if (pane && /frozen/.test(at(pane, 'state') || '')) { sh.freeze = { r: num(at(pane, 'ySplit'), 0), c: num(at(pane, 'xSplit'), 0) }; }
      const sel = kid(sv, 'selection'); if (sel) { const ac = at(sel, 'activeCell'); const p = ac && F.parseRef(ac); if (p) sh.view.sel = { r: p.r1, c: p.c1 }; }
      const tl = at(sv, 'topLeftCell'); const tp = tl && F.parseRef(tl); if (tp) { sh.view.r = tp.r1; sh.view.c = tp.c1; }
    }
    for (const col of desc(desc(doc, 'cols')[0], 'col')) {
      const mn = +at(col, 'min') - 1, mx = Math.min(+at(col, 'max') - 1, 16383);
      const w = num(at(col, 'width'), null); const hid = at(col, 'hidden') === '1';
      const span = mx - mn;
      if (span > 2000 && !hid && w == null) continue;
      if (span > 2000) { if (w != null && Math.abs(Math.round(w * 7 + 5) - sh.defColW) > 0 && mn === 0) { sh.defColW = Math.round(w * 7 + 5); } if (hid) { for (let c = mn; c <= Math.min(mx, 300); c++) sh.hiddenCols.add(c); } continue; }
      for (let c = mn; c <= mx; c++) { if (w != null) sh.colW.set(c, Math.round(w * 7 + 5)); if (hid) sh.hiddenCols.add(c); }
    }
    // 셀
    const sdata = desc(doc, 'sheetData')[0];
    const shared = new Map(); const arrayAreas = [];
    const inArea = (r, c) => { for (const a of arrayAreas) if (r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) return true; return false; };
    let maxR = 0;
    for (const row of kids(sdata, 'row')) {
      const rr = +at(row, 'r') - 1;
      const ht = num(at(row, 'ht'), null);
      if (ht != null && (at(row, 'customHeight') === '1' || Math.abs(ht * 4 / 3 - sh.defRowH) > 0.6)) sh.rowH.set(rr, Math.round(ht * 4 / 3 * 100) / 100);
      if (at(row, 'hidden') === '1') sh.hiddenRows.add(rr);
      let cn = 0;
      for (const c of kids(row, 'c')) {
        const ref = at(c, 'r'); let r = rr, cc;
        if (ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); cc = colIdx(m[1]); r = +m[2] - 1; } else cc = cn;
        cn = cc + 1;
        const s = xfStyle[+(at(c, 's') || 0)] || 0;
        const t = at(c, 't');
        const fEl = kid(c, 'f'), vEl = kid(c, 'v');
        let v;
        if (t === 's') v = sst[+vEl.textContent] ?? '';
        else if (t === 'str') v = vEl ? vEl.textContent : '';
        else if (t === 'b') v = vEl ? vEl.textContent === '1' : false;
        else if (t === 'e') v = F.ERR[vEl ? vEl.textContent : '#VALUE!'] || F.eVAL;
        else if (t === 'inlineStr') { const is = kid(c, 'is'); v = is ? desc(is, 't').map(x => x.textContent).join('') : ''; }
        else v = vEl && vEl.textContent !== '' ? parseFloat(vEl.textContent) : undefined;
        let cell = { s };
        if (fEl) {
          const ft = at(fEl, 't'); let f = fEl.textContent;
          if (ft === 'shared') {
            const si = at(fEl, 'si');
            if (f) shared.set(si, { f, r, c: cc }); else { const m = shared.get(si); if (m) f = F.translate(m.f, r - m.r, cc - m.c); }
          }
          if (f) {
            f = cleanFormula(f);
            cell.f = f;
            if (ft === 'array') {
              const ar = F.parseRef(at(fEl, 'ref') || ref);
              if (ar && (ar.r2 > ar.r1 || ar.c2 > ar.c1)) { arrayAreas.push({ r1: ar.r1, c1: ar.c1, r2: ar.r2, c2: ar.c2 }); sh.anchors.add(K(r, cc)); }
              else cell.ii = 1;
            } else cell.ii = 1;
            if (v !== undefined) cell.cv = v;
          } else if (v !== undefined) cell.v = v;
        } else {
          if (arrayAreas.length && inArea(r, cc)) continue;
          if (v !== undefined) cell.v = v; else if (!s) continue; else cell.v = null;
        }
        if (cell.f === undefined && cell.v === undefined) cell.v = null;
        sh.cells.set(K(r, cc), cell);
        if (r > maxR) maxR = r;
      }
    }
    // 병합
    for (const m of desc(doc, 'mergeCell')) { const p = F.parseRef(at(m, 'ref')); if (p) sh.merges.push({ r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }); }
    // 조건부 서식
    for (const cf of kids(root, 'conditionalFormatting')) {
      const ranges = (at(cf, 'sqref') || '').split(/\s+/).map(F.parseRef).filter(Boolean).map(p => ({ r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }));
      if (!ranges.length) continue;
      for (const rule of kids(cf, 'cfRule')) {
        const type = at(rule, 'type'); const o = { type: null, ranges, pri: num(at(rule, 'priority'), 99), stop: at(rule, 'stopIfTrue') === '1' };
        const dx = at(rule, 'dxfId'); if (dx != null && dxfs[+dx]) o.style = dxfs[+dx]; else o.style = {};
        const fs = kids(rule, 'formula').map(x => x.textContent);
        switch (type) {
          case 'cellIs': o.type = 'cellIs'; o.op = at(rule, 'operator'); o.f1 = fs[0]; o.f2 = fs[1]; break;
          case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith': o.type = 'text'; o.op = type; o.text = at(rule, 'text'); break;
          case 'expression': o.type = 'expr'; o.f1 = fs[0]; break;
          case 'top10': o.type = 'top'; o.rank = num(at(rule, 'rank'), 10); o.pct = at(rule, 'percent') === '1'; o.bottom = at(rule, 'bottom') === '1'; break;
          case 'aboveAverage': o.type = 'avg'; o.above = at(rule, 'aboveAverage') !== '0'; o.eq = at(rule, 'equalAverage') === '1'; break;
          case 'duplicateValues': o.type = 'dup'; break; case 'uniqueValues': o.type = 'uniq'; break;
          case 'containsBlanks': o.type = 'blank'; break; case 'notContainsBlanks': o.type = 'notblank'; break;
          case 'containsErrors': o.type = 'err'; break; case 'notContainsErrors': o.type = 'noerr'; break;
          case 'colorScale': {
            const cs = kid(rule, 'colorScale'); o.type = 'scale';
            o.vo = kids(cs, 'cfvo').map(x => ({ t: at(x, 'type'), v: at(x, 'val') })); o.colors = kids(cs, 'color').map(x => color(x) || '#FFFFFF'); break;
          }
          case 'dataBar': {
            const db = kid(rule, 'dataBar'); o.type = 'bar'; o.vo = kids(db, 'cfvo').map(x => ({ t: at(x, 'type'), v: at(x, 'val') })); o.color = color(kid(db, 'color')) || '#638EC6'; break;
          }
          case 'iconSet': warn('아이콘 집합 조건부 서식은 지원하지 않아 저장 시 제거됩니다.'); break;
          default: break;
        }
        if (o.type) sh.cf.push(o);
      }
    }
    sh.cf.sort((a, b) => a.pri - b.pri);
    // 데이터 유효성
    for (const dv of desc(doc, 'dataValidation')) {
      const ranges = (at(dv, 'sqref') || '').split(/\s+/).map(F.parseRef).filter(Boolean).map(p => ({ r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }));
      sh.dv.push({
        ranges, type: at(dv, 'type') || 'any', op: at(dv, 'operator') || 'between', f1: (kid(dv, 'formula1') || {}).textContent, f2: (kid(dv, 'formula2') || {}).textContent,
        allowBlank: at(dv, 'allowBlank') === '1', drop: at(dv, 'showDropDown') !== '1', showInput: at(dv, 'showInputMessage') === '1', showErr: at(dv, 'showErrorMessage') !== '0',
        errStyle: at(dv, 'errorStyle') || 'stop', errTitle: at(dv, 'errorTitle') || '', err: at(dv, 'error') || '', promptTitle: at(dv, 'promptTitle') || '', prompt: at(dv, 'prompt') || ''
      });
    }
    sh.dv = sh.dv.filter(d => d.type !== 'any');
    // 하이퍼링크
    for (const h of desc(doc, 'hyperlink')) {
      const p = F.parseRef(at(h, 'ref')); if (!p) continue;
      const id = atr(h, 'id'); const rel = id && rels.get(id);
      const link = { url: rel ? rel.target : null, loc: at(h, 'location'), tip: at(h, 'tooltip') };
      for (let r = p.r1; r <= Math.min(p.r2, p.r1 + 200); r++) for (let c = p.c1; c <= Math.min(p.c2, p.c1 + 50); c++) sh.links.set(K(r, c), link);
    }
    // 자동 필터
    const af = kid(root, 'autoFilter');
    if (af) {
      const p = F.parseRef(at(af, 'ref'));
      if (p) {
        sh.filter = { ref: { r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }, cols: {} };
        for (const fc of kids(af, 'filterColumn')) {
          const idx = +at(fc, 'colId'); const fl = kid(fc, 'filters'); const cu = kid(fc, 'customFilters');
          if (fl) { sh.filter.cols[idx] = { vals: kids(fl, 'filter').map(x => at(x, 'val')), blank: at(fl, 'blank') === '1' }; }
          else if (cu) { sh.filter.cols[idx] = { custom: kids(cu, 'customFilter').map(x => ({ op: at(x, 'operator') || 'equal', val: at(x, 'val') })), and: at(cu, 'and') === '1' }; }
          else if (kid(fc, 'top10') || kid(fc, 'dynamicFilter') || kid(fc, 'colorFilter')) warn('일부 필터 조건(상위 N, 동적, 색 필터)은 지원하지 않습니다.');
        }
      }
    }
    // 페이지 설정
    const ps = desc(doc, 'pageSetup')[0]; if (ps) { sh.print.orient = at(ps, 'orientation') === 'landscape' ? 'landscape' : 'portrait'; sh.print.paper = num(at(ps, 'paperSize'), 9); const fw = at(ps, 'fitToWidth'); const spr = desc(doc, 'pageSetUpPr')[0]; if (spr && at(spr, 'fitToPage') === '1') sh.print.fitW = fw == null ? 1 : +fw; }
    const po = desc(doc, 'printOptions')[0]; if (po && at(po, 'gridLines') === '1') sh.print.grid = true;
    const pm = desc(doc, 'pageMargins')[0]; if (pm) sh.print.margins = { l: num(at(pm, 'left'), 0.7), r: num(at(pm, 'right'), 0.7), t: num(at(pm, 'top'), 0.75), b: num(at(pm, 'bottom'), 0.75) };
    // 표
    for (const tp of desc(doc, 'tablePart')) {
      const rel = rels.get(atr(tp, 'id')); if (!rel) continue;
      const td = await xml(rel.path); if (!td) continue;
      const tr = td.documentElement; const p = F.parseRef(at(tr, 'ref')); if (!p) continue;
      const tsi = kid(tr, 'tableStyleInfo');
      const t = { name: at(tr, 'displayName') || at(tr, 'name'), rg: { r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 }, cols: kids(kid(tr, 'tableColumns'), 'tableColumn').map(x => at(x, 'name')), header: at(tr, 'headerRowCount') !== '0', totals: num(at(tr, 'totalsRowCount'), 0) > 0, style: tsi ? at(tsi, 'name') : null, banded: tsi ? at(tsi, 'showRowStripes') !== '0' : true, firstCol: tsi ? at(tsi, 'showFirstColumn') === '1' : false, filterBtn: !!kid(tr, 'autoFilter') };
      sh.tables.push(t);
      if (t.filterBtn && !sh.filter) sh.filter = { ref: { r1: p.r1, c1: p.c1, r2: p.r1 + (t.header ? 0 : 0) === p.r1 ? p.r2 - (t.totals ? 1 : 0) : p.r2, c2: p.c2 }, cols: {} };
    }
    // 메모
    for (const rel of rels.values()) {
      if (/\/comments$/.test(rel.type)) {
        const cd = await xml(rel.path); if (!cd) continue;
        const authors = desc(cd, 'author').map(a => a.textContent);
        for (const cm of desc(cd, 'comment')) {
          const p = F.parseRef(at(cm, 'ref')); if (!p) continue;
          const text = desc(cm, 't').filter(t => !t.closest || true).map(t => t.textContent).join('');
          sh.notes.set(K(p.r1, p.c1), { text, author: authors[+at(cm, 'authorId')] || '' });
        }
      }
    }
    // 그리기 (차트/그림)
    const dr = desc(doc, 'drawing')[0];
    if (dr) {
      const rel = rels.get(atr(dr, 'id'));
      if (rel) await readDrawing(rel.path, sh);
    }
    // 메모/필터 숨김 정리
    if (sh.filter && Object.keys(sh.filter.cols).length) XL.applyFilter(sh, true);
    // 확장 이후 정리
    sh.dirty();
  };

  // 드로잉 처리
  const colLeft = (sh, c) => { let x = c * sh.defColW; for (const [i, w] of sh.colW) if (i < c) x += w - sh.defColW; for (const i of sh.hiddenCols) if (i < c) x -= (sh.colW.has(i) ? sh.colW.get(i) : sh.defColW); return x; };
  const rowTop = (sh, r) => { let y = r * sh.defRowH; for (const [i, h] of sh.rowH) if (i < r) y += h - sh.defRowH; for (const i of sh.hiddenRows) if (i < r) y -= (sh.rowH.has(i) ? sh.rowH.get(i) : sh.defRowH); return y; };
  async function readDrawing(path, sh) {
    const dd = await xml(path); if (!dd) return;
    const rels = await relsOf(path);
    let skipped = 0;
    for (const an of dd.documentElement.children) {
      const ln = an.localName; if (!/Anchor$/.test(ln)) continue;
      const from = kid(an, 'from'), to = kid(an, 'to');
      const g = (el, n) => num((kid(el, n) || {}).textContent, 0);
      let anchor;
      if (from) {
        const r = g(from, 'row'), c = g(from, 'col'), dx = g(from, 'colOff') / 9525, dy = g(from, 'rowOff') / 9525;
        let w, h;
        if (to) { w = colLeft(sh, g(to, 'col')) + g(to, 'colOff') / 9525 - (colLeft(sh, c) + dx); h = rowTop(sh, g(to, 'row')) + g(to, 'rowOff') / 9525 - (rowTop(sh, r) + dy); }
        else { const ext = kid(an, 'ext'); w = ext ? at(ext, 'cx') / 9525 : 320; h = ext ? at(ext, 'cy') / 9525 : 200; }
        anchor = { r, c, dx, dy, w: Math.max(20, w), h: Math.max(20, h) };
      } else { const pos = kid(an, 'pos'), ext = kid(an, 'ext'); anchor = { r: 0, c: 0, dx: pos ? at(pos, 'x') / 9525 : 0, dy: pos ? at(pos, 'y') / 9525 : 0, w: ext ? at(ext, 'cx') / 9525 : 320, h: ext ? at(ext, 'cy') / 9525 : 200 }; }
      const gf = kid(an, 'graphicFrame'), pic = kid(an, 'pic');
      if (gf) {
        const ce = desc(gf, 'chart')[0]; const rel = ce && rels.get(atr(ce, 'id'));
        if (rel) { const ch = await readChart(rel.path); if (ch) { ch.anchor = anchor; ch.id = 'c' + Math.random().toString(36).slice(2, 8); sh.charts.push(ch); } else skipped++; }
      } else if (pic) {
        const bl = desc(pic, 'blip')[0]; const rel = bl && rels.get(atr(bl, 'embed'));
        if (rel) { const f = zip.file(rel.path); if (f) { const b64 = await f.async('base64'); const ext = rel.path.split('.').pop().toLowerCase(); const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' }[ext]; if (mime) sh.images.push({ id: 'i' + Math.random().toString(36).slice(2, 8), data: 'data:' + mime + ';base64,' + b64, mime, anchor }); else skipped++; } }
      } else skipped++;
    }
    if (skipped) warn('도형·텍스트 상자·SmartArt·일부 차트는 지원하지 않아 저장 시 제거됩니다.');
  }
  async function readChart(path) {
    const cd = await xml(path); if (!cd) return null;
    const pa = desc(cd, 'plotArea')[0]; if (!pa) return null;
    const types = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'areaChart', 'area3DChart', 'scatterChart'];
    const ctEl = [...pa.children].find(e => types.includes(e.localName));
    if (!ctEl) return null;
    const ln = ctEl.localName.replace('3DChart', 'Chart');
    let type = { barChart: 'col', lineChart: 'line', pieChart: 'pie', doughnutChart: 'doughnut', areaChart: 'area', scatterChart: 'scatter' }[ln];
    const grp = at(kid(ctEl, 'grouping'), 'val');
    if (ln === 'barChart') type = at(kid(ctEl, 'barDir'), 'val') === 'bar' ? 'bar' : 'col';
    const ch = { type, grouping: grp === 'stacked' ? 'stacked' : grp === 'percentStacked' ? 'percent' : 'clustered', title: '', series: [], legend: 'r', xTitle: '', yTitle: '', smooth: false };
    const titleEl = kid(kid(desc(cd, 'chart')[0], 'title'), 'tx'); ch.title = titleEl ? desc(titleEl, 't').map(x => x.textContent).join('') : '';
    const lg = desc(cd, 'legend')[0]; if (!lg) ch.legend = null; else { const lp = at(kid(lg, 'legendPos'), 'val'); ch.legend = lp || 'r'; }
    const axT = n => { const ax = kid(pa, n); const t = ax && kid(kid(ax, 'title'), 'tx'); return t ? desc(t, 't').map(x => x.textContent).join('') : ''; };
    ch.xTitle = axT('catAx') || ''; ch.yTitle = axT('valAx') || '';
    const refOf = el => {
      if (!el) return null;
      const f = desc(el, 'f')[0];
      if (f) return { ref: f.textContent };
      const vs = desc(el, 'v').map(x => x.textContent);
      return { lit: vs };
    };
    for (const s of kids(ctEl, 'ser')) {
      const se = {};
      const tx = kid(s, 'tx'); se.name = tx ? (desc(tx, 'f')[0] ? { ref: desc(tx, 'f')[0].textContent } : { text: desc(tx, 'v').map(x => x.textContent).join('') }) : { text: '' };
      if (type === 'scatter') { se.x = refOf(kid(s, 'xVal')); se.y = refOf(kid(s, 'yVal')); } else { se.cat = refOf(kid(s, 'cat')); se.val = refOf(kid(s, 'val')); }
      const sp = kid(s, 'spPr'); const sc = sp && desc(sp, 'srgbClr')[0]; if (sc) se.color = '#' + at(sc, 'val');
      ch.series.push(se);
    }
    if (type === 'line' || type === 'scatter') { const sm = desc(ctEl, 'smooth')[0]; ch.smooth = !!(sm && at(sm, 'val') !== '0'); }
    if (pa.children.length && [...pa.children].filter(e => types.includes(e.localName)).length > 1) warn('콤보(혼합) 차트는 첫 번째 종류만 유지됩니다.');
    return ch;
  }

  for (const info of sheetInfos) { try { await readSheet(info); } catch (e) { console.error('시트 읽기 실패', info.sh.name, e); warn('시트 "' + info.sh.name + '"를 읽는 중 문제가 있었습니다: ' + e.message); } }
  if (!wb.sheets.length) wb.addSheet('Sheet1');
  // 숨김 시트 처리: 활성 시트가 숨김이면 첫 보이는 시트
  if (wb.sheets[wb.active] && wb.sheets[wb.active].state !== 'visible') wb.active = Math.max(0, wb.sheets.findIndex(s => s.state === 'visible'));
  // 이름/함수 접두사 제거 이후 재계산
  wb.fileName = fileName || null;
  wb.recalc();
  return wb;
}
function cleanFormula(f) {
  if (!/_xl/i.test(f)) return f;
  return F.rewrite(f, t => (t.t === 'func' || t.t === 'name') ? t.v.replace(/^_xlfn\.(_xlws\.)?/i, '').replace(/^_xlpm\./i, '') : null);
}

/* =====================================================================
   쓰기
   ===================================================================== */
const XLFN = new Set(['IFNA', 'IFS', 'SWITCH', 'MAXIFS', 'MINIFS', 'CONCAT', 'TEXTJOIN', 'XLOOKUP', 'XMATCH', 'UNIQUE', 'SORTBY', 'SEQUENCE', 'RANDARRAY', 'TEXTSPLIT', 'TEXTBEFORE', 'TEXTAFTER', 'VSTACK', 'HSTACK', 'TOCOL', 'TOROW', 'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS', 'EXPAND', 'DAYS', 'ISOWEEKNUM', 'FORMULATEXT', 'ISFORMULA', 'SHEET', 'SHEETS', 'NUMBERVALUE', 'UNICHAR', 'UNICODE', 'BITAND', 'BITOR', 'BITXOR', 'BASE', 'DECIMAL', 'CEILING.MATH', 'FLOOR.MATH', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'MODE.SNGL', 'RANK.EQ', 'RANK.AVG', 'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE.INC', 'QUARTILE.EXC', 'PERCENTRANK.INC', 'NORM.DIST', 'NORM.S.DIST', 'NORM.INV', 'NORM.S.INV', 'BINOM.DIST', 'POISSON.DIST', 'EXPON.DIST', 'COVARIANCE.P', 'COVARIANCE.S', 'FORECAST.LINEAR', 'COT']);
const XLWS = new Set(['FILTER', 'SORT']);
function fileFormula(f) {
  return F.rewrite(f, t => {
    if (t.t === 'func') { const n = t.v.toUpperCase(); if (XLWS.has(n)) return '_xlfn._xlws.' + n; if (XLFN.has(n)) return '_xlfn.' + n; return n; }
    return null;
  });
}
const BI_REV = (() => { const m = new Map(); for (let i = 0; i < 50; i++) { const c = fmt.getBuiltin(i); if (c && ![14, 22].includes(i) && !(i >= 27 && i <= 36)) m.set(c, i); } m.set('yyyy-mm-dd', 14); m.set('yyyy-mm-dd h:mm', 22); return m; })();
const BORDER_STYLES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
const hex = c => c ? 'FF' + c.replace('#', '').toUpperCase() : null;
const numStr = n => { if (!isFinite(n)) return '0'; return String(n); };

async function writeXlsx(wb) {
  wb.recalc();
  const zip = new JSZip();
  const files = {};
  const ct = [], wbRelsArr = [];
  const sstMap = new Map(); const sstList = [];
  const sstIdx = s => { let i = sstMap.get(s); if (i === undefined) { i = sstList.length; sstList.push(s); sstMap.set(s, i); } return i; };

  // 스타일 수집
  const fonts = [], fontKey = new Map(), fills = [], fillKey = new Map(), borders = [], borderKey = new Map(), nfs = [], nfKey = new Map(), xfs = [], xfKey = new Map();
  const intern = (list, map, o, str) => { const k = str; let i = map.get(k); if (i === undefined) { i = list.length; list.push(o); map.set(k, i); } return i; };
  const fontXml = f => `<font>${f.b ? '<b/>' : ''}${f.i ? '<i/>' : ''}${f.st ? '<strike/>' : ''}${f.u ? (f.u === 2 ? '<u val="double"/>' : '<u/>') : ''}<sz val="${f.sz}"/>${f.c ? `<color rgb="${hex(f.c)}"/>` : '<color theme="1"/>'}<name val="${esc(f.n)}"/><family val="2"/></font>`;
  const fillXml = c => c ? `<fill><patternFill patternType="solid"><fgColor rgb="${hex(c)}"/><bgColor indexed="64"/></patternFill></fill>` : null;
  const bdXml = b => { const side = (n, s) => s ? `<${n} style="${BORDER_STYLES.includes(s.s) ? s.s : 'thin'}"><color rgb="${hex(s.c || '#000000')}"/></${n}>` : `<${n}/>`; return `<border>${side('left', b.l)}${side('right', b.r)}${side('top', b.t)}${side('bottom', b.b)}<diagonal/></border>`; };
  intern(fills, fillKey, '<fill><patternFill patternType="none"/></fill>', 'none'); intern(fills, fillKey, '<fill><patternFill patternType="gray125"/></fill>', 'gray');
  const xfIndex = new Map();
  const xfFor = sid => {
    let i = xfIndex.get(sid); if (i !== undefined) return i;
    const st = wb.style(sid);
    const fi = intern(fonts, fontKey, fontXml(st.font), fontXml(st.font));
    const fl = st.fill ? intern(fills, fillKey, fillXml(st.fill), st.fill) : 0;
    const bx = bdXml(st.bd); const bi = intern(borders, borderKey, bx, bx);
    let nid = 0;
    if (st.nf !== 'General') { if (BI_REV.has(st.nf)) nid = BI_REV.get(st.nf); else { if (!nfKey.has(st.nf)) { nfKey.set(st.nf, 164 + nfs.length); nfs.push(st.nf); } nid = nfKey.get(st.nf); } }
    const al = st.al; const hasAl = al.h || al.v || al.w || al.ind || al.rot;
    const x = `<xf numFmtId="${nid}" fontId="${fi}" fillId="${fl}" borderId="${bi}" xfId="0"${nid ? ' applyNumberFormat="1"' : ''} applyFont="1"${fl ? ' applyFill="1"' : ''}${bi ? ' applyBorder="1"' : ''}${hasAl ? ' applyAlignment="1"' : ''}${st.qp ? ' quotePrefix="1"' : ''}>${hasAl ? `<alignment${al.h ? ` horizontal="${al.h}"` : ''}${al.v ? ` vertical="${al.v}"` : ''}${al.w ? ' wrapText="1"' : ''}${al.ind ? ` indent="${al.ind}"` : ''}${al.rot ? ` textRotation="${al.rot}"` : ''}/>` : ''}</xf>`;
    i = xfs.length; xfs.push(x); xfIndex.set(sid, i); return i;
  };
  xfFor(0);
  // dxf 수집
  const dxfs = []; const dxfKey = new Map();
  const dxfFor = st => {
    st = st || {}; const k = JSON.stringify(st); let i = dxfKey.get(k); if (i !== undefined) return i;
    let x = '<dxf>';
    if (st.b || st.i || st.color || st.st || st.u) x += `<font>${st.b ? '<b/>' : ''}${st.i ? '<i/>' : ''}${st.st ? '<strike/>' : ''}${st.u ? '<u/>' : ''}${st.color ? `<color rgb="${hex(st.color)}"/>` : ''}</font>`;
    if (st.nf) x += `<numFmt numFmtId="${200 + dxfs.length}" formatCode="${esc(st.nf)}"/>`;
    if (st.fill) x += `<fill><patternFill patternType="solid"><fgColor rgb="${hex(st.fill)}"/><bgColor rgb="${hex(st.fill)}"/></patternFill></fill>`;
    if (st.bd) { x += '<border>'; for (const [n, kk] of [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b']]) x += st.bd[kk] ? `<${n} style="${st.bd[kk].s}"><color rgb="${hex(st.bd[kk].c || '#000000')}"/></${n}>` : ''; x += '</border>'; }
    x += '</dxf>'; i = dxfs.length; dxfs.push(x); dxfKey.set(k, i); return i;
  };

  // 값 평가 도우미
  const rangeVals = (refStr, sh0) => {
    const p = F.parseRef(refStr); if (!p) return null;
    const sh = p.sheet ? wb.sheetByName(p.sheet) : sh0; if (!sh) return null;
    const out = []; for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) out.push(F.getV(sh, r, c));
    return { vals: out, rows: p.r2 - p.r1 + 1, cols: p.c2 - p.c1 + 1 };
  };

  const sheetFiles = []; const drawingInfo = [];
  let chartN = 0, imgN = 0, tableN = 0, commentN = 0, drawingN = 0;
  const media = [];
  for (let si = 0; si < wb.sheets.length; si++) {
    const sh = wb.sheets[si]; const n = si + 1;
    const rels = []; // {id,type,target,ext}
    const addRel = (type, target, ext) => { const id = 'rId' + (rels.length + 1); rels.push({ id, type, target, ext }); return id; };
    const ex = sh.extent();
    // 행별 셀 수집
    const rowsMap = new Map();
    const push = (r, c, cell) => { let a = rowsMap.get(r); if (!a) rowsMap.set(r, a = []); a.push([c, cell]); };
    for (const [k, cell] of sh.cells) push(Math.floor(k / COLMAX), k % COLMAX, cell);
    for (const [k, v] of sh.spill) { const r = Math.floor(k / COLMAX), c = k % COLMAX; if (!sh.cells.has(k)) push(r, c, { v, s: 0, spillChild: true }); }
    for (const r of sh.rowH.keys()) if (!rowsMap.has(r)) rowsMap.set(r, []);
    for (const r of sh.hiddenRows) if (!rowsMap.has(r)) rowsMap.set(r, []);
    const rowKeys = [...rowsMap.keys()].sort((a, b) => a - b);
    let maxR = 0, maxC = 0; const sd = [];
    for (const r of rowKeys) {
      const cells = rowsMap.get(r).sort((a, b) => a[0] - b[0]);
      const ht = sh.rowH.get(r); const hid = sh.hiddenRows.has(r) || sh.filterHidden.has(r);
      let rowXml = `<row r="${r + 1}"${ht !== undefined ? ` ht="${(ht * 0.75).toFixed(2)}" customHeight="1"` : ''}${hid ? ' hidden="1"' : ''}>`;
      for (const [c, cell] of cells) {
        const ref = colName(c) + (r + 1); const s = cell.s ? xfFor(cell.s) : 0;
        if (r > maxR) maxR = r; if (c > maxC) maxC = c;
        const sAttr = s ? ` s="${s}"` : '';
        if (cell.f !== undefined) {
          let v = F.getV(sh, r, c);
          const isAnchor = sh.spillRanges.has(r * COLMAX + c);
          let fAttr = ''; if (isAnchor) { const sr = sh.spillRanges.get(r * COLMAX + c); fAttr = ` t="array" ref="${colName(sr.c1)}${sr.r1 + 1}:${colName(sr.c2)}${sr.r2 + 1}"`; } else if (sh.anchors.has(r * COLMAX + c)) fAttr = ` t="array" ref="${ref}"`;
          let t = '', vx = '';
          if (v instanceof F.XlErr) { t = ' t="e"'; vx = `<v>${esc(v.code)}</v>`; }
          else if (typeof v === 'string') { t = ' t="str"'; vx = `<v>${esc(v)}</v>`; }
          else if (typeof v === 'boolean') { t = ' t="b"'; vx = `<v>${v ? 1 : 0}</v>`; }
          else if (typeof v === 'number') vx = `<v>${numStr(v)}</v>`;
          rowXml += `<c r="${ref}"${sAttr}${t}><f${fAttr}>${esc(fileFormula(expandThisRow(cell.f, sh, r, c)))}</f>${vx}</c>`;
        } else {
          const v = cell.v;
          if (v === null || v === undefined) { if (s) rowXml += `<c r="${ref}"${sAttr}/>`; }
          else if (typeof v === 'number') rowXml += `<c r="${ref}"${sAttr}><v>${numStr(v)}</v></c>`;
          else if (typeof v === 'boolean') rowXml += `<c r="${ref}"${sAttr} t="b"><v>${v ? 1 : 0}</v></c>`;
          else if (v instanceof F.XlErr) rowXml += `<c r="${ref}"${sAttr} t="e"><v>${esc(v.code)}</v></c>`;
          else rowXml += `<c r="${ref}"${sAttr} t="s"><v>${sstIdx(String(v))}</v></c>`;
        }
      }
      rowXml += '</row>'; sd.push(rowXml);
    }
    // 열
    const colSet = new Set([...sh.colW.keys(), ...sh.hiddenCols]); const cols = [...colSet].sort((a, b) => a - b);
    let colsXml = '';
    for (let i = 0; i < cols.length;) {
      let j = i; const c = cols[i]; const w = sh.colW.has(c) ? sh.colW.get(c) : sh.defColW; const hid = sh.hiddenCols.has(c);
      while (j + 1 < cols.length && cols[j + 1] === cols[j] + 1 && ((sh.colW.has(cols[j + 1]) ? sh.colW.get(cols[j + 1]) : sh.defColW) === w) && sh.hiddenCols.has(cols[j + 1]) === hid) j++;
      colsXml += `<col min="${c + 1}" max="${cols[j] + 1}" width="${Math.max(0, (w - 5) / 7).toFixed(2)}" customWidth="1"${hid ? ' hidden="1"' : ''}/>`;
      i = j + 1;
    }
    // 시트 XML
    let x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + NS_R + '">';
    x += `<sheetPr>${sh.tabColor ? `<tabColor rgb="${hex(sh.tabColor)}"/>` : ''}${sh.print.fitW ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>`;
    x += `<dimension ref="A1${maxR || maxC ? ':' + colName(maxC) + (maxR + 1) : ''}"/>`;
    const sel = sh.view.sel || { r: 0, c: 0 };
    const frz = sh.freeze.r || sh.freeze.c;
    x += `<sheetViews><sheetView${si === wb.active ? ' tabSelected="1"' : ''}${sh.showGrid ? '' : ' showGridLines="0"'}${sh.showHeadings ? '' : ' showRowColHeaders="0"'}${sh.zoom !== 100 ? ` zoomScale="${sh.zoom}" zoomScaleNormal="${sh.zoom}"` : ''} workbookViewId="0">`;
    if (frz) { const tl = colName(sh.freeze.c) + (sh.freeze.r + 1); x += `<pane${sh.freeze.c ? ` xSplit="${sh.freeze.c}"` : ''}${sh.freeze.r ? ` ySplit="${sh.freeze.r}"` : ''} topLeftCell="${tl}" activePane="${sh.freeze.r && sh.freeze.c ? 'bottomRight' : sh.freeze.r ? 'bottomLeft' : 'topRight'}" state="frozen"/>`; }
    x += `<selection${frz ? ` pane="${sh.freeze.r && sh.freeze.c ? 'bottomRight' : sh.freeze.r ? 'bottomLeft' : 'topRight'}"` : ''} activeCell="${colName(sel.c)}${sel.r + 1}" sqref="${colName(sel.c)}${sel.r + 1}"/></sheetView></sheetViews>`;
    x += `<sheetFormatPr${sh.defColW !== 64 ? ` defaultColWidth="${((sh.defColW - 5) / 7).toFixed(2)}"` : ''} defaultRowHeight="${(sh.defRowH * 0.75).toFixed(2)}"${sh.defRowH !== 20 ? ' customHeight="1"' : ''}/>`;
    if (colsXml) x += '<cols>' + colsXml + '</cols>';
    x += '<sheetData>' + sd.join('') + '</sheetData>';
    // 자동 필터 (표와 겹치면 표 쪽에 기록)
    const tblOfFilter = sh.filter && sh.tables.find(t => t.rg.r1 === sh.filter.ref.r1 && t.rg.c1 === sh.filter.ref.c1);
    if (sh.filter && !tblOfFilter) x += autoFilterXml(sh.filter);
    if (sh.merges.length) x += `<mergeCells count="${sh.merges.length}">` + sh.merges.map(m => `<mergeCell ref="${colName(m.c1)}${m.r1 + 1}:${colName(m.c2)}${m.r2 + 1}"/>`).join('') + '</mergeCells>';
    // 조건부 서식
    let pri = 1;
    const sq = rs => rs.map(r => `${colName(r.c1)}${r.r1 + 1}${r.r1 === r.r2 && r.c1 === r.c2 ? '' : ':' + colName(r.c2) + (r.r2 + 1)}`).join(' ');
    for (const rule of sh.cf) {
      let inner = '';
      const dx = () => dxfFor(rule.style);
      const tl = colName(rule.ranges[0].c1) + (rule.ranges[0].r1 + 1);
      switch (rule.type) {
        case 'cellIs': inner = `<cfRule type="cellIs" dxfId="${dx()}" priority="${pri++}" operator="${rule.op}"><formula>${esc(rule.f1 || '0')}</formula>${/between/i.test(rule.op) ? `<formula>${esc(rule.f2 || '0')}</formula>` : ''}</cfRule>`; break;
        case 'text': { const t = rule.text || ''; const f = rule.op === 'containsText' ? `NOT(ISERROR(SEARCH("${t.replace(/"/g, '""')}",${tl})))` : rule.op === 'notContainsText' ? `ISERROR(SEARCH("${t.replace(/"/g, '""')}",${tl}))` : rule.op === 'beginsWith' ? `LEFT(${tl},${t.length})="${t.replace(/"/g, '""')}"` : `RIGHT(${tl},${t.length})="${t.replace(/"/g, '""')}"`; inner = `<cfRule type="${rule.op}" dxfId="${dx()}" priority="${pri++}" operator="${rule.op === 'containsText' ? 'containsText' : rule.op === 'notContainsText' ? 'notContains' : rule.op === 'beginsWith' ? 'beginsWith' : 'endsWith'}" text="${esc(t)}"><formula>${esc(f)}</formula></cfRule>`; break; }
        case 'expr': inner = `<cfRule type="expression" dxfId="${dx()}" priority="${pri++}"><formula>${esc((rule.f1 || '').replace(/^=/, ''))}</formula></cfRule>`; break;
        case 'top': inner = `<cfRule type="top10" dxfId="${dx()}" priority="${pri++}"${rule.pct ? ' percent="1"' : ''}${rule.bottom ? ' bottom="1"' : ''} rank="${rule.rank}"/>`; break;
        case 'avg': inner = `<cfRule type="aboveAverage" dxfId="${dx()}" priority="${pri++}"${rule.above ? '' : ' aboveAverage="0"'}${rule.eq ? ' equalAverage="1"' : ''}/>`; break;
        case 'dup': inner = `<cfRule type="duplicateValues" dxfId="${dx()}" priority="${pri++}"/>`; break;
        case 'uniq': inner = `<cfRule type="uniqueValues" dxfId="${dx()}" priority="${pri++}"/>`; break;
        case 'blank': inner = `<cfRule type="containsBlanks" dxfId="${dx()}" priority="${pri++}"><formula>LEN(TRIM(${tl}))=0</formula></cfRule>`; break;
        case 'notblank': inner = `<cfRule type="notContainsBlanks" dxfId="${dx()}" priority="${pri++}"><formula>LEN(TRIM(${tl}))&gt;0</formula></cfRule>`; break;
        case 'err': inner = `<cfRule type="containsErrors" dxfId="${dx()}" priority="${pri++}"><formula>ISERROR(${tl})</formula></cfRule>`; break;
        case 'noerr': inner = `<cfRule type="notContainsErrors" dxfId="${dx()}" priority="${pri++}"><formula>NOT(ISERROR(${tl}))</formula></cfRule>`; break;
        case 'scale': inner = `<cfRule type="colorScale" priority="${pri++}"><colorScale>${rule.vo.map(v => `<cfvo type="${v.t}"${v.v != null ? ` val="${esc(v.v)}"` : ''}/>`).join('')}${rule.colors.map(c => `<color rgb="${hex(c)}"/>`).join('')}</colorScale></cfRule>`; break;
        case 'bar': inner = `<cfRule type="dataBar" priority="${pri++}"><dataBar>${rule.vo.map(v => `<cfvo type="${v.t}"${v.v != null ? ` val="${esc(v.v)}"` : ''}/>`).join('')}<color rgb="${hex(rule.color)}"/></dataBar></cfRule>`; break;
      }
      if (inner) x += `<conditionalFormatting sqref="${sq(rule.ranges)}">${inner}</conditionalFormatting>`;
    }
    // 데이터 유효성
    if (sh.dv.length) {
      x += `<dataValidations count="${sh.dv.length}">`;
      for (const d of sh.dv) {
        x += `<dataValidation type="${d.type}"${d.errStyle && d.errStyle !== 'stop' ? ` errorStyle="${d.errStyle}"` : ''}${d.type !== 'list' && d.type !== 'custom' && d.op && d.op !== 'between' ? ` operator="${d.op}"` : ''}${d.allowBlank ? ' allowBlank="1"' : ''}${d.drop === false ? ' showDropDown="1"' : ''}${d.showInput ? ' showInputMessage="1"' : ''}${d.showErr !== false ? ' showErrorMessage="1"' : ''}${d.errTitle ? ` errorTitle="${esc(d.errTitle)}"` : ''}${d.err ? ` error="${esc(d.err)}"` : ''}${d.promptTitle ? ` promptTitle="${esc(d.promptTitle)}"` : ''}${d.prompt ? ` prompt="${esc(d.prompt)}"` : ''} sqref="${sq(d.ranges)}">`;
        if (d.f1 != null && d.f1 !== '') x += `<formula1>${esc(d.f1)}</formula1>`; if (d.f2 != null && d.f2 !== '' && /between/i.test(d.op || '')) x += `<formula2>${esc(d.f2)}</formula2>`;
        x += '</dataValidation>';
      }
      x += '</dataValidations>';
    }
    // 하이퍼링크
    if (sh.links.size) {
      x += '<hyperlinks>';
      for (const [k, l] of sh.links) { const ref = colName(k % COLMAX) + (Math.floor(k / COLMAX) + 1); let a = `<hyperlink ref="${ref}"`; if (l.url) a += ` r:id="${addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', l.url, true)}"`; if (l.loc) a += ` location="${esc(l.loc)}"`; if (l.tip) a += ` tooltip="${esc(l.tip)}"`; x += a + '/>'; }
      x += '</hyperlinks>';
    }
    if (sh.print.grid) x += '<printOptions gridLines="1"/>';
    const pmg = sh.print.margins || { l: 0.7, r: 0.7, t: 0.75, b: 0.75 };
    x += `<pageMargins left="${pmg.l}" right="${pmg.r}" top="${pmg.t}" bottom="${pmg.b}" header="0.3" footer="0.3"/>`;
    x += `<pageSetup paperSize="${sh.print.paper || 9}" orientation="${sh.print.orient}"${sh.print.fitW ? ` fitToWidth="${sh.print.fitW}" fitToHeight="0"` : ''}/>`;
    // 그림/차트
    if (sh.charts.length || sh.images.length) {
      drawingN++;
      const dn = drawingN; const drels = []; let dx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + NS_R + '" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">';
      const anchorXml = (a, inner, id, name) => {
        const left = XL.geomLeft(sh, a.c) + a.dx, top = XL.geomTop(sh, a.r) + a.dy;
        const toC = XL.geomColAt(sh, left + a.w), toR = XL.geomRowAt(sh, top + a.h);
        const emu = v => Math.round(v * 9525);
        return `<xdr:twoCellAnchor><xdr:from><xdr:col>${a.c}</xdr:col><xdr:colOff>${emu(a.dx)}</xdr:colOff><xdr:row>${a.r}</xdr:row><xdr:rowOff>${emu(a.dy)}</xdr:rowOff></xdr:from><xdr:to><xdr:col>${toC.i}</xdr:col><xdr:colOff>${emu(toC.off)}</xdr:colOff><xdr:row>${toR.i}</xdr:row><xdr:rowOff>${emu(toR.off)}</xdr:rowOff></xdr:to>${inner}<xdr:clientData/></xdr:twoCellAnchor>`;
      };
      let oid = 2;
      for (const ch of sh.charts) {
        chartN++; const cn = chartN;
        files[`xl/charts/chart${cn}.xml`] = chartXml(ch, sh, rangeVals); ct.push([`/xl/charts/chart${cn}.xml`, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml']);
        drels.push({ id: 'rId' + (drels.length + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart', target: `../charts/chart${cn}.xml` });
        dx += anchorXml(ch.anchor, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${oid}" name="차트 ${oid - 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${drels[drels.length - 1].id}"/></a:graphicData></a:graphic></xdr:graphicFrame>`); oid++;
      }
      for (const im of sh.images) {
        imgN++; const ext = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/webp': 'webp', 'image/svg+xml': 'svg' }[im.mime] || 'png';
        media.push({ path: `xl/media/image${imgN}.${ext}`, data: im.data.split(',')[1] }); drels.push({ id: 'rId' + (drels.length + 1), type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: `../media/image${imgN}.${ext}` });
        dx += anchorXml(im.anchor, `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${oid}" name="그림 ${oid - 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${drels[drels.length - 1].id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`); oid++;
      }
      dx += '</xdr:wsDr>';
      files[`xl/drawings/drawing${dn}.xml`] = dx; ct.push([`/xl/drawings/drawing${dn}.xml`, 'application/vnd.openxmlformats-officedocument.drawing+xml']);
      files[`xl/drawings/_rels/drawing${dn}.xml.rels`] = relsXml(drels);
      x += `<drawing r:id="${addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', `../drawings/drawing${dn}.xml`)}"/>`;
    }
    // 메모
    if (sh.notes.size) {
      commentN++; const cn = commentN;
      const authors = [...new Set([...sh.notes.values()].map(n => n.author || 'Author'))];
      let cx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>' + authors.map(a => `<author>${esc(a)}</author>`).join('') + '</authors><commentList>';
      let vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="' + cn + '"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
      let sn = 1;
      for (const [k, nt] of sh.notes) {
        const r = Math.floor(k / COLMAX), c = k % COLMAX;
        cx += `<comment ref="${colName(c)}${r + 1}" authorId="${authors.indexOf(nt.author || 'Author')}"><text><t xml:space="preserve">${esc(nt.text)}</t></text></comment>`;
        vml += `<v:shape id="_x0000_s${cn * 1000 + sn++}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:160pt;height:70pt;z-index:${sn};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${Math.max(0, r - 1)}, 2, ${c + 3}, 15, ${r + 3}, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
      }
      cx += '</commentList></comments>'; vml += '</xml>';
      files[`xl/comments${cn}.xml`] = cx; ct.push([`/xl/comments${cn}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml']);
      files[`xl/drawings/vmlDrawing${cn}.vml`] = vml;
      addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', `../comments${cn}.xml`);
      x += `<legacyDrawing r:id="${addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing', `../drawings/vmlDrawing${cn}.vml`)}"/>`;
    }
    // 표
    if (sh.tables.length) {
      x += `<tableParts count="${sh.tables.length}">`;
      for (const t of sh.tables) {
        tableN++; const tn = tableN; const rg = t.rg;
        const colsN = []; for (let c = rg.c1; c <= rg.c2; c++) { let nm = t.header ? F.getV(sh, rg.r1, c) : null; nm = nm == null || nm === '' ? 'Column' + (c - rg.c1 + 1) : String(nm); colsN.push(nm); }
        t.cols = colsN;
        const ref = `${colName(rg.c1)}${rg.r1 + 1}:${colName(rg.c2)}${rg.r2 + 1}`;
        const fRef = sh.filter && sh.filter.ref.r1 === rg.r1 && sh.filter.c1 === rg.c1 ? sh.filter : null;
        let tx = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${tn}" name="${esc(t.name)}" displayName="${esc(t.name)}" ref="${ref}"${t.header ? '' : ' headerRowCount="0"'}${t.totals ? ' totalsRowCount="1"' : ''}>`;
        if (t.header && t.filterBtn !== false) tx += `<autoFilter ref="${colName(rg.c1)}${rg.r1 + 1}:${colName(rg.c2)}${rg.r2 + 1 - (t.totals ? 1 : 0)}"/>`;
        tx += `<tableColumns count="${colsN.length}">` + colsN.map((n, i) => `<tableColumn id="${i + 1}" name="${esc(n)}"/>`).join('') + '</tableColumns>';
        tx += `<tableStyleInfo name="${t.style || 'TableStyleMedium2'}" showFirstColumn="${t.firstCol ? 1 : 0}" showLastColumn="0" showRowStripes="${t.banded === false ? 0 : 1}" showColumnStripes="0"/></table>`;
        files[`xl/tables/table${tn}.xml`] = tx; ct.push([`/xl/tables/table${tn}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml']);
        x += `<tablePart r:id="${addRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/table', `../tables/table${tn}.xml`)}"/>`;
      }
      x += '</tableParts>';
    }
    x += '</worksheet>';
    files[`xl/worksheets/sheet${n}.xml`] = x; ct.push([`/xl/worksheets/sheet${n}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml']);
    if (rels.length) files[`xl/worksheets/_rels/sheet${n}.xml.rels`] = relsXml(rels.map(r => ({ id: r.id, type: r.type, target: r.target, ext: r.ext })));
    wbRelsArr.push({ id: 'rId' + n, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet', target: `worksheets/sheet${n}.xml` });
  }
  // styles.xml
  let sx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
  if (nfs.length) sx += `<numFmts count="${nfs.length}">` + nfs.map((c, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(c)}"/>`).join('') + '</numFmts>';
  sx += `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders>`;
  sx += '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>';
  sx += `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`;
  sx += `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;
  files['xl/styles.xml'] = sx; ct.push(['/xl/styles.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml']);
  // sharedStrings
  files['xl/sharedStrings.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + sstList.length + '" uniqueCount="' + sstList.length + '">' + sstList.map(s => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('') + '</sst>';
  ct.push(['/xl/sharedStrings.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml']);
  wbRelsArr.push({ id: 'rIdStyles', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', target: 'styles.xml' });
  wbRelsArr.push({ id: 'rIdSst', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings', target: 'sharedStrings.xml' });
  // workbook.xml
  let wx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + NS_R + '">';
  wx += `<workbookPr${wb.d1904 ? ' date1904="1"' : ''} defaultThemeVersion="124226"/><bookViews><workbookView activeTab="${wb.active || 0}"/></bookViews><sheets>`;
  wx += wb.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}"${s.state && s.state !== 'visible' ? ` state="${s.state}"` : ''} r:id="rId${i + 1}"/>`).join('') + '</sheets>';
  const dn = [];
  for (const [, d] of wb.names) dn.push(`<definedName name="${esc(d.name)}"${d.scope != null ? ` localSheetId="${d.scope}"` : ''}>${esc(fileFormula(d.ref))}</definedName>`);
  wb.sheets.forEach((s, i) => { if (s.print.area) { const a = s.print.area; dn.push(`<definedName name="_xlnm.Print_Area" localSheetId="${i}">${esc(F.sheetPrefix(s.name))}$${colName(a.c1)}$${a.r1 + 1}:$${colName(a.c2)}$${a.r2 + 1}</definedName>`); } });
  if (dn.length) wx += '<definedNames>' + dn.join('') + '</definedNames>';
  wx += '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>';
  files['xl/workbook.xml'] = wx; ct.push(['/xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml']);
  files['xl/_rels/workbook.xml.rels'] = relsXml(wbRelsArr);
  files['_rels/.rels'] = relsXml([{ id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', target: 'xl/workbook.xml' }, { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' }, { id: 'rId3', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties', target: 'docProps/app.xml' }]);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  files['docProps/core.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>엑셀 작업실</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`;
  files['docProps/app.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>';
  ct.push(['/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'], ['/docProps/app.xml', 'application/vnd.openxmlformats-officedocument.extended-properties+xml']);
  const exts = new Set(['png', 'jpeg', 'gif', 'bmp', 'webp', 'svg']);
  let ctx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>';
  const mimeExt = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
  for (const e of exts) ctx += `<Default Extension="${e}" ContentType="${mimeExt[e]}"/>`;
  ctx += ct.map(([p, t]) => `<Override PartName="${p}" ContentType="${t}"/>`).join('') + '</Types>';
  files['[Content_Types].xml'] = ctx;
  for (const [p, c] of Object.entries(files)) zip.file(p, c);
  for (const m of media) zip.file(m.path, m.data, { base64: true });
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}
function expandThisRow(f, sh, r, c) {
  if (!/\[@|\[#This Row\]/i.test(f)) return f;
  const t = sh.tables.find(t => r >= t.rg.r1 && r <= t.rg.r2 && c >= t.rg.c1 && c <= t.rg.c2);
  if (!t) return f;
  return f.replace(/(^|[^\w\]])\[@([^\]]+)\]/g, (m, p, col) => p + t.name + '[[#This Row],[' + col + ']]');
}
function relsXml(list) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list.map(r => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"${r.ext ? ' TargetMode="External"' : ''}/>`).join('') + '</Relationships>';
}
function autoFilterXml(flt) {
  const rg = flt.ref; let x = `<autoFilter ref="${colName(rg.c1)}${rg.r1 + 1}:${colName(rg.c2)}${rg.r2 + 1}">`;
  for (const [idx, cr] of Object.entries(flt.cols || {})) {
    if (cr.vals) x += `<filterColumn colId="${idx}"><filters${cr.blank ? ' blank="1"' : ''}>${cr.vals.map(v => `<filter val="${esc(v)}"/>`).join('')}</filters></filterColumn>`;
    else if (cr.custom) x += `<filterColumn colId="${idx}"><customFilters${cr.and ? ' and="1"' : ''}>${cr.custom.map(c => `<customFilter operator="${c.op}" val="${esc(c.val)}"/>`).join('')}</customFilters></filterColumn>`;
  }
  return x + '</autoFilter>';
}

/* ---------- 차트 XML ---------- */
function chartXml(ch, sh, rangeVals) {
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const palette = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E'];
  const strCache = (vals) => `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v instanceof F.XlErr ? v.code : v == null ? '' : (typeof v === 'number' ? fmt.numToStr(v) : String(v)))}</c:v></c:pt>`).join('')}</c:strCache>`;
  const numCache = (vals) => `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => typeof v === 'number' ? `<c:pt idx="${i}"><c:v>${numStr(v)}</c:v></c:pt>` : '').join('')}</c:numCache>`;
  const refOrLit = (o, kind) => {
    if (!o) return '';
    if (o.ref) { const rv = rangeVals(o.ref, sh); const vals = rv ? rv.vals : []; return kind === 'num' ? `<c:numRef><c:f>${esc(o.ref)}</c:f>${numCache(vals)}</c:numRef>` : `<c:strRef><c:f>${esc(o.ref)}</c:f>${strCache(vals)}</c:strRef>`; }
    const vals = o.lit || []; return kind === 'num' ? `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:numLit>` : `<c:strLit><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strLit>`;
  };
  const txEl = nm => !nm ? '' : nm.ref ? `<c:tx><c:strRef><c:f>${esc(nm.ref)}</c:f>${strCache(rangeVals(nm.ref, sh) ? rangeVals(nm.ref, sh).vals : [])}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(nm.text || '')}</c:v></c:tx>`;
  const richTitle = t => t ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${esc(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '';
  const isPie = ch.type === 'pie' || ch.type === 'doughnut';
  const sers = ch.series.map((s, i) => {
    const col = (s.color || '#' + palette[i % palette.length]).replace('#', '');
    let x = `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${txEl(s.name)}`;
    if (ch.type === 'line') x += `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>`;
    else if (ch.type === 'scatter') x += `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></c:spPr></c:marker>`;
    else if (!isPie) x += `<c:spPr><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></c:spPr>` + (ch.type === 'col' || ch.type === 'bar' ? '<c:invertIfNegative val="0"/>' : '');
    else { const n = (rangeVals(s.val && s.val.ref || '', sh) || { vals: [] }).vals.length || (s.val && s.val.lit ? s.val.lit.length : 0); x += '<c:spPr/>'; for (let k = 0; k < n; k++) x += `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${palette[k % palette.length]}"/></a:solidFill></c:spPr></c:dPt>`; }
    if (ch.type === 'scatter') x += `<c:xVal>${refOrLit(s.x, 'num')}</c:xVal><c:yVal>${refOrLit(s.y, 'num')}</c:yVal><c:smooth val="0"/>`;
    else { if (s.cat) x += `<c:cat>${refOrLit(s.cat, 'str')}</c:cat>`; x += `<c:val>${refOrLit(s.val, 'num')}</c:val>`; if (ch.type === 'line') x += `<c:smooth val="${ch.smooth ? 1 : 0}"/>`; }
    return x + '</c:ser>';
  }).join('');
  const grp = ch.grouping === 'stacked' ? 'stacked' : ch.grouping === 'percent' ? 'percentStacked' : 'clustered';
  let plot = '';
  if (ch.type === 'col' || ch.type === 'bar') plot = `<c:barChart><c:barDir val="${ch.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grp}"/><c:varyColors val="0"/>${sers}<c:gapWidth val="150"/>${grp !== 'clustered' ? '<c:overlap val="100"/>' : ''}<c:axId val="111"/><c:axId val="222"/></c:barChart>`;
  else if (ch.type === 'line') plot = `<c:lineChart><c:grouping val="${grp === 'clustered' ? 'standard' : grp}"/><c:varyColors val="0"/>${sers}<c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart>`;
  else if (ch.type === 'area') plot = `<c:areaChart><c:grouping val="${grp === 'clustered' ? 'standard' : grp}"/><c:varyColors val="0"/>${sers}<c:axId val="111"/><c:axId val="222"/></c:areaChart>`;
  else if (ch.type === 'pie') plot = `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`;
  else if (ch.type === 'doughnut') plot = `<c:doughnutChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
  else plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}<c:axId val="111"/><c:axId val="222"/></c:scatterChart>`;
  let axes = '';
  if (!isPie) {
    const horiz = ch.type === 'bar';
    if (ch.type === 'scatter') axes = `<c:valAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${richTitle(ch.xTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${richTitle(ch.yTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
    else axes = `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horiz ? 'l' : 'b'}"/>${richTitle(ch.xTitle)}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horiz ? 'b' : 'l'}"/><c:majorGridlines/>${richTitle(ch.yTitle)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_R}"><c:roundedCorners val="0"/><c:chart>${ch.title ? richTitle(ch.title) + '<c:autoTitleDeleted val="0"/>' : '<c:autoTitleDeleted val="1"/>'}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${ch.legend ? `<c:legend><c:legendPos val="${ch.legend}"/><c:overlay val="0"/></c:legend>` : ''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

/* ---------- 지오메트리 (px, 100%) ---------- */
XL.geomLeft = (sh, c) => { let x = c * sh.defColW; for (const [i, w] of sh.colW) if (i < c) x += w - sh.defColW; for (const i of sh.hiddenCols) if (i < c) x -= (sh.colW.has(i) ? sh.colW.get(i) : sh.defColW); return x; };
XL.geomTop = (sh, r) => { let y = r * sh.defRowH; for (const [i, h] of sh.rowH) if (i < r) y += h - sh.defRowH; for (const i of sh.hiddenRows) if (i < r) y -= (sh.rowH.has(i) ? sh.rowH.get(i) : sh.defRowH); return y; };
XL.geomColAt = (sh, x) => { let acc = 0; for (let c = 0; c < COLMAX; c++) { const w = sh.colWidth(c); if (x < acc + w || c === COLMAX - 1) return { i: c, off: Math.max(0, x - acc) }; acc += w; } return { i: 0, off: 0 }; };
XL.geomRowAt = (sh, y) => { let acc = 0; for (let r = 0; r < ROWMAX; r++) { const h = sh.rowHeight(r); if (y < acc + h || r > 100000) return { i: r, off: Math.max(0, y - acc) }; acc += h; } return { i: 0, off: 0 }; };

/* ---------- CSV ---------- */
function parseCsv(text, delim) {
  if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
  if (!delim) { const first = text.split(/\r?\n/)[0] || ''; const cnt = d => (first.match(new RegExp(d === '\t' ? '\t' : '\\' + d, 'g')) || []).length; delim = [',', '\t', ';', '|'].map(d => [d, cnt(d)]).sort((a, b) => b[1] - a[1])[0][0]; }
  const rows = []; let row = [], cur = '', q = false, i = 0; const n = text.length;
  while (i < n) {
    const ch = text[i];
    if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i += 2; continue; } q = false; i++; continue; } cur += ch; i++; continue; }
    if (ch === '"' && cur === '') { q = true; i++; continue; }
    if (ch === delim) { row.push(cur); cur = ''; i++; continue; }
    if (ch === '\r') { i++; continue; }
    if (ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; i++; continue; }
    cur += ch; i++;
  }
  if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
  return rows;
}
function decodeText(buf) {
  const u8 = new Uint8Array(buf);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(u8); } catch (e) { }
  try { return new TextDecoder('euc-kr').decode(u8); } catch (e) { }
  return new TextDecoder('utf-8').decode(u8);
}
function readCsv(buf, fileName) {
  const text = decodeText(buf);
  const rows = parseCsv(text, /\.tsv$/i.test(fileName || '') ? '\t' : null);
  const wb = XL.newWorkbook(1); const sh = wb.sheets[0];
  rows.forEach((row, r) => row.forEach((v, c) => { if (v === '') return; const t = fmt.parseTyped(v); const s = t && t.nf ? wb.patch(0, { nf: t.nf }) : 0; if (t && !/^0\d/.test(v.trim()) ) sh.set(r, c, { v: t.v, s }); else sh.set(r, c, { v, s: 0 }); }));
  wb.fileName = fileName; sh.name = (fileName || 'Sheet1').replace(/\.[^.]+$/, '').replace(/[\\/?*\[\]:]/g, '').slice(0, 31) || 'Sheet1';
  wb.recalc(); return wb;
}
function writeCsv(wb, sh) {
  const ex = sh.extent(); const lines = [];
  for (let r = 0; r <= ex.r; r++) {
    const row = [];
    for (let c = 0; c <= ex.c; c++) { let t = wb.display(sh, r, c).text; if (/[",\r\n]/.test(t)) t = '"' + t.replace(/"/g, '""') + '"'; row.push(t); }
    lines.push(row.join(','));
  }
  return '﻿' + lines.join('\r\n');
}

XL.io = { readXlsx, writeXlsx, readCsv, writeCsv, parseCsv, decodeText, cleanFormula };
})(window.XL = window.XL || {});
