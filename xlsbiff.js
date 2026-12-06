/* XLS(BIFF8) 읽기 전용 파서: OLE2 복합 파일 + 레코드 + 수식 디코더 */
(function (XL) {
'use strict';
const F = XL.F, fmt = XL.fmt;
const K = (r, c) => r * F.COLMAX + c;
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

/* ---------- OLE2 ---------- */
function readCfb(buf) {
  const u8 = new Uint8Array(buf); const dv = new DataView(buf instanceof ArrayBuffer ? buf : u8.buffer, u8.byteOffset, u8.byteLength);
  const sig = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
  for (let i = 0; i < 8; i++) if (u8[i] !== sig[i]) throw new Error('올바른 xls 파일이 아닙니다.');
  const ss = 1 << dv.getUint16(30, true), mss = 1 << dv.getUint16(32, true);
  const nFat = dv.getUint32(44, true), dirStart = dv.getUint32(48, true), cutoff = dv.getUint32(56, true), miniStart = dv.getUint32(60, true), nMini = dv.getUint32(64, true), difStart = dv.getUint32(68, true), nDif = dv.getUint32(72, true);
  const sec = n => u8.subarray((n + 1) * ss, (n + 2) * ss);
  const difat = []; for (let i = 0; i < 109; i++) { const v = dv.getUint32(76 + i * 4, true); if (v < 0xFFFFFFFA) difat.push(v); }
  let ds = difStart;
  for (let i = 0; i < nDif && ds < 0xFFFFFFFA; i++) { const s = sec(ds); const sdv = new DataView(s.buffer, s.byteOffset, s.byteLength); for (let j = 0; j < ss / 4 - 1; j++) { const v = sdv.getUint32(j * 4, true); if (v < 0xFFFFFFFA) difat.push(v); } ds = sdv.getUint32(ss - 4, true); }
  const fat = [];
  for (const d of difat.slice(0, nFat)) { const s = sec(d); const sdv = new DataView(s.buffer, s.byteOffset, s.byteLength); for (let j = 0; j < ss / 4; j++) fat.push(sdv.getUint32(j * 4, true)); }
  const chain = (start, table) => { const out = []; let n = start, guard = 0; while (n < 0xFFFFFFFA && guard++ < 5e6) { out.push(n); n = table[n]; } return out; };
  const readChain = (start) => { const ch = chain(start, fat); const out = new Uint8Array(ch.length * ss); ch.forEach((n, i) => out.set(sec(n), i * ss)); return out; };
  const dir = readChain(dirStart); const ddv = new DataView(dir.buffer);
  const entries = [];
  for (let i = 0; i < dir.length / 128; i++) {
    const o = i * 128; const nl = ddv.getUint16(o + 64, true); if (!nl) continue;
    let name = ''; for (let j = 0; j < nl / 2 - 1; j++) name += String.fromCharCode(ddv.getUint16(o + j * 2, true));
    entries.push({ name, type: dir[o + 66], start: ddv.getUint32(o + 116, true), size: ddv.getUint32(o + 120, true) });
  }
  const root = entries.find(e => e.type === 5);
  let miniStream = null, miniFat = null;
  const getStream = e => {
    if (e.size < cutoff && e.type === 2) {
      if (!miniStream) {
        miniStream = readChain(root.start);
        const mf = readChain(miniStart); const mdv = new DataView(mf.buffer); miniFat = []; for (let j = 0; j < mf.length / 4; j++) miniFat.push(mdv.getUint32(j * 4, true));
      }
      const ch = chain(e.start, miniFat); const out = new Uint8Array(ch.length * mss);
      ch.forEach((n, i) => out.set(miniStream.subarray(n * mss, (n + 1) * mss), i * mss));
      return out.subarray(0, e.size);
    }
    return readChain(e.start).subarray(0, e.size);
  };
  return { find: n => { const e = entries.find(x => x.name === n && x.type === 2); return e ? getStream(e) : null; } };
}

/* ---------- 함수 이름 표 ---------- */
const FN_NAMES = { 0: 'COUNT', 1: 'IF', 2: 'ISNA', 3: 'ISERROR', 4: 'SUM', 5: 'AVERAGE', 6: 'MIN', 7: 'MAX', 8: 'ROW', 9: 'COLUMN', 10: 'NA', 11: 'NPV', 12: 'STDEV', 13: 'DOLLAR', 14: 'FIXED', 15: 'SIN', 16: 'COS', 17: 'TAN', 18: 'ATAN', 19: 'PI', 20: 'SQRT', 21: 'EXP', 22: 'LN', 23: 'LOG10', 24: 'ABS', 25: 'INT', 26: 'SIGN', 27: 'ROUND', 28: 'LOOKUP', 29: 'INDEX', 30: 'REPT', 31: 'MID', 32: 'LEN', 33: 'VALUE', 34: 'TRUE', 35: 'FALSE', 36: 'AND', 37: 'OR', 38: 'NOT', 39: 'MOD', 46: 'VAR', 48: 'TEXT', 56: 'PV', 57: 'FV', 58: 'NPER', 59: 'PMT', 60: 'RATE', 62: 'IRR', 63: 'RAND', 64: 'MATCH', 65: 'DATE', 66: 'TIME', 67: 'DAY', 68: 'MONTH', 69: 'YEAR', 70: 'WEEKDAY', 71: 'HOUR', 72: 'MINUTE', 73: 'SECOND', 74: 'NOW', 75: 'AREAS', 76: 'ROWS', 77: 'COLUMNS', 78: 'OFFSET', 82: 'SEARCH', 83: 'TRANSPOSE', 86: 'TYPE', 97: 'ATAN2', 98: 'ASIN', 99: 'ACOS', 100: 'CHOOSE', 101: 'HLOOKUP', 102: 'VLOOKUP', 105: 'ISREF', 109: 'LOG', 111: 'CHAR', 112: 'LOWER', 113: 'UPPER', 114: 'PROPER', 115: 'LEFT', 116: 'RIGHT', 117: 'EXACT', 118: 'TRIM', 119: 'REPLACE', 120: 'SUBSTITUTE', 121: 'CODE', 124: 'FIND', 125: 'CELL', 126: 'ISERR', 127: 'ISTEXT', 128: 'ISNUMBER', 129: 'ISBLANK', 130: 'T', 131: 'N', 140: 'DATEVALUE', 141: 'TIMEVALUE', 142: 'SLN', 143: 'SYD', 144: 'DDB', 148: 'INDIRECT', 162: 'CLEAN', 163: 'MDETERM', 164: 'MINVERSE', 165: 'MMULT', 167: 'IPMT', 168: 'PPMT', 169: 'COUNTA', 183: 'PRODUCT', 184: 'FACT', 190: 'ISNONTEXT', 193: 'STDEVP', 194: 'VARP', 197: 'TRUNC', 198: 'ISLOGICAL', 211: 'LENB', 212: 'ROUNDUP', 213: 'ROUNDDOWN', 216: 'RANK', 219: 'ADDRESS', 220: 'DAYS360', 221: 'TODAY', 227: 'MEDIAN', 228: 'SUMPRODUCT', 229: 'SINH', 230: 'COSH', 231: 'TANH', 232: 'ASINH', 233: 'ACOSH', 234: 'ATANH', 247: 'DB', 252: 'FREQUENCY', 261: 'ERROR.TYPE', 269: 'AVEDEV', 276: 'COMBIN', 279: 'EVEN', 283: 'FISHER', 285: 'FLOOR', 288: 'CEILING', 293: 'NORMDIST', 294: 'NORMSDIST', 295: 'NORMINV', 296: 'NORMSINV', 297: 'STANDARDIZE', 298: 'ODD', 299: 'PERMUT', 300: 'POISSON', 307: 'CORREL', 308: 'COVAR', 309: 'FORECAST', 311: 'INTERCEPT', 312: 'PEARSON', 313: 'RSQ', 314: 'STEYX', 315: 'SLOPE', 318: 'DEVSQ', 319: 'GEOMEAN', 320: 'HARMEAN', 321: 'SUMSQ', 322: 'KURT', 323: 'SKEW', 325: 'LARGE', 326: 'SMALL', 327: 'QUARTILE', 328: 'PERCENTILE', 329: 'PERCENTRANK', 330: 'MODE', 336: 'CONCATENATE', 337: 'POWER', 342: 'RADIANS', 343: 'DEGREES', 344: 'SUBTOTAL', 345: 'SUMIF', 346: 'COUNTIF', 347: 'COUNTBLANK', 351: 'DATEDIF', 354: 'ROMAN', 359: 'HYPERLINK', 361: 'AVERAGEA', 362: 'MAXA', 363: 'MINA' };
const FN_FIXED = { 2: 1, 3: 1, 10: 0, 15: 1, 16: 1, 17: 1, 18: 1, 19: 0, 20: 1, 21: 1, 22: 1, 23: 1, 24: 1, 25: 1, 26: 1, 27: 2, 30: 2, 31: 3, 32: 1, 33: 1, 34: 0, 35: 0, 38: 1, 39: 2, 63: 0, 65: 3, 66: 3, 67: 1, 68: 1, 69: 1, 71: 1, 72: 1, 73: 1, 74: 0, 75: 1, 76: 1, 77: 1, 83: 1, 86: 1, 97: 2, 98: 1, 99: 1, 105: 1, 111: 1, 112: 1, 113: 1, 114: 1, 117: 2, 118: 1, 119: 4, 121: 1, 126: 1, 127: 1, 128: 1, 129: 1, 130: 1, 131: 1, 140: 1, 141: 1, 162: 1, 163: 1, 164: 1, 165: 2, 184: 1, 190: 1, 198: 1, 211: 1, 221: 0, 229: 1, 230: 1, 231: 1, 232: 1, 233: 1, 234: 1, 261: 1, 276: 2, 279: 1, 285: 2, 288: 2, 298: 1, 299: 2, 337: 2, 342: 1, 343: 1, 346: 2, 347: 1, 212: 2, 213: 2, 197: 1, 294: 1, 296: 1, 297: 3, 283: 1, 294: 1, 307: 2, 308: 2, 311: 2, 312: 2, 313: 2, 314: 2, 315: 2, 325: 2, 326: 2, 327: 2, 328: 2, 345: 2, 351: 3, 359: 1, 255: 0, 48: 2, 142: 3, 143: 4, 252: 2, 293: 4, 295: 3, 300: 3 };
const ERRS = { 0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A' };

async function readXls(buf, fileName) {
  const cfb = readCfb(buf);
  const data = cfb.find('Workbook') || cfb.find('Book');
  if (!data) throw new Error('Excel 통합 문서 스트림을 찾을 수 없습니다. (암호가 걸렸거나 Excel 5.0/95 이전 형식일 수 있습니다)');
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const u16 = o => dv.getUint16(o, true), u32 = o => dv.getUint32(o, true), i16 = o => dv.getInt16(o, true), f64 = o => dv.getFloat64(o, true);
  // 레코드 분할
  const recs = []; // {id, off, len, conts:[{off,len}]}
  for (let o = 0; o + 4 <= data.length;) {
    const id = u16(o), len = u16(o + 2);
    if (id === 0x3C && recs.length) recs[recs.length - 1].conts.push({ off: o + 4, len }); else recs.push({ id, off: o + 4, len, start: o, conts: [] });
    o += 4 + len;
  }
  const wb = new XL.Workbook(); wb.warnings = [];
  const warn = m => { if (!wb.warnings.includes(m)) wb.warnings.push(m); };
  warn('.xls 파일은 읽기만 지원합니다. 저장하면 .xlsx 형식의 새 파일로 저장됩니다.');
  // BIFF 문자열
  const readStr = (o, cch, flags) => {
    const wide = flags & 1; let s = '';
    if (wide) for (let i = 0; i < cch; i++) s += String.fromCharCode(u16(o + i * 2)); else for (let i = 0; i < cch; i++) s += String.fromCharCode(data[o + i]);
    return s;
  };
  const readUStr = (o, lenBytes) => { // cch(lenBytes) flags chars
    const cch = lenBytes === 1 ? data[o] : u16(o); let p = o + lenBytes; const fl = data[p++]; let rich = 0, ext = 0;
    if (fl & 8) { rich = u16(p); p += 2; } if (fl & 4) { ext = u32(p); p += 4; }
    const s = readStr(p, cch, fl); p += cch * ((fl & 1) ? 2 : 1) + rich * 4 + ext;
    return { s, end: p };
  };
  // 전역 레코드
  const fonts = [], formats = new Map(), xfs = [], sheetsInfo = [], sst = [], extSheets = [], names = [], externNames = []; let palette = null, d1904 = false, supbookInternal = [], curSup = -1;
  let i = 0;
  for (; i < recs.length; i++) {
    const r = recs[i];
    if (r.id === 0x0809) { const ver = u16(r.off); if (i === 0 && ver !== 0x0600) throw new Error('Excel 97 이전 형식(BIFF5)의 .xls 는 지원하지 않습니다. Excel에서 .xlsx로 저장한 뒤 열어 주세요.'); if (u16(r.off + 2) !== 0x0005 && i === 0) throw new Error('통합 문서가 아닙니다.'); continue; }
    if (r.id === 0x000A) { i++; break; }
    if (r.id === 0x0022) d1904 = u16(r.off) === 1;
    if (r.id === 0x002F) throw new Error('암호가 걸린 .xls 파일은 열 수 없습니다.');
    if (r.id === 0x0031) { // FONT
      const h = u16(r.off), fl = u16(r.off + 2), ci = u16(r.off + 4), w = u16(r.off + 6), ul = data[r.off + 10]; const cch = data[r.off + 14], f2 = data[r.off + 15];
      fonts.push({ n: readStr(r.off + 16, cch, f2), sz: h / 20, b: w >= 700 ? 1 : 0, i: fl & 2 ? 1 : 0, u: ul ? (ul === 2 || ul === 0x22 ? 2 : 1) : 0, st: fl & 8 ? 1 : 0, ci });
    }
    if (r.id === 0x041E) { const idx = u16(r.off); const o = readUStr(r.off + 2, 2); formats.set(idx, o.s); }
    if (r.id === 0x00E0) xfs.push({ font: u16(r.off), fmt: u16(r.off + 2), flags: u16(r.off + 4), al: data[r.off + 6], rot: data[r.off + 7], ind: data[r.off + 8] & 15, b10: u32(r.off + 10), b14: u32(r.off + 14), c18: u16(r.off + 18) });
    if (r.id === 0x0092) { const n = u16(r.off); palette = []; for (let k = 0; k < n; k++) { const o = r.off + 2 + k * 4; palette.push([data[o], data[o + 1], data[o + 2]].map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase()); } }
    if (r.id === 0x0085) { const off = u32(r.off), vis = data[r.off + 4], cch = data[r.off + 6], fl = data[r.off + 7]; sheetsInfo.push({ off, vis, type: data[r.off + 5], name: readStr(r.off + 8, cch, fl) }); }
    if (r.id === 0x00FC) { // SST
      const chunks = [data.subarray(r.off, r.off + r.len)].concat(r.conts.map(c => data.subarray(c.off, c.off + c.len)));
      let ci = 0, pos = 8; const uniq = u32(r.off + 4);
      const cdv = c => new DataView(c.buffer, c.byteOffset, c.byteLength);
      const skip = n => { while (n > 0) { const av = chunks[ci].length - pos; if (av <= 0) { if (ci + 1 >= chunks.length) return; ci++; pos = 0; continue; } const k = Math.min(av, n); pos += k; n -= k; } };
      for (let k = 0; k < uniq; k++) {
        if (pos >= chunks[ci].length && ci + 1 < chunks.length) { ci++; pos = 0; }
        if (ci >= chunks.length || pos + 3 > chunks[ci].length) break;
        const c = chunks[ci]; const cch = cdv(c).getUint16(pos, true); let fl = c[pos + 2]; pos += 3; let rich = 0, ext = 0;
        if (fl & 8) { rich = cdv(chunks[ci]).getUint16(pos, true); pos += 2; } if (fl & 4) { ext = cdv(chunks[ci]).getUint32(pos, true); pos += 4; }
        let s = '', rem = cch, wide = fl & 1;
        while (rem > 0) {
          if (pos >= chunks[ci].length) { ci++; pos = 0; if (ci >= chunks.length) break; wide = chunks[ci][pos++] & 1; }
          const cc = chunks[ci]; const bp = wide ? 2 : 1; const take = Math.min(rem, Math.floor((cc.length - pos) / bp));
          if (take <= 0) { ci++; pos = 0; if (ci >= chunks.length) break; wide = chunks[ci][pos++] & 1; continue; }
          for (let j = 0; j < take; j++) { s += wide ? String.fromCharCode(cc[pos + j * 2] | (cc[pos + j * 2 + 1] << 8)) : String.fromCharCode(cc[pos + j]); }
          pos += take * bp; rem -= take;
        }
        skip(rich * 4 + ext); sst.push(s);
      }
    }
    if (r.id === 0x01AE) { const cnt = u16(r.off); curSup++; supbookInternal.push(u16(r.off + 2) === 0x0401 && cnt >= 0 ? true : (r.len === 4 && u16(r.off + 2) === 0x0401)); externNames[curSup] = []; }
    if (r.id === 0x0023) { const o = readUStr(r.off + 6, 1); if (curSup >= 0) externNames[curSup].push(o.s); }
    if (r.id === 0x0017) { const n = u16(r.off); for (let k = 0; k < n; k++) { const o = r.off + 2 + k * 6; extSheets.push({ sup: u16(o), first: i16(o + 2), last: i16(o + 4) }); } }
    if (r.id === 0x0018) { const fl = u16(r.off), cch = data[r.off + 3], cce = u16(r.off + 4), itab = u16(r.off + 8); const nfl = data[r.off + 14]; const name = readStr(r.off + 15, cch, nfl); const rg = r.off + 15 + cch * ((nfl & 1) ? 2 : 1); names.push({ fl, name, itab, rgce: data.subarray(rg, rg + cce), builtin: !!(fl & 0x20) }); }
  }
  wb.d1904 = d1904;
  if (fonts.length) wb.defFont = { n: fonts[0].n, sz: fonts[0].sz };
  wb.initStyles();
  const pal = idx => { if (idx === 64 || idx === 0x7FFF) return null; if (idx === 65) return '#FFFFFF'; if (palette && idx >= 8 && idx - 8 < palette.length) return '#' + palette[idx - 8]; const c = INDEXED[idx]; return c ? '#' + c : null; };
  const fontAt = idx => fonts[idx < 4 ? idx : idx - 1] || fonts[0] || { n: wb.defFont.n, sz: wb.defFont.sz, b: 0, i: 0, u: 0, st: 0, ci: 0x7FFF };
  const BS = ['', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
  const xfIds = xfs.map(x => {
    const f = fontAt(x.font); const nf = formats.has(x.fmt) ? formats.get(x.fmt) : (fmt.getBuiltin(x.fmt) || 'General');
    const side = (st, ci) => st && BS[st] ? { s: BS[st], c: pal(ci) || '#000000' } : null;
    const b10 = x.b10, b14 = x.b14, pat = (b14 >>> 26) & 63;
    const hmap = [null, 'left', 'center', 'right', 'fill', 'justify', 'center', 'distributed'], vmap = ['top', 'center', null, 'justify', 'distributed'];
    const rot = x.rot === 255 ? 255 : x.rot > 90 ? 360 - (x.rot - 90) : x.rot; // 대략
    const o = {
      font: { n: f.n, sz: f.sz, b: f.b, i: f.i, u: f.u, st: f.st, c: pal(f.ci) === '#000000' ? null : pal(f.ci) },
      fill: pat >= 1 ? pal(x.c18 & 127) : null,
      bd: { l: side(b10 & 15, (b10 >> 16) & 127), r: side((b10 >> 4) & 15, (b10 >> 23) & 127), t: side((b10 >> 8) & 15, b14 & 127), b: side((b10 >> 12) & 15, (b14 >> 7) & 127) },
      nf, al: { h: hmap[x.al & 7], v: vmap[(x.al >> 4) & 7] === undefined ? null : vmap[(x.al >> 4) & 7], w: (x.al >> 3) & 1, ind: x.ind, rot: rot > 90 && rot !== 255 ? 0 : rot === 255 ? 0 : x.rot }, qp: 0
    };
    return wb.styleId(o);
  });
  const xfStyle = i => xfIds[i] || 0;

  // 이름 처리 준비
  const sheetNameAt = k => (sheetsInfo[k] ? sheetsInfo[k].name : '#REF');

  /* --- 수식 디코더 --- */
  function decode(rg, row, col, shared, arrayData) {
    const st = []; let p = 0; const n = rg.length; const rdv = new DataView(rg.buffer, rg.byteOffset, rg.byteLength);
    const ru16 = o => rdv.getUint16(o, true), ri16 = o => rdv.getInt16(o, true);
    const cn = (c, abs) => (abs ? '$' : '') + F.colName(c);
    const ref = (r, c, rowRel, colRel, N) => {
      let rr = r, cc = c;
      if (N) { if (rowRel) rr = (row + ri16Of(r)) & 0xFFFF; if (colRel) cc = (col + s8(c)) & 0xFF; else cc = c & 0xFF; }
      return cn(cc, !colRel) + (!rowRel ? '$' : '') + (rr + 1);
    };
    const ri16Of = v => v > 32767 ? v - 65536 : v; const s8 = v => (v & 0xFF) > 127 ? (v & 0xFF) - 256 : (v & 0xFF);
    const sheetPrefixOf = ixti => { const e = extSheets[ixti]; if (!e) return null; if (!supbookInternal[e.sup]) return null; if (e.first < 0) return ''; return F.sheetPrefix(sheetNameAt(e.first)); };
    const pop = () => st.pop() ?? '';
    const bin = op => { const b = pop(), a = pop(); st.push(a + op + b); };
    const arrayConsts = [];
    while (p < n) {
      let id = rg[p++];
      if (id >= 0x20) id = (id & 0x1F) | 0x20;
      switch (id) {
        case 0x03: bin('+'); break; case 0x04: bin('-'); break; case 0x05: bin('*'); break; case 0x06: bin('/'); break; case 0x07: bin('^'); break; case 0x08: bin('&'); break;
        case 0x09: bin('<'); break; case 0x0A: bin('<='); break; case 0x0B: bin('='); break; case 0x0C: bin('>='); break; case 0x0D: bin('>'); break; case 0x0E: bin('<>'); break;
        case 0x0F: bin(' '); break; case 0x10: bin(','); break; case 0x11: bin(':'); break;
        case 0x12: st.push('+' + pop()); break; case 0x13: st.push('-' + pop()); break; case 0x14: st.push(pop() + '%'); break; case 0x15: st.push('(' + pop() + ')'); break;
        case 0x16: st.push(''); break;
        case 0x17: { const cch = rg[p], fl = rg[p + 1]; p += 2; let s = ''; if (fl & 1) { for (let k = 0; k < cch; k++) s += String.fromCharCode(ru16(p + k * 2)); p += cch * 2; } else { for (let k = 0; k < cch; k++) s += String.fromCharCode(rg[p + k]); p += cch; } st.push('"' + s.replace(/"/g, '""') + '"'); break; }
        case 0x19: { const t = rg[p]; if (t === 0x10) { st.push('SUM(' + pop() + ')'); p += 3; } else if (t === 0x04) { const c = ru16(p + 1); p += 3 + 2 * (c + 1); } else p += 3; break; }
        case 0x1C: st.push(ERRS[rg[p]] || '#VALUE!'); p += 1; break;
        case 0x1D: st.push(rg[p] ? 'TRUE' : 'FALSE'); p += 1; break;
        case 0x1E: st.push(String(ru16(p))); p += 2; break;
        case 0x1F: st.push(String(rdv.getFloat64(p, true))); p += 8; break;
        case 0x20: { st.push('{ARRAY}'); p += 7; break; }
        case 0x21: { const idx = ru16(p); p += 2; const na = FN_FIXED[idx]; const name = FN_NAMES[idx] || ('FUNC' + idx); const args = []; for (let k = 0; k < (na === undefined ? 1 : na); k++) args.unshift(pop()); st.push(name + '(' + args.join(',') + ')'); break; }
        case 0x22: { const cp = rg[p] & 0x7F; const idx = ru16(p + 1) & 0x7FFF; p += 3; const args = []; for (let k = 0; k < cp; k++) args.unshift(pop()); if (idx === 255) { const fname = args.shift() || 'UNKNOWN'; st.push(fname.replace(/^_xlfn\./i, '') + '(' + args.join(',') + ')'); } else st.push((FN_NAMES[idx] || ('FUNC' + idx)) + '(' + args.join(',') + ')'); break; }
        case 0x23: { const ix = ru16(p); p += 4; const nm = names[ix - 1]; st.push(nm ? nm.name : '#NAME?'); break; }
        case 0x24: { const r = ru16(p), c = ru16(p + 2); p += 4; st.push(ref(r, c & 0x3FFF, !!(c & 0x8000), !!(c & 0x4000), false).replace(/^\$?/, m => m)); break; }
        case 0x25: { const r1 = ru16(p), r2 = ru16(p + 2), c1 = ru16(p + 4), c2 = ru16(p + 6); p += 8; st.push(ref(r1, c1 & 0x3FFF, !!(c1 & 0x8000), !!(c1 & 0x4000)) + ':' + ref(r2, c2 & 0x3FFF, !!(c2 & 0x8000), !!(c2 & 0x4000))); break; }
        case 0x26: case 0x27: case 0x28: p += 6; break;
        case 0x29: p += 2; break;
        case 0x2A: p += 4; st.push('#REF!'); break; case 0x2B: p += 8; st.push('#REF!'); break;
        case 0x2C: { const r = ru16(p), c = ru16(p + 2); p += 4; st.push(ref(r, c, !!(c & 0x8000), !!(c & 0x4000), true)); break; }
        case 0x2D: { const r1 = ru16(p), r2 = ru16(p + 2), c1 = ru16(p + 4), c2 = ru16(p + 6); p += 8; st.push(ref(r1, c1, !!(c1 & 0x8000), !!(c1 & 0x4000), true) + ':' + ref(r2, c2, !!(c2 & 0x8000), !!(c2 & 0x4000), true)); break; }
        case 0x39: { const ix = ru16(p), ni = ru16(p + 2); p += 6; const e = extSheets[ix]; const nm = e && externNames[e.sup] ? externNames[e.sup][ni - 1] : null; st.push(nm || 'UNKNOWN'); break; }
        case 0x3A: { const ix = ru16(p), r = ru16(p + 2), c = ru16(p + 4); p += 6; const pre = sheetPrefixOf(ix); st.push(pre === null ? '#REF!' : pre + ref(r, c & 0x3FFF, !!(c & 0x8000), !!(c & 0x4000), false)); break; }
        case 0x3B: { const ix = ru16(p), r1 = ru16(p + 2), r2 = ru16(p + 4), c1 = ru16(p + 6), c2 = ru16(p + 8); p += 10; const pre = sheetPrefixOf(ix); st.push(pre === null ? '#REF!' : pre + ref(r1, c1 & 0x3FFF, !!(c1 & 0x8000), !!(c1 & 0x4000)) + ':' + ref(r2, c2 & 0x3FFF, !!(c2 & 0x8000), !!(c2 & 0x4000))); break; }
        case 0x3C: p += 6; st.push('#REF!'); break; case 0x3D: p += 10; st.push('#REF!'); break;
        default: throw new Error('지원하지 않는 수식 토큰 0x' + id.toString(16));
      }
    }
    return st.length ? st[st.length - 1] : '';
  }
  // 이름 해석
  names.forEach(nm => {
    if (nm.builtin || !nm.name || /^_xlfn/i.test(nm.name) || (nm.fl & 0x02 && false)) return;
    try { const f = decode(nm.rgce, 0, 0, false); if (!f || f === '#NAME?') return; wb.addName(nm.name, f, nm.itab ? nm.itab - 1 : null); } catch (e) { }
  });

  // 시트
  const bofs = []; for (let k = 0; k < recs.length; k++) if (recs[k].id === 0x0809) bofs.push(k);
  const sheetByOff = new Map(); recs.forEach((r, k) => { if (r.id === 0x0809) sheetByOff.set(r.start, k); });
  let unsupported = new Set();
  for (let si = 0; si < sheetsInfo.length; si++) {
    const info = sheetsInfo[si];
    const sh = wb.addSheet(info.name); if (info.vis) sh.state = info.vis === 1 ? 'hidden' : 'veryHidden';
    if (info.type !== 0) { sh.cells.set(K(0, 0), { v: '(차트 시트는 지원하지 않습니다)', s: 0 }); continue; }
    let k = sheetByOff.get(info.off); if (k === undefined) continue;
    // 시트 레코드 수집
    const list = []; let depth = 0;
    for (k = k + 1; k < recs.length; k++) { const r = recs[k]; if (r.id === 0x0809) { depth++; continue; } if (r.id === 0x000A) { if (depth === 0) break; depth--; continue; } if (depth === 0) list.push(r); }
    const shrf = new Map(), arrf = new Map();
    for (const r of list) {
      if (r.id === 0x04BC) { const r1 = u16(r.off), c1 = data[r.off + 4]; shrf.set(r1 + ',' + c1, { rg: data.subarray(r.off + 10, r.off + 10 + u16(r.off + 8)), r1, c1 }); }
      if (r.id === 0x0221) { const r1 = u16(r.off), r2 = u16(r.off + 2), c1 = data[r.off + 4], c2 = data[r.off + 5]; arrf.set(r1 + ',' + c1, { rg: data.subarray(r.off + 14, r.off + 14 + u16(r.off + 12)), r1, c1, r2, c2 }); }
    }
    const put = (r, c, xf, v, f, cv) => {
      const s = xfStyle(xf);
      if (f !== undefined) { const cell = { f, s, ii: 1 }; if (cv !== undefined) cell.cv = cv; sh.cells.set(K(r, c), cell); }
      else if (v === undefined || v === null) { if (s) sh.cells.set(K(r, c), { v: null, s }); }
      else sh.cells.set(K(r, c), { v, s });
    };
    const rk = (v) => { let x; if (v & 2) x = (v >> 2); else { const b = new DataView(new ArrayBuffer(8)); b.setUint32(4, v & 0xFFFFFFFC, true); x = b.getFloat64(0, true); } return (v & 1) ? x / 100 : x; };
    let defColChars = 8; let lastFormula = null;
    for (let q = 0; q < list.length; q++) {
      const r = list[q], o = r.off;
      switch (r.id) {
        case 0x0055: defColChars = u16(o); sh.defColW = Math.round((defColChars + 0.43) * 7 + 5); break;
        case 0x0099: break;
        case 0x0225: { const h = u16(o + 2); if (h) sh.defRowH = Math.round(h / 20 * 4 / 3); break; }
        case 0x0208: { const rr = u16(o), h = u16(o + 6); const fl = u32(o + 12); if (fl & 0x20) sh.hiddenRows.add(rr); if ((fl & 0x40) && !(h & 0x8000)) sh.rowH.set(rr, Math.round((h & 0x7FFF) / 20 * 4 / 3 * 100) / 100); break; }
        case 0x007D: { const c1 = u16(o), c2 = Math.min(u16(o + 2), 255), w = u16(o + 4), fl = u16(o + 8); for (let c = c1; c <= c2; c++) { if (fl & 1) sh.hiddenCols.add(c); sh.colW.set(c, Math.round(w / 256 * 7 + 5)); } break; }
        case 0x00FD: put(u16(o), u16(o + 2), u16(o + 4), sst[u32(o + 6)] ?? ''); break;
        case 0x0204: { const u = readUStr(o + 6, 2); put(u16(o), u16(o + 2), u16(o + 4), u.s); break; }
        case 0x0203: put(u16(o), u16(o + 2), u16(o + 4), f64(o + 6)); break;
        case 0x027E: put(u16(o), u16(o + 2), u16(o + 4), rk(u32(o + 6))); break;
        case 0x00BD: { const rr = u16(o), c1 = u16(o + 2), c2 = u16(o + r.len - 2); for (let c = c1; c <= c2; c++) { const p = o + 4 + (c - c1) * 6; put(rr, c, u16(p), rk(u32(p + 2))); } break; }
        case 0x0201: put(u16(o), u16(o + 2), u16(o + 4), null); break;
        case 0x00BE: { const rr = u16(o), c1 = u16(o + 2), c2 = u16(o + r.len - 2); for (let c = c1; c <= c2; c++) put(rr, c, u16(o + 4 + (c - c1) * 2), null); break; }
        case 0x0205: { const v = data[o + 6], isE = data[o + 7]; put(u16(o), u16(o + 2), u16(o + 4), isE ? (F.ERR[ERRS[v]] || F.eVAL) : !!v); break; }
        case 0x0006: { // FORMULA
          const rr = u16(o), cc = u16(o + 2), xf = u16(o + 4); let cv;
          if (u16(o + 12) === 0xFFFF) { const t = data[o + 6]; if (t === 0) { const nx = list[q + 1]; let sIdx = q + 1; if (nx && (nx.id === 0x04BC || nx.id === 0x0221)) sIdx = q + 2; const sr = list[sIdx]; if (sr && sr.id === 0x0207) { const u = readUStr(sr.off, 2); cv = u.s; } else cv = ''; } else if (t === 1) cv = !!data[o + 8]; else if (t === 2) cv = F.ERR[ERRS[data[o + 8]]] || F.eVAL; else cv = ''; } else cv = f64(o + 6);
          const cce = u16(o + 20); const rg = data.subarray(o + 22, o + 22 + cce);
          let f;
          try {
            if (rg[0] === 0x01) { const mr = u16(o + 22 + 1), mc = u16(o + 22 + 3); const sf = shrf.get(mr + ',' + mc); const af = arrf.get(mr + ',' + mc); if (sf) f = decode(sf.rg, rr, cc, true); else if (af) f = decode(af.rg, rr, cc, false); else throw new Error('공유 수식 없음'); }
            else f = decode(rg, rr, cc, false);
          } catch (e) { f = undefined; unsupported.add(e.message); }
          if (f === undefined) put(rr, cc, xf, cv); else put(rr, cc, xf, null, f, cv);
          break;
        }
        case 0x00E5: { const n = u16(o); for (let m = 0; m < n; m++) { const p = o + 2 + m * 8; sh.merges.push({ r1: u16(p), r2: u16(p + 2), c1: u16(p + 4), c2: u16(p + 6) }); } break; }
        case 0x023E: { const fl = u16(o); sh.showGrid = !!(fl & 2); sh.showHeadings = !!(fl & 4); sh._frozen = !!(fl & 8); break; }
        case 0x0041: { const x = u16(o), y = u16(o + 2); if (sh._frozen) sh.freeze = { r: y, c: x }; break; }
        case 0x00A0: { const a = u16(o), b = u16(o + 2); if (b) sh.zoom = Math.round(a / b * 100); break; }
        case 0x01B1: unsupported.add('조건부 서식'); break; case 0x01BE: unsupported.add('데이터 유효성'); break;
        case 0x005D: break;
      }
    }
    delete sh._frozen;
    sh.merges = sh.merges.filter(m => m.r2 > m.r1 || m.c2 > m.c1);
    sh.dirty();
  }
  if (unsupported.has('조건부 서식') || unsupported.has('데이터 유효성')) warn('.xls의 조건부 서식과 데이터 유효성은 읽지 못했습니다. .xlsx로 먼저 저장한 파일을 사용하면 유지됩니다.');
  const badF = [...unsupported].filter(x => x !== '조건부 서식' && x !== '데이터 유효성');
  if (badF.length) warn('일부 수식을 해석하지 못해 값으로 가져왔습니다: ' + badF.slice(0, 3).join(', '));
  if (names.length === 0 && !wb.names.size) { /* nothing */ }
  if (!wb.sheets.length) wb.addSheet('Sheet1');
  wb.active = 0; wb.fileName = fileName || null; wb.sourceXls = true;
  wb.recalc();
  return wb;
}
XL.io.readXls = readXls;
})(window.XL = window.XL || {});
