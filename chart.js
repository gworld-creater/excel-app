/* 차트 렌더링 (SVG 문자열) */
(function (XL) {
'use strict';
const F = XL.F;
const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function valsOf(sh, o) {
  if (!o) return [];
  if (o.lit) return o.lit.map(v => v === '' ? null : (isNaN(+v) ? v : +v));
  if (!o.ref) return [];
  const p = F.parseRef(o.ref); if (!p) return [];
  const s = p.sheet ? sh.wb.sheetByName(p.sheet) : sh; if (!s) return [];
  const out = [];
  for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) {
    if (s.hiddenRows.has(r) || s.filterHidden.has(r) || s.hiddenCols.has(c)) continue;
    out.push(F.getV(s, r, c));
  }
  return out;
}
function fmtV(sh, o, i, v) {
  return typeof v === 'number' ? XL.fmt.general(v) : v == null ? '' : v instanceof F.XlErr ? v.code : String(v);
}
function seriesData(ch, sh) {
  return ch.series.map((s, i) => {
    let name = s.name ? (s.name.ref ? String(valsOf(sh, s.name)[0] ?? '') : s.name.text || '') : '';
    if (!name) name = '계열' + (i + 1);
    if (ch.type === 'scatter') return { name, xs: valsOf(sh, s.x).map(v => typeof v === 'number' ? v : NaN), vals: valsOf(sh, s.y).map(v => typeof v === 'number' ? v : null), color: s.color || PALETTE[i % PALETTE.length] };
    const cats = valsOf(sh, s.cat).map(v => typeof v === 'number' ? XL.fmt.general(v) : v == null ? '' : String(v));
    const vals = valsOf(sh, s.val).map(v => typeof v === 'number' ? v : null);
    return { name, cats, vals, color: s.color || PALETTE[i % PALETTE.length] };
  });
}
function nice(min, max, n) {
  if (min === max) { if (min === 0) { max = 1; } else { const d = Math.abs(min) * 0.1; min -= d; max += d; } }
  const range = max - min; const raw = range / n; const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const nr = raw / mag; const step = (nr < 1.5 ? 1 : nr < 3 ? 2 : nr < 7 ? 5 : 10) * mag;
  const lo = Math.floor(min / step) * step, hi = Math.ceil(max / step) * step;
  const ticks = []; for (let v = lo; v <= hi + step * 1e-9; v += step) ticks.push(+v.toPrecision(12));
  return { lo, hi, ticks, step };
}
function fmtTick(v) { if (Math.abs(v) >= 10000) return v.toLocaleString('en-US'); return XL.fmt.general(v); }

function render(ch, sh, W, H) {
  const data = seriesData(ch, sh);
  let out = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="'맑은 고딕','Malgun Gothic',sans-serif" font-size="11"><rect width="${W}" height="${H}" fill="#fff"/>`;
  let top = 10, bottom = H - 10, left = 10, right = W - 10;
  if (ch.title) { out += `<text x="${W / 2}" y="24" text-anchor="middle" font-size="15" fill="#404040">${esc(ch.title)}</text>`; top = 38; }
  // 범례
  const isPie = ch.type === 'pie' || ch.type === 'doughnut';
  let legendItems = isPie ? ((data[0] && data[0].cats) || []).map((c, i) => ({ name: c, color: PALETTE[i % PALETTE.length] })) : data.map(d => ({ name: d.name, color: d.color }));
  if (ch.legend && legendItems.length) {
    const pos = ch.legend;
    if (pos === 'r' || pos === 'l') {
      const lw = Math.min(140, Math.max(...legendItems.map(l => l.name.length * 7 + 28)));
      const lx = pos === 'r' ? W - lw - 4 : 6; const ly = Math.max(top + 4, (top + bottom) / 2 - legendItems.length * 9);
      legendItems.slice(0, 20).forEach((l, i) => { out += `<rect x="${lx}" y="${ly + i * 18}" width="10" height="10" fill="${l.color}"/><text x="${lx + 15}" y="${ly + i * 18 + 9}" fill="#595959">${esc(l.name)}</text>`; });
      if (pos === 'r') right -= lw + 8; else left += lw + 8;
    } else {
      const total = legendItems.reduce((a, l) => a + l.name.length * 7 + 28, 0); let lx = Math.max(6, (W - total) / 2); const ly = pos === 't' ? top + 4 : H - 16;
      legendItems.forEach(l => { out += `<rect x="${lx}" y="${ly - 9}" width="10" height="10" fill="${l.color}"/><text x="${lx + 15}" y="${ly}" fill="#595959">${esc(l.name)}</text>`; lx += l.name.length * 7 + 28; });
      if (pos === 't') top += 20; else bottom -= 20;
    }
  }
  if (!data.length || !data.some(d => (d.vals || []).length)) return out + `<text x="${W / 2}" y="${H / 2}" text-anchor="middle" fill="#999">데이터가 없습니다</text></svg>`;
  if (isPie) {
    const d = data[0]; const vals = d.vals.map(v => v == null || v < 0 ? 0 : v); const tot = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = (left + right) / 2, cy = (top + bottom) / 2 + 4, R = Math.max(10, Math.min(right - left, bottom - top) / 2 - 12);
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a1 = a0 + v / tot * Math.PI * 2; const large = a1 - a0 > Math.PI ? 1 : 0; const col = PALETTE[i % PALETTE.length];
      const x0 = cx + R * Math.cos(a0), y0 = cy + R * Math.sin(a0), x1 = cx + R * Math.cos(a1), y1 = cy + R * Math.sin(a1);
      if (v / tot > 0.9999) out += `<circle cx="${cx}" cy="${cy}" r="${R}" fill="${col}" stroke="#fff"/>`;
      else if (v > 0) out += `<path d="M${cx},${cy} L${x0},${y0} A${R},${R} 0 ${large} 1 ${x1},${y1} Z" fill="${col}" stroke="#fff" stroke-width="1.5"/>`;
      if (v / tot > 0.04) { const am = (a0 + a1) / 2; const rr = ch.type === 'doughnut' ? R * 0.78 : R * 0.62; out += `<text x="${cx + rr * Math.cos(am)}" y="${cy + rr * Math.sin(am) + 4}" text-anchor="middle" fill="#fff" font-size="11">${(v / tot * 100).toFixed(0)}%</text>`; }
      a0 = a1;
    });
    if (ch.type === 'doughnut') out += `<circle cx="${cx}" cy="${cy}" r="${R * 0.5}" fill="#fff"/>`;
    return out + '</svg>';
  }
  const horiz = ch.type === 'bar';
  // 축 제목
  if (ch.yTitle) { if (horiz) { out += `<text x="${(left + right) / 2}" y="${H - 6}" text-anchor="middle" fill="#595959">${esc(ch.yTitle)}</text>`; bottom -= 16; } else { out += `<text transform="translate(14,${(top + bottom) / 2}) rotate(-90)" text-anchor="middle" fill="#595959">${esc(ch.yTitle)}</text>`; left += 16; } }
  if (ch.xTitle) { if (horiz) { out += `<text transform="translate(${W > 0 ? 14 : 0},${(top + bottom) / 2}) rotate(-90)" text-anchor="middle" fill="#595959">${esc(ch.xTitle)}</text>`; left += 16; } else { out += `<text x="${(left + right) / 2}" y="${bottom - 2}" text-anchor="middle" fill="#595959">${esc(ch.xTitle)}</text>`; bottom -= 16; } }
  // 값 범위
  const stacked = ch.grouping === 'stacked' || ch.grouping === 'percent';
  let minV = 0, maxV = 0;
  if (ch.type === 'scatter') {
    const allX = data.flatMap(d => d.xs.filter(v => !isNaN(v))), allY = data.flatMap(d => d.vals.filter(v => v != null));
    const xn = nice(Math.min(...allX), Math.max(...allX), 6), yn = nice(Math.min(...allY, 0 > Math.min(...allY) ? Math.min(...allY) : Math.min(...allY)), Math.max(...allY), 6);
    const pl = left + 44, pr = right - 8, pt = top + 8, pb = bottom - 24;
    yn.ticks.forEach(t => { const y = pb - (t - yn.lo) / (yn.hi - yn.lo) * (pb - pt); out += `<line x1="${pl}" x2="${pr}" y1="${y}" y2="${y}" stroke="#d9d9d9"/><text x="${pl - 6}" y="${y + 4}" text-anchor="end" fill="#595959">${fmtTick(t)}</text>`; });
    xn.ticks.forEach(t => { const x = pl + (t - xn.lo) / (xn.hi - xn.lo) * (pr - pl); out += `<text x="${x}" y="${pb + 16}" text-anchor="middle" fill="#595959">${fmtTick(t)}</text><line x1="${x}" x2="${x}" y1="${pb}" y2="${pb + 4}" stroke="#bfbfbf"/>`; });
    out += `<line x1="${pl}" x2="${pr}" y1="${pb}" y2="${pb}" stroke="#bfbfbf"/>`;
    data.forEach(d => d.xs.forEach((x, i) => { const y = d.vals[i]; if (isNaN(x) || y == null) return; out += `<circle cx="${pl + (x - xn.lo) / (xn.hi - xn.lo) * (pr - pl)}" cy="${pb - (y - yn.lo) / (yn.hi - yn.lo) * (pb - pt)}" r="4" fill="${d.color}"/>`; }));
    return out + '</svg>';
  }
  const nCat = Math.max(...data.map(d => d.vals.length));
  const cats = (data.find(d => d.cats && d.cats.length) || {}).cats || Array.from({ length: nCat }, (_, i) => String(i + 1));
  if (stacked) { for (let i = 0; i < nCat; i++) { let pos = 0, neg = 0; data.forEach(d => { const v = d.vals[i] || 0; if (v >= 0) pos += v; else neg += v; }); if (ch.grouping === 'percent') { maxV = 100; minV = 0; } else { maxV = Math.max(maxV, pos); minV = Math.min(minV, neg); } } }
  else data.forEach(d => d.vals.forEach(v => { if (v != null) { maxV = Math.max(maxV, v); minV = Math.min(minV, v); } }));
  if (ch.type === 'line' && !stacked) { /* 선 그래프는 0 포함하지 않아도 됨 */ }
  const sc = nice(minV, maxV, 6);
  const longest = Math.max(...cats.map(c => c.length), 1);
  const padL = horiz ? Math.min(100, longest * 7 + 14) : 8 + Math.max(...sc.ticks.map(t => fmtTick(t).length)) * 6.5;
  const pl = left + padL, pr = right - 8, pt = top + 8, pb = bottom - (horiz ? 22 : 24);
  const nC = Math.max(1, nCat);
  if (horiz) {
    const vx = v => pl + (v - sc.lo) / (sc.hi - sc.lo) * (pr - pl);
    sc.ticks.forEach(t => { const x = vx(t); out += `<line x1="${x}" x2="${x}" y1="${pt}" y2="${pb}" stroke="#d9d9d9"/><text x="${x}" y="${pb + 15}" text-anchor="middle" fill="#595959">${fmtTick(t)}</text>`; });
    const bh = (pb - pt) / nC;
    cats.slice(0, nC).forEach((c, i) => { out += `<text x="${pl - 6}" y="${pt + bh * (nC - 1 - i) + bh / 2 + 4}" text-anchor="end" fill="#595959">${esc(c.length > 14 ? c.slice(0, 13) + '…' : c)}</text>`; });
    const gw = bh * 0.7; const n = stacked ? 1 : data.length;
    for (let i = 0; i < nC; i++) {
      const cy = pt + bh * (nC - 1 - i) + bh / 2; let pos = 0, neg = 0, tot = 0; if (ch.grouping === 'percent') data.forEach(d => tot += Math.abs(d.vals[i] || 0));
      data.forEach((d, k) => {
        let v = d.vals[i]; if (v == null) return; if (ch.grouping === 'percent') v = tot ? v / tot * 100 : 0;
        const bw = gw / n; const y = stacked ? cy - gw / 2 : cy - gw / 2 + bw * k;
        let a, b; if (stacked) { if (v >= 0) { a = pos; pos += v; b = pos; } else { a = neg; neg += v; b = neg; } } else { a = 0; b = v; }
        out += `<rect x="${Math.min(vx(a), vx(b))}" y="${y}" width="${Math.abs(vx(b) - vx(a))}" height="${bw - 1}" fill="${d.color}"/>`;
      });
    }
    out += `<line x1="${vx(0)}" x2="${vx(0)}" y1="${pt}" y2="${pb}" stroke="#bfbfbf"/>`;
    return out + '</svg>';
  }
  const vy = v => pb - (v - sc.lo) / (sc.hi - sc.lo) * (pb - pt);
  sc.ticks.forEach(t => { const y = vy(t); out += `<line x1="${pl}" x2="${pr}" y1="${y}" y2="${y}" stroke="#d9d9d9"/><text x="${pl - 6}" y="${y + 4}" text-anchor="end" fill="#595959">${fmtTick(t)}${ch.grouping === 'percent' ? '%' : ''}</text>`; });
  const cw = (pr - pl) / nC;
  const step = Math.ceil(nC / Math.max(1, Math.floor((pr - pl) / (longest * 7 + 8))));
  cats.slice(0, nC).forEach((c, i) => { if (i % step) return; out += `<text x="${pl + cw * i + cw / 2}" y="${pb + 16}" text-anchor="middle" fill="#595959">${esc(c.length > 12 ? c.slice(0, 11) + '…' : c)}</text>`; });
  out += `<line x1="${pl}" x2="${pr}" y1="${vy(0 < sc.lo ? sc.lo : 0)}" y2="${vy(0 < sc.lo ? sc.lo : 0)}" stroke="#bfbfbf"/>`;
  if (ch.type === 'col') {
    const gw = cw * 0.7; const n = stacked ? 1 : data.length;
    for (let i = 0; i < nC; i++) {
      let pos = 0, neg = 0, tot = 0; if (ch.grouping === 'percent') data.forEach(d => tot += Math.abs(d.vals[i] || 0));
      data.forEach((d, k) => {
        let v = d.vals[i]; if (v == null) return; if (ch.grouping === 'percent') v = tot ? v / tot * 100 : 0;
        const bw = gw / n; const x = pl + cw * i + (cw - gw) / 2 + (stacked ? 0 : bw * k);
        let a, b; if (stacked) { if (v >= 0) { a = pos; pos += v; b = pos; } else { a = neg; neg += v; b = neg; } } else { a = Math.max(0, sc.lo); b = v; }
        out += `<rect x="${x}" y="${Math.min(vy(a), vy(b))}" width="${Math.max(1, bw - 1)}" height="${Math.abs(vy(b) - vy(a))}" fill="${d.color}"/>`;
      });
    }
  } else if (ch.type === 'line') {
    data.forEach(d => {
      let path = '', pen = false; const pts = [];
      d.vals.forEach((v, i) => { if (v == null) { pen = false; return; } const x = pl + cw * i + cw / 2, y = vy(v); path += (pen ? 'L' : 'M') + x + ',' + y; pen = true; pts.push([x, y]); });
      out += `<path d="${path}" fill="none" stroke="${d.color}" stroke-width="2.25" stroke-linejoin="round"/>`;
      pts.forEach(p => out += `<circle cx="${p[0]}" cy="${p[1]}" r="3.5" fill="${d.color}"/>`);
    });
  } else if (ch.type === 'area') {
    const acc = new Array(nC).fill(0);
    data.forEach((d, k) => {
      const top_ = [], bot = [];
      for (let i = 0; i < nC; i++) { const x = pl + cw * i + cw / 2; const v = d.vals[i] || 0; const b0 = stacked ? acc[i] : 0; const t0 = b0 + v; top_.push([x, vy(t0)]); bot.push([x, vy(b0)]); if (stacked) acc[i] = t0; }
      out += `<path d="M${top_.map(p => p.join(',')).join(' L')} L${bot.reverse().map(p => p.join(',')).join(' L')} Z" fill="${d.color}" fill-opacity="0.75" stroke="${d.color}"/>`;
    });
  }
  return out + '</svg>';
}
XL.chart = { render, seriesData, PALETTE, valsOf };
})(window.XL = window.XL || {});
