/* UI 도우미: 대화상자, 메뉴, 색상표, 알림 */
(function (XL) {
'use strict';
const $ = (s, r) => (r || document).querySelector(s), $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
let toastT = null;
function toast(msg, err, ms) { const t = $('#toast'); t.textContent = msg; t.className = err ? 'err' : ''; t.style.display = 'block'; clearTimeout(toastT); toastT = setTimeout(() => t.style.display = 'none', ms || (err ? 5000 : 2500)); }
const stack = [];
function dialog(o) {
  const root = $('#dlg-root'); const ov = document.createElement('div'); ov.className = 'ov';
  const d = document.createElement('div'); d.className = 'dlg'; if (o.width) d.style.width = o.width + 'px';
  d.innerHTML = `<h3>${esc(o.title || '')}</h3><div class="db">${o.html || ''}</div><div class="df"></div>`;
  ov.appendChild(d); root.appendChild(ov);
  if (o.modeless) { ov.classList.add('modeless'); ov.style.cssText = 'background:transparent;pointer-events:none;align-items:flex-start;justify-content:flex-end;padding:70px 24px'; d.style.pointerEvents = 'auto'; d.style.boxShadow = '0 4px 20px rgba(0,0,0,.35)'; }
  const self = { root: d, ov, closed: false };
  const close = (v) => { if (self.closed) return; self.closed = true; ov.remove(); stack.pop(); document.removeEventListener('keydown', key, true); if (o.onClose) o.onClose(v); if (self.res) self.res(v); setTimeout(() => window.App && App.focusGrid(), 0); };
  self.close = close; self.promise = new Promise(r => self.res = r);
  const df = $('.df', d);
  (o.buttons || [{ text: '확인', ok: true }, { text: '취소' }]).forEach(b => {
    const bt = document.createElement('button'); bt.textContent = b.text; if (b.ok) bt.className = 'ok';
    bt.onclick = () => { if (b.cb) { const r = b.cb(d, self); if (r === false) return; close(b.ok ? (r === undefined ? true : r) : false); } else close(b.ok ? true : false); };
    bt._ok = !!b.ok; df.appendChild(bt);
  });
  const key = e => {
    if (stack[stack.length - 1] !== self) return;
    if (o.modeless && !d.contains(e.target)) return;
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(false); }
    else if (e.key === 'Enter' && !(e.target.tagName === 'TEXTAREA') && !e.target.closest('.list') && e.target.tagName !== 'BUTTON' && !o.noEnter) { const ok = $('button.ok', df); if (ok) { e.preventDefault(); e.stopPropagation(); ok.click(); } }
  };
  stack.push(self); document.addEventListener('keydown', key, true);
  // 이동
  const h = $('h3', d); let drag = null;
  h.addEventListener('mousedown', e => { const r = d.getBoundingClientRect(); drag = { dx: e.clientX - r.left, dy: e.clientY - r.top }; d.style.position = 'fixed'; d.style.left = r.left + 'px'; d.style.top = r.top + 'px'; d.style.margin = '0'; e.preventDefault(); });
  window.addEventListener('mousemove', e => { if (drag && !self.closed) { d.style.left = (e.clientX - drag.dx) + 'px'; d.style.top = (e.clientY - drag.dy) + 'px'; } });
  window.addEventListener('mouseup', () => drag = null);
  if (o.onOpen) o.onOpen(d, self);
  const first = $('input:not([type=checkbox]):not([type=radio]),select,textarea', d); if (first && !o.noFocus) { first.focus(); if (first.select) try { first.select(); } catch (e) { } }
  return self;
}
const alertBox = (msg, title) => dialog({ title: title || '엑셀 도우미', html: `<div style="max-width:440px;white-space:pre-wrap">${esc(msg)}</div>`, buttons: [{ text: '확인', ok: true }] }).promise;
const confirmBox = (msg, ok, no, title) => dialog({ title: title || '엑셀 도우미', html: `<div style="max-width:440px;white-space:pre-wrap">${esc(msg)}</div>`, buttons: [{ text: ok || '예', ok: true }, { text: no || '아니요' }] }).promise;
const promptBox = (title, label, val) => new Promise(res => { let v = null; const d = dialog({ title, html: `<div class="f"><span>${esc(label)}</span><input type="text" id="pv" value="${esc(val || '')}" style="width:220px"></div>`, buttons: [{ text: '확인', ok: true, cb: dd => { v = $('#pv', dd).value; } }, { text: '취소' }], onClose: ok => res(ok ? v : null) }); });

function closeMenus() { $('#menu-root').innerHTML = ''; }
function menu(items, x, y, opts) {
  closeMenus(); const root = $('#menu-root'); const m = document.createElement('div'); m.className = 'menu'; if (opts && opts.minWidth) m.style.minWidth = opts.minWidth + 'px';
  for (const it of items) {
    if (it === '-' || it.hr) { m.appendChild(document.createElement('hr')); continue; }
    if (it.html) { const d = document.createElement('div'); d.style.padding = '0'; d.innerHTML = it.html; m.appendChild(d); if (it.onMount) it.onMount(d); continue; }
    const d = document.createElement('div'); d.innerHTML = (it.ck !== undefined ? `<span class="ck">${it.ck ? '✓' : ''}</span>` : '') + esc(it.t) + (it.k ? `<span class="k">${esc(it.k)}</span>` : '');
    if (it.dis) d.className = 'dis'; else d.onclick = () => { closeMenus(); it.fn && it.fn(); };
    m.appendChild(d);
  }
  root.appendChild(m); const r = m.getBoundingClientRect();
  m.style.left = Math.max(2, Math.min(x, innerWidth - r.width - 4)) + 'px'; m.style.top = Math.max(2, Math.min(y, innerHeight - r.height - 4)) + 'px';
  return m;
}
document.addEventListener('mousedown', e => { if (!e.target.closest('.menu') && !e.target.closest('[data-menu]')) closeMenus(); }, true);
/* 색상표 */
function tint(hex, t) { const p = [1, 3, 5].map(i => parseInt(hex.substr(i, 2), 16)); return '#' + p.map(v => Math.round(t > 0 ? v + (255 - v) * t : v * (1 + t)).toString(16).padStart(2, '0')).join('').toUpperCase(); }
const BASE = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
const STD = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
function paletteHtml() {
  let h = '<div class="pal">' + BASE.map(c => `<i style="background:${c}" data-c="${c}" title="${c}"></i>`).join('') + '</div><div class="pal" style="padding-top:0">';
  const rows = [[.8, .6, .4, -.25, -.5], [.5, .35, .25, -.1, -.35]];
  const tints = [0.8, 0.6, 0.4, -0.25, -0.5];
  for (const t of tints) h += BASE.map((c, i) => { let cc = i === 0 ? tint('#FFFFFF', t < 0 ? -(-t * 0.5) : 0) : i === 1 ? tint('#000000', 0) : tint(c, t); if (i === 0) cc = ['#F2F2F2', '#D9D9D9', '#BFBFBF', '#A6A6A6', '#7F7F7F'][tints.indexOf(t)]; if (i === 1) cc = ['#7F7F7F', '#595959', '#404040', '#262626', '#0D0D0D'][tints.indexOf(t)]; return `<i style="background:${cc}" data-c="${cc}"></i>`; }).join('');
  h += '</div><div style="font-size:11px;padding:2px 10px;color:#666">표준 색</div><div class="pal" style="padding-top:0">' + STD.map(c => `<i style="background:${c}" data-c="${c}"></i>`).join('') + '</div>';
  return h;
}
function colorMenu(x, y, cb, opts) {
  opts = opts || {};
  const items = [];
  if (opts.none) items.push({ t: opts.none, fn: () => cb(null) });
  items.push({ html: paletteHtml(), onMount: d => d.addEventListener('click', e => { const c = e.target.dataset && e.target.dataset.c; if (c) { closeMenus(); cb(c); } }) });
  items.push({ t: '다른 색...', fn: () => { const i = document.createElement('input'); i.type = 'color'; i.value = opts.cur || '#ffff00'; i.style.position = 'fixed'; i.style.left = '-100px'; document.body.appendChild(i); i.oninput = () => { }; i.onchange = () => { cb(i.value.toUpperCase()); i.remove(); }; i.click(); } });
  return menu(items, x, y);
}
function pickerPalette(cur, onPick) { // 대화상자용
  const wrap = document.createElement('div'); wrap.innerHTML = paletteHtml(); wrap.addEventListener('click', e => { const c = e.target.dataset && e.target.dataset.c; if (c) { $$('i', wrap).forEach(i => i.classList.remove('on')); e.target.classList.add('on'); onPick(c); } }); return wrap;
}
XL.ui = { $, $$, esc, toast, dialog, alertBox, confirmBox, promptBox, menu, closeMenus, colorMenu, pickerPalette };
})(window.XL = window.XL || {});
