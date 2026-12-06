/* 시작 */
(function (XL) {
'use strict';
window.addEventListener('DOMContentLoaded', () => {
  window.App = new XL.App(); XL.ribbon.init();
  const app = window.App;
  // 자동 저장 복구 (IndexedDB)
  const DB = 'excel-app-auto'; const open = () => new Promise((res, rej) => { const q = indexedDB.open(DB, 1); q.onupgradeneeded = () => q.result.createObjectStore('f'); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); });
  const put = async (k, v) => { try { const db = await open(); await new Promise((r, j) => { const t = db.transaction('f', 'readwrite'); t.objectStore('f').put(v, k); t.oncomplete = r; t.onerror = j; }); } catch (e) { } };
  const get = async k => { try { const db = await open(); return await new Promise((r, j) => { const q = db.transaction('f').objectStore('f').get(k); q.onsuccess = () => r(q.result); q.onerror = j; }); } catch (e) { return null; } };
  const del = async k => { try { const db = await open(); await new Promise((r, j) => { const t = db.transaction('f', 'readwrite'); t.objectStore('f').delete(k); t.oncomplete = r; t.onerror = j; }); } catch (e) { } };
  let timer = null;
  app.autosaveSoon = () => { clearTimeout(timer); timer = setTimeout(async () => { if (!app.dirty || app.editing) return; try { const blob = await XL.io.writeXlsx(app.wb); put('auto', { blob, name: app.wb.fileName, t: Date.now() }); } catch (e) { } }, 8000); };
  app.clearAutosave = () => del('auto');
  get('auto').then(rec => {
    if (rec && rec.blob) XL.ui.dialog({ title: '자동 저장된 문서 복구', html: `<div style="max-width:420px">저장하지 않고 닫힌 문서가 있습니다.<br><b>${XL.ui.esc(rec.name || '')}</b> (${new Date(rec.t).toLocaleString('ko-KR')})<br><br>복구하시겠습니까?</div>`, buttons: [{ text: '복구', ok: true, cb: async () => { const buf = await rec.blob.arrayBuffer(); await app.openBuffer(buf, rec.name || '복구된 문서.xlsx', null); app.dirty = true; app.updateTitle(); } }, { text: '삭제', cb: () => del('auto') }, { text: '나중에' }] });
  });
  // 열기 인자 (테스트/바로가기용)
  const q = new URLSearchParams(location.search); if (q.get('new') === '1') app.newDoc();
});
})(window.XL = window.XL || {});
