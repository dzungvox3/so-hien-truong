/* Sổ hiện trường – lớp dữ liệu trên máy (IndexedDB) thay cho kho dữ liệu claude.ai.
   Cung cấp window.claude.use('db' | 'user' | 'assets' | 'downloads') cùng giao diện mà ứng dụng đang dùng. */
(() => {
  const APP_VER = '1.1.1';
  const DBN = 'sohientruong', DBV = 1;
  const W = window;
  const rid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 10);

  /* ---------- IndexedDB ---------- */
  let idbP = null;
  function idb() {
    if (!idbP) idbP = new Promise((ok, no) => {
      const r = indexedDB.open(DBN, DBV);
      r.onupgradeneeded = () => {
        const d = r.result;
        if (!d.objectStoreNames.contains('docs')) d.createObjectStore('docs', {keyPath: 'k'});
        if (!d.objectStoreNames.contains('blobs')) d.createObjectStore('blobs', {keyPath: 'id'});
      };
      r.onsuccess = () => ok(r.result);
      r.onerror = () => no(r.error || new Error('Không mở được kho dữ liệu trên máy'));
    });
    return idbP;
  }
  const reqP = r => new Promise((ok, no) => { r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
  async function tx(stores, mode, fn) {
    const d = await idb();
    return await new Promise((ok, no) => {
      const t = d.transaction(stores, mode); let out;
      Promise.resolve(fn(t)).then(v => { out = v; }, no);
      t.oncomplete = () => ok(out); t.onerror = () => no(t.error); t.onabort = () => no(t.error || new Error('Huỷ ghi dữ liệu'));
    });
  }

  /* ---------- tài liệu (dự án, bản vẽ, quan sát) ---------- */
  const MEM = new Map(); // 'col/id' -> {col, id, data}
  let memP = null;
  const loadAll = () => memP || (memP = tx(['docs'], 'readonly', t => reqP(t.objectStore('docs').getAll())).then(all => { for (const r of all) MEM.set(r.k, r); }));
  const L = [];
  const clone = v => JSON.parse(JSON.stringify(v));
  function snapOf(col, f) {
    const docs = [...MEM.values()].filter(r => r.col === col && (!f || r.data[f[0]] === f[1])).map(r => ({id: r.id, data: () => clone(r.data)}));
    return {docs, size: docs.length, empty: !docs.length, metadata: {fromCache: false, hasPendingWrites: false}};
  }
  function notify(col) { for (const l of L) if (l.col === col) { try { l.cb(snapOf(col, l.f)); } catch (e) { console.error(e); } } }
  async function put(col, id, data) {
    const r = {k: col + '/' + id, col, id, data: clone(data)};
    await tx(['docs'], 'readwrite', t => { t.objectStore('docs').put(r); });
    MEM.set(r.k, r); notify(col);
  }
  function docRef(col, id) {
    return {
      id,
      async get() { await loadAll(); const r = MEM.get(col + '/' + id); return {id, exists: !!r, data: () => r ? clone(r.data) : undefined}; },
      async set(data, o) { await loadAll(); const r = MEM.get(col + '/' + id); await put(col, id, o && o.merge && r ? {...r.data, ...data} : data); },
      async update(p) { await loadAll(); const r = MEM.get(col + '/' + id); if (!r) throw new Error('Không tìm thấy dữ liệu cần cập nhật'); await put(col, id, {...r.data, ...p}); },
      async delete() { await loadAll(); const k = col + '/' + id; await tx(['docs'], 'readwrite', t => { t.objectStore('docs').delete(k); }); MEM.delete(k); notify(col); }
    };
  }
  function query(col, f) {
    return {
      where(field, op, val) { if (op !== '==') throw new Error('Chỉ hỗ trợ so sánh =='); return query(col, [field, val]); },
      doc(id) { return docRef(col, id || rid()); },
      async add(data) { const r = docRef(col, rid()); await r.set(data); return r; },
      async get() { await loadAll(); return snapOf(col, f); },
      onSnapshot(cb, err) {
        const l = {col, f, cb}; L.push(l);
        loadAll().then(() => { if (L.includes(l)) cb(snapOf(col, f)); }, e => err && err(e));
        return () => { const i = L.indexOf(l); if (i >= 0) L.splice(i, 1); };
      }
    };
  }
  const db = {collection: c => query(c, null), doc: p => { const [c, id] = String(p).split('/'); return docRef(c, id); }};

  /* ---------- tệp (bản vẽ, ảnh) ---------- */
  const URLS = new Map();
  let swMode = false;
  const assets = {
    async upload(blob) {
      const id = rid();
      await tx(['blobs'], 'readwrite', t => { t.objectStore('blobs').put({id, blob, type: blob.type || 'application/octet-stream', at: Date.now()}); });
      return {id, url: W.__shtBlob(id)};
    },
    async delete(id) { await tx(['blobs'], 'readwrite', t => { t.objectStore('blobs').delete(String(id)); }); const u = URLS.get(id); if (u) { URLS.delete(id); setTimeout(() => URL.revokeObjectURL(u), 2000); } }
  };
  // Khi có service worker, ảnh được phục vụ qua ./_blob/<id>; nếu không, dùng object URL tải sẵn.
  W.__shtBlob = id => swMode ? './_blob/' + encodeURIComponent(String(id || '')) : (URLS.get(String(id)) || 'data:,');
  async function preloadUrls() {
    const all = await tx(['blobs'], 'readonly', t => reqP(t.objectStore('blobs').getAll()));
    for (const r of all) if (!URLS.has(r.id)) URLS.set(r.id, URL.createObjectURL(r.blob));
  }
  const origUpload = assets.upload;
  assets.upload = async b => { const a = await origUpload(b); if (!swMode) URLS.set(a.id, URL.createObjectURL(b)); return a; };

  /* ---------- người dùng ---------- */
  const user = {
    id: async () => 'me',
    can: async () => true,
    profiles: async ids => Object.fromEntries(ids.map(i => [i, {name: i === 'me' ? 'Bạn' : ''}]))
  };

  /* ---------- hộp thoại dùng chung ---------- */
  function sheet(html) {
    let ov = document.getElementById('lov');
    if (!ov) { ov = document.createElement('div'); ov.id = 'lov'; ov.className = 'ov top'; ov.innerHTML = '<div class="dlg sm" id="ldlg" role="dialog" aria-modal="true"></div>'; document.body.appendChild(ov); }
    const d = document.getElementById('ldlg'); d.innerHTML = html; ov.hidden = false; return {ov, d, close() { ov.hidden = true; d.innerHTML = ''; d.onclick = null; }};
  }
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
  const size = n => n > 1048576 ? (n / 1048576).toFixed(1).replace('.', ',') + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
  const isIOS = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);

  /* ---------- lưu / chia sẻ tệp ---------- */
  function saveFile(file) {
    const url = URL.createObjectURL(file);
    const a = document.createElement('a'); a.href = url; a.download = file.name; a.rel = 'noopener';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }
  const downloads = {
    save({filename, data, type}) {
      const mime = type || (data && data.type) || (/\.csv$/i.test(filename) ? 'text/csv' : /\.pdf$/i.test(filename) ? 'application/pdf' : /\.docx$/i.test(filename) ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' : 'application/octet-stream');
      const file = new File([data], filename, {type: mime});
      const canShare = !!(navigator.canShare && (() => { try { return navigator.canShare({files: [file]}); } catch (e) { return false; } })());
      return new Promise(res => {
        const s = sheet(`<div class="dh"><h2>Tệp đã sẵn sàng</h2></div><div class="db"><p style="margin:0;overflow-wrap:anywhere"><b>${esc(filename)}</b><br><span class="muted">${size(file.size)}</span></p>
          ${canShare ? `<p class="muted" style="margin:10px 0 0">Bấm “Lưu hoặc gửi” rồi chọn ${isIOS ? '“Lưu vào Tệp”' : 'nơi lưu'}, hoặc gửi thẳng qua Zalo, Mail.</p>` : ''}</div>
          <div class="df">${canShare ? '<button class="pri" data-d="share">Lưu hoặc gửi</button>' : ''}<button ${canShare ? '' : 'class="pri"'} data-d="dl">Tải xuống</button><button data-d="x">Đóng</button></div>`);
        s.d.onclick = async e => {
          const b = e.target.closest('[data-d]'); if (!b) return;
          const k = b.dataset.d;
          if (k === 'share') { try { await navigator.share({files: [file], title: filename}); } catch (err) { if (err && err.name !== 'AbortError') saveFile(file); } }
          else if (k === 'dl') saveFile(file);
          s.close(); res();
        };
      });
    }
  };

  /* ---------- sao lưu / khôi phục ---------- */
  // Định dạng: "SHT1" + 4 byte độ dài phần mô tả + JSON mô tả + các tệp nối tiếp.
  async function exportBackup() {
    await loadAll();
    const docs = [...MEM.values()].map(r => ({col: r.col, id: r.id, data: r.data}));
    const blobs = await tx(['blobs'], 'readonly', t => reqP(t.objectStore('blobs').getAll()));
    const used = new Set();
    for (const d of docs) { if (d.data.assetId) used.add(String(d.data.assetId)); for (const p of (Array.isArray(d.data.photos) ? d.data.photos : [])) used.add(String(p.id)); }
    const keep = blobs.filter(b => used.has(b.id));
    const index = {app: 'sohientruong', v: 1, at: Date.now(), docs, files: keep.map(b => ({id: b.id, type: b.type, size: b.blob.size}))};
    const head = new TextEncoder().encode(JSON.stringify(index));
    const len = new Uint8Array(4); new DataView(len.buffer).setUint32(0, head.length, true);
    return new Blob([new TextEncoder().encode('SHT1'), len, head, ...keep.map(b => b.blob)], {type: 'application/octet-stream'});
  }
  async function importBackup(file) {
    const magic = new TextDecoder().decode(await file.slice(0, 4).arrayBuffer());
    if (magic !== 'SHT1') throw new Error('Tệp này không phải bản sao lưu của Sổ hiện trường');
    const n = new DataView(await file.slice(4, 8).arrayBuffer()).getUint32(0, true);
    const index = JSON.parse(new TextDecoder().decode(await file.slice(8, 8 + n).arrayBuffer()));
    let off = 8 + n; const recs = [];
    for (const f of index.files || []) { recs.push({id: String(f.id), type: f.type, blob: file.slice(off, off + f.size, f.type), at: Date.now()}); off += f.size; }
    // Chép tệp sang bộ nhớ thật (Safari không giữ được lát cắt của tệp ngoài)
    for (const r of recs) r.blob = new Blob([await r.blob.arrayBuffer()], {type: r.type});
    await tx(['blobs', 'docs'], 'readwrite', t => {
      for (const r of recs) t.objectStore('blobs').put(r);
      for (const d of index.docs || []) t.objectStore('docs').put({k: d.col + '/' + d.id, col: d.col, id: d.id, data: d.data});
    });
    return {docs: (index.docs || []).length, files: recs.length, projects: (index.docs || []).filter(d => d.col === 'projects').length};
  }
  const stamp = () => { const d = new Date(), p = x => String(x).padStart(2, '0'); return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes()); };

  async function storageInfo() {
    let est = null, persisted = null;
    try { est = navigator.storage && navigator.storage.estimate ? await navigator.storage.estimate() : null; } catch (e) {}
    try { persisted = navigator.storage && navigator.storage.persisted ? await navigator.storage.persisted() : null; } catch (e) {}
    return {est, persisted};
  }
  const standalone = () => (W.matchMedia && W.matchMedia('(display-mode: standalone)').matches) || navigator.standalone === true;

  async function openData() {
    const {est, persisted} = await storageInfo();
    await loadAll();
    const nP = [...MEM.values()].filter(r => r.col === 'projects').length, nO = [...MEM.values()].filter(r => r.col === 'obs').length;
    const s = sheet(`<div class="dh"><h2>Dữ liệu trên máy</h2></div><div class="db">
      <p style="margin:0">${nP} dự án, ${nO} tồn tại. ${est ? 'Đang dùng ' + size(est.usage || 0) + (est.quota ? ' trên ' + size(est.quota) + ' cho phép' : '') + '.' : ''}</p>
      <p class="muted" style="margin:8px 0 0">${standalone() ? 'Đang chạy như ứng dụng đã cài.' : 'Đang mở trong trình duyệt. Nên cài lên màn hình chính để dữ liệu được giữ lâu dài.'} ${persisted ? 'Máy đã cho phép giữ dữ liệu lâu dài.' : ''} ${navigator.onLine ? 'Đang có mạng.' : 'Đang ngoại tuyến.'}</p>
      <p style="margin:14px 0 0">Dữ liệu chỉ nằm trên máy này. Sao lưu định kỳ, và dùng bản sao lưu để chuyển dữ liệu sang điện thoại, iPad hay máy khác.</p>
      <p style="margin:8px 0 0"><a href="./huong-dan.html">Hướng dẫn cài và dùng</a></p><p class="muted" style="margin:8px 0 0">Phiên bản ${APP_VER}</p></div>
      <div class="df"><button class="pri" data-b="exp">Sao lưu</button><button data-b="imp">Khôi phục từ tệp</button><button data-b="x">Đóng</button></div>`);
    s.d.onclick = async e => {
      const b = e.target.closest('[data-b]'); if (!b) return;
      const k = b.dataset.b;
      if (k === 'x') { s.close(); return; }
      if (k === 'exp') {
        b.disabled = true; b.textContent = 'Đang gói dữ liệu…';
        try { const blob = await exportBackup(); s.close(); await downloads.save({filename: 'SoHienTruong-saoluu-' + stamp() + '.sht', data: blob, type: 'application/octet-stream'}); }
        catch (err) { b.disabled = false; b.textContent = 'Sao lưu'; alertMsg('Chưa sao lưu được: ' + (err && err.message || '')); }
        return;
      }
      if (k === 'imp') {
        const inp = document.createElement('input'); inp.type = 'file';
        inp.onchange = async () => {
          const f = inp.files && inp.files[0]; if (!f) return;
          s.close();
          const c = sheet(`<div class="dh"><h2>Khôi phục dữ liệu</h2></div><div class="db"><p style="margin:0">Gộp dữ liệu trong “${esc(f.name)}” vào máy này? Mục trùng sẽ được thay bằng bản trong tệp, các mục khác giữ nguyên.</p></div><div class="df"><button class="pri" data-c="1">Khôi phục</button><button data-c="0">Thôi</button></div>`);
          c.d.onclick = async ev => {
            const bb = ev.target.closest('[data-c]'); if (!bb) return;
            if (bb.dataset.c !== '1') { c.close(); return; }
            bb.disabled = true; bb.textContent = 'Đang khôi phục…';
            try { const r = await importBackup(f); c.close(); alertMsg(`Đã khôi phục ${r.projects} dự án, ${r.files} tệp ảnh và bản vẽ. Ứng dụng sẽ tải lại.`, () => location.reload()); }
            catch (err) { c.close(); alertMsg('Không khôi phục được: ' + (err && err.message || '')); }
          };
        };
        inp.click();
      }
    };
  }
  function alertMsg(t, then) {
    const s = sheet(`<div class="db"><p style="margin:0">${esc(t)}</p></div><div class="df"><button class="pri" data-ok="1">Đồng ý</button></div>`);
    s.d.onclick = e => { if (e.target.closest('[data-ok]')) { s.close(); then && then(); } };
  }
  document.addEventListener('click', e => { if (e.target.closest('#dataBtn')) openData(); });
  // Android, máy tính: nút "Cài ứng dụng" khi trình duyệt cho phép cài
  let instEvt = null;
  W.addEventListener('beforeinstallprompt', e => { e.preventDefault(); instEvt = e; const b = document.getElementById('instBtn'); if (b) b.hidden = false; });
  W.addEventListener('appinstalled', () => { instEvt = null; const b = document.getElementById('instBtn'); if (b) b.hidden = true; });
  document.addEventListener('click', async e => {
    if (!e.target.closest('#instBtn')) return;
    if (instEvt) { instEvt.prompt(); try { await instEvt.userChoice; } catch (err) {} instEvt = null; e.target.closest('#instBtn').hidden = true; }
  });
  // iPhone, iPad: chưa cài thì hiện nút dẫn tới hướng dẫn "Thêm vào MH chính"
  document.addEventListener('DOMContentLoaded', () => { const b = document.getElementById('instBtn'); if (b && isIOS && !standalone()) { b.hidden = false; b.onclick = () => { location.href = './huong-dan.html#cai-dat'; }; } });

  /* ---------- service worker: chạy khi mất mạng ---------- */
  let booted = false;
  const swReady = (async () => {
    if (!('serviceWorker' in navigator) || !W.isSecureContext) return false;
    try {
      const reg = await navigator.serviceWorker.register('./sw.js');
      if (navigator.serviceWorker.controller) return true;
      // lần mở đầu tiên: chờ service worker nhận quyền điều khiển trang
      return await new Promise(ok => {
        const t = setTimeout(() => ok(!!navigator.serviceWorker.controller), 6000);
        navigator.serviceWorker.addEventListener('controllerchange', () => { clearTimeout(t); ok(true); }, {once: true});
        if (reg.active && !navigator.serviceWorker.controller) reg.active.postMessage('claim');
      });
    } catch (e) { console.warn('SW', e); return false; }
  })();
  if ('serviceWorker' in navigator) navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (!booted) return;
    const n = document.getElementById('updBar'); if (n) n.hidden = false;
  });

  const ready = (async () => {
    swMode = await swReady;
    await loadAll();
    if (!swMode) await preloadUrls();
    try { if (navigator.storage && navigator.storage.persist) await navigator.storage.persist(); } catch (e) {}
    booted = true;
    return true;
  })();
  const ok = v => ready.then(() => v);
  W.claude = {use: n => n === 'db' ? ok(db) : n === 'user' ? ok(user) : n === 'assets' ? ok(assets) : n === 'downloads' ? ok(downloads) : Promise.resolve(null)};
  W.__shtLocal = {exportBackup, importBackup, openData, ready, APP_VER, MEM};
})();
