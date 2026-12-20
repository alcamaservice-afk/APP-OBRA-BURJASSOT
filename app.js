(function () {
  'use strict';

  // URL Web App Google Apps Script di "Casa Burjassot - Trabajos"
  const DEFAULT_API_URL = 'https://script.google.com/macros/s/AKfycbxHFFq_0NgVe39LPTGyHZsRT1LwM2oC8YroJSJNuB83vPnKivbtycqs4VBokSDlR5-ynw/exec';
  const STORAGE_CACHE_KEY = 'obra_burjassot_cache_v2';
  const BASE_OFICIOS = ['Fontanería', 'Electricidad', 'Carpintería', 'Obra', 'Pintura'];
  const BASE_TIENDAS = ['Brico Depôt', 'Leroy Merlin', 'IKEA', 'Electro Depot', 'Bauhaus', 'Obramat', 'Amazon', 'JYSK'];

  let T = [];
  let pin = '';
  try { pin = sessionStorage.getItem('obra_pin') || sessionStorage.getItem('pin') || ''; } catch (e) { pin = ''; }

  // Stato vista e filtri
  let viewMode = 'z'; // 'z' | 'o' | 't' | 'all'
  let filterOficio = '';
  let filterZona = '';
  let filterEstado = '';
  let filterAcordado = '';
  let filterTienda = '';
  let filterFoto = '';
  let sortBy = 'pending-first';
  let searchQuery = '';

  // Stato modale / foto
  let cur = null;
  let keptPhotos = []; // ID Drive gia' salvati mantenuti
  let newPhotos = [];  // { data: base64, previewUrl: dataUrl }
  let isBusy = false;

  // Stato Lightbox multi-foto
  let lbPhotos = [];
  let lbIndex = 0;

  const $ = (id) => document.getElementById(id);
  const el = {
    lk: $('lk'),
    btnRefresh: $('btn-refresh'),
    btnShare: $('btn-share'),
    syncCaption: $('sync-caption'),
    searchInput: $('search-input'),
    searchClear: $('search-clear'),
    vw: $('vw'),
    fl: $('fl'),
    filterZona: $('filter-zona'),
    filterEstado: $('filter-estado'),
    filterAcordado: $('filter-acordado'),
    filterTienda: $('filter-tienda'),
    filterFoto: $('filter-foto'),
    sortBy: $('sort-by'),
    sm: $('sm'),
    btnResetFilters: $('btn-reset-filters'),
    m: $('m'),
    add: $('add'),
    lb: $('lb'),
    li: $('li'),
    lbCounter: $('lb-counter'),
    lbTitle: $('lb-title'),
    lbOpenHd: $('lb-open-hd'),
    lbClose: $('lb-close'),
    lbPrev: $('lb-prev'),
    lbNext: $('lb-next'),
    lbThumbs: $('lb-thumbs'),
    md: $('md'),
    mt: $('mt'),
    ft: $('ft'),
    fz: $('fz'),
    fo: $('fo'),
    ftienda: $('ftienda'),
    dz: $('dz'),
    doList: $('do'),
    dtienda: $('dtienda'),
    fa: $('fa'),
    fh: $('fh'),
    btnCam: $('btn-cam'),
    btnGal: $('btn-gal'),
    btnClearPhotos: $('btn-clear-photos'),
    cam: $('cam'),
    gal: $('gal'),
    pvGrid: $('pv-grid'),
    photoCountLabel: $('photo-count-label'),
    btnSave: $('btn-save'),
    btnCancelMd: $('btn-cancel-md'),
    btnCloseMd: $('btn-close-md'),
    bdel: $('bdel'),
    mdShare: $('md-share'),
    btnCloseShare: $('btn-close-share'),
    btnWa: $('btn-wa'),
    btnCopy: $('btn-copy'),
    toast: $('toast')
  };

  function hasGasBridge() {
    return typeof window.google !== 'undefined' &&
      window.google.script &&
      window.google.script.run;
  }

  function photoThumbUrl(id) {
    return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w900';
  }

  function photoHdUrl(id) {
    return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w1800';
  }

  function parsePhotoIds(t) {
    const out = [];
    const pushVal = (v) => {
      if (!v) return;
      if (Array.isArray(v)) {
        v.forEach(pushVal);
        return;
      }
      const s = String(v).trim();
      if (!s) return;
      if (s.startsWith('[')) {
        try {
          const arr = JSON.parse(s);
          if (Array.isArray(arr)) { arr.forEach(pushVal); return; }
        } catch (e) { /* fallback */ }
      }
      if (s.includes(',')) {
        s.split(',').forEach(part => pushVal(part));
        return;
      }
      if (!out.includes(s)) out.push(s);
    };
    if (t) {
      pushVal(t.fotos);
      pushVal(t.foto);
    }
    return out;
  }

  function normalizeTarea(t) {
    const fotos = parsePhotoIds(t);
    return {
      id: String((t && t.id) || ''),
      titulo: String((t && t.titulo) || '').trim(),
      zona: String((t && t.zona) || '').trim(),
      oficio: String((t && t.oficio) || '').trim(),
      tienda: String((t && (t.tienda || t.negocio || t.store)) || '').trim(),
      acordado: !!(t && t.acordado),
      hecho: !!(t && t.hecho),
      foto: fotos[0] || '',
      fotos: fotos
    };
  }

  function normalizeList(arr) {
    return (Array.isArray(arr) ? arr : []).map(normalizeTarea);
  }

  function saveLocalCache() {
    try { localStorage.setItem(STORAGE_CACHE_KEY, JSON.stringify(T)); } catch (e) { /* ignore */ }
  }

  function loadLocalCache() {
    try {
      const raw = localStorage.getItem(STORAGE_CACHE_KEY);
      if (raw) T = normalizeList(JSON.parse(raw));
    } catch (e) { /* ignore */ }
  }

  function esc(s) {
    return String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  }

  function uq(a) {
    return [...new Set(a.map(x => String(x || '').trim()).filter(Boolean))];
  }

  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.add('show');
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => el.toast.classList.remove('show'), 2800);
  }

  function timeLabel() {
    return new Date().toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
  }

  // --- COMUNICAZIONE CON GOOGLE APPS SCRIPT (GAS BRIDGE O HTTP API) ---
  async function apiGet(params) {
    const qs = new URLSearchParams(Object.assign({}, params, { t: String(Date.now()) })).toString();
    const res = await fetch(DEFAULT_API_URL + '?' + qs, {
      method: 'GET',
      headers: { 'Accept': 'application/json' }
    });
    const text = await res.text();
    let json = null;
    try { json = JSON.parse(text); } catch (e) { json = null; }
    if (!json || json.status !== 'success') {
      throw new Error((json && json.message) || 'El script de Google aún no tiene la API JSON activa.');
    }
    return json;
  }

  async function apiPost(body) {
    const res = await fetch(DEFAULT_API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body)
    });
    const text = await res.text();
    let json = null;
    try { json = JSON.parse(text); } catch (e) { json = null; }
    if (!json || json.status !== 'success') {
      throw new Error((json && json.message) || 'Error al guardar en Google Apps Script.');
    }
    return json;
  }

  async function loadData(silent) {
    try {
      if (hasGasBridge()) {
        const list = await new Promise((resolve, reject) => {
          window.google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).getData();
        });
        T = normalizeList(list);
      } else {
        const data = await apiGet({ action: 'getData' });
        T = normalizeList(data.tareas || data.data || []);
      }
      saveLocalCache();
      el.syncCaption.textContent = `Para Raúl y Yoendi · Sincronizado ${timeLabel()}`;
      if (!silent) showToast('✅ Datos actualizados');
      render();
    } catch (err) {
      el.syncCaption.textContent = 'Sin conexión con el servidor (mostrando caché local)';
      el.sm.textContent = 'Aviso: ' + (err.message || err);
      render();
    }
  }

  async function verifyPin(candidate) {
    if (!candidate) return false;
    if (hasGasBridge()) {
      return new Promise((resolve, reject) => {
        window.google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).checkPin(candidate);
      });
    }
    const data = await apiGet({ action: 'checkPin', pin: candidate });
    return !!data.valid;
  }

  async function toggleHecho(id, checked) {
    if (!pin) return;
    try {
      let list;
      if (hasGasBridge()) {
        list = await new Promise((resolve, reject) => {
          window.google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).toggleHecho(pin, id, checked);
        });
      } else {
        const data = await apiPost({ action: 'toggleHecho', pin, id, hecho: checked });
        list = data.tareas;
      }
      T = normalizeList(list);
      saveLocalCache();
      render();
      showToast(checked ? '✅ Marcado como hecho' : '⏳ Marcado como pendiente');
    } catch (err) {
      alert(err.message || err);
      render();
    }
  }

  async function saveTarea() {
    if (!el.ft.value.trim()) {
      alert('Escribe un título');
      return;
    }
    if (isBusy) return;
    isBusy = true;
    el.btnSave.disabled = true;
    el.btnSave.textContent = 'Guardando…';

    const payloadTarea = {
      id: cur && cur.id,
      titulo: el.ft.value.trim(),
      zona: el.fz.value.trim(),
      oficio: el.fo.value.trim(),
      tienda: el.ftienda.value.trim(),
      acordado: el.fa.checked,
      hecho: el.fh.checked,
      keepFotos: keptPhotos.slice(),
      quitarFoto: keptPhotos.length === 0 && newPhotos.length === 0
    };
    const photosPayload = newPhotos.map(p => ({ data: p.data }));

    try {
      let list;
      if (hasGasBridge()) {
        list = await new Promise((resolve, reject) => {
          window.google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).saveTarea(pin, payloadTarea, photosPayload);
        });
      } else {
        const data = await apiPost({
          action: 'saveTarea',
          pin,
          tarea: payloadTarea,
          newPhotos: photosPayload
        });
        list = data.tareas;
      }
      T = normalizeList(list);
      saveLocalCache();
      el.md.classList.remove('s');
      render();
      showToast('✅ Trabajo guardado');
    } catch (err) {
      alert(err.message || err);
    } finally {
      isBusy = false;
      el.btnSave.disabled = false;
      el.btnSave.textContent = 'Guardar';
    }
  }

  async function deleteTarea() {
    if (!cur || !cur.id) return;
    if (!confirm('¿Eliminar este trabajo?')) return;
    if (isBusy) return;
    isBusy = true;
    try {
      let list;
      if (hasGasBridge()) {
        list = await new Promise((resolve, reject) => {
          window.google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).deleteTarea(pin, cur.id);
        });
      } else {
        const data = await apiPost({ action: 'deleteTarea', pin, id: cur.id });
        list = data.tareas;
      }
      T = normalizeList(list);
      saveLocalCache();
      el.md.classList.remove('s');
      render();
      showToast('🗑️ Trabajo eliminado');
    } catch (err) {
      alert(err.message || err);
    } finally {
      isBusy = false;
    }
  }

  // --- FILTRI & ORDINAMENTO ---
  function updateFilterSelectOptions() {
    const zonas = uq(T.map(t => t.zona || 'Sin zona')).sort((a, b) => a.localeCompare(b, 'es'));
    let zOpts = '<option value="">📍 Todas las zonas</option>';
    zonas.forEach(z => { zOpts += `<option value="${esc(z)}">${esc(z)}</option>`; });
    el.filterZona.innerHTML = zOpts;
    if (zonas.includes(filterZona)) el.filterZona.value = filterZona;
    else { filterZona = ''; el.filterZona.value = ''; }

    const tiendas = uq(T.map(t => t.tienda)).sort((a, b) => a.localeCompare(b, 'es'));
    let tOpts = '<option value="">🏪 Todas las tiendas</option>';
    tOpts += '<option value="__with__">🏷️ Con tienda asignada</option>';
    tOpts += '<option value="__without__">➖ Sin tienda</option>';
    tiendas.forEach(ti => { tOpts += `<option value="${esc(ti)}">🏪 ${esc(ti)}</option>`; });
    el.filterTienda.innerHTML = tOpts;
    if (filterTienda === '__with__' || filterTienda === '__without__' || tiendas.includes(filterTienda)) {
      el.filterTienda.value = filterTienda;
    } else {
      filterTienda = '';
      el.filterTienda.value = '';
    }
  }

  function hasActiveFilters() {
    return !!(filterOficio || filterZona || filterEstado || filterAcordado || filterTienda || filterFoto || searchQuery);
  }

  function getFilteredList() {
    const list = T.filter(t => {
      if (filterOficio && t.oficio !== filterOficio) return false;
      if (filterZona && (t.zona || 'Sin zona') !== filterZona) return false;
      if (filterEstado === 'pendientes' && t.hecho) return false;
      if (filterEstado === 'hechos' && !t.hecho) return false;
      if (filterAcordado === 'si' && !t.acordado) return false;
      if (filterAcordado === 'no' && t.acordado) return false;
      if (filterTienda === '__with__' && !t.tienda) return false;
      if (filterTienda === '__without__' && t.tienda) return false;
      if (filterTienda && filterTienda !== '__with__' && filterTienda !== '__without__' && t.tienda !== filterTienda) return false;
      if (filterFoto === 'con' && t.fotos.length === 0) return false;
      if (filterFoto === 'sin' && t.fotos.length > 0) return false;
      if (searchQuery) {
        const hay = `${t.titulo} ${t.zona} ${t.oficio} ${t.tienda}`.toLowerCase();
        if (!hay.includes(searchQuery)) return false;
      }
      return true;
    });

    list.sort((a, b) => {
      if (sortBy === 'pending-first') {
        if (a.hecho !== b.hecho) return a.hecho ? 1 : -1;
        return a.titulo.localeCompare(b.titulo, 'es');
      }
      if (sortBy === 'alpha') return a.titulo.localeCompare(b.titulo, 'es');
      if (sortBy === 'zona') return (a.zona || '').localeCompare(b.zona || '', 'es') || a.titulo.localeCompare(b.titulo, 'es');
      if (sortBy === 'oficio') return (a.oficio || '').localeCompare(b.oficio || '', 'es') || a.titulo.localeCompare(b.titulo, 'es');
      return 0;
    });

    return list;
  }

  function btn(label, on, actionAttr) {
    return `<button type="button" class="${on ? 'on' : ''}" ${actionAttr}>${label}</button>`;
  }

  function card(t, showZoneTag) {
    const photoThumbs = t.fotos.length > 0
      ? `<div class="card-photos">${t.fotos.map((id, idx) =>
          `<img src="${photoThumbUrl(id)}" alt="Foto ${idx + 1}" loading="lazy" data-open-lb="${esc(t.id)}" data-photo-idx="${idx}">`
        ).join('')}</div>`
      : '';

    return `
      <div class="t ${t.hecho ? 'd' : ''}" data-id="${esc(t.id)}">
        <input type="checkbox" ${t.hecho ? 'checked' : ''} ${pin ? '' : 'disabled'} data-toggle-id="${esc(t.id)}" aria-label="Hecho">
        <div class="b">
          <div class="x">${esc(t.titulo)}</div>
          <div class="tags-line">
            ${t.oficio ? `<span class="tag">${esc(t.oficio)}</span>` : ''}
            ${showZoneTag && t.zona ? `<span class="tag zn-tag">📍 ${esc(t.zona)}</span>` : ''}
            ${t.acordado ? `<span class="tag ac">✓ Ya acordado</span>` : ''}
            ${t.tienda ? `<span class="tag store-tag">🏪 ${esc(t.tienda)}</span>` : ''}
            ${t.fotos.length > 1 ? `<span class="tag photo-tag">📷 ${t.fotos.length} fotos</span>` : ''}
          </div>
          ${photoThumbs}
        </div>
        ${pin ? `<button type="button" class="ed" data-edit-id="${esc(t.id)}" title="Editar">✏️</button>` : ''}
      </div>
    `;
  }

  function render() {
    updateFilterSelectOptions();

    el.lk.textContent = pin ? '🔓 Salir' : '🔒 Editar';
    el.add.style.display = pin ? 'block' : 'none';
    el.btnResetFilters.style.display = hasActiveFilters() ? 'inline-block' : 'none';

    // Bottoni vista
    el.vw.innerHTML =
      btn('📍 Por zona', viewMode === 'z', 'data-view="z"') +
      btn('👷 Por oficio', viewMode === 'o', 'data-view="o"') +
      btn('🏪 Por tienda', viewMode === 't', 'data-view="t"') +
      btn('📋 Todos', viewMode === 'all', 'data-view="all"');

    // Pills oficio
    const ofs = uq(BASE_OFICIOS.concat(T.map(t => t.oficio)));
    const usedOfs = ofs.filter(o => T.some(t => t.oficio === o));
    el.fl.innerHTML =
      btn(`Todos (${T.length})`, !filterOficio, 'data-oficio=""') +
      usedOfs.map(o => {
        const cnt = T.filter(t => t.oficio === o).length;
        return btn(`${esc(o)} (${cnt})`, filterOficio === o, `data-oficio="${esc(o)}"`);
      }).join('');

    const L = getFilteredList();
    const pendingFiltered = L.filter(t => !t.hecho).length;
    const totalDone = T.filter(t => t.hecho).length;
    el.sm.textContent = `${L.length} mostrados (${pendingFiltered} pendientes) · ${totalDone} de ${T.length} hechos` +
      (pin ? ' · modo edición' : ' · solo lectura');

    if (L.length === 0) {
      el.m.innerHTML = `<div class="empty-msg">No hay trabajos que coincidan con los filtros actuales.</div>`;
      return;
    }

    if (viewMode === 'all') {
      el.m.innerHTML = `<h2>Todos los trabajos <small>(${L.length})</small></h2>` + L.map(t => card(t, true)).join('');
      return;
    }

    const key = viewMode === 'z' ? 'zona' : (viewMode === 'o' ? 'oficio' : 'tienda');
    const fallback = viewMode === 'z' ? 'Sin zona' : (viewMode === 'o' ? 'Sin oficio' : 'Sin tienda asignada');
    const groups = uq(L.map(t => t[key] || fallback));

    el.m.innerHTML = groups.map(g => {
      const q = L.filter(t => (t[key] || fallback) === g);
      const pend = q.filter(t => !t.hecho).length;
      return `<h2><span>${esc(g)}</span> <small>${pend} pend. / ${q.length} total</small></h2>` +
        q.map(t => card(t, viewMode !== 'z')).join('');
    }).join('');
  }

  // --- LIGHTBOX MULTI-FOTO ---
  function openLightbox(tareaId, startIdx) {
    const t = T.find(x => x.id === tareaId);
    if (!t || t.fotos.length === 0) return;
    lbPhotos = t.fotos.slice();
    lbIndex = Math.max(0, Math.min(startIdx || 0, lbPhotos.length - 1));
    el.lbTitle.textContent = t.titulo;
    updateLightboxFrame();
    el.lb.classList.add('s');
  }

  function updateLightboxFrame() {
    if (lbPhotos.length === 0) return;
    const id = lbPhotos[lbIndex];
    el.li.src = photoThumbUrl(id);
    el.lbOpenHd.href = photoHdUrl(id);
    el.lbCounter.textContent = `${lbIndex + 1} / ${lbPhotos.length}`;
    const multi = lbPhotos.length > 1;
    el.lbPrev.style.display = multi ? 'block' : 'none';
    el.lbNext.style.display = multi ? 'block' : 'none';
    el.lbThumbs.style.display = multi ? 'flex' : 'none';
    if (multi) {
      el.lbThumbs.innerHTML = lbPhotos.map((pid, idx) =>
        `<img src="${photoThumbUrl(pid)}" class="${idx === lbIndex ? 'active' : ''}" data-lb-idx="${idx}" alt="Miniatura ${idx + 1}">`
      ).join('');
    } else {
      el.lbThumbs.innerHTML = '';
    }
  }

  // --- MODALE EDIT + PREVIEW MULTI-FOTO ---
  function renderPhotoPreviews() {
    const total = keptPhotos.length + newPhotos.length;
    el.photoCountLabel.textContent = total > 0 ? `(${total} seleccionadas)` : '(puedes añadir varias)';

    let html = '';
    keptPhotos.forEach((id, idx) => {
      html += `
        <div class="pv-item">
          <img src="${photoThumbUrl(id)}" alt="Foto guardada ${idx + 1}">
          <button type="button" class="pv-remove" data-rm-kept="${idx}" title="Quitar foto">✕</button>
        </div>
      `;
    });
    newPhotos.forEach((np, idx) => {
      html += `
        <div class="pv-item">
          <img src="${np.previewUrl}" alt="Nueva foto ${idx + 1}">
          <span class="pv-badge-new">Nueva</span>
          <button type="button" class="pv-remove" data-rm-new="${idx}" title="Quitar foto">✕</button>
        </div>
      `;
    });
    el.pvGrid.innerHTML = html;
  }

  function openEditModal(id) {
    cur = id ? (T.find(t => t.id === id) || null) : null;
    keptPhotos = cur ? cur.fotos.slice() : [];
    newPhotos = [];

    el.mt.textContent = cur ? 'Editar trabajo' : 'Nuevo trabajo';
    el.ft.value = cur ? cur.titulo : '';
    el.fz.value = cur ? cur.zona : '';
    el.fo.value = cur ? cur.oficio : (filterOficio || '');
    el.ftienda.value = cur ? cur.tienda : '';
    el.fa.checked = cur ? cur.acordado : false;
    el.fh.checked = cur ? cur.hecho : false;

    el.dz.innerHTML = uq(T.map(t => t.zona)).map(z => `<option value="${esc(z)}">`).join('');
    el.doList.innerHTML = uq(BASE_OFICIOS.concat(T.map(t => t.oficio))).map(o => `<option value="${esc(o)}">`).join('');
    el.dtienda.innerHTML = uq(BASE_TIENDAS.concat(T.map(t => t.tienda))).map(ti => `<option value="${esc(ti)}">`).join('');

    el.bdel.style.display = cur ? 'inline-block' : 'none';
    renderPhotoPreviews();
    el.md.classList.add('s');
  }

  function compressFile(file) {
    return new Promise((resolve) => {
      const im = new Image();
      const objUrl = URL.createObjectURL(file);
      im.onload = () => {
        const k = Math.min(1, 1280 / Math.max(im.width, im.height));
        const c = document.createElement('canvas');
        c.width = Math.round(im.width * k);
        c.height = Math.round(im.height * k);
        c.getContext('2d').drawImage(im, 0, 0, c.width, c.height);
        const dataUrl = c.toDataURL('image/jpeg', 0.74);
        URL.revokeObjectURL(objUrl);
        resolve({ data: dataUrl.split(',')[1], previewUrl: dataUrl });
      };
      im.onerror = () => { URL.revokeObjectURL(objUrl); resolve(null); };
      im.src = objUrl;
    });
  }

  async function handleFilePick(e) {
    const files = Array.from(e.target.files || []);
    if (files.length === 0) return;
    for (const file of files) {
      const item = await compressFile(file);
      if (item) newPhotos.push(item);
    }
    e.target.value = '';
    renderPhotoPreviews();
  }

  // --- CONDIVISIONE ---
  function buildShareText() {
    const list = getFilteredList();
    let txt = `🏠 *CASA BURJASSOT - TRABAJOS (${list.length})*\n`;
    txt += `Actualizado: ${new Date().toLocaleDateString('es-ES')}\n\n`;
    list.forEach(t => {
      const mark = t.hecho ? '✅' : '⏳';
      const parts = [t.oficio, t.zona, t.tienda ? `🏪 ${t.tienda}` : '', t.acordado ? 'Ya acordado' : ''].filter(Boolean);
      txt += `${mark} *${t.titulo}*`;
      if (parts.length) txt += ` (${parts.join(' · ')})`;
      txt += `\n`;
    });
    return txt;
  }

  // --- EVENT LISTENERS ---
  function bindEvents() {
    el.lk.addEventListener('click', async () => {
      if (pin) {
        pin = '';
        try { sessionStorage.removeItem('obra_pin'); sessionStorage.removeItem('pin'); } catch (e) { /* ignore */ }
        render();
        return;
      }
      const p = prompt('PIN de edición');
      if (!p) return;
      try {
        const ok = await verifyPin(p);
        if (!ok) { alert('PIN incorrecto'); return; }
        pin = p;
        try { sessionStorage.setItem('obra_pin', p); sessionStorage.setItem('pin', p); } catch (e) { /* ignore */ }
        render();
        showToast('🔓 Modo edición activado');
      } catch (err) {
        alert(err.message || err);
      }
    });

    el.btnRefresh.addEventListener('click', () => loadData(false));
    el.add.addEventListener('click', () => openEditModal(null));

    el.searchInput.addEventListener('input', () => {
      searchQuery = el.searchInput.value.trim().toLowerCase();
      el.searchClear.style.display = searchQuery ? 'block' : 'none';
      render();
    });
    el.searchClear.addEventListener('click', () => {
      el.searchInput.value = '';
      searchQuery = '';
      el.searchClear.style.display = 'none';
      render();
    });

    el.vw.addEventListener('click', (e) => {
      const b = e.target.closest('[data-view]');
      if (!b) return;
      viewMode = b.dataset.view;
      render();
    });

    el.fl.addEventListener('click', (e) => {
      const b = e.target.closest('[data-oficio]');
      if (!b) return;
      filterOficio = b.dataset.oficio;
      render();
    });

    el.filterZona.addEventListener('change', () => { filterZona = el.filterZona.value; render(); });
    el.filterEstado.addEventListener('change', () => { filterEstado = el.filterEstado.value; render(); });
    el.filterAcordado.addEventListener('change', () => { filterAcordado = el.filterAcordado.value; render(); });
    el.filterTienda.addEventListener('change', () => { filterTienda = el.filterTienda.value; render(); });
    el.filterFoto.addEventListener('change', () => { filterFoto = el.filterFoto.value; render(); });
    el.sortBy.addEventListener('change', () => { sortBy = el.sortBy.value; render(); });

    el.btnResetFilters.addEventListener('click', () => {
      filterOficio = '';
      filterZona = '';
      filterEstado = '';
      filterAcordado = '';
      filterTienda = '';
      filterFoto = '';
      searchQuery = '';
      el.searchInput.value = '';
      el.searchClear.style.display = 'none';
      el.filterZona.value = '';
      el.filterEstado.value = '';
      el.filterAcordado.value = '';
      el.filterTienda.value = '';
      el.filterFoto.value = '';
      render();
    });

    el.m.addEventListener('click', (e) => {
      const imgEl = e.target.closest('[data-open-lb]');
      if (imgEl) {
        openLightbox(imgEl.dataset.openLb, parseInt(imgEl.dataset.photoIdx, 10) || 0);
        return;
      }
      const editBtn = e.target.closest('[data-edit-id]');
      if (editBtn) {
        openEditModal(editBtn.dataset.editId);
      }
    });

    el.m.addEventListener('change', (e) => {
      const chk = e.target.closest('[data-toggle-id]');
      if (chk) toggleHecho(chk.dataset.toggleId, chk.checked);
    });

    // Lightbox events
    el.lbClose.addEventListener('click', () => el.lb.classList.remove('s'));
    el.lbPrev.addEventListener('click', (e) => {
      e.stopPropagation();
      lbIndex = (lbIndex - 1 + lbPhotos.length) % lbPhotos.length;
      updateLightboxFrame();
    });
    el.lbNext.addEventListener('click', (e) => {
      e.stopPropagation();
      lbIndex = (lbIndex + 1) % lbPhotos.length;
      updateLightboxFrame();
    });
    el.lbThumbs.addEventListener('click', (e) => {
      const thumb = e.target.closest('[data-lb-idx]');
      if (!thumb) return;
      lbIndex = parseInt(thumb.dataset.lbIdx, 10) || 0;
      updateLightboxFrame();
    });
    el.lb.addEventListener('click', (e) => {
      if (e.target === el.lb || e.target.classList.contains('lb-stage')) el.lb.classList.remove('s');
    });

    // Modal edit events
    el.btnCam.addEventListener('click', () => el.cam.click());
    el.btnGal.addEventListener('click', () => el.gal.click());
    el.btnClearPhotos.addEventListener('click', () => {
      keptPhotos = [];
      newPhotos = [];
      renderPhotoPreviews();
    });
    el.cam.addEventListener('change', handleFilePick);
    el.gal.addEventListener('change', handleFilePick);
    el.pvGrid.addEventListener('click', (e) => {
      const rk = e.target.closest('[data-rm-kept]');
      if (rk) {
        keptPhotos.splice(parseInt(rk.dataset.rmKept, 10), 1);
        renderPhotoPreviews();
        return;
      }
      const rn = e.target.closest('[data-rm-new]');
      if (rn) {
        newPhotos.splice(parseInt(rn.dataset.rmNew, 10), 1);
        renderPhotoPreviews();
      }
    });
    el.btnSave.addEventListener('click', saveTarea);
    el.bdel.addEventListener('click', deleteTarea);
    el.btnCancelMd.addEventListener('click', () => el.md.classList.remove('s'));
    el.btnCloseMd.addEventListener('click', () => el.md.classList.remove('s'));
    el.md.addEventListener('click', (e) => { if (e.target === el.md) el.md.classList.remove('s'); });

    // Share modal
    el.btnShare.addEventListener('click', () => el.mdShare.classList.add('s'));
    el.btnCloseShare.addEventListener('click', () => el.mdShare.classList.remove('s'));
    el.mdShare.addEventListener('click', (e) => { if (e.target === el.mdShare) el.mdShare.classList.remove('s'); });
    el.btnWa.addEventListener('click', () => {
      window.open('https://wa.me/?text=' + encodeURIComponent(buildShareText()), '_blank');
    });
    el.btnCopy.addEventListener('click', () => {
      const text = buildShareText();
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(() => {
          showToast('📋 Lista copiada');
          el.mdShare.classList.remove('s');
        });
      }
    });
  }

  function setupPWA() {
    if ('serviceWorker' in navigator && !hasGasBridge()) {
      window.addEventListener('load', () => {
        navigator.serviceWorker.register('./sw.js?v=2.0', { updateViaCache: 'none' }).then(reg => reg.update()).catch(() => {});
      });
    }
  }

  async function init() {
    loadLocalCache();
    bindEvents();
    setupPWA();
    if (T.length > 0) render();

    if (pin) {
      try {
        const ok = await verifyPin(pin);
        if (!ok) pin = '';
      } catch (e) { /* keep silent until loadData */ }
    }
    await loadData(true);
  }

  init();
})();
