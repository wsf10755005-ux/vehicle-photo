(function () {
  'use strict';
  const UI = window.VehiclePhotoUI;
  const D = window.VehiclePhotoData;
  const Word = window.VehicleWordEngine;
  const appConfig = window.VehiclePhotoConfig || {};
  const state = {api: null, identity: null, vehicles: [], vehicle: null, queue: [], batch: null, busy: false, template: null, photoCache: new Map(), brighten: false};
  const drafts = new D.LocalStore();
  const phaseName = stage => ({before: '前', during: '中', after: '後', front: '車頭', head: '車頭', 維修前: '前', 維修中: '中', 維修後: '後'}[stage] || stage);
  const photoId = photo => photo.id || photo.photoId;
  const asArray = (value, field) => Array.isArray(value) ? value : value && Array.isArray(value[field]) ? value[field] : [];
  const carId = car => String(car.carId || car.id || car.plate || '');

  function showError(error) {
    UI.showMessage(error && error.message || String(error), 'error');
    if (state.queue.length) UI.renderQueue(state.queue);
  }
  async function busy(message, action) {
    if (state.busy) return;
    state.busy = true; UI.setBusy(true, message);
    try { return await action(); }
    catch (error) {
      if (state.connectionFailed) UI.setConnection('error');
      if (error?.code === 'VEHICLE_DELETED') {
        if (state.vehicle && (!error.requestedCarId || error.requestedCarId === state.vehicle.carId)) await clearVehicleLocally(state.vehicle.carId);
        try { await refreshVehicles(); } catch (_) {}
        showError(error);
      } else if (error?.code === 'BATCH_INVALIDATED' && state.queue.length) {
        try { await adoptLatestDocument(undefined, true); } catch (recoveryError) { showError(recoveryError); }
      } else if (error && ['VERSION_CONFLICT', 'VERSION_MISMATCH'].includes(error.code) && state.queue.length) {
        try { await adoptLatestDocument(); } catch (recoveryError) { showError(recoveryError); }
      } else showError(error);
    }
    finally { state.busy = false; UI.setBusy(false); }
  }
  function currentVersion() { return state.vehicle && String(state.vehicle.version || state.vehicle.templateVersion || ''); }
  function currentGeneration() { return String(state.vehicle?.editGeneration || ''); }
  async function draftKey() {
    if (!state.api || !state.vehicle) return null;
    const scope = state.api.demo ? 'demo' : await D.hash(new TextEncoder().encode(state.api.url + '\n' + state.api.key));
    return 'draft:' + scope + ':' + state.vehicle.carId + ':' + currentVersion() + (currentGeneration() ? ':g' + currentGeneration() : '');
  }
  async function saveDraft() {
    const key = await draftKey();
    if (!key) return;
    if (!state.queue.length) { await drafts.delete(key); return; }
    const photos = state.queue.map(({previewUrl, ...photo}) => photo);
    await drafts.set(key, {kind: 'draft', photos, batch: state.batch, selection: UI.getSelection(), updatedAt: Date.now()});
  }
  function clearQueue() {
    for (const photo of state.queue) if (photo.previewUrl) URL.revokeObjectURL(photo.previewUrl);
    state.queue = []; state.batch = null; UI.renderQueue([]);
  }
  async function clearVehicleLocally(id) {
    if (!state.vehicle || state.vehicle.carId !== id) return;
    const key = await draftKey();
    clearQueue(); state.vehicle = null; state.template = null; state.photoCache.clear();
    UI.clearPreview(); renderVehicle(); UI.setSelection({vehicleId:'',itemId:'',phase:'前'});
    if (key) await drafts.delete(key);
  }
  async function allowChange() {
    if (state.batch) { UI.showMessage('這批已開始上傳，請先按重試完成原本的項目，避免照片被改到別台車或其他項目。', 'error'); return false; }
    if (!state.queue.length) return true;
    if (!confirm('這台車還有尚未完成的照片。要清除這批待傳照片並切換嗎？')) return false;
    const key = await draftKey();
    if (key) await drafts.delete(key);
    clearQueue(); return true;
  }
  function normalizeVehicle(data) {
    const vehicle = {...data, carId: carId(data), version: String(data.version || data.templateVersion || ''), editGeneration:String(data.editGeneration || '')};
    vehicle.inspection = vehicle.inspection || {items: vehicle.items || [], metadata: vehicle.metadata || {}, headSlots: []};
    vehicle.items = vehicle.items || vehicle.inspection.items || [];
    vehicle.photos = asArray(vehicle.photos, 'photos').map(photo => ({...photo, id: photoId(photo), stage: phaseName(photo.stage)}));
    vehicle.metadata = vehicle.metadata || vehicle.inspection.metadata || {};
    vehicle.counts = {};
    for (const item of vehicle.items) vehicle.counts[item.id] = {前: 0, 中: 0, 後: 0};
    vehicle.headCount = 0;
    for (const photo of vehicle.photos) {
      if (photo.stage === '車頭') vehicle.headCount++;
      else if (vehicle.counts[photo.itemId] && D.STAGES.includes(photo.stage)) vehicle.counts[photo.itemId][photo.stage]++;
    }
    return vehicle;
  }
  function renderVehicle() {
    const vehicle = state.vehicle;
    if (!vehicle) { UI.renderVehicle(null); UI.renderItems([]); return; }
    UI.renderVehicle({...vehicle, id: vehicle.carId, plate: vehicle.carId});
    const items = vehicle.items.map(item => ({...item, label: item.title, counts: {before: vehicle.counts[item.id]?.前 || 0, during: vehicle.counts[item.id]?.中 || 0, after: vehicle.counts[item.id]?.後 || 0}}));
    if (vehicle.inspection.headSlots && vehicle.inspection.headSlots.length) items.unshift({id: '__vehicle__', title: '車頭照片', label: '車頭照片', counts: {front: vehicle.headCount}});
    UI.renderItems(items);
    UI.setSelection({vehicleId: vehicle.carId});
  }
  async function refreshVehicles() {
    state.vehicles = asArray(await state.api.call('listVehicles'), 'vehicles');
    UI.renderVehicles(state.vehicles.map(car => ({...car, id: carId(car), plate: carId(car), docName: car.filename || car.docName})));
  }
  async function loadVehicle(id, restoreDraft = true) {
    const prior = state.vehicle;
    let payload;
    try { payload = await state.api.call('getVehicle', {carId: id}); }
    catch (error) { error.requestedCarId = id; throw error; }
    const vehicle = normalizeVehicle(payload);
    if (!vehicle.version) throw new Error('車輛文件缺少版本資料，請管理員重新匯入。');
    clearQueue(); state.vehicle = vehicle; state.template = null; state.photoCache.clear();
    UI.clearPreview(); renderVehicle();
    if (restoreDraft) {
      const draft = await drafts.get(await draftKey());
      if (draft && draft.photos && draft.photos.length) {
        state.queue = draft.photos.map(photo => ({...photo, previewUrl: URL.createObjectURL(new Blob([photo.data], {type: photo.mime || 'image/jpeg'}))}));
        state.batch = draft.batch || null;
        UI.renderQueue(state.queue);
        if (draft.selection) UI.setSelection({...draft.selection, vehicleId: vehicle.carId});
        UI.showMessage('已恢復這台車尚未完成的照片草稿，可繼續加入照片或重試上傳。', 'info');
      }
    }
    return prior;
  }
  async function reloadCurrent() {
    const selected = UI.getSelection();
    const priorVersion = currentVersion();
    const priorGeneration = currentGeneration();
    const latest = normalizeVehicle(await state.api.call('getVehicle', {carId: state.vehicle.carId}));
    if (latest.version !== priorVersion || latest.editGeneration !== priorGeneration) {
      if (state.queue.length) { await adoptLatestDocument(latest); throw new Error('文件已更新，照片已保留，請重新選擇新版文件的項目。'); }
      state.template = null; state.photoCache.clear(); UI.clearPreview();
    }
    state.vehicle = latest;
    renderVehicle(); UI.setSelection(selected);
  }
  async function adoptLatestDocument(latest, force = false) {
    if (!state.vehicle) throw new Error('請重新選擇車號。');
    const oldKey = await draftKey();
    latest = latest || normalizeVehicle(await state.api.call('getVehicle', {carId: state.vehicle.carId}));
    if (!force && latest.version === currentVersion() && latest.editGeneration === currentGeneration()) throw new Error('這批照片無法完成，請檢查項目與連線後重試。');
    state.queue = state.queue.map(photo => ({...photo, id: D.id(), version: latest.version, status: 'pending'}));
    state.batch = null; state.vehicle = latest; state.template = null; state.photoCache.clear();
    UI.clearPreview(); renderVehicle(); UI.renderQueue(state.queue);
    UI.setSelection({vehicleId: latest.carId, itemId: '', phase: '前'});
    await saveDraft(); if (oldKey) await drafts.delete(oldKey);
    UI.showMessage('車輛資料已更新或復原。待傳照片仍保留，請重新選擇項目與階段後完成。', 'info');
  }
  async function runMaintenance() {
    const operation = state.pendingMaintenance;
    if (!operation) return;
    let result;
    try { result = await state.api.call(operation.action, operation.payload); }
    catch (error) {
      error.requestedCarId = operation.carId;
      if (error.server && !['SERVICE_ERROR','BUSY'].includes(error.code)) state.pendingMaintenance = null;
      if (error.code === 'UNKNOWN_ACTION') throw new Error('這個功能需要先更新一次 Google 後端並部署新版本。');
      throw error;
    }
    if (operation.action === 'deleteVehicle') {
      await clearVehicleLocally(operation.carId);
      await refreshVehicles();
      UI.showMessage('車號 ' + operation.carId + ' 的資料與照片已移到回收桶，可從回收桶復原。', 'success');
    } else {
      await refreshVehicles();
      if (!state.queue.length && !state.batch) await loadVehicle(result.carId || operation.carId, false);
      UI.closeDialog('trash-dialog');
      UI.showMessage('車號 ' + operation.carId + ' 的資料與照片已復原。', 'success');
    }
    state.pendingMaintenance = null;
  }
  async function deleteSelectedVehicle(id) {
    if (!state.vehicle || state.vehicle.carId !== id) throw new Error('請先選擇要刪除的車號。');
    if (!confirm('確定將車號 ' + id + ' 的整份資料與已上傳照片移到回收桶？此車待傳照片也會清除；之後可以復原。')) return;
    state.pendingMaintenance = {action:'deleteVehicle',carId:id,payload:{carId:id,version:currentVersion(),confirmCarId:id,operationId:D.id()}};
    await runMaintenance();
  }
  async function openTrash() {
    if (!state.api || state.api.demo) throw new Error('請從正式共用工作區開啟回收桶。');
    const result = await state.api.call('listDeletedVehicles');
    UI.renderTrash({vehicles:asArray(result,'vehicles')});
  }
  async function restoreDeletedVehicle(detail) {
    if (!confirm('確定復原車號 ' + detail.carId + ' 的資料與照片？')) return;
    state.pendingMaintenance = {action:'restoreVehicle',carId:detail.carId,payload:{trashId:detail.trashId}};
    await runMaintenance();
  }
  async function selectVehicle(id) {
    if (state.vehicle && state.vehicle.carId === id) return;
    const previous = state.vehicle && state.vehicle.carId;
    if (!await allowChange()) { UI.setSelection({vehicleId: previous || ''}); return; }
    try { await loadVehicle(id); }
    catch (error) { UI.setSelection({vehicleId: previous || ''}); throw error; }
  }
  function auditData() {
    const vehicle = state.vehicle;
    const missing = [];
    let completeItems = 0;
    for (const item of vehicle.items) {
      const absent = D.STAGES.filter(stage => !vehicle.counts[item.id][stage]);
      if (!absent.length) completeItems++;
      for (const stage of absent) missing.push({itemId: item.id, itemName: item.title, phase: stage});
    }
    return {totalItems: vehicle.items.length, completeItems, missing, vehiclePhotoMissing: !!vehicle.inspection.headSlots?.length && !vehicle.headCount};
  }
  async function connect(settings) {
    if (!await allowChange()) return;
    state.lastConnectionSettings = {...settings};
    state.connectionFailed = true;
    if (UI.setSharedFolder) UI.setSharedFolder('');
    UI.setConnection('connecting', '正在連線共用工作區…');
    const api = new D.CloudApi(String(settings.backendUrl || appConfig.backendUrl || '').trim(), settings.accessKey.trim());
    let identity, vehicles;
    try { [identity, vehicles] = await Promise.all([api.call('ping'), api.call('listVehicles')]); }
    catch (error) { UI.setConnection('error'); throw error; }
    state.api = api; state.identity = identity; state.vehicle = null; state.template = null; state.photoCache.clear();
    if (UI.setSharedFolder) UI.setSharedFolder(identity.sharedFolderUrl || '');
    state.brighten = !!settings.brighten;
    const config = {backendUrl: api.url, operatorName: settings.operatorName || '', brighten: state.brighten, rememberKey: !!settings.rememberKey};
    localStorage.setItem('vehicle-photo-settings', JSON.stringify(config));
    sessionStorage.removeItem('vehicle-photo-key'); localStorage.removeItem('vehicle-photo-key');
    (settings.rememberKey ? localStorage : sessionStorage).setItem('vehicle-photo-key', settings.accessKey.trim());
    sessionStorage.removeItem('vehicle-photo-pending-entry');
    UI.setConnection('connected', '團隊共用 · ' + (identity.userName || identity.name || '已連線'));
    UI.setReady(true); renderVehicle();
    state.vehicles = asArray(vehicles, 'vehicles');
    UI.renderVehicles(state.vehicles.map(car => ({...car, id: carId(car), plate: carId(car), docName: car.filename || car.docName})));
    UI.closeSettings();
    if (state.vehicles.length === 1) await loadVehicle(carId(state.vehicles[0]));
    UI.showMessage(state.vehicles.length ? '已連上共用資料。先選車號；項目和階段可以在加完照片後再選。' : '目前沒有車輛。請按「匯入 Word」加入已填好項目的文件。', 'success');
    setRole(identity.role || 'member');
    state.connectionFailed = false;
  }
  function setRole(role) {
    const input = document.querySelector('input[type="file"][accept*="docx"]');
    if (input) input.disabled = !['admin','member'].includes(role);
    document.documentElement.dataset.role = role;
    if (UI.setRole) UI.setRole(role, {demo: !!state.api?.demo});
  }
  async function createMemberLink(name) {
    if (!state.api || state.api.demo || state.identity?.role !== 'admin') throw new Error('請先使用管理員入口連線正式工作區。');
    name = String(name || '同事').trim();
    if (!name || name.length > 80) throw new Error('請填入80字以內的連結名稱。');
    if (!state.pendingInvite || state.pendingInvite.name !== name) {
      const memberKey = Array.from(crypto.getRandomValues(new Uint8Array(32)), byte => byte.toString(16).padStart(2, '0')).join('');
      state.pendingInvite = {name, memberKey};
    }
    try { await state.api.call('provisionMember', state.pendingInvite); }
    catch (error) {
      if (error.code === 'UNKNOWN_ACTION') throw new Error('管理員需先更新一次 Google 後端並部署新版本，之後即可直接在這裡建立同事連結。');
      throw error;
    }
    const entry = new URL('./', location.href);
    entry.search = 'v=' + (appConfig.entryRevision || '4'); entry.hash = 'join=' + state.pendingInvite.memberKey;
    UI.showMemberLink(entry.href); state.pendingInvite = null;
  }
  async function openDemo() {
    if (!await allowChange()) return;
    state.api = new D.DemoApi(); state.identity = await state.api.call('ping'); state.vehicle = null;
    UI.setConnection('demo', '本機示範 · 不會上傳雲端'); UI.setReady(true); setRole('admin');
    await refreshVehicles();
    if (!state.vehicles.some(vehicle => carId(vehicle) === '00001')) {
      const bytes = await window.VehiclePhotoDemo.makeDemoTemplate();
      const inspection = await Word.inspectTemplate(bytes, '00001.docx');
      await state.api.call('importTemplate', {carId: inspection.carId, filename: '00001.docx', docxBase64: D.toBase64(bytes), inspection});
      await refreshVehicles();
    }
    await loadVehicle('00001'); UI.closeSettings();
    UI.showMessage('這是本機示範。可用自己的照片測試整批歸類與文件預覽；不同手機不會看到這裡的示範資料。', 'info');
  }
  async function decodeImage(file) {
    if ('createImageBitmap' in window) {
      try { return await createImageBitmap(file, {imageOrientation: 'from-image'}); } catch (_) {}
    }
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file); const image = new Image();
      image.onload = () => { URL.revokeObjectURL(url); resolve(image); };
      image.onerror = () => { URL.revokeObjectURL(url); reject(new Error('無法讀取「' + file.name + '」，請使用此手機瀏覽器可開啟的 JPG、PNG 或 WebP。')); };
      image.src = url;
    });
  }
  async function preparePhoto(file) {
    if (file.size > 50 * 1024 * 1024) throw new Error('「' + file.name + '」超過50MB，請先縮小。');
    const image = await decodeImage(file);
    try {
      const width = image.width || image.naturalWidth; const height = image.height || image.naturalHeight;
      if (!width || !height || width * height > 80000000) throw new Error('「' + file.name + '」尺寸過大或不完整。');
      const ratio = Math.min(1, 1280 / Math.max(width, height));
      const canvas = document.createElement('canvas'); canvas.width = Math.max(1, Math.round(width * ratio)); canvas.height = Math.max(1, Math.round(height * ratio));
      const context = canvas.getContext('2d'); context.fillStyle = '#fff'; context.fillRect(0, 0, canvas.width, canvas.height);
      if (state.brighten) context.filter = 'brightness(1.1)';
      context.drawImage(image, 0, 0, canvas.width, canvas.height);
      const blob = await new Promise((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error('照片壓縮失敗。')), 'image/jpeg', .75));
      const data = new Uint8Array(await blob.arrayBuffer());
      return {id: D.id(), name: file.name.replace(/\.[^.]+$/, '') + '.jpg', mime: 'image/jpeg', data, width: canvas.width, height: canvas.height, sha256: await D.hash(data), previewUrl: URL.createObjectURL(blob), carId: state.vehicle.carId, version: currentVersion(), status: 'pending'};
    } finally { if (typeof image.close === 'function') image.close(); }
  }
  async function addFiles(files) {
    if (!state.vehicle) throw new Error('請先選擇車號，再加入照片。');
    if (state.batch) throw new Error('這批已開始上傳，請先重試完成後再加入下一批。');
    if (state.queue.length + files.length > 200) throw new Error('一批最多200張，可分成多批完成，不限制每項只能一張。');
    let duplicates = 0;
    for (let index = 0; index < files.length; index++) {
      UI.setProgress(index, files.length); UI.setBusy(true, '準備照片 ' + (index + 1) + '／' + files.length);
      const photo = await preparePhoto(files[index]);
      if (state.queue.some(existing => existing.sha256 === photo.sha256)) { URL.revokeObjectURL(photo.previewUrl); duplicates++; continue; }
      state.queue.push(photo); UI.renderQueue(state.queue); await saveDraft();
    }
    UI.setProgress(files.length, files.length);
    UI.showMessage('待傳區共 ' + state.queue.length + ' 張。可以繼續加入，全部加入後再按「完成這批」。' + (duplicates ? ' 已略過' + duplicates + '張重複照片。' : ''), 'info');
  }
  async function importFiles(files) {
    if (!state.api || !['admin','member'].includes(state.identity?.role)) throw new Error('請先從共用工作區連結開啟。');
    if (!await allowChange()) return;
    let imported = null;
    for (let index = 0; index < files.length; index++) {
      const file = files[index];
      if (!/\.docx$/i.test(file.name)) throw new Error('只接受 .docx 格式，請先在 Word 另存為 .docx。');
      if (file.size > 10 * 1024 * 1024) throw new Error('範本超過10MB，請先移除照片再匯入。');
      UI.setImportStatus('讀取 ' + (index + 1) + '／' + files.length + '：' + file.name);
      const bytes = await file.arrayBuffer(); const inspection = await Word.inspectTemplate(bytes, file.name);
      if (inspection.metadata?.existingPhotoCount) throw new Error('「' + file.name + '」已有照片，請匯入尚未貼照片的預填文件。');
      if (!inspection.items.length) throw new Error('「' + file.name + '」沒有維修項目名稱。請先在 Word 的「維修零件項目」各列填好名稱，再匯入。');
      if (state.vehicles.some(vehicle => carId(vehicle) === inspection.carId) && !confirm('車號 ' + inspection.carId + ' 已有文件。要匯入新版本嗎？原版本照片會保留，新版重新開始整理。')) continue;
      await state.api.call('importTemplate', {carId: inspection.carId, filename: file.name, docxBase64: D.toBase64(bytes), inspection});
      imported = inspection.carId;
    }
    await refreshVehicles();
    if (imported) await loadVehicle(imported);
    UI.setImportStatus('匯入完成。'); UI.showMessage('已從文件建立車號與項目清單，其他手機連線同一資料庫即可選用。', 'success');
  }
  async function submitBatch() {
    if (!state.vehicle || !state.queue.length) throw new Error('請選擇車號並加入一張或多張照片。');
    await reloadCurrent();
    let selected = UI.getSelection();
    selected.phase = phaseName(selected.phase);
    if (selected.itemId === '__vehicle__') selected.phase = '車頭';
    if (!selected.itemId || ![...D.STAGES, '車頭'].includes(selected.phase)) throw new Error('請選擇維修項目與維修前、中、後；車頭照請選「車頭照片」。');
    if (state.queue.some(photo => photo.carId !== state.vehicle.carId || photo.version !== currentVersion())) throw new Error('這批照片屬於其他車號或舊版文件，請先回到原車號完成。');
    if (state.batch) {
      selected = {itemId: state.batch.itemId, phase: state.batch.stage};
      UI.setSelection({...selected, phase: selected.phase, vehicleId: state.batch.carId});
    } else {
      const existing = state.vehicle.photos.filter(photo => photo.itemId === selected.itemId && photo.stage === selected.phase);
      const duplicates = state.queue.filter(photo => existing.some(saved => saved.sha256 === photo.sha256));
      for (const duplicate of duplicates) URL.revokeObjectURL(duplicate.previewUrl);
      state.queue = state.queue.filter(photo => !duplicates.includes(photo));
      UI.renderQueue(state.queue);
      if (!state.queue.length) { await saveDraft(); UI.showMessage('這批照片已經放在相同項目與階段，沒有重複新增。', 'success'); return; }
      state.batch = {carId: state.vehicle.carId, version: currentVersion(), editGeneration:currentGeneration(), itemId: selected.itemId, stage: selected.phase, count: state.queue.length, batchId: D.id()};
      await saveDraft();
    }
    const batch = state.batch;
    const begun = await state.api.call('beginBatch', batch);
    if (!begun.committed && String(begun.state || begun.status || '').toUpperCase() !== 'COMMITTED') {
      for (let index = 0; index < state.queue.length; index++) {
        const photo = state.queue[index]; photo.status = 'uploading'; UI.renderQueue(state.queue);
        UI.setBusy(true, '傳送照片 ' + (index + 1) + '／' + state.queue.length); UI.setProgress(index, state.queue.length);
        await state.api.call('uploadPhoto', {batchId: batch.batchId, photoId: photo.id, filename: photo.name, name: photo.name, mime: photo.mime, base64: D.toBase64(photo.data), width: photo.width, height: photo.height, sha256: photo.sha256});
        photo.status = 'uploaded'; state.photoCache.set(photo.id, {...photo, itemId: batch.itemId, stage: batch.stage});
        UI.renderQueue(state.queue); await saveDraft();
      }
    }
    await state.api.call('commitBatch', {batchId: batch.batchId});
    UI.setProgress(batch.count, batch.count); const key = await draftKey();
    clearQueue(); if (key) await drafts.delete(key);
    await reloadCurrent(); UI.showMessage('這批已完成，正在把照片填入文件預覽。', 'success');
    await previewDocument(false);
  }
  async function previewDocument(refresh = true) {
    if (!state.vehicle) throw new Error('請先選擇車號。');
    UI.setPreviewLoading(true);
    try {
      if (refresh) await reloadCurrent();
      const vehicle = state.vehicle;
      if (!state.template) {
        const template = await state.api.call('getTemplate', {carId: vehicle.carId, version: currentVersion()});
        state.template = D.fromBase64(template.base64 || template.docxBase64);
      }
      const photos = [];
      for (let index = 0; index < vehicle.photos.length; index++) {
        const metadata = vehicle.photos[index]; const id = photoId(metadata);
        let photo = state.photoCache.get(id);
        if (!photo) {
          UI.setBusy(true, '準備文件照片 ' + (index + 1) + '／' + vehicle.photos.length);
          const payload = await state.api.call('getPhoto', {photoId: id});
          photo = {...metadata, ...payload, data: D.fromBase64(payload.base64), itemId: metadata.itemId, stage: phaseName(metadata.stage)};
          state.photoCache.set(id, photo);
        }
        photos.push({...photo, id, itemId: metadata.itemId, stage: phaseName(metadata.stage), mime: photo.mime || 'image/jpeg'});
      }
      const result = await Word.fillTemplate(state.template, vehicle.inspection, photos, {});
      await UI.showPreview(result.blob, undefined, vehicle.carId + '_照片證明文件.docx');
      if (result.warnings && result.warnings.length) UI.showMessage(result.warnings.join('；'), 'info');
    } finally { UI.setPreviewLoading(false); }
  }
  UI.on('settings-save', detail => busy('連線共用資料庫…', () => connect(detail)));
  UI.on('create-member-link', detail => busy('建立同事專用連結…', () => createMemberLink(detail.name)));
  UI.on('delete-vehicle', detail => busy('移至回收桶…', () => deleteSelectedVehicle(detail.vehicleId)));
  UI.on('open-trash', () => busy('讀取回收桶…', openTrash));
  UI.on('restore-vehicle', detail => busy('復原車輛資料…', () => restoreDeletedVehicle(detail)));
  UI.on('demo', () => busy('準備本機示範…', openDemo));
  UI.on('vehicle-change', detail => { if (detail.vehicleId) busy('讀取車輛文件…', () => selectVehicle(detail.vehicleId)); });
  UI.on('files-selected', detail => busy('準備照片…', () => addFiles(detail.files)));
  UI.on('queue-remove', detail => busy('更新待傳照片…', async () => {
    if (state.batch) throw new Error('這批已開始上傳，請先完成或重試，避免少傳照片。');
    const photo = state.queue.find(value => value.id === detail.id);
    if (photo) URL.revokeObjectURL(photo.previewUrl);
    state.queue = state.queue.filter(value => value.id !== detail.id); UI.renderQueue(state.queue); await saveDraft();
  }));
  UI.on('submit-batch', () => busy('完成這批照片…', submitBatch));
  UI.on('retry', () => {
    if (state.connectionFailed && state.lastConnectionSettings) return busy('重新連線共用工作區…', () => connect(state.lastConnectionSettings));
    if (state.pendingMaintenance) return busy('重試資料操作…', runMaintenance);
    return busy('重試這批照片…', submitBatch);
  });
  UI.on('preview', () => busy('準備文件預覽…', previewDocument));
  UI.on('audit', () => busy('檢查缺少的照片…', async () => { if (!state.vehicle) throw new Error('請先選擇車號。'); await reloadCurrent(); UI.renderAudit(auditData()); }));
  UI.on('audit-select', detail => UI.setSelection({itemId: detail.itemId, phase: phaseName(detail.phase)}));
  UI.on('import-files', detail => busy('匯入已填好的 Word…', () => importFiles(detail.files)));
  UI.on('photo-setting-change', detail => { state.brighten = !!detail.brighten; });
  UI.on('item-change', () => { if (!state.batch) saveDraft().catch(showError); });
  UI.on('phase-change', () => { if (!state.batch) saveDraft().catch(showError); });
  UI.on('update', async () => {
    if (state.queue.length && !confirm('有照片尚未完成，更新後會從本機草稿恢復。現在更新嗎？')) return;
    await saveDraft(); location.reload();
  });
  window.addEventListener('beforeunload', event => { if (state.queue.length) { event.preventDefault(); event.returnValue = ''; } });
  window.VehiclePhotoApp = {getState: () => ({mode: state.api ? state.api.demo ? 'demo' : 'cloud' : 'offline', carId: state.vehicle?.carId || '', version: currentVersion(), queueCount: state.queue.length, busy: state.busy, pendingBatch: !!state.batch}), auditData, openDemo, previewDocument};
  async function initialize() {
    const entry = new URLSearchParams(location.hash.slice(1));
    const entryKey = entry.get('join') || entry.get('admin');
    const hasEntry = entry.has('join') || entry.has('admin');
    if (hasEntry) history.replaceState(history.state, '', location.pathname + location.search);
    let settings = {};
    try { settings = JSON.parse(localStorage.getItem('vehicle-photo-settings') || '{}'); } catch (_) {}
    let pendingEntry = null;
    try { pendingEntry = JSON.parse(sessionStorage.getItem('vehicle-photo-pending-entry') || 'null'); } catch (_) {}
    settings.backendUrl = appConfig.backendUrl || settings.backendUrl || '';
    settings.accessKey = hasEntry ? entryKey : pendingEntry?.accessKey || sessionStorage.getItem('vehicle-photo-key') || localStorage.getItem('vehicle-photo-key') || '';
    if (hasEntry) {
      if (!entryKey || !/^[A-Za-z0-9_-]{32,256}$/.test(entryKey) || entry.has('join') && entry.has('admin')) throw new Error('專用連結不完整，請向管理員取得新的連結。');
      settings.rememberKey = true;
      sessionStorage.setItem('vehicle-photo-pending-entry', JSON.stringify({accessKey:entryKey}));
    }
    if (pendingEntry) settings.rememberKey = true;
    UI.setSettings(settings); state.brighten = !!settings.brighten; UI.setReady(false); UI.setConnection('offline', '尚未連線');
    if (settings.backendUrl && settings.accessKey) await busy('重新連線共用資料庫…', () => connect(settings));
    else UI.showMessage('請使用管理員提供的同事專用連結，開啟後會自動進入共用工作區。', 'info');
  }
  initialize().catch(showError);
})();
