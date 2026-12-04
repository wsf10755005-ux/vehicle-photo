/* UI 不儲存金鑰、文件或照片；資料與批次處理由 main.js 管理。 */
(() => {
  'use strict';
  const $ = id => document.getElementById(id);
  const subscribers = new Map();
  const state = { vehicles: [], items: [], queue: [], vehicleId: '', renderedVehicleId: '', itemId: '', phase: '前', repairPhase: '前', ready: false, busy: false, busyMessage: '', connection: 'offline', demo: false, documentsOnly: false, sharedFolderUrl: '', activeOption: -1, shownVehicles: [], previewUrl: null, previewToken: 0, registration: null, updateRequested: false };
  const phases = { '前': '維修前', '中': '維修中', '後': '維修後', '車頭': '車頭照片' };
  const phaseAliases = { before: '前', during: '中', after: '後', front: '車頭', '維修前': '前', '維修中': '中', '維修後': '後' };
  const normalisePhase = phase => phases[phase] ? phase : (phaseAliases[phase] || '前');
  const vehicleId = vehicle => String(vehicle.id ?? vehicle.vehicleId ?? vehicle.plate ?? '');
  const vehicleLabel = vehicle => String(vehicle.plate ?? vehicle.label ?? vehicleId(vehicle));
  const itemId = item => String(item.id ?? item.itemId ?? '');
  const itemLabel = item => String(item.label ?? item.name ?? item.itemName ?? itemId(item));
  const node = (tag, className, content) => {
    const element = document.createElement(tag);
    if (className) element.className = className;
    if (content !== undefined) element.textContent = String(content);
    return element;
  };
  const on = (event, handler) => {
    if (!subscribers.has(event)) subscribers.set(event, new Set());
    subscribers.get(event).add(handler);
    return () => subscribers.get(event)?.delete(handler);
  };
  const emit = (event, detail = {}) => {
    for (const handler of subscribers.get(event) || []) {
      try {
        const result = handler(detail);
        if (result?.catch) result.catch(error => console.error('介面事件處理失敗', event, error));
      } catch (error) { console.error('介面事件處理失敗', event, error); }
    }
    document.dispatchEvent(new CustomEvent(`vp:${event}`, { detail }));
  };
  const getSelection = () => ({ vehicleId: state.vehicleId, itemId: state.itemId, phase: state.phase });
  const selectedVehicle = () => state.vehicles.find(vehicle => vehicleId(vehicle) === state.vehicleId);

  function syncControls() {
    const hasVehicle = Boolean(state.vehicleId);
    const active = hasVehicle && state.ready && !state.busy;
    const isAdmin = document.documentElement.dataset.role === 'admin';
    const canInvite = state.ready && isAdmin && !state.demo && state.connection === 'connected';
    const sharedReady = state.ready && !state.demo && state.connection === 'connected';
    $('vehicle-search').disabled = !state.ready || !state.vehicles.length || state.busy;
    $('item-select').disabled = !active;
    $('phase-fieldset').disabled = !active || state.itemId === '__vehicle__';
    $('photo-input').disabled = !active;
    $('photo-zone').setAttribute('aria-disabled', String(!active));
    $('preview-button').disabled = !active;
    $('audit-button').disabled = !active;
    $('submit-batch').disabled = !active || !state.itemId || !state.queue.length;
    $('submit-batch').textContent = state.busy ? (state.busyMessage || '處理中…') : '完成這批';
    $('settings-save').disabled = state.busy;
    const cannotImport = state.busy || !state.ready;
    $('import-input').disabled = cannotImport;
    $('import-label').setAttribute('aria-disabled', String(cannotImport));
    $('import-section').hidden = !state.ready;
    $('workspace-actions').hidden = !state.ready;
    $('import-word-button').disabled = cannotImport;
    $('shared-folder-link').hidden = !state.ready || state.demo || state.connection !== 'connected' || !state.sharedFolderUrl;
    $('open-trash-button').hidden = !sharedReady;
    $('open-trash-button').disabled = !sharedReady || state.busy;
    $('vehicle-actions').hidden = !sharedReady || !hasVehicle;
    $('delete-vehicle-button').disabled = !sharedReady || !hasVehicle || state.busy;
    document.querySelectorAll('.trash-restore').forEach(button => { button.disabled = !sharedReady || state.busy || button.dataset.canRestore !== 'true'; });
    $('settings-form').hidden = state.documentsOnly || !isAdmin;
    $('member-link-section').hidden = state.documentsOnly || !canInvite;
    $('photo-settings-section').hidden = state.documentsOnly;
    document.querySelector('.install-note').hidden = state.documentsOnly;
    $('member-link-name').disabled = state.busy || !canInvite;
    $('create-member-link').disabled = state.busy || !canInvite;
    $('settings-dialog').dataset.view = state.documentsOnly ? 'documents' : 'settings';
    $('settings-title').textContent = state.documentsOnly ? '匯入 Word' : state.ready ? (isAdmin ? '管理員設定與文件' : '文件與照片設定') : '工作區設定';
    document.querySelectorAll('.settings-entry').forEach(button => { button.hidden = !state.ready; button.textContent = isAdmin ? '設定／匯入文件' : '文件與照片設定'; });
    $('demo-button').disabled = state.busy;
    $('settings-demo-button').disabled = state.busy;
    ['backend-url', 'access-key', 'remember-key', 'operator-name', 'brighten-photos'].forEach(id => { $(id).disabled = state.busy; });
    document.querySelectorAll('.queue-remove').forEach(button => { button.disabled = state.busy; });
    $('photo-zone-title').textContent = state.queue.length ? '還有照片嗎？' : '加入這批照片';
    $('photo-add-label').textContent = state.queue.length ? '再加入照片' : '選取照片';
    $('photo-zone-hint').textContent = hasVehicle ? '拍照或從相簿多選，可分次加入' : '先選車號，再拍照或從相簿多選';
    document.body.dataset.hasQueue = String(state.queue.length > 0);
    document.body.dataset.busy = String(state.busy);
  }

  function closeVehicleOptions() {
    $('vehicle-options').hidden = true;
    $('vehicle-search').setAttribute('aria-expanded', 'false');
    $('vehicle-search').removeAttribute('aria-activedescendant');
    state.activeOption = -1;
  }
  function activateOption(index) {
    if (!state.shownVehicles.length) return;
    state.activeOption = (index + state.shownVehicles.length) % state.shownVehicles.length;
    Array.from($('vehicle-options').children).forEach((option, i) => option.classList.toggle('is-active', i === state.activeOption));
    const option = $(`vehicle-option-${state.activeOption}`);
    if (option) {
      $('vehicle-search').setAttribute('aria-activedescendant', option.id);
      option.scrollIntoView({ block: 'nearest' });
    }
  }
  function showVehicleOptions(query = '') {
    if ($('vehicle-search').disabled) return;
    const search = String(query).trim().toLocaleLowerCase();
    state.shownVehicles = state.vehicles.filter(vehicle => `${vehicleLabel(vehicle)} ${vehicle.docName || ''}`.toLocaleLowerCase().includes(search));
    const list = $('vehicle-options');
    list.replaceChildren();
    state.activeOption = -1;
    $('vehicle-search').removeAttribute('aria-activedescendant');
    if (!state.shownVehicles.length) list.append(node('div', 'vehicle-empty', '沒有符合的車號'));
    state.shownVehicles.forEach((vehicle, index) => {
      const option = node('div', 'vehicle-option');
      option.id = `vehicle-option-${index}`;
      option.setAttribute('role', 'option');
      option.setAttribute('aria-selected', String(vehicleId(vehicle) === state.vehicleId));
      option.append(node('strong', '', vehicleLabel(vehicle)));
      if (vehicle.docName) option.append(node('small', '', vehicle.docName));
      option.addEventListener('pointerdown', event => event.preventDefault());
      option.addEventListener('click', () => chooseVehicle(vehicle));
      list.append(option);
    });
    list.hidden = false;
    $('vehicle-search').setAttribute('aria-expanded', 'true');
  }
  function chooseVehicle(vehicle) {
    const nextId = vehicleId(vehicle);
    const previousVehicleId = state.vehicleId;
    state.vehicleId = nextId;
    $('vehicle-search').value = vehicleLabel(vehicle);
    closeVehicleOptions();
    if (nextId !== previousVehicleId) emit('vehicle-change', { vehicleId: nextId, previousVehicleId });
  }
  function renderVehicles(vehicles = []) {
    state.vehicles = Array.isArray(vehicles) ? vehicles : [];
    $('vehicle-count').textContent = state.vehicles.length ? `${state.vehicles.length} 輛` : '';
    $('vehicle-help').textContent = state.vehicles.length ? '可輸入車號搜尋。' : '連線後，從設定匯入已填好的 Word 文件。';
    const selected = selectedVehicle();
    if (selected) $('vehicle-search').value = vehicleLabel(selected);
    else if (!state.vehicleId) $('vehicle-search').value = '';
    closeVehicleOptions();
    syncControls();
  }

  const metadataLabels = { unit: '單位', equipment: '裝備名稱', applicationNo: '申請編號', applicationNumber: '申請編號', model: '型式', applicant: '申請人', repairDate: '申請日期', date: '日期', plate: '車號', equipmentName: '裝備名稱', repairNo: '申請編號', department: '單位' };
  function renderVehicle(vehicle) {
    const changed = vehicleId(vehicle || {}) !== state.renderedVehicleId;
    state.vehicleId = vehicle ? vehicleId(vehicle) : '';
    state.renderedVehicleId = state.vehicleId;
    if (changed) { state.itemId = ''; state.phase = '前'; state.repairPhase = '前'; }
    $('vehicle-search').value = vehicle ? vehicleLabel(vehicle) : '';
    const summary = $('vehicle-summary');
    summary.replaceChildren();
    if (vehicle) {
      const metadata = vehicle.metadata || vehicle.meta || {};
      const fields = Array.isArray(metadata) ? metadata : Array.isArray(metadata.fields) ? metadata.fields : null;
      const entries = fields ? fields.map(field => [field.label || field.name || '', field.value]) : Object.entries(metadata).filter(([key]) => metadataLabels[key] || /[\u3400-\u9fff]/.test(key));
      const shown = new Set();
      entries.forEach(([key, value]) => {
        if (value === undefined || value === null || value === '') return;
        const label = (value && typeof value === 'object' && value.label) || metadataLabels[key] || key;
        const text = value && typeof value === 'object' ? value.value : value;
        if (text === undefined || text === null || text === '') return;
        const signature = label + '\n' + text;
        if (shown.has(signature)) return;
        shown.add(signature);
        const cell = node('div', 'metadata-cell');
        cell.append(node('span', 'metadata-label', label), node('span', 'metadata-value', text));
        summary.append(cell);
      });
    }
    summary.hidden = !summary.childElementCount;
    if (vehicle?.items) renderItems(vehicle.items);
    else if (!vehicle) renderItems([]);
    syncPhase();
    syncControls();
  }
  const countValue = (item, phase) => Number(item?.counts?.[phase] ?? item?.counts?.[{ before: '前', during: '中', after: '後', front: '車頭' }[phase]] ?? 0) || 0;
  function syncItemHint() {
    if (state.itemId === '__vehicle__') {
      const item = state.items.find(item => itemId(item) === '__vehicle__');
      $('item-counts').textContent = `文件首頁的車頭照片${item ? `：已存 ${countValue(item, 'front')} 張` : ''}。`;
      return;
    }
    const item = state.items.find(item => itemId(item) === state.itemId);
    $('item-counts').textContent = item ? `已存照片：維修前 ${countValue(item, 'before')} 張 · 中 ${countValue(item, 'during')} 張 · 後 ${countValue(item, 'after')} 張` : '同一批照片會放在同一個項目及階段。';
  }
  function renderItems(items = []) {
    state.items = Array.isArray(items) ? items : [];
    const select = $('item-select');
    select.replaceChildren(new Option('可先加入照片，稍後再選項目', ''));
    if (state.items.some(item => itemId(item) === '__vehicle__')) select.add(new Option('車頭照片', '__vehicle__'));
    state.items.filter(item => itemId(item) !== '__vehicle__').forEach(item => {
      const counts = `前 ${countValue(item, 'before')}・中 ${countValue(item, 'during')}・後 ${countValue(item, 'after')}`;
      select.add(new Option(`${itemLabel(item)}  (${counts})`, itemId(item)));
    });
    if (!state.items.some(item => itemId(item) === state.itemId)) state.itemId = '';
    select.value = state.itemId;
    syncPhase();
    syncItemHint();
    syncControls();
  }
  function syncPhase() {
    const isFront = state.itemId === '__vehicle__';
    if (isFront) state.phase = '車頭';
    else if (state.phase === '車頭') state.phase = state.repairPhase;
    $('phase-control').hidden = isFront;
    $('front-photo-phase').hidden = !isFront;
    document.querySelectorAll('input[name="phase"]').forEach(input => { input.checked = input.value === state.phase; });
  }
  function setSelection(selection = {}) {
    if (selection.vehicleId !== undefined) {
      state.vehicleId = String(selection.vehicleId || '');
      const selected = selectedVehicle();
      $('vehicle-search').value = selected ? vehicleLabel(selected) : state.vehicleId;
    }
    if (selection.itemId !== undefined) {
      state.itemId = String(selection.itemId || '');
      $('item-select').value = state.itemId;
    }
    if (selection.phase !== undefined) {
      state.phase = normalisePhase(selection.phase);
      if (state.phase !== '車頭') state.repairPhase = state.phase;
    }
    syncPhase(); syncItemHint(); syncControls();
  }

  const statusLabels = { ready: '待上傳', queued: '待上傳', pending: '待上傳', compressing: '處理中', processing: '處理中', uploading: '上傳中', uploaded: '已上傳', done: '已上傳', success: '已上傳', error: '上傳失敗', failed: '上傳失敗' };
  function renderQueue(queue = []) {
    state.queue = Array.isArray(queue) ? queue : [];
    const grid = $('photo-queue');
    grid.replaceChildren();
    state.queue.forEach((photo, index) => {
      const figure = node('div', 'queue-photo');
      figure.dataset.status = ['error', 'failed'].includes(photo.status) ? 'error' : (photo.status || 'ready');
      const imageWrap = node('div', 'queue-image-wrap');
      if (photo.previewUrl) {
        const img = node('img');
        img.src = photo.previewUrl;
        img.alt = `這批第 ${index + 1} 張照片`;
        img.loading = 'lazy';
        imageWrap.append(img);
      } else imageWrap.append(node('div', 'queue-no-image', '處理中'));
      const remove = node('button', 'queue-remove', '×');
      remove.type = 'button';
      remove.setAttribute('aria-label', `移除第 ${index + 1} 張照片${photo.name ? `，${photo.name}` : ''}`);
      remove.addEventListener('click', () => emit('queue-remove', { id: photo.id }));
      imageWrap.append(remove);
      figure.append(imageWrap, node('span', 'queue-name', photo.name || `照片 ${index + 1}`), node('span', 'queue-status', photo.statusLabel || statusLabels[photo.status] || '待上傳'));
      grid.append(figure);
    });
    $('queue-count').textContent = String(state.queue.length);
    $('queue-section').hidden = !state.queue.length;
    syncControls();
  }
  function setBusy(busy, message = '') {
    state.busy = Boolean(busy);
    state.busyMessage = message;
    $('progress-section').hidden = !state.busy;
    if (state.busy) {
      $('progress-message').textContent = message || '正在處理照片…';
      $('upload-progress').removeAttribute('value');
      $('progress-count').textContent = '';
      closeVehicleOptions();
    }
    syncControls();
  }
  function setProgress(done, total) {
    const max = Math.max(0, Number(total) || 0);
    const value = Math.max(0, Math.min(max, Number(done) || 0));
    $('progress-section').hidden = false;
    $('upload-progress').max = max || 1;
    if (max) $('upload-progress').value = value;
    else $('upload-progress').removeAttribute('value');
    $('progress-count').textContent = max ? `${value} / ${max}` : '';
  }
  function showMessage(text, type = 'info', options = {}) {
    $('message').hidden = !text;
    $('message-text').textContent = text || '';
    $('message').dataset.type = type;
    $('message').setAttribute('role', type === 'error' ? 'alert' : 'status');
    $('message').setAttribute('aria-live', type === 'error' ? 'assertive' : 'polite');
    $('retry-button').hidden = !(options.retry ?? type === 'error');
    // 原生 modal 會讓主頁 inert；把同一則提示也顯示在目前抽屜內。
    document.querySelectorAll('.dialog-message').forEach(element => element.remove());
    const dialog = document.querySelector('dialog[open]');
    if (dialog && text) {
      const inline = node('div', 'message dialog-message');
      inline.dataset.type = type;
      inline.setAttribute('role', type === 'error' ? 'alert' : 'status');
      inline.append(node('span', '', text));
      if (options.retry ?? type === 'error') {
        const retry = node('button', 'text-button', '重試');
        retry.type = 'button';
        retry.addEventListener('click', () => emit('retry'));
        inline.append(retry);
      }
      dialog.insertBefore(inline, dialog.children[1] || null);
    }
  }
  function setReady(ready) { state.ready = Boolean(ready); syncControls(); }
  function setSharedFolder(url) {
    state.sharedFolderUrl = '';
    $('shared-folder-link').removeAttribute('href');
    if (typeof url === 'string' && url.trim()) {
      try {
        const parsed = new URL(url.trim());
        const query = Array.from(parsed.searchParams.entries());
        const validQuery = query.length === 0 || query.length === 1 && query[0][0] === 'resourcekey' && /^[A-Za-z0-9_-]+$/.test(query[0][1]);
        if (parsed.origin === 'https://drive.google.com' && !parsed.username && !parsed.password && /^\/drive\/folders\/[A-Za-z0-9_-]+$/.test(parsed.pathname) && !parsed.hash && validQuery) {
          state.sharedFolderUrl = parsed.href;
          $('shared-folder-link').href = parsed.href;
        }
      } catch (_) { }
    }
    syncControls();
    return Boolean(state.sharedFolderUrl);
  }
  function setRole(role, options = {}) {
    document.documentElement.dataset.role = ['admin', 'member'].includes(role) ? role : 'guest';
    state.demo = Boolean(options.demo);
    syncControls();
  }
  function setConnection(connection, label) {
    const aliases = { online: 'connected', disconnected: 'offline', pending: 'connecting', failed: 'error' };
    const value = aliases[connection] || connection || 'offline';
    state.connection = value;
    const labels = { connected: '已連線', offline: '尚未連線', connecting: '連線中', demo: '示範模式', error: '連線失敗' };
    const text = label || labels[value] || value;
    $('connection-badge').dataset.state = value;
    $('connection-label').textContent = text;
    $('connection-badge').setAttribute('aria-label', `${text}，開啟設定`);
    const welcome = $('connection-welcome');
    const connecting = value === 'connecting';
    const failed = value === 'error';
    $('welcome-title').textContent = connecting ? '正在進入共用工作區…' : failed ? '連線暫時未完成' : '請從共用工作區連結開啟';
    welcome.querySelector('p').textContent = connecting ? '正在讀取車輛與維修項目，請稍候。' : failed ? '請按下方「重試」，再次進入工作區。' : '開啟共用工作區連結，就能匯入文件、選車與整理照片。';
    welcome.querySelector('[data-open-settings]').hidden = true;
    welcome.querySelector('.button-row').hidden = true;
    welcome.setAttribute('aria-busy', String(connecting));
    welcome.hidden = ['connected', 'demo'].includes(value);
    $('demo-notice').hidden = value !== 'demo';
    setReady(value === 'connected' || value === 'demo');
  }
  function setSettings(values = {}) {
    const ids = { backendUrl: 'backend-url', accessKey: 'access-key', operatorName: 'operator-name', rememberKey: 'remember-key', brighten: 'brighten-photos' };
    Object.entries(ids).forEach(([key, id]) => {
      if (values[key] === undefined) return;
      if ($(id).type === 'checkbox') $(id).checked = Boolean(values[key]);
      else $(id).value = values[key] || '';
    });
  }
  function getSettings() {
    return { backendUrl: $('backend-url').value.trim(), accessKey: $('access-key').value.trim(), operatorName: $('operator-name').value.trim(), rememberKey: $('remember-key').checked, brighten: $('brighten-photos').checked };
  }

  function openDialog(id) {
    const dialog = $(id);
    if (!dialog.open) dialog.showModal();
    document.body.classList.add('modal-open');
  }
  function closeDialog(id) { $(id)?.close(); }
  function openSettings(options = {}) {
    state.documentsOnly = Boolean(options.documentsOnly);
    syncControls();
    openDialog('settings-dialog');
  }
  function openDocuments() { if (state.ready && !state.busy) openSettings({documentsOnly: true}); }
  function showMemberLink(url) {
    const parsed = new URL(url, location.href);
    if (document.documentElement.dataset.role !== 'admin' || state.demo || state.connection !== 'connected') throw new Error('請先以管理員連上共用資料。');
    if (parsed.origin !== location.origin || parsed.pathname !== new URL('./', location.href).pathname || !/^\?v=(0|[1-9]\d*)$/.test(parsed.search) || !/^#join=[A-Za-z0-9_-]{32,256}$/.test(parsed.hash)) throw new Error('同事專用連結格式不正確。');
    $('member-link-url').value = parsed.href;
    $('member-link-copy-status').textContent = '';
    closeDialog('settings-dialog');
    openDialog('member-link-dialog');
  }
  function clearPreview() {
    state.previewToken++;
    if (state.previewUrl) URL.revokeObjectURL(state.previewUrl);
    state.previewUrl = null;
    $('download-document').hidden = true;
    $('download-document').removeAttribute('href');
    $('document-preview').replaceChildren(node('p', 'empty-panel', '正在產生預覽…'));
  }
  async function showPreview(blob, containerOrAuto, filename) {
    if (!(blob instanceof Blob)) throw new TypeError('預覽需要 Word Blob');
    clearPreview();
    const token = state.previewToken;
    const container = typeof containerOrAuto === 'string' ? document.querySelector(containerOrAuto) : (containerOrAuto instanceof Element ? containerOrAuto : $('document-preview'));
    if (!container) throw new TypeError('找不到文件預覽容器');
    state.previewUrl = URL.createObjectURL(blob);
    $('download-document').href = state.previewUrl;
    $('download-document').download = filename || blob.name || `${vehicleLabel(selectedVehicle() || { plate: '維修照片紀錄' })}.docx`;
    $('download-document').hidden = false;
    if (container === $('document-preview')) openDialog('preview-dialog');
    container.replaceChildren(node('p', 'empty-panel', '正在排版預覽…'));
    if (window.docx?.renderAsync) {
      const staging = node('div', 'preview-render');
      try {
        await window.docx.renderAsync(blob, staging, null, { className: 'docx-preview', inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: false });
        if (token === state.previewToken) container.replaceChildren(staging);
      } catch (error) {
        if (token === state.previewToken) container.replaceChildren(node('p', 'empty-panel', '瀏覽器無法顯示這份文件，請下載 Word 檔查看。'));
        console.warn('Word 預覽失敗', error);
      }
    } else container.replaceChildren(node('p', 'empty-panel', '文件已產生，可以下載 Word 檔查看。'));
  }
  function setPreviewLoading(message = '正在產生預覽…') {
    if (message === false) return;
    if (typeof message !== 'string') message = '正在產生預覽…';
    clearPreview();
    $('document-preview').replaceChildren(node('p', 'empty-panel', message));
    openDialog('preview-dialog');
  }

  function renderAudit(audit = {}) {
    const content = $('audit-content');
    content.replaceChildren();
    let missing = Array.isArray(audit) ? audit : (audit.missing || []);
    if (!missing.length && Array.isArray(audit.items)) {
      missing = audit.items.flatMap(item => (item.missing || []).map(phase => ({ itemId: itemId(item), itemName: itemLabel(item), phase })));
    }
    if (audit.vehiclePhotoMissing && !missing.some(item => item.itemId === '__vehicle__')) missing = [{ itemId: '__vehicle__', itemName: '車頭照片', phase: '車頭' }, ...missing];
    const total = audit.totalItems ?? state.items.filter(item => itemId(item) !== '__vehicle__').length;
    const incompleteIds = new Set(missing.filter(item => (item.itemId || item.id) !== '__vehicle__').map(item => item.itemId || item.id));
    const complete = audit.completeItems ?? Math.max(0, total - incompleteIds.size);
    const summary = node('div', 'audit-summary');
    summary.append(node('strong', '', missing.length ? `還有 ${missing.length} 處需要補照` : '照片已齊全'), node('p', '', `${complete} / ${total} 個維修項目的前、中、後照片已齊全`));
    content.append(summary);
    if (missing.length) {
      content.append(node('p', 'audit-note', '點選缺照項目，即可回到拍攝位置。'));
      const list = node('div', 'audit-missing-list');
      missing.forEach(entry => {
        const id = String(entry.itemId ?? entry.id ?? '');
        const phase = id === '__vehicle__' ? '車頭' : normalisePhase(entry.phase);
        const item = state.items.find(item => itemId(item) === id);
        const button = node('button', 'audit-missing');
        button.type = 'button';
        button.append(node('span', 'audit-item-name', entry.itemName || entry.label || (id === '__vehicle__' ? '車頭照片' : item ? itemLabel(item) : id)), node('span', 'audit-phase', `缺${phases[phase]}`));
        button.addEventListener('click', () => {
          closeDialog('audit-dialog');
          setSelection({ itemId: id, phase });
          emit('audit-select', { itemId: id, phase });
          $('item-select').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'center' });
          $('item-select').focus({ preventScroll: true });
        });
        list.append(button);
      });
      content.append(list);
    } else {
      const completePanel = node('div', 'audit-complete');
      completePanel.append(node('strong', '', '可以預覽與下載文件'), node('p', '', '仍可加入照片，完成後文件會一併更新。'));
      content.append(completePanel);
    }
    openDialog('audit-dialog');
  }

  function renderTrash(data = {}) {
    const content = $('trash-content');
    const vehicles = Array.isArray(data.vehicles) ? data.vehicles : [];
    content.replaceChildren(node('p', 'trash-explanation field-hint', '這裡保留整台車的維修項目，以及維修前、中、後和車頭照片，可一起復原。'));
    if (!vehicles.length) {
      content.append(node('p', 'empty-panel', '回收桶是空的'));
    } else {
      const list = node('div', 'trash-list');
      vehicles.forEach(vehicle => {
        const trashId = String(vehicle.trashId || '');
        const carId = String(vehicle.carId || '');
        const canRestore = vehicle.canRestore !== false && Boolean(trashId && carId);
        const card = node('article', 'trash-card');
        const details = node('div', 'trash-details');
        details.append(node('strong', 'trash-car-id', carId || '未命名車輛'));
        if (vehicle.filename) details.append(node('span', 'trash-filename', vehicle.filename));
        if (vehicle.version !== undefined && vehicle.version !== null && vehicle.version !== '') details.append(node('span', 'trash-meta', '版本 ' + String(vehicle.version)));
        if (vehicle.deletedAt) {
          const deletedAt = new Date(vehicle.deletedAt);
          if (!Number.isNaN(deletedAt.getTime())) details.append(node('span', 'trash-meta', '刪除時間：' + deletedAt.toLocaleString('zh-TW', {timeZone: 'Asia/Taipei', hour12: false})));
        }
        if (!canRestore) details.append(node('p', 'trash-blocked', vehicle.canRestore === false ? '同車號已有資料，避免覆蓋，暫時無法復原。' : '此筆資料暫時無法復原。'));
        const restore = node('button', 'button button-outline trash-restore', '復原');
        restore.type = 'button';
        restore.dataset.canRestore = String(canRestore);
        restore.setAttribute('aria-label', '復原車號 ' + (carId || '未命名車輛'));
        restore.addEventListener('click', () => { if (!restore.disabled) emit('restore-vehicle', {trashId, carId}); });
        card.append(details, restore);
        list.append(card);
      });
      content.append(list);
    }
    syncControls();
    openDialog('trash-dialog');
  }

  $('vehicle-search').addEventListener('focus', () => { showVehicleOptions(''); $('vehicle-search').select(); });
  $('vehicle-search').addEventListener('input', event => showVehicleOptions(event.target.value));
  $('vehicle-search').addEventListener('blur', () => setTimeout(() => {
    if (!$('vehicle-picker').contains(document.activeElement)) {
      closeVehicleOptions();
      const selected = selectedVehicle();
      $('vehicle-search').value = selected ? vehicleLabel(selected) : '';
    }
  }, 120));
  $('vehicle-search').addEventListener('keydown', event => {
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      if ($('vehicle-options').hidden) showVehicleOptions('');
      activateOption(state.activeOption < 0 ? (event.key === 'ArrowDown' ? 0 : state.shownVehicles.length - 1) : state.activeOption + (event.key === 'ArrowDown' ? 1 : -1));
    } else if (event.key === 'Enter') {
      event.preventDefault();
      const vehicle = state.shownVehicles[state.activeOption >= 0 ? state.activeOption : 0];
      if (!$('vehicle-options').hidden && vehicle) chooseVehicle(vehicle);
    } else if (event.key === 'Escape') {
      closeVehicleOptions();
      const selected = selectedVehicle();
      $('vehicle-search').value = selected ? vehicleLabel(selected) : '';
    }
  });
  document.addEventListener('pointerdown', event => { if (!$('vehicle-picker').contains(event.target)) closeVehicleOptions(); });
  $('item-select').addEventListener('change', event => {
    state.itemId = event.target.value;
    syncPhase(); syncItemHint(); syncControls();
    emit('item-change', { itemId: state.itemId, phase: state.phase });
  });
  document.querySelectorAll('input[name="phase"]').forEach(input => input.addEventListener('change', () => {
    state.phase = input.value; state.repairPhase = input.value;
    emit('phase-change', { phase: state.phase, itemId: state.itemId });
  }));
  function receiveFiles(files) {
    if ($('photo-input').disabled) return;
    const images = Array.from(files || []).filter(file => file.type.startsWith('image/') || /\.(heic|heif|jpe?g|png|webp|gif|avif|bmp)$/i.test(file.name));
    if (images.length) emit('files-selected', { files: images });
    else if (files?.length) showMessage('請加入照片檔案。', 'info');
  }
  $('photo-input').addEventListener('change', event => { receiveFiles(event.target.files); event.target.value = ''; });
  ['dragenter', 'dragover'].forEach(name => $('photo-zone').addEventListener(name, event => {
    event.preventDefault();
    if (!$('photo-input').disabled) $('photo-zone').classList.add('is-dragover');
  }));
  ['dragleave', 'drop'].forEach(name => $('photo-zone').addEventListener(name, event => {
    event.preventDefault(); $('photo-zone').classList.remove('is-dragover');
    if (name === 'drop') receiveFiles(event.dataTransfer?.files);
  }));
  $('submit-batch').addEventListener('click', () => { if (!$('submit-batch').disabled) emit('submit-batch', getSelection()); });
  $('preview-button').addEventListener('click', () => { setPreviewLoading(); emit('preview', { vehicleId: state.vehicleId }); });
  $('audit-button').addEventListener('click', () => { $('audit-content').replaceChildren(node('p', 'empty-panel', '正在檢查照片…')); openDialog('audit-dialog'); emit('audit', { vehicleId: state.vehicleId }); });
  document.querySelectorAll('[data-open-settings]').forEach(button => button.addEventListener('click', () => openSettings()));
  $('import-word-button').addEventListener('click', openDocuments);
  $('delete-vehicle-button').addEventListener('click', () => { if (!$('delete-vehicle-button').disabled) emit('delete-vehicle', {vehicleId: state.vehicleId}); });
  $('open-trash-button').addEventListener('click', () => {
    if ($('open-trash-button').disabled) return;
    $('trash-content').replaceChildren(node('p', 'empty-panel', '正在讀取回收桶…'));
    openDialog('trash-dialog');
    emit('open-trash');
  });
  document.querySelectorAll('[data-close-dialog]').forEach(button => button.addEventListener('click', () => closeDialog(button.dataset.closeDialog)));
  document.querySelectorAll('dialog').forEach(dialog => {
    dialog.addEventListener('close', () => {
      if (dialog.id === 'member-link-dialog') { $('member-link-url').value = ''; $('member-link-copy-status').textContent = ''; }
      if (!document.querySelector('dialog[open]')) document.body.classList.remove('modal-open');
    });
    dialog.addEventListener('click', event => {
      if (event.target !== dialog) return;
      const rect = dialog.getBoundingClientRect();
      if (event.clientX < rect.left || event.clientX > rect.right || event.clientY < rect.top || event.clientY > rect.bottom) dialog.close();
    });
  });
  $('settings-form').addEventListener('submit', event => { event.preventDefault(); emit('settings-save', getSettings()); });
  $('create-member-link').addEventListener('click', () => {
    if (!$('create-member-link').disabled) emit('create-member-link', {name: $('member-link-name').value.trim() || '同事'});
  });
  $('member-link-url').addEventListener('focus', event => event.target.select());
  $('copy-member-link').addEventListener('click', async () => {
    const input = $('member-link-url');
    if (!input.value) return;
    try {
      if (!window.isSecureContext || !navigator.clipboard?.writeText) throw new Error('Clipboard unavailable');
      await navigator.clipboard.writeText(input.value);
      $('member-link-copy-status').textContent = '已複製，可以私下傳給同事。';
    } catch (_) {
      input.focus(); input.select(); input.setSelectionRange(0, input.value.length);
      $('member-link-copy-status').textContent = '連結已選取，請按 Ctrl+C，或在手機長按後選擇「複製」。';
    }
  });
  $('brighten-photos').addEventListener('change', () => emit('photo-setting-change', { brighten: $('brighten-photos').checked }));
  $('import-input').addEventListener('change', event => {
    const files = Array.from(event.target.files || []);
    event.target.value = '';
    if (files.length) { $('import-status').textContent = `已選取 ${files.length} 份文件，正在處理…`; emit('import-files', { files }); }
  });
  ['demo-button', 'settings-demo-button'].forEach(id => $(id).addEventListener('click', () => { closeDialog('settings-dialog'); emit('demo'); }));
  $('retry-button').addEventListener('click', () => emit('retry'));
  $('message-close').addEventListener('click', () => showMessage(''));
  $('update-button').addEventListener('click', () => {
    if (state.busy || state.queue.length) { showMessage('請先完成這批照片，再更新版本。', 'info'); return; }
    emit('update', {});
    if (state.registration?.waiting) {
      state.updateRequested = true;
      state.registration.waiting.postMessage({ type: 'SKIP_WAITING' });
    }
  });
  if ('serviceWorker' in navigator && ['http:', 'https:'].includes(location.protocol)) {
    window.addEventListener('load', () => navigator.serviceWorker.register('./sw.js', { scope: './', updateViaCache: 'none' }).then(registration => {
      state.registration = registration;
      if (registration.waiting) $('update-notice').hidden = false;
      registration.addEventListener('updatefound', () => {
        const installing = registration.installing;
        installing?.addEventListener('statechange', () => {
          if (installing.state === 'installed' && navigator.serviceWorker.controller) $('update-notice').hidden = false;
        });
      });
    }).catch(error => console.warn('離線介面目前不可用', error)));
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (state.updateRequested) location.reload(); });
  }

  window.VehiclePhotoUI = { on, renderVehicles, renderVehicle, renderItems, renderQueue, setBusy, setProgress, showMessage, renderAudit, renderTrash, showPreview, clearPreview, setPreviewLoading, showMemberLink, setSharedFolder, setRole, setConnection, setReady, setSettings, getSettings, setSelection, getSelection, openSettings, openDocuments, closeSettings: () => closeDialog('settings-dialog'), closeDialog, setImportStatus: text => { $('import-status').textContent = text || ''; }, dispose: clearPreview };
  syncControls();
})();
