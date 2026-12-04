(function () {
  'use strict';
  const STAGES = ['前', '中', '後'];
  const id = () => crypto.randomUUID ? crypto.randomUUID() : Array.from(crypto.getRandomValues(new Uint8Array(20)), x => x.toString(16).padStart(2, '0')).join('');
  async function hash(bytes) {
    const digest = await crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(digest), n => n.toString(16).padStart(2, '0')).join('');
  }
  function toBase64(value) {
    const bytes = value instanceof Uint8Array ? value : new Uint8Array(value);
    const parts = [];
    for (let i = 0; i < bytes.length; i += 16384) parts.push(String.fromCharCode.apply(null, bytes.subarray(i, i + 16384)));
    return btoa(parts.join(''));
  }
  function fromBase64(value) { return Uint8Array.from(atob(value), c => c.charCodeAt(0)); }
  class LocalStore {
    constructor() {
      this.ready = new Promise((resolve, reject) => {
        const request = indexedDB.open('vehicle-photo-local-demo', 1);
        request.onupgradeneeded = () => request.result.createObjectStore('entries');
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(new Error('瀏覽器無法建立本機暫存，請確認未使用限制儲存的模式。'));
      });
    }
    async run(mode, action) {
      const db = await this.ready;
      return new Promise((resolve, reject) => {
        const transaction = db.transaction('entries', mode);
        let request;
        try { request = action(transaction.objectStore('entries')); } catch (error) { reject(error); return; }
        transaction.oncomplete = () => resolve(request.result);
        transaction.onerror = () => reject(transaction.error || new Error('本機儲存失敗'));
        transaction.onabort = () => reject(transaction.error || new Error('本機儲存已中止'));
      });
    }
    get(key) { return this.run('readonly', store => store.get(key)); }
    set(key, value) { return this.run('readwrite', store => store.put(value, key)); }
    delete(key) { return this.run('readwrite', store => store.delete(key)); }
    all() { return this.run('readonly', store => store.getAll()); }
  }
  function summarize(vehicle, photos) {
    const counts = {};
    for (const item of vehicle.inspection.items) counts[item.id] = {前: 0, 中: 0, 後: 0};
    let headCount = 0;
    for (const photo of photos) {
      if (photo.stage === '車頭') headCount++;
      else if (counts[photo.itemId] && STAGES.includes(photo.stage)) counts[photo.itemId][photo.stage]++;
    }
    return {...vehicle, items: vehicle.inspection.items, metadata: vehicle.inspection.metadata, photos, counts, headCount};
  }
  class DemoApi {
    constructor() { this.store = new LocalStore(); this.demo = true; }
    async call(action, payload = {}) {
      if (action === 'ping') return {userName: '本機示範', role: 'admin', mode: 'demo'};
      if (action === 'listVehicles') {
        return (await this.store.all()).filter(x => x.kind === 'vehicle').map(x => ({carId: x.carId, filename: x.filename, version: x.version, itemCount: x.inspection.items.length}));
      }
      if (action === 'importTemplate') {
        const bytes = fromBase64(payload.docxBase64);
        const digest = await hash(bytes);
        const old = await this.store.get('vehicle:' + payload.carId);
        if (old && old.hash === digest) return {carId: old.carId, version: old.version, unchanged: true};
        const version = id();
        const vehicle = {kind: 'vehicle', carId: payload.carId, filename: payload.filename, inspection: payload.inspection, version, templateVersion: version, hash: digest, updatedAt: new Date().toISOString()};
        await this.store.set('template:' + version, {kind: 'template', bytes});
        await this.store.set('vehicle:' + payload.carId, vehicle);
        return {carId: payload.carId, version};
      }
      if (action === 'getVehicle' || action === 'audit' || action === 'listPhotos') {
        const vehicle = await this.store.get('vehicle:' + payload.carId);
        if (!vehicle) throw new Error('找不到這台車的文件。');
        if (payload.version && payload.version !== vehicle.version) throw new Error('文件版本已更新，請重新選擇這台車。');
        const photos = (await this.store.all()).filter(x => x.kind === 'photo' && x.status === 'COMMITTED' && x.carId === vehicle.carId && x.version === vehicle.version).map(({base64, ...metadata}) => metadata);
        const summary = summarize(vehicle, photos);
        if (action === 'listPhotos') return photos;
        if (action === 'audit') return {...summary, missing: vehicle.inspection.items.flatMap(item => STAGES.filter(stage => !summary.counts[item.id][stage]).map(stage => ({itemId: item.id, title: item.title, stage}))), headMissing: !summary.headCount};
        return summary;
      }
      if (action === 'getTemplate') {
        const vehicle = await this.call('getVehicle', payload);
        const entry = await this.store.get('template:' + vehicle.version);
        return {base64: toBase64(entry.bytes), filename: vehicle.filename};
      }
      if (action === 'beginBatch') {
        const vehicle = await this.call('getVehicle', payload);
        if (payload.stage !== '車頭' && !vehicle.inspection.items.some(item => item.id === payload.itemId)) throw new Error('找不到選定的維修項目。');
        if (![...STAGES, '車頭'].includes(payload.stage)) throw new Error('請選擇維修階段。');
        const prior = await this.store.get('batch:' + payload.batchId);
        if (prior) return prior;
        const batch = {kind: 'batch', ...payload, status: 'PENDING'};
        await this.store.set('batch:' + payload.batchId, batch);
        return batch;
      }
      if (action === 'uploadPhoto') {
        const batch = await this.store.get('batch:' + payload.batchId);
        if (!batch) throw new Error('找不到這一批照片，請重新操作。');
        if (await this.store.get('photo:' + payload.photoId)) return {photoId: payload.photoId, duplicate: true};
        const photo = {kind: 'photo', ...payload, id: payload.photoId, carId: batch.carId, version: batch.version, itemId: batch.itemId, stage: batch.stage, status: 'PENDING'};
        await this.store.set('photo:' + payload.photoId, photo);
        return {photoId: payload.photoId};
      }
      if (action === 'commitBatch') {
        const batch = await this.store.get('batch:' + payload.batchId);
        if (!batch) throw new Error('找不到這批照片。');
        const photos = (await this.store.all()).filter(x => x.kind === 'photo' && x.batchId === payload.batchId);
        if (photos.length !== batch.count) throw new Error('這批尚未全部傳完，請按重試。');
        for (const photo of photos) await this.store.set('photo:' + photo.id, {...photo, status: 'COMMITTED'});
        await this.store.set('batch:' + payload.batchId, {...batch, status: 'COMMITTED'});
        return {batchId: payload.batchId, count: photos.length, status: 'COMMITTED'};
      }
      if (action === 'getPhoto') {
        const photo = await this.store.get('photo:' + payload.photoId);
        if (!photo || photo.status !== 'COMMITTED') throw new Error('找不到已完成的照片。');
        return photo;
      }
      throw new Error('不支援的操作：' + action);
    }
  }
  class CloudApi {
    constructor(url, key, workspace = '') {
      const parsed = new URL(url);
      if (parsed.origin !== 'https://script.google.com' || !/^\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(parsed.pathname) || parsed.search || parsed.hash) throw new Error('請填入 Google Apps Script 部署後的 /exec 網址。');
      if (!key || key.length < 20) throw new Error('請貼上管理員提供的完整團隊通行碼，不是 Google 密碼。');
      this.url = parsed.href; this.key = key; this.demo = false; this.workspace = workspace;
    }
    async call(action, payload = {}) {
      const requestId = id();
      for (let attempt = 0; attempt < 3; attempt++) {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), 90000);
        try {
          const response = await fetch(this.url, {method: 'POST', headers: {'Content-Type': 'text/plain;charset=utf-8'}, body: JSON.stringify({action, accessKey: this.key, requestId, workspace: this.workspace, payload}), credentials: 'omit', redirect: 'follow', cache: 'no-store', referrerPolicy: 'no-referrer', signal: controller.signal});
          if (!response.ok) throw new Error('Google 服務暫時無法回應（' + response.status + '）。');
          const text = await response.text();
          let body;
          try { body = JSON.parse(text); } catch { throw new Error('Google 回傳的不是資料，請確認部署權限為可存取的網頁應用程式，並使用 /exec 網址。'); }
          if (!body.ok) { const error = new Error(body.error && body.error.message || body.message || '操作未完成'); error.code = body.error && body.error.code; error.server = true; throw error; }
          return body.data;
        } catch (error) {
          if (error.server || attempt === 2 || error.name !== 'AbortError' && !(error instanceof TypeError)) {
            if (error.name === 'AbortError') throw new Error('連線逾時，照片仍保留在待傳區，可按重試。');
            if (error instanceof TypeError) throw new Error('無法連線至共用資料庫。請檢查網路、部署網址及 Google 的跨網站連線設定。');
            throw error;
          }
          await new Promise(resolve => setTimeout(resolve, 800 * (attempt + 1)));
        } finally { clearTimeout(timer); }
      }
    }
  }
  window.VehiclePhotoData = {CloudApi, DemoApi, LocalStore, id, hash, toBase64, fromBase64, summarize, STAGES};
})();
