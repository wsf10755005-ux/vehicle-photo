/**
 * Vehicle repair photos API. Google Apps Script V8; no paid APIs / external fetch.
 * Review locally, then the OWNER may run setupWorkspace() in the Apps Script editor.
 * Never put access keys, Word files, photos or database contents in a public repository.
 * API entry point is doPost ONLY. Owner setup/member functions are not HTTP actions.
 */
var VP_WORKSPACE = '';
var VP = Object.freeze({
  API_VERSION: 1,
  MAX_DOCX_BYTES: 10 * 1024 * 1024,
  MAX_PHOTO_BYTES: 3 * 1024 * 1024,
  MAX_BATCH: 200,
  MAX_ITEMS: 500,
  MAX_JSON_CELL: 45000,
  MAX_REQUEST_CHARS: 15 * 1024 * 1024,
  RESERVATION_MS: 180000,
  STAGES: ['前', '中', '後'],
  TABLES: {
    Cars: ['carId', 'latestVersion', 'filename', 'updatedAt'],
    Templates: ['carId', 'version', 'filename', 'sha256', 'fileId', 'inspectionJson', 'createdAt', 'userName', 'state'],
    Items: ['carId', 'version', 'itemId', 'position', 'itemJson'],
    Batches: ['batchId', 'carId', 'version', 'itemId', 'stage', 'expectedCount', 'state', 'memberHash', 'userName', 'createdAt', 'committedAt'],
    Photos: ['photoId', 'batchId', 'carId', 'version', 'itemId', 'stage', 'filename', 'mime', 'sha256', 'bytes', 'width', 'height', 'fileId', 'state', 'uploadToken', 'leaseUntil', 'createdAt', 'userName']
  }
});

/** Owner-only, manual editor Run: creates at most one folder and one spreadsheet.
 * Existing ROOT_FOLDER_ID / DB_SHEET_ID are reused, never silently replaced.
 * The account may be asked to grant Drive + Sheets OAuth permissions.
 */
function setupWorkspace() {
  return withLock_(function () {
    var props = PropertiesService.getScriptProperties();
    var folderId = props.getProperty('ROOT_FOLDER_ID');
    var folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.createFolder('車輛維修照片_私人資料');
    if (!folderId) props.setProperty('ROOT_FOLDER_ID', folder.getId());
    assertPrivate_(folder);
    var sheetId = props.getProperty('DB_SHEET_ID');
    var db = sheetId ? SpreadsheetApp.openById(sheetId) : SpreadsheetApp.create('車輛維修照片_資料庫');
    if (!sheetId) {
      props.setProperty('DB_SHEET_ID', db.getId());
      DriveApp.getFileById(db.getId()).moveTo(folder);
    }
    assertPrivate_(DriveApp.getFileById(db.getId()));
    ensureTables_(db);
    var result = { rootFolderId: folder.getId(), dbSheetId: db.getId(), apiVersion: VP.API_VERSION };
    var hasAdmin = Object.keys(props.getProperties()).some(function (key) {
      if (!/^MEMBER_[a-f0-9]{64}$/.test(key)) return false;
      try { return JSON.parse(props.getProperty(key)).role === 'admin'; } catch (ignored) { return false; }
    });
    if (!hasAdmin) {
      var adminKey = randomKey_();
      result.adminMemberHash = registerMember_(adminKey, props.getProperty('ADMIN_NAME') || '管理員', 'admin');
      result.adminKey = adminKey;
    }
    console.log(JSON.stringify(result));
    return result;
  });
}

/** Owner-only, manual editor Run. First set NEW_MEMBER_NAME in Script Properties.
 * Two independent UUIDs give a long random token; the server persists SHA-256 only.
 * The key is intentionally shown ONCE in this execution's log; copy it privately.
 * A password manager / Web Crypto-generated 32+ byte key may also be registered
 * through registerMember_ from a private owner script, never through the public API.
 */
function createMemberKey(name, role) {
  var props = PropertiesService.getScriptProperties();
  name = text_(name || props.getProperty('NEW_MEMBER_NAME'), 'NEW_MEMBER_NAME', 80);
  role = role || props.getProperty('NEW_MEMBER_ROLE') || 'member';
  var key = randomKey_();
  var memberHash = registerMember_(key, name, role);
  var result = { userName: name, role: role, memberKey: key, memberHash: memberHash };
  console.log(JSON.stringify(result));
  return result;
}

/** Owner-only. Put the selected member HASH (not key) in REVOKE_MEMBER_HASH. */
function revokeMemberKey() {
  var props = PropertiesService.getScriptProperties();
  var hash = String(props.getProperty('REVOKE_MEMBER_HASH') || '').toLowerCase();
  require_(/^[a-f0-9]{64}$/.test(hash), 'BAD_INPUT', '請設定有效的 REVOKE_MEMBER_HASH。');
  props.deleteProperty('MEMBER_' + hash);
  props.deleteProperty('REVOKE_MEMBER_HASH');
  return { revoked: true, memberHash: hash };
}

function listMemberHashes() {
  var properties = PropertiesService.getScriptProperties().getProperties();
  var members = Object.keys(properties).filter(function (k) { return /^MEMBER_[a-f0-9]{64}$/.test(k); })
    .map(function (k) { var member = JSON.parse(properties[k]); return { memberHash: k.slice(7), userName: member.name, role: member.role }; });
  console.log(JSON.stringify(members));
  return members;
}

function doGet() {
  return json_({ ok: false, requestId: '', error: { code: 'POST_REQUIRED', message: '請使用 POST；不要把成員金鑰放入網址。' } });
}

function doPost(e) {
  VP_WORKSPACE = '';
  var requestId = '';
  try {
    var raw = e && e.postData && e.postData.contents;
    require_(typeof raw === 'string' && raw.length <= VP.MAX_REQUEST_CHARS, 'BAD_REQUEST', '請求過大或沒有 JSON 內容。');
    var req;
    try { req = JSON.parse(raw); } catch (ignored) { fail_('BAD_JSON', '無法解析 JSON。'); }
    require_(req && typeof req === 'object' && !Array.isArray(req), 'BAD_REQUEST', '請求格式錯誤。');
    requestId = text_(req.requestId, 'requestId', 100);
    var user = authenticate_(req.accessKey);
    require_(req.workspace === undefined || req.workspace === '' || req.workspace === 'proof' || req.workspace === 'repair', 'BAD_WORKSPACE', '工作區不正確。');
    VP_WORKSPACE = req.workspace === 'repair' ? 'REPAIR_' : '';
    var selectedWorkspace = VP_WORKSPACE ? 'repair' : 'proof';
    require_(user.role === 'admin' || user.workspace === selectedWorkspace, 'WORKSPACE_FORBIDDEN', '這個連結屬於另一個部門，請使用本部門的專用連結。');
    if (VP_WORKSPACE) ensureRepairWorkspace_();
    var action = text_(req.action, 'action', 40);
    var p = req.payload || {};
    require_(typeof p === 'object' && !Array.isArray(p), 'BAD_INPUT', 'payload 格式錯誤。');
    var actions = {
      ping: function () { return { userName: user.userName, role: user.role, mode: 'shared', apiVersion: VP.API_VERSION, workspace: VP_WORKSPACE ? 'repair' : 'proof', repairVersion: 2, workspaceIsolationVersion: 1,
        sharedFolderUrl: VP_WORKSPACE ? '' : PropertiesService.getScriptProperties().getProperty('COLLABORATION_FOLDER_URL') || '',
        limits: { photoBytes: VP.MAX_PHOTO_BYTES, docxBytes: VP.MAX_DOCX_BYTES, batchCount: VP.MAX_BATCH } }; },
      provisionMember: function () { return provisionMember_(p, user); },
      shareCollaborationFolder: function () { return shareCollaborationFolder_(p, user); },
      listVehicles: function () { return listVehicles_(); },
      deleteVehicle: function () { return deleteVehicle_(p, user); },
      listDeletedVehicles: function () { return listDeletedVehicles_(); },
      restoreVehicle: function () { return restoreVehicle_(p, user); },
      importTemplate: function () { return importTemplate_(p, user); },
      getVehicle: function () { return getVehicle_(p); },
      getTemplate: function () { return getTemplate_(p); },
      beginBatch: function () { return beginBatch_(p, user); },
      uploadPhoto: function () { return uploadPhoto_(p, user); },
      commitBatch: function () { return commitBatch_(p, user); },
      listPhotos: function () { return listPhotos_(p); },
      getPhoto: function () { return getPhoto_(p); },
      audit: function () { return audit_(p); },
      saveRepairCatalog: function () { return saveRepairCatalog_(p); },
      getRepairCatalog: function () { return getRepairCatalog_(p); },
      ensureRepairItem: function () { return ensureRepairItem_(p); }
    };
    require_(Object.prototype.hasOwnProperty.call(actions, action), 'UNKNOWN_ACTION', '不支援此動作。');
    return json_({ ok: true, requestId: requestId, data: actions[action]() });
  } catch (err) {
    var code = err && err.apiCode || 'SERVICE_ERROR';
    // No request body, key, file content, Google exception or stack in API/log output.
    console.error(JSON.stringify({ requestId: requestId, code: code }));
    return json_({ ok: false, requestId: requestId, error: { code: code, message: err && err.apiCode ? err.message : 'Google 服務暫時無法完成。請稍後用相同批次與照片 ID 重試，並請管理員檢查配額。' } });
  }
}

function importTemplate_(p, user) {
  require_(user && (user.role === 'member' || user.role === 'admin'), 'FORBIDDEN', '請先透過有效的團隊連結連線，再匯入 Word。');
  var filename = filename_(p.filename, '.docx');
  var derivedCarId = carIdFromFilename_(filename);
  if (p.carId) require_(carId_(p.carId) === derivedCarId, 'CAR_ID_MISMATCH', '車號必須與 Word 檔名一致。');
  var bytes = decode_(p.docxBase64, VP.MAX_DOCX_BYTES);
  require_(bytes.length >= 4 && unsigned_(bytes[0]) === 80 && unsigned_(bytes[1]) === 75 && unsigned_(bytes[2]) === 3 && unsigned_(bytes[3]) === 4,
    'INVALID_DOCX', '請選擇有效的 .docx Word 檔案。');
  var hash = sha256_(bytes);
  var inspection = normalizeInspection_(p.inspection);
  if (VP_WORKSPACE) {
    require_(inspection.repairCatalogHash && inspection.metadata && inspection.metadata.plate && inspection.metadata.chassis && inspection.metadata.equipment, 'BAD_INSPECTION', '請完整填寫車籍並匯入訂購單。');
    getRepairCatalog_({hash:inspection.repairCatalogHash});
  }
  require_(carId_(inspection.carId) === derivedCarId, 'CAR_ID_MISMATCH', 'Word 項目車號必須與檔名一致。');
  inspection.carId = derivedCarId;
  var inspectionJson = JSON.stringify(inspection);
  require_(inspectionJson.length <= VP.MAX_JSON_CELL, 'INSPECTION_TOO_LARGE', 'Word 項目資料過大，請拆成較小文件。');
  var inspected = withLock_(function () {
    var db = database_();
    var state = vehicleState_(derivedCarId);
    var existing = !state.deleted && rows_(db, 'Templates').find(function (r) { return r.carId === derivedCarId && r.sha256 === hash && sameRepairImport_(r, inspection) && templateVisible_(r, state); });
    return { existing: existing, lifecycle: vehicleLifecycle_(state) };
  });
  if (inspected.existing) return importResult_(derivedCarId, inspected.existing.version, true);
  storagePreflight_(bytes.length, 0);
  var ownFile = privateFolder_().createFile(Utilities.newBlob(bytes, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', filename));
  var ownFileId = ownFile.getId();
  try {
    return withLock_(function () {
      var db = database_();
      var vehicleState = vehicleState_(derivedCarId);
      require_(vehicleLifecycle_(vehicleState) === inspected.lifecycle, 'VEHICLE_CHANGED', '此車資料已刪除或復原，請重新整理後再匯入 Word。');
      finalizeVehicleRecords_(vehicleState);
      var templates = rows_(db, 'Templates');
      var duplicate = !vehicleState.deleted && templates.find(function (r) { return r.carId === derivedCarId && r.sha256 === hash && sameRepairImport_(r, inspection) && templateVisible_(r, vehicleState); });
      if (duplicate) return importResult_(derivedCarId, duplicate.version, true);
      var era = vehicleState.deleted ? Utilities.getUuid() : vehicleState.era || 'legacy';
      var version = templates.filter(function (r) { return r.carId === derivedCarId; })
        .reduce(function (max, r) { return Math.max(max, Number(r.version)); }, 0) + 1;
      var now = now_();
      var template = { carId: derivedCarId, version: version, filename: filename, sha256: hash, fileId: ownFileId,
        inspectionJson: inspectionJson, createdAt: now, userName: user.userName, state: 'PREPARING' };
      append_(db, 'Templates', template);
      appendMany_(db, 'Items', inspection.items.map(function (item, index) {
        return { carId: derivedCarId, version: version, itemId: item.id, position: index, itemJson: JSON.stringify(item) };
      }));
      // The READY marker is written only after every item row exists. Readers use it
      // as the source of truth even if the redundant Cars index write later fails.
      template.state = era === 'legacy' ? 'READY' : 'READY:' + era;
      save_(db, 'Templates', template);
      var car = rows_(db, 'Cars').find(function (r) { return r.carId === derivedCarId; });
      var nextCar = { carId: derivedCarId, latestVersion: version, filename: filename, updatedAt: now };
      if (car) { nextCar._row = car._row; save_(db, 'Cars', nextCar); } else append_(db, 'Cars', nextCar);
      saveVehicleState_(derivedCarId, { deleted: false, era: era, activeVersion: version, lastDeletedAt: Number(vehicleState.lastDeletedAt) || 0 });
      return importResult_(derivedCarId, version, false);
    });
  } finally {
    // Only remove THIS execution's file after proving no metadata references it.
    // If the metadata read itself fails, preserve it for owner recovery.
    trashIfUnreferenced_(ownFileId);
  }
}

function importResult_(carId, importedVersion, duplicate) {
  var vehicle = getVehicle_({ carId: carId });
  vehicle.importedVersion = Number(importedVersion);
  vehicle.alreadyExists = duplicate;
  return vehicle;
}

function listVehicles_() {
  var allProperties = PropertiesService.getScriptProperties().getProperties();
  var templates = rows_(database_(), 'Templates').filter(function (r) { return templateVisible_(r, vehicleState_(r.carId, allProperties)); });
  var latest = Object.create(null);
  templates.forEach(function (r) { if (!latest[r.carId] || Number(r.version) > Number(latest[r.carId].version)) latest[r.carId] = r; });
  return { vehicles: Object.keys(latest).sort().map(function (id) {
    var t = latest[id];
    var inspection = JSON.parse(t.inspectionJson);
    return { carId: id, version: Number(t.version), templateVersion: Number(t.version), filename: t.filename, itemCount: inspection.items.length, updatedAt: t.createdAt };
  }) };
}

function getVehicle_(p) {
  var db = database_();
  var template = template_(db, p.carId, p.version);
  var inspection = JSON.parse(template.inspectionJson);
  var photos = committedPhotos_(db, template.carId, template.version).map(photoMetadata_);
  var counts = countPhotos_(inspection.items, photos);
  return { carId: template.carId, version: Number(template.version), templateVersion: Number(template.version), filename: template.filename,
    editGeneration: String(Number(vehicleState_(template.carId).lastDeletedAt) || ''),
    templateSha256: template.sha256, updatedAt: template.createdAt, inspection: inspection, items: inspection.items,
    photos: photos, counts: counts, audit: counts };
}

function getTemplate_(p) {
  var t = template_(database_(), p.carId, p.version);
  var blob = DriveApp.getFileById(t.fileId).getBlob();
  var bytes = blob.getBytes();
  require_(bytes.length <= VP.MAX_DOCX_BYTES && sha256_(bytes) === t.sha256, 'FILE_INTEGRITY', 'Word 檔案內容與資料庫不符，請管理員檢查。');
  return { carId: t.carId, version: Number(t.version), filename: t.filename, mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    sha256: t.sha256, docxBase64: Utilities.base64Encode(bytes) };
}

function beginBatch_(p, user) {
  var batchId = id_(p.batchId, 'batchId');
  var carId = carId_(p.carId);
  var version = integer_(p.version, 'version', 1, 1000000);
  var stage = stage_(p.stage);
  var itemId = stage === '車頭' ? '__vehicle__' : id_(p.itemId, 'itemId');
  var count = integer_(p.count, 'count', 1, VP.MAX_BATCH);
  return withLock_(function () {
    var db = database_();
    requireLatest_(db, carId, version);
    if (p.editGeneration !== undefined) require_(String(p.editGeneration) === String(Number(vehicleState_(carId).lastDeletedAt) || ''),
      'VERSION_CONFLICT', '車輛資料已變更，請重新整理後確認項目。');
    var t = template_(db, carId, version);
    if (stage !== '車頭') require_(JSON.parse(t.inspectionJson).items.some(function (i) { return i.id === itemId; }), 'ITEM_NOT_FOUND', 'Word 中沒有此項目。');
    var existing = rows_(db, 'Batches').find(function (r) { return r.batchId === batchId; });
    if (existing) {
      require_(existing.memberHash === user.memberHash && existing.carId === carId && Number(existing.version) === version && existing.itemId === itemId && existing.stage === stage && Number(existing.expectedCount) === count,
        'ID_CONFLICT', '此批次 ID 已用於不同內容。請建立新批次。');
      validateBatchLifecycle_(existing);
      return batchMetadata_(existing, db);
    }
    var batch = { batchId: batchId, carId: carId, version: version, itemId: itemId, stage: stage, expectedCount: count,
      state: 'PENDING', memberHash: user.memberHash, userName: user.userName,
      createdAt: new Date(Math.max(Date.now(), (Number(vehicleState_(carId).lastDeletedAt) || 0) + 1)).toISOString(), committedAt: '' };
    append_(db, 'Batches', batch);
    return batchMetadata_(batch, db);
  });
}

function uploadPhoto_(p, user) {
  var batchId = id_(p.batchId, 'batchId');
  var photoId = id_(p.photoId, 'photoId');
  var filename = filename_(p.filename);
  var mime = text_(p.mime, 'mime', 40).toLowerCase();
  require_(mime === 'image/jpeg' || mime === 'image/png', 'INVALID_MIME', '照片僅接受 JPEG 或 PNG，請先在手機轉換。');
  var bytes = decode_(p.base64, VP.MAX_PHOTO_BYTES);
  var jpeg = bytes.length >= 4 && unsigned_(bytes[0]) === 255 && unsigned_(bytes[1]) === 216 && unsigned_(bytes[2]) === 255;
  var pngMagic = [137, 80, 78, 71, 13, 10, 26, 10];
  var png = bytes.length >= 24 && pngMagic.every(function (v, i) { return unsigned_(bytes[i]) === v; });
  require_((mime === 'image/jpeg' && jpeg) || (mime === 'image/png' && png), 'INVALID_IMAGE', '照片類型與檔案內容不符。');
  var hash = sha256_(bytes);
  require_(/^[a-f0-9]{64}$/i.test(String(p.sha256 || '')) && hash === p.sha256.toLowerCase(), 'HASH_MISMATCH', '照片傳輸檢查失敗，請重新選取。');
  var width = integer_(p.width, 'width', 1, 30000);
  var height = integer_(p.height, 'height', 1, 30000);
  var token = Utilities.getUuid();
  var reserved = withLock_(function () {
    var db = database_();
    var batch = ownedBatch_(db, batchId, user);
    requireLatest_(db, batch.carId, batch.version);
    var photos = rows_(db, 'Photos');
    var existing = photos.find(function (r) { return r.photoId === photoId; });
    if (existing) {
      require_(existing.batchId === batchId && existing.sha256 === hash && existing.mime === mime && Number(existing.bytes) === bytes.length,
        'ID_CONFLICT', '此照片 ID 已用於不同照片。');
      if (existing.state === 'READY') return { existing: existing };
      require_(batch.state === 'PENDING', 'BATCH_CLOSED', '此批次已完成。');
      require_(Number(existing.leaseUntil) <= Date.now(), 'UPLOAD_BUSY', '這張照片仍在處理，請稍後以相同 ID 重試。');
    } else {
      require_(batch.state === 'PENDING', 'BATCH_CLOSED', '此批次已完成。');
      require_(photos.filter(function (r) { return r.batchId === batchId; }).length < Number(batch.expectedCount), 'BATCH_FULL', '此批次照片已達原選取數量。');
    }
    var outstanding = photos.filter(function (r) { return r.state === 'UPLOADING' && Number(r.leaseUntil) > Date.now() && r.photoId !== photoId; })
      .reduce(function (sum, r) { return sum + Number(r.bytes); }, 0);
    storagePreflight_(bytes.length, outstanding);
    var row = { photoId: photoId, batchId: batchId, carId: batch.carId, version: batch.version, itemId: batch.itemId, stage: batch.stage,
      filename: filename, mime: mime, sha256: hash, bytes: bytes.length, width: width, height: height, fileId: '', state: 'UPLOADING',
      uploadToken: token, leaseUntil: Date.now() + VP.RESERVATION_MS, createdAt: now_(), userName: user.userName };
    if (existing) { row._row = existing._row; save_(db, 'Photos', row); } else append_(db, 'Photos', row);
    return { row: row };
  });
  if (reserved.existing) return { photo: photoMetadata_(reserved.existing), alreadyExists: true };
  // Slow Drive writes happen WITHOUT a metadata lock. A short reservation lease
  // plus unique upload token prevents concurrent retries from linking two files.
  var ownFileId = '';
  try {
    ownFileId = privateFolder_().createFile(Utilities.newBlob(bytes, mime, filename)).getId();
    return withLock_(function () {
      var db = database_();
      var batch = ownedBatch_(db, batchId, user);
      requireLatest_(db, batch.carId, batch.version);
      var row = rows_(db, 'Photos').find(function (r) { return r.photoId === photoId; });
      require_(row && row.uploadToken === token && row.state === 'UPLOADING' && batch.state === 'PENDING', 'UPLOAD_SUPERSEDED', '本次上傳已由重試接替，請重新整理批次狀態。');
      row.fileId = ownFileId;
      row.state = 'READY';
      row.leaseUntil = 0;
      save_(db, 'Photos', row);
      return { photo: photoMetadata_(row), alreadyExists: false };
    });
  } catch (err) {
    // Permit immediate retry after a known failure, without replacing another
    // execution's reservation or a READY row whose save had already succeeded.
    try {
      withLock_(function () {
        var db = database_();
        var row = rows_(db, 'Photos').find(function (r) { return r.photoId === photoId; });
        if (row && row.uploadToken === token && row.state === 'UPLOADING') { row.leaseUntil = 0; save_(db, 'Photos', row); }
      });
    } catch (ignored) { /* Owner can inspect expired reservations. */ }
    throw err;
  } finally {
    if (ownFileId) trashIfUnreferenced_(ownFileId);
  }
}

function commitBatch_(p, user) {
  return withLock_(function () {
    var db = database_();
    var batch = ownedBatch_(db, id_(p.batchId, 'batchId'), user);
    if (batch.state === 'COMMITTED') return batchMetadata_(batch, db);
    requireLatest_(db, batch.carId, batch.version);
    var photos = rows_(db, 'Photos').filter(function (r) { return r.batchId === batch.batchId; });
    require_(photos.length === Number(batch.expectedCount) && photos.every(function (r) { return r.state === 'READY' && r.fileId && r.sha256 && Number(r.bytes) > 0; }),
      'BATCH_INCOMPLETE', '照片尚未全部上傳完成，請保留目前批次並重試。');
    // Only the short metadata transaction holds this lock. Each READY row was
    // linked after its Drive write completed and the upload token was verified.
    batch.state = 'COMMITTED';
    batch.committedAt = now_();
    save_(db, 'Batches', batch);
    return batchMetadata_(batch, db);
  });
}

function listPhotos_(p) {
  var db = database_();
  var t = template_(db, p.carId, p.version);
  return { carId: t.carId, version: Number(t.version), photos: committedPhotos_(db, t.carId, t.version).map(photoMetadata_) };
}

function getPhoto_(p) {
  var db = database_();
  var photo = rows_(db, 'Photos').find(function (r) { return r.photoId === id_(p.photoId, 'photoId'); });
  require_(photo && photo.state === 'READY', 'PHOTO_NOT_FOUND', '找不到已完成的照片。');
  if (p.carId) require_(carId_(p.carId) === photo.carId, 'PHOTO_NOT_FOUND', '照片不屬於此車輛。');
  if (p.version !== undefined) require_(integer_(p.version, 'version', 1, 1000000) === Number(photo.version), 'PHOTO_NOT_FOUND', '照片不屬於此 Word 版本。');
  template_(db, photo.carId, photo.version);
  var batch = rows_(db, 'Batches').find(function (r) { return r.batchId === photo.batchId; });
  require_(batch && batch.state === 'COMMITTED' && batch.carId === photo.carId && Number(batch.version) === Number(photo.version), 'PHOTO_NOT_FOUND', '照片尚未整批完成。');
  var bytes = DriveApp.getFileById(photo.fileId).getBlob().getBytes();
  require_(bytes.length <= VP.MAX_PHOTO_BYTES && sha256_(bytes) === photo.sha256, 'FILE_INTEGRITY', '照片內容與資料庫不符，請管理員檢查。');
  return { photo: photoMetadata_(photo), base64: Utilities.base64Encode(bytes), mime: photo.mime, width: Number(photo.width), height: Number(photo.height), name: photo.filename, filename: photo.filename };
}

function audit_(p) {
  var v = getVehicle_(p);
  return { carId: v.carId, version: v.version, items: v.counts.items, missing: v.counts.missing, vehicleFrontCount: v.counts.vehicleFrontCount,
    totalPhotos: v.photos.length, complete: v.counts.complete };
}

function countPhotos_(items, photos) {
  var missing = [];
  var result = items.map(function (item) {
    var stages = {};
    VP.STAGES.forEach(function (stage) {
      stages[stage] = photos.filter(function (p) { return p.itemId === item.id && p.stage === stage; }).length;
      if (!stages[stage]) missing.push({ itemId: item.id, stage: stage });
    });
    return { itemId: item.id, counts: stages, missing: VP.STAGES.filter(function (s) { return !stages[s]; }) };
  });
  var front = photos.filter(function (p) { return p.stage === '車頭'; }).length;
  return { items: result, missing: missing, vehicleFrontCount: front, totalPhotos: photos.length, complete: missing.length === 0 && front > 0 };
}

function committedPhotos_(db, carId, version) {
  var batches = Object.create(null);
  rows_(db, 'Batches').filter(function (r) { return r.carId === carId && Number(r.version) === Number(version) && r.state === 'COMMITTED'; })
    .forEach(function (b) { batches[b.batchId] = true; });
  return rows_(db, 'Photos').filter(function (r) { return r.carId === carId && Number(r.version) === Number(version) && r.state === 'READY' && batches[r.batchId]; });
}

function photoMetadata_(r) {
  return { photoId: r.photoId, batchId: r.batchId, carId: r.carId, version: Number(r.version), itemId: r.itemId, stage: r.stage,
    filename: r.filename, mime: r.mime, sha256: r.sha256, bytes: Number(r.bytes), width: Number(r.width), height: Number(r.height),
    createdAt: r.createdAt, userName: r.userName };
}

function batchMetadata_(b, db) {
  var photos = rows_(db, 'Photos').filter(function (r) { return r.batchId === b.batchId && r.state === 'READY'; }).map(photoMetadata_);
  return { batchId: b.batchId, carId: b.carId, version: Number(b.version), itemId: b.itemId, stage: b.stage, count: Number(b.expectedCount),
    expectedCount: Number(b.expectedCount), uploadedCount: photos.length, state: b.state, committed: b.state === 'COMMITTED', photos: photos };
}

function ownedBatch_(db, batchId, user) {
  var batch = rows_(db, 'Batches').find(function (r) { return r.batchId === batchId; });
  require_(batch && batch.memberHash === user.memberHash, 'BATCH_NOT_FOUND', '找不到您建立的批次。請使用建立批次時的成員金鑰。');
  template_(db, batch.carId, batch.version);
  validateBatchLifecycle_(batch);
  return batch;
}

function template_(db, value, version) {
  var carId = carId_(value);
  var state = vehicleState_(carId);
  require_(!state.deleted, 'VEHICLE_DELETED', '這台車已移至回收桶，請重新整理車輛清單，或先從回收桶復原。');
  var candidates = rows_(db, 'Templates').filter(function (r) { return r.carId === carId && templateVisible_(r, state); });
  if (version !== undefined && version !== null && version !== '') {
    var requested = integer_(version, 'version', 1, 1000000);
    candidates = candidates.filter(function (r) { return Number(r.version) === requested; });
  }
  candidates.sort(function (a, b) { return Number(b.version) - Number(a.version); });
  require_(candidates.length > 0, 'VEHICLE_NOT_FOUND', '找不到此車輛或 Word 版本，請先匯入 Word。');
  return candidates[0];
}

function requireLatest_(db, carId, version) {
  var latest = template_(db, carId);
  require_(Number(latest.version) === Number(version), 'VERSION_CONFLICT', '已有新版 Word。請重新整理後，確認正確項目再上傳。');
}

// The trash index changes visibility only. Original Drive files stay private and
// remain available for an explicit restore; no shared-folder files are moved.
function vehicleStateKey_(carId) { return VP_WORKSPACE + 'CAR_STATE_' + sha256_(carId); }
function trashRecordKey_(trashId) { return VP_WORKSPACE + 'CAR_TRASH_' + sha256_(trashId); }
function storedJson_(raw) {
  if (!raw) return null;
  try { var value = JSON.parse(raw); require_(value && typeof value === 'object' && !Array.isArray(value), 'DB_STATE', '回收桶資料格式異常，請管理員檢查。'); return value; }
  catch (error) { if (error.apiCode) throw error; fail_('DB_STATE', '回收桶資料格式異常，請管理員檢查。'); }
}
function vehicleState_(carId, allProperties) {
  var key = vehicleStateKey_(carId);
  var raw = allProperties ? allProperties[key] : PropertiesService.getScriptProperties().getProperty(key);
  return storedJson_(raw) || { deleted: false, era: 'legacy', activeVersion: 0, lastDeletedAt: 0 };
}
function saveVehicleState_(carId, state) {
  PropertiesService.getScriptProperties().setProperty(vehicleStateKey_(carId), JSON.stringify(state));
}
function templateEra_(template) {
  return template.state === 'READY' ? 'legacy' : String(template.state).indexOf('READY:') === 0 ? String(template.state).slice(6) : '';
}
function templateVisible_(template, state) {
  return !state.deleted && templateEra_(template) === (state.era || 'legacy') && (!state.activeVersion || Number(template.version) <= Number(state.activeVersion));
}
function vehicleLifecycle_(state) {
  return JSON.stringify([!!state.deleted, state.era || 'legacy', Number(state.lastDeletedAt) || 0]);
}
function validateBatchLifecycle_(batch) {
  var state = vehicleState_(batch.carId);
  require_(!state.deleted, 'VEHICLE_DELETED', '這台車已移至回收桶。');
  require_(batch.state === 'COMMITTED' || !state.lastDeletedAt || Date.parse(batch.createdAt) > Number(state.lastDeletedAt),
    'BATCH_INVALIDATED', '這批照片建立後，車輛資料已刪除或復原，請重新選擇車號、項目與照片建立新批次。');
}
function trashRecord_(trashId) { return storedJson_(PropertiesService.getScriptProperties().getProperty(trashRecordKey_(trashId))); }
function saveTrashRecord_(record) { PropertiesService.getScriptProperties().setProperty(trashRecordKey_(record.trashId), JSON.stringify(record)); }
function finalizeVehicleRecords_(state) {
  var record;
  if (state.deleted && state.trashId) {
    record = trashRecord_(state.trashId);
    require_(record, 'DB_STATE', '找不到車輛回收紀錄，請管理員檢查。');
    if (record.status === 'PREPARED') { record.status = 'DELETED'; saveTrashRecord_(record); }
  }
  if (!state.deleted && state.lastRestoreId) {
    record = trashRecord_(state.lastRestoreId);
    require_(record, 'DB_STATE', '找不到車輛復原紀錄，請管理員檢查。');
    if (record.status !== 'RESTORED') { record.status = 'RESTORED'; saveTrashRecord_(record); }
  }
}
function deleteVehicle_(p, user) {
  require_(user && (user.role === 'member' || user.role === 'admin'), 'FORBIDDEN', '請先連線共用工作區。');
  var carId = carId_(p.carId), version = integer_(p.version, 'version', 1, 1000000), operationId = id_(p.operationId, 'operationId');
  require_(p.confirmCarId === carId, 'CONFIRMATION_REQUIRED', '請先確認要刪除的完整車號。');
  return withLock_(function () {
    var db = database_(), state = vehicleState_(carId), record = trashRecord_(operationId);
    if (record) {
      require_(record.carId === carId && Number(record.version) === version, 'OPERATION_CONFLICT', '此刪除操作 ID 已用於另一份資料。');
      if (record.status === 'RESTORED') return { carId: carId, version: version, trashId: operationId, state: 'RESTORED', alreadyApplied: true };
      if (record.status === 'DELETED' || state.deleted && state.trashId === operationId) {
        finalizeVehicleRecords_(state);
        return { carId: carId, version: version, trashId: operationId, state: 'TRASHED', deletedAt: record.deletedAt, alreadyApplied: true };
      }
      require_(record.status === 'PREPARED' && record.previousLifecycle === vehicleLifecycle_(state), 'VEHICLE_CHANGED', '這台車的狀態已改變，請重新整理後確認刪除。');
    }
    requireLatest_(db, carId, version);
    finalizeVehicleRecords_(state);
    var template = template_(db, carId, version);
    var newestBatchTime = rows_(db, 'Batches').filter(function (b) { return b.carId === carId; })
      .reduce(function (latest, b) { return Math.max(latest, Date.parse(b.createdAt) || 0); }, 0);
    var deletedAtMs = Math.max(Date.now(), (Number(state.lastDeletedAt) || 0) + 1, newestBatchTime, record ? Number(record.deletedAtMs) || 0 : 0);
    if (!record) {
      record = { trashId: operationId, carId: carId, version: version, filename: template.filename, era: state.era || 'legacy',
        deletedAt: new Date(deletedAtMs).toISOString(), deletedAtMs: deletedAtMs, deletedBy: user.userName,
        previousLifecycle: vehicleLifecycle_(state), status: 'PREPARED' };
    }
    // A prior PREPARED write may have succeeded while its visibility update
    // failed. Include batches created before THIS successful deletion attempt.
    record.deletedAtMs = deletedAtMs; record.deletedAt = new Date(deletedAtMs).toISOString(); saveTrashRecord_(record);
    saveVehicleState_(carId, { deleted: true, era: record.era, activeVersion: version, lastDeletedAt: record.deletedAtMs, trashId: operationId });
    record.status = 'DELETED'; saveTrashRecord_(record);
    return { carId: carId, version: version, trashId: operationId, state: 'TRASHED', deletedAt: record.deletedAt, alreadyApplied: false };
  });
}
function listDeletedVehicles_() {
  return withLock_(function () {
    database_();
    var properties = PropertiesService.getScriptProperties().getProperties();
    var records = Object.keys(properties).filter(function (key) { return new RegExp('^' + VP_WORKSPACE + 'CAR_TRASH_[a-f0-9]{64}$').test(key); })
      .map(function (key) { return storedJson_(properties[key]); }).filter(function (record) {
        var state = vehicleState_(record.carId, properties);
        if (!state.deleted && state.lastRestoreId === record.trashId) return false;
        return record.status === 'DELETED' || record.status === 'PREPARED' && state.deleted && state.trashId === record.trashId;
      }).map(function (record) {
        var state = vehicleState_(record.carId, properties);
        return { trashId: record.trashId, carId: record.carId, filename: record.filename, version: Number(record.version),
          deletedAt: record.deletedAt, canRestore: !!state.deleted };
      });
    records.sort(function (a, b) { return b.deletedAt.localeCompare(a.deletedAt) || a.trashId.localeCompare(b.trashId); });
    return { vehicles: records };
  });
}
function restoreVehicle_(p, user) {
  require_(user && (user.role === 'member' || user.role === 'admin'), 'FORBIDDEN', '請先連線共用工作區。');
  var trashId = id_(p.trashId, 'trashId');
  return withLock_(function () {
    var db = database_(), record = trashRecord_(trashId);
    require_(record, 'TRASH_NOT_FOUND', '找不到這筆回收資料。');
    var state = vehicleState_(record.carId);
    if (record.status === 'RESTORED' || !state.deleted && state.lastRestoreId === trashId) {
      finalizeVehicleRecords_(state);
      return { carId: record.carId, version: Number(record.version), alreadyRestored: true };
    }
    require_(record.status === 'DELETED' || record.status === 'PREPARED' && state.deleted && state.trashId === trashId, 'TRASH_NOT_FOUND', '找不到已完成刪除的資料。');
    require_(state.deleted, 'RESTORE_CONFLICT', '目前已有同車號資料，請先處理現有資料後再復原，避免覆寫。');
    require_(rows_(db, 'Templates').some(function (t) { return t.carId === record.carId && Number(t.version) === Number(record.version) && templateEra_(t) === record.era; }),
      'TRASH_NOT_FOUND', '找不到回收的 Word 版本，請管理員檢查。');
    finalizeVehicleRecords_(state);
    saveVehicleState_(record.carId, { deleted: false, era: record.era, activeVersion: Number(record.version), lastDeletedAt: Number(state.lastDeletedAt) || 0, lastRestoreId: trashId });
    record.status = 'RESTORED'; saveTrashRecord_(record);
    return { carId: record.carId, version: Number(record.version), alreadyRestored: false };
  });
}

function normalizeInspection_(value) {
  require_(value && typeof value === 'object' && !Array.isArray(value), 'BAD_INSPECTION', '缺少 Word 項目。');
  var clean;
  try { clean = JSON.parse(JSON.stringify(value)); } catch (ignored) { fail_('BAD_INSPECTION', 'Word 項目格式錯誤。'); }
  require_(Array.isArray(clean.items) && clean.items.length > 0 && clean.items.length <= VP.MAX_ITEMS, 'BAD_INSPECTION', 'Word 需包含 1 至 ' + VP.MAX_ITEMS + ' 個維修項目。');
  var seen = Object.create(null);
  clean.items = clean.items.map(function (item, index) {
    require_(item && typeof item === 'object' && !Array.isArray(item), 'BAD_INSPECTION', 'Word 項目格式錯誤。');
    var id = id_(item.id || item.itemId || ('item-' + (index + 1)), 'itemId');
    require_(id !== '__vehicle__' && !seen[id], 'BAD_INSPECTION', 'Word 項目 ID 重複或使用保留名稱。');
    seen[id] = true;
    item.id = id;
    item.itemId = id;
    require_(JSON.stringify(item).length < 15000, 'BAD_INSPECTION', '單一 Word 項目內容過大。');
    return item;
  });
  return clean;
}

function carIdFromFilename_(filename) {
  var stem = filename.replace(/\.docx$/i, '').normalize('NFKC').trim();
  var matches = stem.match(/(?:^|\D)(\d{5})(?=\D|$)/g) || [];
  var numbers = Array.from(new Set(matches.map(function (match) { return match.match(/\d{5}/)[0]; })));
  require_(numbers.length <= 1, 'AMBIGUOUS_CAR_ID', 'Word 檔名包含多個不同的五位車號，請改成單一車號檔名。');
  return carId_(numbers.length === 1 ? numbers[0] : stem);
}

function carId_(value) {
  var result = text_(value, 'carId', 80).normalize('NFKC').replace(/[\u2010-\u2015\u2212\uFE58\uFE63\uFF0D]/g, '-').toUpperCase();
  require_(!/[\\/\u0000-\u001F\u007F]/.test(result), 'BAD_CAR_ID', '車號含有不支援的字元，請檢查 Word 檔名。');
  return result;
}

function authenticate_(key) {
  require_(typeof key === 'string' && /^[A-Za-z0-9_-]{32,256}$/.test(key), 'UNAUTHORIZED', '成員金鑰無效，請向管理員索取。');
  var hash = sha256_(key);
  var memberJson = PropertiesService.getScriptProperties().getProperty('MEMBER_' + hash);
  require_(memberJson, 'UNAUTHORIZED', '成員金鑰無效或已撤銷。');
  var member;
  try { member = JSON.parse(memberJson); } catch (ignored) { fail_('UNAUTHORIZED', '成員設定無效，請聯絡管理員。'); }
  require_(member && (member.role === 'admin' || member.role === 'member'), 'UNAUTHORIZED', '成員設定無效，請聯絡管理員。');
  return { memberHash: hash, userName: member.name, role: member.role, workspace: member.workspace === 'repair' ? 'repair' : 'proof' };
}

function registerMember_(key, name, role, workspace) {
  require_(typeof key === 'string' && /^[A-Za-z0-9_-]{32,256}$/.test(key), 'BAD_INPUT', '請使用至少 32 字元的高熵金鑰。');
  var hash = sha256_(key);
  role = role || 'member';
  require_(role === 'admin' || role === 'member', 'BAD_INPUT', '成員角色只能是 admin 或 member。');
  require_(!workspace || workspace === 'proof' || workspace === 'repair', 'BAD_WORKSPACE', '部門不正確。');
  PropertiesService.getScriptProperties().setProperty('MEMBER_' + hash, JSON.stringify({ name: text_(name, 'userName', 80), role: role, workspace: workspace || 'proof' }));
  return hash;
}

/** Authenticated admin API: register a client-generated invitation token.
 * Persist only its SHA-256 hash, never return or log the original token.
 * A script lock makes retries/concurrent invitations check-and-create atomically.
 */
function provisionMember_(p, user) {
  require_(user.role === 'admin', 'FORBIDDEN', '只有管理員可以建立成員連結。');
  var name = text_(p.name, 'name', 80);
  require_(typeof p.memberKey === 'string' && /^[a-f0-9]{64}$/i.test(p.memberKey), 'BAD_INPUT', '成員金鑰必須是隨機產生的 64 位十六進位字串。');
  require_(p.role === undefined || p.role === 'member', 'BAD_INPUT', '成員連結只能建立一般成員。');
  var hash = sha256_(p.memberKey);
  var workspace = p.workspace || 'proof';
  require_(workspace === 'proof' || workspace === 'repair', 'BAD_WORKSPACE', '部門不正確。');
  return withLock_(function () {
    var props = PropertiesService.getScriptProperties();
    var existingJson = props.getProperty('MEMBER_' + hash);
    if (existingJson !== null) {
      var existing;
      try { existing = JSON.parse(existingJson); } catch (ignored) { fail_('KEY_CONFLICT', '此成員金鑰已有設定，請使用新的隨機金鑰。'); }
      require_(existing && existing.role === 'member' && existing.name === name && (existing.workspace || 'proof') === workspace, 'KEY_CONFLICT', '此成員金鑰已用於其他設定，請使用新的隨機金鑰。');
      return { userName: existing.name, role: 'member', workspace: workspace, memberHash: hash, alreadyExists: true };
    }
    registerMember_(p.memberKey, name, 'member', workspace);
    return { userName: name, role: 'member', workspace: workspace, memberHash: hash, alreadyExists: false };
  });
}

/** Admin-only setup for the separate, explicitly selected Word collaboration folder.
 * Never share the private application folder or spreadsheet. The first setup may
 * publish only an EMPTY folder named exactly 車輛部. A completed setup is read-only
 * on retries: it must not silently re-open a folder whose owner changed sharing.
 */
function shareCollaborationFolder_(p, user) {
  require_(user.role === 'admin', 'FORBIDDEN', '只有管理員可以設定共用資料夾。');
  var folderId = id_(p.folderId, 'folderId');
  return withLock_(function () {
    var props = PropertiesService.getScriptProperties();
    require_(folderId !== props.getProperty('ROOT_FOLDER_ID') && folderId !== props.getProperty('DB_SHEET_ID'),
      'PRIVATE_STORAGE_PROTECTED', '不得分享應用程式的私人資料夾或資料庫。');
    var registeredId = props.getProperty('COLLABORATION_FOLDER_ID');
    require_(!registeredId || registeredId === folderId, 'FOLDER_ALREADY_CONFIGURED', '已設定其他共用資料夾，請管理員先確認現有設定。');
    var attemptedId = props.getProperty('COLLABORATION_FOLDER_ATTEMPT_ID');
    require_(!attemptedId || attemptedId === folderId, 'FOLDER_ALREADY_CONFIGURED', '已有另一個資料夾的設定嘗試，請管理員先確認現有設定。');
    var folder = DriveApp.getFolderById(folderId);
    require_(!folder.isTrashed() && folder.getName() === '車輛部', 'INVALID_COLLABORATION_FOLDER', '請選擇未刪除且名稱恰為「車輛部」的專用資料夾。');
    if (!registeredId && !attemptedId) {
      require_(!folder.getFiles().hasNext() && !folder.getFolders().hasNext(), 'FOLDER_NOT_EMPTY', '首次設定只能使用沒有檔案或子資料夾的空白「車輛部」資料夾。');
      // Persist BEFORE the permission side effect. If later property writes fail,
      // a retry must not re-open access that the owner may have since restricted.
      props.setProperty('COLLABORATION_FOLDER_ATTEMPT_ID', folderId);
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    }
    require_(folder.getSharingAccess() === DriveApp.Access.ANYONE_WITH_LINK && folder.getSharingPermission() === DriveApp.Permission.EDIT,
      registeredId || attemptedId ? 'FOLDER_SHARING_CHANGED' : 'SHARING_VERIFY_FAILED',
      registeredId || attemptedId ? '共用資料夾的權限已變更或前次設定未完成，請管理員確認；不會自動重新開放。' : '無法確認資料夾已開放連結編輯，請管理員檢查 Google 權限。');
    var url = folder.getUrl();
    require_(typeof url === 'string' && url.length > 0, 'SHARING_VERIFY_FAILED', '無法讀取共用資料夾網址。');
    props.setProperty('COLLABORATION_FOLDER_ID', folderId);
    props.setProperty('COLLABORATION_FOLDER_URL', url);
    return { folderId: folderId, name: folder.getName(), url: url, access: 'anyone_with_link', role: 'writer' };
  });
}

function randomKey_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }

// 少甫工作區使用獨立私人資料夾、試算表與回收桶；沿用團隊登入。
function ensureRepairWorkspace_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('REPAIR_READY') === '1') return;
  withLock_(function () {
    var folderId = props.getProperty('REPAIR_ROOT_FOLDER_ID');
    var folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.createFolder('少甫維修照片_私人資料');
    if (!folderId) props.setProperty('REPAIR_ROOT_FOLDER_ID', folder.getId());
    assertPrivate_(folder);
    var dbId = props.getProperty('REPAIR_DB_SHEET_ID');
    var db = dbId ? SpreadsheetApp.openById(dbId) : SpreadsheetApp.create('少甫維修照片_資料庫');
    if (!dbId) props.setProperty('REPAIR_DB_SHEET_ID', db.getId());
    DriveApp.getFileById(db.getId()).moveTo(folder);
    assertPrivate_(DriveApp.getFileById(db.getId()));
    ensureTables_(db);
    props.setProperty('REPAIR_READY', '1');
  });
}
function requireRepair_() { require_(VP_WORKSPACE === 'REPAIR_', 'BAD_WORKSPACE', '此功能只供少甫維修工作區使用。'); }
function sameRepairImport_(template, inspection) {
  if (!VP_WORKSPACE) return true;
  var previous = JSON.parse(template.inspectionJson);
  return previous.repairCatalogHash === inspection.repairCatalogHash && JSON.stringify(previous.metadata) === JSON.stringify(inspection.metadata);
}
function saveRepairCatalog_(p) {
  requireRepair_();
  require_(Array.isArray(p.records) && p.records.length > 0 && p.records.length <= 459, 'BAD_CATALOG', '請提供1至459筆訂購單項次。');
  var seen = {};
  var records = p.records.map(function (r) {
    var id = integer_(r.id, '項次', 1, 459);
    require_(!seen[id], 'BAD_CATALOG', '訂購單項次重複。'); seen[id] = true;
    var quantity = r.quantity === '' || r.quantity === null ? '' : String(r.quantity);
    require_(quantity === '' || /^\d+(?:\.\d+)?$/.test(quantity), 'BAD_CATALOG', '數量必須是非負數字或空白。');
    return {id:id, name:String(r.name || '').slice(0,2000), detail:String(r.detail || '').slice(0,4000), quantity:quantity,
      unit:String(r.unit || '').slice(0,30), contract:String(r.contract || '').slice(0,1000), category:r.category === '零件' ? '零件' : '工時'};
  }).sort(function (a,b) { return a.id-b.id; });
  var json = JSON.stringify(records), hash = sha256_(json);
  require_(json.length < 1500000, 'BAD_CATALOG', '訂購單資料太大。');
  return withLock_(function () {
    var props = PropertiesService.getScriptProperties(), key = 'REPAIR_CATALOG_' + hash;
    if (!props.getProperty(key)) {
      storagePreflight_(json.length * 3, 0);
      var file = privateFolder_().createFile(Utilities.newBlob(json, 'application/json', '訂購單_' + hash.slice(0,12) + '.json'));
      props.setProperty(key, file.getId());
    }
    if (p.makeLatest !== false) props.setProperty('REPAIR_LATEST_CATALOG', hash);
    return {hash:hash, count:records.length};
  });
}
function getRepairCatalog_(p) {
  requireRepair_();
  var props = PropertiesService.getScriptProperties(), hash = p.hash || props.getProperty('REPAIR_LATEST_CATALOG');
  if (!hash) return {hash:'', records:[]};
  require_(/^[a-f0-9]{64}$/.test(hash), 'BAD_CATALOG', '訂購單版本不正確。');
  var fileId = props.getProperty('REPAIR_CATALOG_' + hash);
  require_(fileId, 'CATALOG_NOT_FOUND', '找不到此車使用的訂購單版本。');
  var file = DriveApp.getFileById(fileId); assertPrivate_(file);
  var json = file.getBlob().getDataAsString('UTF-8');
  require_(sha256_(json) === hash, 'FILE_INTEGRITY', '訂購單資料已變更，請重新匯入。');
  return {hash:hash, records:JSON.parse(json)};
}
function ensureRepairItem_(p) {
  requireRepair_();
  var members = p.members || [], name = String(p.name || '').trim();
  require_(Array.isArray(members) && members.length <= 18 && name.length <= 100, 'BAD_ITEM', '維修項目格式錯誤。');
  require_(name || members.length, 'BAD_ITEM', '請選擇項次或填入名稱。');
  require_(!name || !members.length, 'BAD_ITEM', '名稱項目與數字項次請分開。');
  members = members.map(function (ids) {
    require_(Array.isArray(ids) && ids.length > 0 && ids.length <= 18, 'BAD_ITEM', '項次組格式錯誤。');
    return Array.from(new Set(ids.map(function (id) { return integer_(id, '項次', 1, 459); }))).sort(function(a,b){return a-b;});
  }).sort(function(a,b){return a.join(',').localeCompare(b.join(','));});
  var descriptor = {members:members, name:name}, itemId = 'r-' + sha256_(JSON.stringify(descriptor));
  return withLock_(function () {
    var db = database_(), carId = carId_(p.carId), version = integer_(p.version,'version',1,1000000);
    requireLatest_(db, carId, version);
    var t = template_(db, carId, version);
    require_(p.editGeneration === undefined || String(p.editGeneration) === String(Number(vehicleState_(t.carId).lastDeletedAt)||''), 'VERSION_CONFLICT', '車輛已變更，請重新選擇。');
    var inspection = JSON.parse(t.inspectionJson);
    require_(inspection.repairCatalogHash, 'BAD_ITEM', '此文件不是少甫維修範本。');
    var existing = inspection.items.find(function(i){return i.id === itemId;});
    if (existing) return existing;
    var item = {id:itemId, title:name || members.map(function(ids){return ids.join('＋');}).join('、'), members:members, name:name};
    inspection.items = inspection.items.filter(function(i){return i.id !== 'repair-empty';});
    inspection.items.push(item);
    require_(inspection.items.length <= VP.MAX_ITEMS && JSON.stringify(inspection).length <= VP.MAX_JSON_CELL, 'TOO_MANY_ITEMS', '此車項目太多，請拆分文件。');
    t.inspectionJson = JSON.stringify(inspection); save_(db,'Templates',t);
    return item;
  });
}

function database_() {
  var id = PropertiesService.getScriptProperties().getProperty(VP_WORKSPACE + 'DB_SHEET_ID');
  require_(id, 'NOT_CONFIGURED', '管理員尚未設定資料庫。');
  assertPrivate_(DriveApp.getFileById(id));
  var db = SpreadsheetApp.openById(id);
  Object.keys(VP.TABLES).forEach(function (name) { require_(db.getSheetByName(name), 'DB_SCHEMA', '資料庫缺少工作表，請管理員執行 setupWorkspace。'); });
  return db;
}

function privateFolder_() {
  var id = PropertiesService.getScriptProperties().getProperty(VP_WORKSPACE + 'ROOT_FOLDER_ID');
  require_(id, 'NOT_CONFIGURED', '管理員尚未設定私人資料夾。');
  var folder = DriveApp.getFolderById(id);
  assertPrivate_(folder);
  return folder;
}

function assertPrivate_(fileOrFolder) {
  require_(fileOrFolder.getSharingAccess() === DriveApp.Access.PRIVATE && fileOrFolder.getEditors().length === 0 && fileOrFolder.getViewers().length === 0,
    'FOLDER_NOT_PRIVATE', '資料儲存位置必須是管理員自己的私人檔案或資料夾，請先移除分享權限。');
}

function ensureTables_(db) {
  Object.keys(VP.TABLES).forEach(function (name) {
    var sheet = db.getSheetByName(name) || db.insertSheet(name);
    var columns = VP.TABLES[name];
    if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, columns.length).setValues([columns]);
    var existing = sheet.getRange(1, 1, 1, columns.length).getValues()[0];
    require_(existing.join('|') === columns.join('|'), 'DB_SCHEMA', '資料庫 ' + name + ' 欄位不同；請勿直接改動欄名。');
    sheet.setFrozenRows(1);
  });
}

function rows_(db, name) {
  var sheet = db.getSheetByName(name);
  var columns = VP.TABLES[name];
  require_(sheet, 'DB_SCHEMA', '找不到資料表。');
  var values = sheet.getDataRange().getValues();
  require_(values.length > 0 && values[0].slice(0, columns.length).join('|') === columns.join('|'), 'DB_SCHEMA', '資料庫欄位已變更，請管理員檢查。');
  return values.slice(1).map(function (row, index) {
    var record = { _row: index + 2 };
    columns.forEach(function (key, col) { record[key] = row[col] === undefined ? '' : row[col]; });
    return record;
  }).filter(function (record) { return record[columns[0]] !== ''; });
}

function append_(db, name, record) {
  var sheet = db.getSheetByName(name);
  record._row = sheet.getLastRow() + 1;
  sheet.getRange(record._row, 1, 1, VP.TABLES[name].length).setNumberFormat('@').setValues([rowValues_(name, record)]);
}

function appendMany_(db, name, records) {
  if (!records.length) return;
  var sheet = db.getSheetByName(name);
  sheet.getRange(sheet.getLastRow() + 1, 1, records.length, VP.TABLES[name].length)
    .setNumberFormat('@').setValues(records.map(function (r) { return rowValues_(name, r); }));
}

function save_(db, name, record) {
  require_(record._row >= 2, 'DB_SCHEMA', '資料列位置錯誤。');
  db.getSheetByName(name).getRange(record._row, 1, 1, VP.TABLES[name].length).setNumberFormat('@').setValues([rowValues_(name, record)]);
}

function rowValues_(name, record) {
  return VP.TABLES[name].map(function (key) {
    var value = record[key] === undefined || record[key] === null ? '' : record[key];
    // Prevent a filename/user/description beginning '=' becoming a Sheets formula.
    return typeof value === 'string' && /^[=+@-]/.test(value) ? "'" + value : value;
  });
}

function storagePreflight_(bytes, reservedBytes) {
  var limit = Number(DriveApp.getStorageLimit());
  var used = Number(DriveApp.getStorageUsed());
  // A negative/zero limit can represent unavailable/unlimited information; do not
  // invent free capacity or silently skip checks for this consumer-account setup.
  require_(limit > 0 && used >= 0, 'STORAGE_UNKNOWN', '無法確認 Google Drive 可用空間，請管理員檢查。');
  require_(used + bytes + reservedBytes + 1024 * 1024 <= limit, 'STORAGE_FULL', 'Google 帳戶空間不足，請管理員清理空間後再試。');
}

function trashIfUnreferenced_(fileId) {
  try {
    var referenced = withLock_(function () {
      var db = database_();
      return rows_(db, 'Templates').some(function (r) { return r.fileId === fileId; }) || rows_(db, 'Photos').some(function (r) { return r.fileId === fileId; });
    });
    if (!referenced) DriveApp.getFileById(fileId).setTrashed(true);
  } catch (ignored) { console.warn('Private orphan file retained for owner recovery.'); }
}

function withLock_(callback) {
  var lock = LockService.getScriptLock();
  require_(lock.tryLock(20000), 'BUSY', '其他成員正在更新資料，請稍後重試。');
  try { return callback(); } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}

function decode_(value, maxBytes) {
  // Avoid nested/repeated capture groups: V8 can exhaust its regexp stack on
  // a valid multi-megabyte Base64 string even when its byte size is allowed.
  require_(typeof value === 'string' && value.length > 0 && value.length % 4 === 0 && value.length <= Math.ceil(maxBytes / 3) * 4 && !/[^A-Za-z0-9+/=]/.test(value),
    'FILE_TOO_LARGE', '檔案過大或 Base64 格式錯誤。');
  var firstPadding = value.indexOf('=');
  require_(firstPadding < 0 || firstPadding === value.length - 1 || (firstPadding === value.length - 2 && value.slice(-2) === '=='), 'BAD_BASE64', 'Base64 結尾格式錯誤。');
  var bytes;
  try { bytes = Utilities.base64Decode(value); } catch (ignored) { fail_('BAD_BASE64', '無法解析檔案內容。'); }
  require_(bytes.length > 0 && bytes.length <= maxBytes, 'FILE_TOO_LARGE', '檔案超過大小上限。');
  return bytes;
}

function sha256_(value) {
  var digest = typeof value === 'string' ? Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8) : Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value);
  return digest.map(function (b) { return ('0' + unsigned_(b).toString(16)).slice(-2); }).join('');
}

function text_(value, label, max) {
  require_(typeof value === 'string' && value.trim().length > 0 && value.length <= max && !/[\u0000-\u001F\u007F]/.test(value), 'BAD_INPUT', label + ' 格式錯誤。');
  return value.trim();
}

function id_(value, label) {
  var result = text_(value, label, 100);
  require_(/^[A-Za-z0-9_-]+$/.test(result), 'BAD_INPUT', label + ' 僅能使用英數字、底線與連字號。');
  return result;
}

function filename_(value, suffix) {
  var name = text_(value, 'filename', 180);
  require_(!/[\\/]/.test(name) && name !== '.' && name !== '..', 'BAD_INPUT', '請只提供檔案名稱。');
  if (suffix) require_(name.toLowerCase().slice(-suffix.length) === suffix, 'INVALID_DOCX', '請使用 .docx Word 檔案。');
  return name;
}

function integer_(value, label, min, max) {
  require_((typeof value === 'number' || (typeof value === 'string' && /^\d+$/.test(value))) && Number.isInteger(Number(value)) && Number(value) >= min && Number(value) <= max,
    'BAD_INPUT', label + ' 數值超出範圍。');
  return Number(value);
}

function stage_(value) {
  var stage = text_(value, 'stage', 10);
  var aliases = { '施工前': '前', '施工中': '中', '施工後': '後', '維修前': '前', '維修中': '中', '維修後': '後' };
  stage = aliases[stage] || stage;
  require_(VP.STAGES.indexOf(stage) >= 0 || stage === '車頭', 'BAD_INPUT', '照片階段必須是前、中、後或車頭。');
  return stage;
}

function unsigned_(byte) { return byte < 0 ? byte + 256 : byte; }
function now_() { return new Date().toISOString(); }
function require_(condition, code, message) { if (!condition) fail_(code, message); }
function fail_(code, message) { var error = new Error(message); error.apiCode = code; throw error; }
function json_(object) { return ContentService.createTextOutput(JSON.stringify(object)).setMimeType(ContentService.MimeType.JSON); }
