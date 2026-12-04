/* Local in-memory Apps Script mocks only. No network, Google account or disk data. */
'use strict';
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const source = fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8');

function mock() {
  const properties = new Map();
  const files = new Map();
  const spreadsheets = new Map();
  const logs = [];
  let serial = 0;
  let locked = false;
  let onCreate = null;
  let limit = 15 * 1024 ** 3;
  const id = () => `mock-${++serial}`;
  function makeFile(name, bytes = [], folder = false) {
    const fileId = id();
    const file = {
      id: fileId, name, bytes: [...bytes], trashed: false, sharing: 'PRIVATE', permission: 'NONE', shareCalls: 0, editors: [], viewers: [], folder,
      getId() { return this.id; }, getSize() { return this.bytes.length; },
      getName() { return this.name; }, getUrl() { return `https://drive.google.com/drive/folders/${this.id}`; },
      getSharingAccess() { return this.sharing; }, getEditors() { return this.editors; }, getViewers() { return this.viewers; },
      getSharingPermission() { return this.permission; },
      setSharing(access, permission) { this.shareCalls++; this.sharing = access; this.permission = permission; return this; },
      getFiles() { return { hasNext: () => [...files.values()].some(child => child.parent === this.id && !child.folder && !child.trashed) }; },
      getFolders() { return { hasNext: () => [...files.values()].some(child => child.parent === this.id && child.folder && !child.trashed) }; },
      moveTo(parent) { this.parent = parent.getId(); return this; }, setTrashed(value) { this.trashed = value; return this; },
      isTrashed() { return this.trashed; },
      getBlob() { assert.equal(this.trashed, false); return { getBytes: () => [...this.bytes], getDataAsString: () => Buffer.from(this.bytes).toString('utf8') }; },
      createFile(blob) {
        const created = makeFile(blob.name, blob.bytes); created.parent = fileId;
        if (onCreate) { const hook = onCreate; onCreate = null; hook(created); }
        return created;
      }
    };
    files.set(fileId, file); return file;
  }
  class Sheet {
    constructor(name) { this.name = name; this.values = []; }
    getLastRow() { return this.values.length; }
    getRange(row, col, height, width) {
      let textFormat = false;
      const range = {
        setNumberFormat: format => { textFormat = format === '@'; return range; },
        setValues: values => {
          assert.equal(values.length, height);
          values.forEach((data, r) => {
            assert.equal(data.length, width);
            this.values[row + r - 1] ||= [];
            data.forEach((value, c) => {
              assert.equal(typeof value === 'string' && value.startsWith('='), false, 'A formula must never reach Sheets');
              let stored = typeof value === 'string' && /^'[=+@-]/.test(value) ? value.slice(1) : value;
              if (!textFormat && typeof stored === 'string' && /^\d+$/.test(stored)) stored = Number(stored);
              this.values[row + r - 1][col + c - 1] = stored;
            });
          });
        },
        getValues: () => Array.from({ length: height }, (_, r) => Array.from({ length: width }, (_, c) => this.values[row + r - 1]?.[col + c - 1] ?? ''))
      };
      return range;
    }
    getDataRange() { return this.getRange(1, 1, this.values.length || 1, Math.max(1, ...this.values.map(v => v.length))); }
    setFrozenRows() {}
  }
  const propService = {
    getProperty: key => properties.get(key) ?? null,
    setProperty: (key, value) => { properties.set(key, String(value)); return propService; },
    deleteProperty: key => properties.delete(key), getProperties: () => Object.fromEntries(properties)
  };
  const context = vm.createContext({
    console: { log: value => logs.push(value), error: value => logs.push(value), warn: value => logs.push(value) },
    PropertiesService: { getScriptProperties: () => propService },
    DriveApp: {
      Access: { PRIVATE: 'PRIVATE', ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' }, Permission: { EDIT: 'EDIT' },
      createFolder: name => makeFile(name, [], true), getFolderById: fileId => { assert(files.get(fileId)?.folder); return files.get(fileId); },
      getFileById: fileId => { assert(files.has(fileId), `missing mock file ${fileId}`); return files.get(fileId); },
      getStorageLimit: () => limit,
      getStorageUsed: () => [...files.values()].reduce((sum, file) => sum + file.bytes.length, 0)
    },
    SpreadsheetApp: {
      create: name => {
        const file = makeFile(name); const sheets = new Map();
        const db = { getId: () => file.id, getSheetByName: key => sheets.get(key), insertSheet: key => { const sheet = new Sheet(key); sheets.set(key, sheet); return sheet; }, sheets };
        spreadsheets.set(file.id, db); return db;
      },
      openById: fileId => { assert(spreadsheets.has(fileId)); return spreadsheets.get(fileId); }, flush() {}
    },
    LockService: { getScriptLock: () => ({
      tryLock: () => { if (locked) return false; locked = true; return true; },
      releaseLock: () => { assert(locked); locked = false; }
    }) },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (_, value) => [...crypto.createHash('sha256').update(typeof value === 'string' ? value : Buffer.from(value)).digest()].map(byte => byte > 127 ? byte - 256 : byte),
      base64Decode: value => [...Buffer.from(value, 'base64')], base64Encode: bytes => Buffer.from(bytes).toString('base64'),
      newBlob: (bytes, mime, name) => ({ bytes: [...(typeof bytes === 'string' ? Buffer.from(bytes,'utf8') : bytes)], mime, name })
    },
    ContentService: { MimeType: { JSON: 'application/json' }, createTextOutput: text => ({ text, setMimeType() { return this; } }) }
  });
  vm.runInContext(source, context, { filename: 'Code.gs' });
  const admin = 'SYNTHETIC_ADMIN_TEST_KEY_0123456789_ABCD';
  const member = 'SYNTHETIC_MEMBER_TEST_KEY_0123456789_ABCD';
  context.setupWorkspace();
  context.registerMember_(admin, '=Admin', 'admin');
  context.registerMember_(member, '阿明', 'member');
  const api = (action, payload = {}, key = admin, workspace = '') => JSON.parse(context.doPost({ postData: { contents: JSON.stringify({ action, payload, workspace, requestId: 'test-request', accessKey: key }) } }).text);
  const okay = (action, payload, key) => { const r = api(action, payload, key); assert.equal(r.ok, true, JSON.stringify(r)); return r.data; };
  const inspect = carId => ({ carId, items: [{ id: 't0-r4', title: '=維修項目', tableIndex: 0, rowIndex: 4, stageCells: { 前: 1, 中: 2, 後: 3 } }], headSlots: [], metadata: { blankItemRows: [] }, warnings: [] });
  const template = (suffix = 0, carId = '12345') => ({ carId, filename: `${carId}_維修.docx`, docxBase64: Buffer.from([80, 75, 3, 4, suffix]).toString('base64'), inspection: inspect(carId) });
  const begin = (batchId, count = 1, stage = '前', version = 1) => okay('beginBatch', { carId: '12345', version, itemId: 't0-r4', batchId, stage, count }, member);
  const photo = (batchId, photoId = 'photo-1', suffix = 0) => {
    const bytes = Buffer.from([255, 216, 255, 224, suffix]);
    return { batchId, photoId, filename: '=IMG.jpg', mime: 'image/jpeg', base64: bytes.toString('base64'), width: 1200, height: 900, sha256: crypto.createHash('sha256').update(bytes).digest('hex') };
  };
  return { context, properties, files, spreadsheets, logs, admin, member, api, okay, inspect, template, begin, photo,
    setHook: hook => { onCreate = hook; }, setLimit: value => { limit = value; },
    db: () => spreadsheets.get(properties.get('DB_SHEET_ID')),
    imported: () => okay('importTemplate', template(), member) };
}

module.exports = { createMock: mock, mock, source };
function deletion(operationId = 'delete-1', version = 1, carId = '12345') { return { carId, version, confirmCarId: carId, operationId }; }

if (require.main === module) {
test('owner setup is idempotent; server stores hashes and roles, never plaintext keys', () => {
  const m = mock(); const count = m.files.size;
  const second = m.context.setupWorkspace();
  assert.equal(m.files.size, count); assert.equal(second.adminKey, undefined);
  assert.equal(m.okay('ping', {}, m.member).role, 'member');
  assert.equal(m.okay('ping').role, 'admin');
  assert.equal([...m.properties.values()].some(value => value.includes(m.admin) || value.includes(m.member)), false);
  assert.equal(m.api('listVehicles', {}, 'incorrect').error.code, 'UNAUTHORIZED');
  const importedByMember = m.okay('importTemplate', m.template(), m.member);
  assert.equal(importedByMember.carId, '12345');
  assert.equal(importedByMember.version, 1);
  const filesBeforeUnauthenticatedImport = m.files.size;
  assert.equal(m.api('importTemplate', m.template(1), 'incorrect').error.code, 'UNAUTHORIZED');
  assert.equal(m.api('importTemplate', m.template(1), '').error.code, 'UNAUTHORIZED');
  assert.equal(m.files.size, filesBeforeUnauthenticatedImport);
  assert.equal(m.logs.some(value => value.includes(m.admin) || value.includes(m.member)), false);
  assert.equal(JSON.parse(m.context.doGet().text).error.code, 'POST_REQUIRED');
});

test('a whole batch stays invisible until complete; retries never duplicate photos', () => {
  const m = mock(); m.imported(); m.begin('batch-1', 2);
  const p1 = m.photo('batch-1'); const p2 = m.photo('batch-1', 'photo-2', 2);
  m.okay('uploadPhoto', p1, m.member);
  assert.equal(m.okay('uploadPhoto', p1, m.member).alreadyExists, true);
  assert.equal(m.okay('getVehicle', { carId: '12345' }).photos.length, 0);
  assert.equal(m.api('getPhoto', { photoId: 'photo-1' }).error.code, 'PHOTO_NOT_FOUND');
  assert.equal(m.api('commitBatch', { batchId: 'batch-1' }, m.member).error.code, 'BATCH_INCOMPLETE');
  m.okay('uploadPhoto', p2, m.member);
  assert.equal(m.okay('commitBatch', { batchId: 'batch-1' }, m.member).uploadedCount, 2);
  assert.equal(m.okay('commitBatch', { batchId: 'batch-1' }, m.member).state, 'COMMITTED');
  const v = m.okay('getVehicle', { carId: '12345' });
  assert.equal(v.photos.length, 2); assert.equal(v.counts.items[0].counts.前, 2);
  assert.equal(m.okay('getPhoto', { photoId: 'photo-1', carId: '12345', version: 1 }).name, '=IMG.jpg');
  assert.equal(m.api('getPhoto', { photoId: 'photo-1', carId: '54321' }).error.code, 'PHOTO_NOT_FOUND');
});

test('file checks, member ownership, private storage and quota preflight fail safely', () => {
  const m = mock(); m.imported(); m.begin('batch-1');
  const p = m.photo('batch-1');
  assert.equal(m.api('uploadPhoto', { ...p, sha256: '0'.repeat(64) }, m.member).error.code, 'HASH_MISMATCH');
  assert.equal(m.api('uploadPhoto', { ...p, mime: 'image/gif' }, m.member).error.code, 'INVALID_MIME');
  assert.equal(m.api('uploadPhoto', p).error.code, 'BATCH_NOT_FOUND');
  assert.equal(m.api('uploadPhoto', { ...p, base64: 'x'.repeat(4194308) }, m.member).error.code, 'FILE_TOO_LARGE');
  m.setLimit(1);
  assert.equal(m.api('uploadPhoto', p, m.member).error.code, 'STORAGE_FULL');
  m.setLimit(15 * 1024 ** 3);
  m.files.get(m.properties.get('ROOT_FOLDER_ID')).sharing = 'ANYONE';
  assert.equal(m.api('uploadPhoto', p, m.member).error.code, 'FOLDER_NOT_PRIVATE');
  assert.equal(m.db().sheets.get('Photos').values[1][15], 0, 'failed upload reservation is immediately retryable');
});

test('new Word versions isolate photos and identical bytes stay idempotent', () => {
  const m = mock(); m.imported(); m.begin('old-batch'); m.okay('uploadPhoto', m.photo('old-batch'), m.member);
  m.okay('commitBatch', { batchId: 'old-batch' }, m.member);
  const same = m.imported(); assert.equal(same.alreadyExists, true); assert.equal(same.version, 1);
  const next = m.okay('importTemplate', m.template(1)); assert.equal(next.version, 2); assert.equal(next.photos.length, 0);
  assert.equal(m.okay('getVehicle', { carId: '12345', version: 1 }).photos.length, 1);
  assert.equal(m.api('beginBatch', { carId: '12345', version: 1, itemId: 't0-r4', batchId: 'stale', stage: '前', count: 1 }, m.member).error.code, 'VERSION_CONFLICT');
  const oldImport = m.imported(); assert.equal(oldImport.version, 2); assert.equal(oldImport.importedVersion, 1);
  assert.equal(m.okay('getTemplate', { carId: '12345', version: 1 }).docxBase64, m.template().docxBase64);
});

test('vehicle head count is separate; audit uses only committed photos', () => {
  const m = mock(); m.imported();
  ['前', '中', '後', '車頭'].forEach((stage, index) => {
    const batch = `b-${index}`; m.begin(batch, 1, stage); m.okay('uploadPhoto', m.photo(batch, `p-${index}`), m.member);
    m.okay('commitBatch', { batchId: batch }, m.member);
  });
  const audit = m.okay('audit', { carId: '12345' });
  assert.equal(audit.complete, true); assert.equal(audit.vehicleFrontCount, 1); assert.equal(audit.missing.length, 0);
  assert.deepEqual(audit.items[0].counts, { 前: 1, 中: 1, 後: 1 });
});

test('concurrent same template import keeps only one referenced Word file', () => {
  const m = mock(); m.setHook(() => m.imported());
  const result = m.imported(); assert.equal(result.version, 1);
  const words = [...m.files.values()].filter(file => file.name.endsWith('.docx'));
  assert.equal(words.length, 2); assert.equal(words.filter(file => !file.trashed).length, 1);
  assert.equal(m.db().sheets.get('Templates').values.length, 2);
});

test('expired concurrent photo reservation chooses one file and trashes only the losing execution file', () => {
  const m = mock(); m.imported(); m.begin('batch-1'); const p = m.photo('batch-1');
  m.setHook(() => {
    const sheet = m.db().sheets.get('Photos'); sheet.values[1][15] = 0;
    m.okay('uploadPhoto', p, m.member);
  });
  assert.equal(m.api('uploadPhoto', p, m.member).error.code, 'UPLOAD_SUPERSEDED');
  m.okay('commitBatch', { batchId: 'batch-1' }, m.member);
  assert.equal(m.okay('getVehicle', { carId: '12345' }).photos.length, 1);
  const photos = [...m.files.values()].filter(file => file.name.endsWith('.jpg'));
  assert.equal(photos.length, 2); assert.equal(photos.filter(file => !file.trashed).length, 1);
  assert.equal(m.okay('getPhoto', { photoId: p.photoId }).base64, p.base64);
});

test('importing a new version during an upload cannot attach that photo to the new Word', () => {
  const m = mock(); m.imported(); m.begin('batch-1');
  m.setHook(() => m.okay('importTemplate', m.template(1)));
  assert.equal(m.api('uploadPhoto', m.photo('batch-1'), m.member).error.code, 'VERSION_CONFLICT');
  assert.equal(m.okay('getVehicle', { carId: '12345' }).photos.length, 0);
  assert.equal([...m.files.values()].filter(file => file.name.endsWith('.jpg') && !file.trashed).length, 0);
});

test('ID conflicts, duplicate item IDs and mismatched filename/inspection car IDs are rejected', () => {
  const m = mock();
  assert.equal(m.api('importTemplate', { ...m.template(), carId: '54321' }).error.code, 'CAR_ID_MISMATCH');
  assert.equal(m.api('importTemplate', { ...m.template(), inspection: m.inspect('54321') }).error.code, 'CAR_ID_MISMATCH');
  const p = m.template(); p.inspection.items.push({ ...p.inspection.items[0] });
  assert.equal(m.api('importTemplate', p).error.code, 'BAD_INSPECTION');
  m.imported(); m.begin('batch-1'); m.okay('uploadPhoto', m.photo('batch-1'), m.member);
  assert.equal(m.api('uploadPhoto', m.photo('batch-1', 'photo-1', 8), m.member).error.code, 'ID_CONFLICT');
  assert.equal(m.api('beginBatch', { carId: '12345', version: 1, itemId: 't0-r4', batchId: 'batch-1', stage: '中', count: 1 }, m.member).error.code, 'ID_CONFLICT');
  assert.equal(m.context.carIdFromFilename_('車號１２３４５維修.docx'), '12345');
  assert.equal(m.context.carIdFromFilename_('123456.docx'), '123456');
  assert.throws(() => m.context.carIdFromFilename_('12345與67890.docx'), /多個不同/);
  assert.equal(m.context.carIdFromFilename_('12345與12345.docx'), '12345');
  assert.equal(m.context.carIdFromFilename_('  ａｂｃ-1234 維修.docx'), 'ABC-1234 維修');
});

test('revoking a member hash removes access immediately without deploying again', () => {
  const m = mock(); m.properties.set('REVOKE_MEMBER_HASH', m.context.sha256_(m.member)); m.context.revokeMemberKey();
  assert.equal(m.api('ping', {}, m.member).error.code, 'UNAUTHORIZED');
});

test('prototype-like IDs cannot make a pending batch visible or corrupt lookup maps', () => {
  const m = mock(); const t = m.template(); t.inspection.items[0].id = 'constructor';
  m.okay('importTemplate', t);
  m.okay('beginBatch', { carId: '12345', version: 1, itemId: 'constructor', batchId: '__proto__', stage: '前', count: 1 }, m.member);
  m.okay('uploadPhoto', m.photo('__proto__'), m.member);
  assert.equal(m.okay('getVehicle', { carId: '12345' }).photos.length, 0);
  m.okay('commitBatch', { batchId: '__proto__' }, m.member);
  assert.equal(m.okay('getVehicle', { carId: '12345' }).photos.length, 1);
});

test('valid large files reach the documented 10 MiB ceiling without regexp stack overflow', () => {
  const m = mock(); const bytes = Buffer.alloc(10 * 1024 * 1024); bytes[0] = 80;
  assert.equal(m.context.decode_(bytes.toString('base64'), bytes.length).length, bytes.length);
  assert.throws(() => m.context.decode_('AAAA====', 100), /Base64/);
  assert.throws(() => m.context.decode_('AA=A', 100), /Base64/);
});

test('text-formatted metadata preserves leading-zero vehicle and numeric IDs through Sheets', () => {
  const m = mock(); const t = m.template(0, '00123'); t.inspection.items[0].id = '00004';
  m.okay('importTemplate', t);
  assert.equal(m.okay('getVehicle', { carId: '00123' }).carId, '00123');
  m.okay('beginBatch', { carId: '00123', version: 1, itemId: '00004', batchId: '00001', stage: '前', count: 1 }, m.member);
  m.okay('uploadPhoto', m.photo('00001', '00002'), m.member);
  m.okay('commitBatch', { batchId: '00001' }, m.member);
  const photo = m.okay('getVehicle', { carId: '00123' }).photos[0];
  assert.equal(photo.photoId, '00002'); assert.equal(photo.itemId, '00004'); assert.equal(photo.batchId, '00001');
});

test('admin can provision a member invitation; same name/key retry is idempotent and never exposes the key', () => {
  const m = mock(); const memberKey = 'ab19'.repeat(16); const count = m.properties.size;
  const created = m.okay('provisionMember', { name: ' 小華 ', memberKey });
  const hash = crypto.createHash('sha256').update(memberKey).digest('hex');
  assert.deepEqual(created, { userName: '小華', role: 'member', workspace: 'proof', memberHash: hash, alreadyExists: false });
  assert.equal(m.properties.size, count + 1);
  assert.deepEqual(JSON.parse(m.properties.get('MEMBER_' + hash)), { name: '小華', role: 'member', workspace: 'proof' });
  const retried = m.okay('provisionMember', { name: '小華', memberKey });
  assert.deepEqual(retried, { ...created, alreadyExists: true });
  assert.equal(m.properties.size, count + 1);
  assert.equal(m.okay('ping', {}, memberKey).role, 'member');
  assert.equal([...m.properties.entries()].some(([key, value]) => key.includes(memberKey) || value.includes(memberKey)), false);
  assert.equal(JSON.stringify(created).includes(memberKey), false);
  assert.equal(JSON.stringify(retried).includes(memberKey), false);
  assert.equal(m.logs.some(value => value.includes(memberKey)), false);
});

test('provisionMember forbids members, role elevation, admin overwrite and same-key rename', () => {
  const m = mock(); const memberKey = 'cd28'.repeat(16);
  assert.equal(m.api('provisionMember', { name: '小華', memberKey }, m.member).error.code, 'FORBIDDEN');
  assert.equal(m.api('provisionMember', { name: '小華', memberKey, role: 'admin' }).error.code, 'BAD_INPUT');
  const adminKey = 'de37'.repeat(16); const adminHash = m.context.registerMember_(adminKey, '第二管理員', 'admin');
  const adminBefore = m.properties.get('MEMBER_' + adminHash);
  assert.equal(m.api('provisionMember', { name: '第二管理員', memberKey: adminKey }).error.code, 'KEY_CONFLICT');
  assert.equal(m.properties.get('MEMBER_' + adminHash), adminBefore);
  assert.equal(m.okay('ping', {}, adminKey).role, 'admin');
  m.okay('provisionMember', { name: '小華', memberKey });
  const memberHash = m.context.sha256_(memberKey); const before = m.properties.get('MEMBER_' + memberHash);
  assert.equal(m.api('provisionMember', { name: '其他人', memberKey }).error.code, 'KEY_CONFLICT');
  assert.equal(m.properties.get('MEMBER_' + memberHash), before);
  assert.equal(m.api('provisionMember', { name: '另一成員', memberKey: 'ef46'.repeat(16) }, memberKey).error.code, 'FORBIDDEN');
  assert.equal(m.logs.some(value => value.includes(memberKey) || value.includes(adminKey)), false);
});

test('provisionMember validates the 64-hex token and member name without creating properties', () => {
  const m = mock(); const before = Object.fromEntries(m.properties);
  const invalidKeys = ['', 'x'.repeat(64), 'a'.repeat(63), 'a'.repeat(65), 'a'.repeat(32), null, 123];
  for (const memberKey of invalidKeys) assert.equal(m.api('provisionMember', { name: '小華', memberKey }).error.code, 'BAD_INPUT');
  for (const name of ['', '  ', 'a'.repeat(81), '姓名\n換行', null]) {
    assert.equal(m.api('provisionMember', { name, memberKey: 'fa55'.repeat(16) }).error.code, 'BAD_INPUT');
  }
  assert.deepEqual(Object.fromEntries(m.properties), before);
});

test('admin shares a separate empty collaboration folder and populated-folder retries never reapply sharing', () => {
  const m = mock(); const folder = m.context.DriveApp.createFolder('車輛部');
  assert.equal(m.okay('ping', {}, m.member).sharedFolderUrl, '');
  const shared = m.okay('shareCollaborationFolder', { folderId: folder.id });
  assert.deepEqual(shared, { folderId: folder.id, name: '車輛部', url: folder.getUrl(), access: 'anyone_with_link', role: 'writer' });
  assert.equal(folder.sharing, 'ANYONE_WITH_LINK'); assert.equal(folder.permission, 'EDIT'); assert.equal(folder.shareCalls, 1);
  assert.equal(m.properties.get('COLLABORATION_FOLDER_ID'), folder.id);
  assert.equal(m.properties.get('COLLABORATION_FOLDER_URL'), folder.getUrl());
  folder.createFile({ name: '同事新增.docx', bytes: [80, 75, 3, 4] });
  assert.deepEqual(m.okay('shareCollaborationFolder', { folderId: folder.id }), shared);
  assert.equal(folder.shareCalls, 1, 'repeat setup must not reapply sharing after files are added');
  const other = m.context.DriveApp.createFolder('車輛部');
  assert.equal(m.api('shareCollaborationFolder', { folderId: other.id }).error.code, 'FOLDER_ALREADY_CONFIGURED');
  assert.equal(other.shareCalls, 0);
  m.context.DriveApp.getFolderById = () => { throw new Error('ping must not call Drive'); };
  m.context.DriveApp.getFileById = () => { throw new Error('ping must not call Drive'); };
  assert.equal(m.okay('ping', {}, m.member).sharedFolderUrl, shared.url);
});

test('collaboration sharing rejects members, unauthenticated calls and the private app folder/database', () => {
  const m = mock(); const folder = m.context.DriveApp.createFolder('車輛部');
  assert.equal(m.api('shareCollaborationFolder', { folderId: folder.id }, m.member).error.code, 'FORBIDDEN');
  assert.equal(m.api('shareCollaborationFolder', { folderId: folder.id }, '').error.code, 'UNAUTHORIZED');
  for (const key of ['ROOT_FOLDER_ID', 'DB_SHEET_ID']) {
    const file = m.files.get(m.properties.get(key)); file.name = '車輛部';
    assert.equal(m.api('shareCollaborationFolder', { folderId: file.id }).error.code, 'PRIVATE_STORAGE_PROTECTED');
    assert.equal(file.sharing, 'PRIVATE'); assert.equal(file.shareCalls, 0);
  }
  assert.equal(folder.shareCalls, 0); assert.equal(m.properties.has('COLLABORATION_FOLDER_ID'), false);
});

test('first collaboration setup rejects wrong names, trash, files and subfolders without changing sharing', () => {
  const m = mock();
  const wrong = m.context.DriveApp.createFolder('車輛部備份');
  assert.equal(m.api('shareCollaborationFolder', { folderId: wrong.id }).error.code, 'INVALID_COLLABORATION_FOLDER');
  const trash = m.context.DriveApp.createFolder('車輛部'); trash.trashed = true;
  assert.equal(m.api('shareCollaborationFolder', { folderId: trash.id }).error.code, 'INVALID_COLLABORATION_FOLDER');
  const withFile = m.context.DriveApp.createFolder('車輛部'); withFile.createFile({ name: '既有.docx', bytes: [1] });
  assert.equal(m.api('shareCollaborationFolder', { folderId: withFile.id }).error.code, 'FOLDER_NOT_EMPTY');
  const withFolder = m.context.DriveApp.createFolder('車輛部'); m.context.DriveApp.createFolder('子資料夾').moveTo(withFolder);
  assert.equal(m.api('shareCollaborationFolder', { folderId: withFolder.id }).error.code, 'FOLDER_NOT_EMPTY');
  for (const f of [wrong, trash, withFile, withFolder]) { assert.equal(f.sharing, 'PRIVATE'); assert.equal(f.shareCalls, 0); }
  assert.equal(m.properties.has('COLLABORATION_FOLDER_ID'), false);
});

test('collaboration setup verifies sharing readback and never silently reopens an owner-restricted folder', () => {
  const m = mock(); const failed = m.context.DriveApp.createFolder('車輛部');
  failed.setSharing = function () { this.shareCalls++; return this; };
  assert.equal(m.api('shareCollaborationFolder', { folderId: failed.id }).error.code, 'SHARING_VERIFY_FAILED');
  assert.equal(m.properties.has('COLLABORATION_FOLDER_ID'), false);
  assert.equal(m.api('shareCollaborationFolder', { folderId: failed.id }).error.code, 'FOLDER_SHARING_CHANGED');
  assert.equal(failed.shareCalls, 1);
  const second = mock();
  const folder = second.context.DriveApp.createFolder('車輛部'); second.okay('shareCollaborationFolder', { folderId: folder.id });
  folder.createFile({ name: '私人文件.docx', bytes: [1] }); folder.sharing = 'PRIVATE'; folder.permission = 'NONE';
  assert.equal(second.api('shareCollaborationFolder', { folderId: folder.id }).error.code, 'FOLDER_SHARING_CHANGED');
  assert.equal(folder.sharing, 'PRIVATE'); assert.equal(folder.shareCalls, 1);
});

test('a failed setup property write cannot cause a later retry to reopen owner-restricted sharing', () => {
  const m = mock(); const folder = m.context.DriveApp.createFolder('車輛部');
  const props = m.context.PropertiesService.getScriptProperties(); const originalSet = props.setProperty;
  props.setProperty = (key, value) => {
    if (key === 'COLLABORATION_FOLDER_ID') throw new Error('simulated property storage failure after sharing');
    return originalSet(key, value);
  };
  assert.equal(m.api('shareCollaborationFolder', { folderId: folder.id }).error.code, 'SERVICE_ERROR');
  assert.equal(folder.sharing, 'ANYONE_WITH_LINK'); assert.equal(folder.shareCalls, 1);
  assert.equal(m.properties.get('COLLABORATION_FOLDER_ATTEMPT_ID'), folder.id);
  assert.equal(m.properties.has('COLLABORATION_FOLDER_ID'), false);
  props.setProperty = originalSet; folder.sharing = 'PRIVATE'; folder.permission = 'NONE';
  assert.equal(m.api('shareCollaborationFolder', { folderId: folder.id }).error.code, 'FOLDER_SHARING_CHANGED');
  assert.equal(folder.sharing, 'PRIVATE'); assert.equal(folder.shareCalls, 1);

  const fresh = mock(); const freshFolder = fresh.context.DriveApp.createFolder('車輛部');
  const freshProps = fresh.context.PropertiesService.getScriptProperties(); const freshSet = freshProps.setProperty;
  freshProps.setProperty = (key, value) => {
    if (key === 'COLLABORATION_FOLDER_ATTEMPT_ID') throw new Error('simulated property storage failure before sharing');
    return freshSet(key, value);
  };
  assert.equal(fresh.api('shareCollaborationFolder', { folderId: freshFolder.id }).error.code, 'SERVICE_ERROR');
  assert.equal(freshFolder.sharing, 'PRIVATE'); assert.equal(freshFolder.shareCalls, 0);
});

test('vehicle deletion hides the whole vehicle and its photos, is idempotent, and restores without deleting Drive files', () => {
  const m = mock(); m.imported(); m.begin('old-batch'); const photo = m.photo('old-batch');
  m.okay('uploadPhoto', photo, m.member); m.okay('commitBatch', { batchId: 'old-batch' }, m.member);
  const fileIds = [...m.files.keys()];
  const removed = m.okay('deleteVehicle', deletion(), m.member);
  assert.equal(removed.state, 'TRASHED'); assert.equal(removed.trashId, 'delete-1');
  assert.equal(m.okay('listVehicles').vehicles.length, 0);
  for (const action of ['getVehicle','getTemplate','listPhotos','audit']) assert.equal(m.api(action, { carId:'12345' }).error.code, 'VEHICLE_DELETED');
  assert.equal(m.api('getPhoto', { photoId:photo.photoId }).error.code, 'VEHICLE_DELETED');
  assert.equal(m.api('beginBatch', {carId:'12345',version:1,itemId:'t0-r4',batchId:'new',stage:'前',count:1}, m.member).error.code, 'VEHICLE_DELETED');
  assert.equal(m.api('uploadPhoto', photo, m.member).error.code, 'VEHICLE_DELETED');
  assert.equal(m.api('commitBatch', {batchId:'old-batch'}, m.member).error.code, 'VEHICLE_DELETED');
  assert.equal(m.okay('deleteVehicle', deletion(), m.member).alreadyApplied, true);
  const bin = m.okay('listDeletedVehicles', {}, m.member).vehicles;
  assert.equal(bin.length,1); assert.equal(bin[0].carId,'12345'); assert.equal(bin[0].canRestore,true);
  assert.deepEqual([...m.files.keys()], fileIds); assert.equal([...m.files.values()].some(file => file.trashed),false);
  assert.equal(m.okay('restoreVehicle', {trashId:'delete-1'}, m.member).version,1);
  assert.equal(m.okay('getVehicle',{carId:'12345'}).photos.length,1);
  assert.equal(m.okay('getPhoto',{photoId:photo.photoId}).base64,photo.base64);
  assert.equal(m.okay('listDeletedVehicles').vehicles.length,0);
  assert.equal(m.okay('restoreVehicle',{trashId:'delete-1'}).alreadyRestored,true);
});

test('deletion requires authentication, exact vehicle confirmation and the reviewed version; operation IDs cannot be reused', () => {
  const m = mock(); m.imported();
  for (const action of ['deleteVehicle','listDeletedVehicles','restoreVehicle']) assert.equal(m.api(action, deletion(), '').error.code,'UNAUTHORIZED');
  assert.equal(m.api('deleteVehicle',{...deletion(),confirmCarId:'1234'},m.member).error.code,'CONFIRMATION_REQUIRED');
  assert.equal(m.api('deleteVehicle',deletion('bad-version',2),m.member).error.code,'VERSION_CONFLICT');
  m.okay('importTemplate',m.template(1),m.member);
  assert.equal(m.api('deleteVehicle',deletion(),m.member).error.code,'VERSION_CONFLICT');
  assert.equal(m.okay('listDeletedVehicles').vehicles.length,0);
  m.okay('deleteVehicle',deletion('delete-v2',2),m.member);
  m.okay('importTemplate',m.template(0,'54321'),m.member);
  assert.equal(m.api('deleteVehicle',deletion('delete-v2',1,'54321'),m.member).error.code,'OPERATION_CONFLICT');
  assert.equal(m.api('restoreVehicle',{trashId:'missing'},m.member).error.code,'TRASH_NOT_FOUND');
});

test('identical Word reimport after deletion starts clean; active same-number vehicles block restore and eras never mix photos', () => {
  const m = mock(); m.imported(); m.begin('first'); const first=m.photo('first','first-photo');
  m.okay('uploadPhoto',first,m.member); m.okay('commitBatch',{batchId:'first'},m.member);
  m.okay('deleteVehicle',deletion('first-delete'),m.member);
  const fresh=m.imported(); assert.equal(fresh.version,2); assert.equal(fresh.alreadyExists,false); assert.equal(fresh.photos.length,0);
  assert.equal(m.api('getPhoto',{photoId:first.photoId}).error.code,'VEHICLE_NOT_FOUND');
  assert.equal(m.okay('listDeletedVehicles').vehicles[0].canRestore,false);
  assert.equal(m.api('restoreVehicle',{trashId:'first-delete'},m.member).error.code,'RESTORE_CONFLICT');
  m.begin('second',1,'前',2); const second=m.photo('second','second-photo',8);
  m.okay('uploadPhoto',second,m.member); m.okay('commitBatch',{batchId:'second'},m.member);
  m.okay('deleteVehicle',deletion('second-delete',2),m.member);
  m.okay('restoreVehicle',{trashId:'first-delete'},m.member);
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,1);
  assert.deepEqual(m.okay('getVehicle',{carId:'12345'}).photos.map(p=>p.photoId),['first-photo']);
  assert.equal(m.api('getPhoto',{photoId:second.photoId}).error.code,'VEHICLE_NOT_FOUND');
  m.okay('deleteVehicle',deletion('third-delete',1),m.member);
  m.okay('restoreVehicle',{trashId:'second-delete'},m.member);
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,2);
  assert.deepEqual(m.okay('getVehicle',{carId:'12345'}).photos.map(p=>p.photoId),['second-photo']);
});

test('restoring invalidates old pending batches and exposes a fresh edit generation for new uploads', () => {
  const m = mock(); m.imported(); assert.equal(m.okay('getVehicle',{carId:'12345'}).editGeneration,'');
  m.begin('pending'); const photo=m.photo('pending'); m.okay('uploadPhoto',photo,m.member);
  m.okay('deleteVehicle',deletion(),m.member); m.okay('restoreVehicle',{trashId:'delete-1'},m.member);
  const generation=m.okay('getVehicle',{carId:'12345'}).editGeneration; assert.ok(generation);
  assert.equal(m.api('beginBatch',{carId:'12345',version:1,itemId:'t0-r4',batchId:'pending',stage:'前',count:1},m.member).error.code,'BATCH_INVALIDATED');
  assert.equal(m.api('uploadPhoto',photo,m.member).error.code,'BATCH_INVALIDATED');
  assert.equal(m.api('commitBatch',{batchId:'pending'},m.member).error.code,'BATCH_INVALIDATED');
  assert.equal(m.api('beginBatch',{carId:'12345',version:1,itemId:'t0-r4',batchId:'stale-generation',stage:'前',count:1,editGeneration:''},m.member).error.code,'VERSION_CONFLICT');
  m.okay('beginBatch',{carId:'12345',version:1,itemId:'t0-r4',batchId:'fresh',stage:'前',count:1,editGeneration:generation},m.member);
  m.okay('uploadPhoto',m.photo('fresh','fresh-photo',4),m.member); m.okay('commitBatch',{batchId:'fresh'},m.member);
  assert.deepEqual(m.okay('getVehicle',{carId:'12345'}).photos.map(p=>p.photoId),['fresh-photo']);
});

test('deletion during an in-flight Word import cannot silently reactivate that vehicle', () => {
  const m = mock(); m.imported(); m.setHook(()=>m.okay('deleteVehicle',deletion(),m.member));
  assert.equal(m.api('importTemplate',m.template(1),m.member).error.code,'VEHICLE_CHANGED');
  assert.equal(m.okay('listVehicles').vehicles.length,0);
  assert.equal(m.okay('listDeletedVehicles').vehicles.length,1);
  assert.equal([...m.files.values()].filter(file=>file.name.endsWith('.docx')&&!file.trashed).length,1);
});

test('deletion and restoration during a Drive photo write cannot resume a stale batch', () => {
  const m = mock(); m.imported(); m.begin('pending');
  m.setHook(()=>{m.okay('deleteVehicle',deletion(),m.member);m.okay('restoreVehicle',{trashId:'delete-1'},m.member);});
  assert.equal(m.api('uploadPhoto',m.photo('pending'),m.member).error.code,'BATCH_INVALIDATED');
  assert.equal(m.okay('getVehicle',{carId:'12345'}).photos.length,0);
  assert.equal([...m.files.values()].filter(file=>file.name.endsWith('.jpg')&&!file.trashed).length,0);
});

test('partially failed property writes leave recoverable, idempotent delete and restore operations', () => {
  const m = mock(); m.imported(); const props=m.context.PropertiesService.getScriptProperties(), set=props.setProperty;
  props.setProperty=(key,value)=>{if(key.startsWith('CAR_STATE_'))throw new Error('state write failed');return set(key,value);};
  assert.equal(m.api('deleteVehicle',deletion(),m.member).error.code,'SERVICE_ERROR');
  assert.equal(m.okay('listVehicles').vehicles.length,1); assert.equal(m.okay('listDeletedVehicles').vehicles.length,0);
  props.setProperty=set; m.okay('deleteVehicle',deletion(),m.member);
  props.setProperty=(key,value)=>{if(key.startsWith('CAR_TRASH_')&&JSON.parse(value).status==='RESTORED')throw new Error('restore acknowledgement failed');return set(key,value);};
  assert.equal(m.api('restoreVehicle',{trashId:'delete-1'},m.member).error.code,'SERVICE_ERROR');
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,1); assert.equal(m.okay('listDeletedVehicles').vehicles.length,0);
  props.setProperty=set; assert.equal(m.okay('restoreVehicle',{trashId:'delete-1'},m.member).alreadyRestored,true);
});

test('late delete or restore retries never erase or roll back newer active data', () => {
  const m=mock(); m.imported(); m.okay('deleteVehicle',deletion(),m.member); m.okay('restoreVehicle',{trashId:'delete-1'},m.member);
  m.okay('importTemplate',m.template(1),m.member);
  assert.equal(m.okay('deleteVehicle',deletion(),m.member).state,'RESTORED');
  assert.equal(m.okay('restoreVehicle',{trashId:'delete-1'},m.member).alreadyRestored,true);
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,2);
});

test('trash and restoration preserve leading-zero vehicle IDs', () => {
  const m=mock(); m.okay('importTemplate',m.template(0,'00123'),m.member);
  m.okay('deleteVehicle',deletion('zeros',1,'00123'),m.member);
  assert.equal(m.okay('listDeletedVehicles').vehicles[0].carId,'00123');
  m.okay('restoreVehicle',{trashId:'zeros'},m.member);
  assert.equal(m.okay('listVehicles').vehicles[0].carId,'00123');
});

test('existing pre-trash workspaces remain readable and deletable without rerunning setup or adding Sheet columns', () => {
  const m=mock(); m.imported();
  for(const key of [...m.properties.keys()]) if(key.startsWith('CAR_STATE_'))m.properties.delete(key);
  const columns=Object.fromEntries([...m.db().sheets].map(([name,sheet])=>[name,[...sheet.values[0]]]));
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,1);
  assert.equal(m.okay('getVehicle',{carId:'12345'}).editGeneration,'');
  m.okay('deleteVehicle',deletion(),m.member);m.okay('restoreVehicle',{trashId:'delete-1'},m.member);
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,1);
  assert.deepEqual(Object.fromEntries([...m.db().sheets].map(([name,sheet])=>[name,[...sheet.values[0]]])),columns);
});

test('a delete-then-restore race still rejects the already-started Word import', () => {
  const m=mock();m.imported();
  m.setHook(()=>{m.okay('deleteVehicle',deletion(),m.member);m.okay('restoreVehicle',{trashId:'delete-1'},m.member);});
  assert.equal(m.api('importTemplate',m.template(1),m.member).error.code,'VEHICLE_CHANGED');
  assert.equal(m.okay('getVehicle',{carId:'12345'}).version,1);
  assert.equal([...m.files.values()].filter(file=>file.name.endsWith('.docx')&&!file.trashed).length,1);
});

test('retrying a prepared delete invalidates batches created after its first failed state write', () => {
  const m=mock();m.imported();const props=m.context.PropertiesService.getScriptProperties(),set=props.setProperty;
  props.setProperty=(key,value)=>{if(key.startsWith('CAR_STATE_'))throw new Error('delete visibility failed');return set(key,value);};
  assert.equal(m.api('deleteVehicle',deletion(),m.member).error.code,'SERVICE_ERROR');props.setProperty=set;
  m.begin('created-during-retry');
  const batchSheet=m.db().sheets.get('Batches'), prepared=JSON.parse([...m.properties.entries()].find(([key])=>key.startsWith('CAR_TRASH_'))[1]);
  batchSheet.values[1][9]=new Date(prepared.deletedAtMs+500).toISOString();
  m.okay('deleteVehicle',deletion(),m.member);m.okay('restoreVehicle',{trashId:'delete-1'},m.member);
  assert.equal(m.api('uploadPhoto',m.photo('created-during-retry'),m.member).error.code,'BATCH_INVALIDATED');
  assert.equal(m.api('commitBatch',{batchId:'created-during-retry'},m.member).error.code,'BATCH_INVALIDATED');
});
}
