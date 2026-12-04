/* All Word fixtures stay in memory. Google requests use a local mock; no company data is read. */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
function dependency(name) {
  try { return require(name); } catch (_) {
    return require(path.resolve(path.dirname(process.execPath), '../node_modules', name));
  }
}
const {chromium} = dependency('playwright');
const {PNG} = dependency('pngjs');
const {createMock} = require('../apps-script/backend.test.cjs');
const base = process.env.TEST_URL || 'http://127.0.0.1:8765/';
const report = [];
const passed = name => { report.push(name); process.stdout.write('PASS ' + name + '\n'); };
const idle = page => page.waitForFunction(() => window.VehiclePhotoApp && !VehiclePhotoApp.getState().busy);
const state = page => page.evaluate(() => VehiclePhotoApp.getState());
function picture(name, colour) {
  const png = new PNG({width: 1800, height: 1400});
  for (let i = 0; i < png.data.length; i += 4) {
    png.data[i] = colour; png.data[i + 1] = ((i / 4) % 255); png.data[i + 2] = 255 - colour; png.data[i + 3] = 255;
  }
  return {name, mimeType: 'image/png', buffer: PNG.sync.write(png)};
}
async function queue(page, files, count) {
  await page.locator('#photo-input').setInputFiles(files); await idle(page);
  assert.equal((await state(page)).queueCount, count, await page.locator('#message-text').textContent());
}
async function complete(page, item, phase) {
  await page.locator('#item-select').selectOption(item);
  if (item !== '__vehicle__') await page.locator('label').filter({has: page.locator('input[name="phase"][value="' + phase + '"]')}).click();
  await page.locator('#submit-batch').click(); await idle(page);
  assert.equal((await state(page)).queueCount, 0, await page.locator('#message-text').textContent());
  assert.equal(await page.locator('#preview-dialog').evaluate(node => node.open), true, await page.locator('#message-text').textContent());
  assert.equal(await page.locator('#download-document').isVisible(), true);
  assert.ok(await page.locator('#document-preview .docx-preview').count(), 'Word preview should render');
  await page.locator('[data-close-dialog="preview-dialog"]').click();
}
async function connect(page, url, key) {
  await page.locator('#connection-badge').click();
  await page.locator('#backend-url').fill(url); await page.locator('#access-key').fill(key);
  await page.locator('#settings-save').click(); await idle(page);
}
async function selectCar(page, carId) {
  await page.locator('#vehicle-search').fill(carId);
  await page.locator('#vehicle-options [role="option"]').first().click(); await idle(page);
  assert.equal((await state(page)).carId,carId);
}
(async () => {
  const executablePath = process.env.EDGE_PATH || 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
  const browser = await chromium.launch({executablePath, headless:true});
  const errors = [];
  try {
    const context = await browser.newContext({viewport:{width:390,height:844}, serviceWorkers:'block'});
    const page = await context.newPage(); page.on('pageerror', error => errors.push(error.message));
    page.on('dialog', dialog => dialog.accept());
    await page.goto(base); await idle(page);
    assert.equal(await page.locator('#demo-button').isVisible(),false);
    assert.equal(await page.locator('#settings-demo-button').isVisible(),false);
    await page.evaluate(() => VehiclePhotoApp.openDemo()); await idle(page);
    assert.equal((await state(page)).carId, '00001');
    assert.equal(await page.locator('#item-select option').count(), 4);
    assert.match(await page.locator('#vehicle-summary').textContent(), /示範單位/);
    assert.doesNotMatch(await page.locator('#vehicle-summary').textContent(), /templateFingerprint|sourceFilename/);
    passed('local demo discovers two Word rows and the vehicle front slot');
    const item = await page.locator('#item-select option').nth(2).getAttribute('value');
    const a = picture('一.png', 64), b = picture('二.png', 192), c = picture('三.png', 128);
    await queue(page, [a], 1); await queue(page, [b, a], 2);
    assert.equal(await page.locator('#item-select').inputValue(), '');
    passed('photos can be added repeatedly before choosing an item; duplicate bytes are skipped');
    await page.reload(); await idle(page); await page.evaluate(() => VehiclePhotoApp.openDemo()); await idle(page);
    assert.equal((await state(page)).queueCount, 2);
    passed('reopening restores the pending photo batch');
    await complete(page, item, '前');
    assert.match(await page.locator('#item-counts').textContent(), /維修前 2 張/);
    passed('one finish action fills all photos into the selected Word stage and opens preview');
    await queue(page, [a, b], 2); await completeDuplicate(page);
    passed('repeating the same photos in the same cell does not duplicate them');
    await queue(page, [c], 1); await complete(page, '__vehicle__', '車頭');
    await page.locator('#audit-button').click(); await idle(page);
    const audit = await page.evaluate(() => VehiclePhotoApp.auditData());
    assert.equal(audit.missing.length, 5); assert.equal(audit.vehiclePhotoMissing, false);
    assert.equal(audit.completeItems, 0);
    passed('missing-photo audit counts only completed stage and front-photo batches');
    await page.locator('[data-close-dialog="audit-dialog"]').click();
    assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1));
    passed('390px mobile layout has no horizontal page overflow');
    const fixture = await page.evaluate(async () => VehiclePhotoData.toBase64(await VehiclePhotoDemo.makeDemoTemplate()));
    await context.close();

    const mock = createMock(); const endpoint = 'https://script.google.com/macros/s/LOCAL_TEST/exec';
    const sharedFolderFixture='https://drive.google.com/drive/folders/SYNTHETIC_FOLDER_123';
    mock.properties.set('COLLABORATION_FOLDER_URL',sharedFolderFixture);
    const cloud = await browser.newContext({viewport:{width:1280,height:900},serviceWorkers:'block'});
    await cloud.route('**/config.js*',route=>route.fulfill({contentType:'text/javascript',body:'window.VehiclePhotoConfig=Object.freeze({backendUrl:'+JSON.stringify(endpoint)+'});'}));
    const cp = await cloud.newPage(); cp.on('pageerror', error => errors.push(error.message)); cp.on('dialog', dialog => dialog.accept());
    let lostUploadReply = true; let lostCommitReply = true; let lostDeleteReply = true; let lostRestoreReply = true;
    await cloud.route(endpoint, async route => {
      const request = JSON.parse(route.request().postData());
      const result = mock.api(request.action, request.payload, request.accessKey);
      if (result.ok && request.action === 'uploadPhoto' && lostUploadReply) { lostUploadReply = false; return route.abort('failed'); }
      if (result.ok && request.action === 'commitBatch' && lostCommitReply) { lostCommitReply = false; return route.abort('failed'); }
      if (result.ok && request.action === 'deleteVehicle' && lostDeleteReply) { lostDeleteReply = false; return route.abort('failed'); }
      if (result.ok && request.action === 'restoreVehicle' && lostRestoreReply) { lostRestoreReply = false; return route.abort('failed'); }
      return route.fulfill({status:200, headers:{'Access-Control-Allow-Origin':'*','Content-Type':'application/json'}, body:JSON.stringify(result)});
    });
    await cp.goto(base + '#admin=' + mock.admin); await idle(cp);
    assert.equal((await state(cp)).mode,'cloud');
    assert.equal(new URL(cp.url()).hash,'');
    assert.equal(await cp.locator('html').getAttribute('data-role'),'admin');
    await cp.locator('#connection-badge').click();
    await cp.locator('#import-input').setInputFiles({name:'00001.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(fixture,'base64')});
    await idle(cp); assert.equal((await state(cp)).carId, '00001', await cp.locator('#message-text').textContent());
    await cp.locator('[data-close-dialog="settings-dialog"]').click();
    const cloudItem = await cp.locator('#item-select option').nth(2).getAttribute('value');
    await queue(cp,[a,b],2); await complete(cp,cloudItem,'前');
    assert.equal(mock.okay('getVehicle',{carId:'00001'}).photos.length,2);
    passed('real frontend matches backend API, including lost upload and commit responses without duplicates');
    await cp.locator('#connection-badge').click();
    await cp.locator('#member-link-name').fill('維修同事');
    await cp.locator('#create-member-link').click(); await idle(cp);
    const inviteUrl = await cp.locator('#member-link-url').inputValue();
    assert.ok(inviteUrl, await cp.locator('#message-text').textContent());
    const inviteToken = new URL(inviteUrl).hash.slice('#join='.length);
    assert.match(inviteToken,/^[0-9a-f]{64}$/);
    assert.equal(mock.okay('ping',{},inviteToken).role,'member');
    assert.equal(mock.okay('ping',{},inviteToken).userName,'維修同事');
    await cp.locator('[data-close-dialog="member-link-dialog"]').click();
    const invited = await browser.newContext({viewport:{width:390,height:844},serviceWorkers:'block'});
    await invited.route('**/config.js*',route=>route.fulfill({contentType:'text/javascript',body:'window.VehiclePhotoConfig=Object.freeze({backendUrl:'+JSON.stringify(endpoint)+'});'}));
    await invited.route(endpoint,async route=>{const req=JSON.parse(route.request().postData());return route.fulfill({status:200,headers:{'Access-Control-Allow-Origin':'*','Content-Type':'application/json'},body:JSON.stringify(mock.api(req.action,req.payload,req.accessKey))});});
    const ip=await invited.newPage(); ip.on('pageerror',error=>errors.push(error.message));
    await ip.goto(inviteUrl); await idle(ip);
    assert.equal((await state(ip)).mode,'cloud'); assert.equal((await state(ip)).carId,'00001');
    assert.equal(await ip.locator('#shared-folder-link').isVisible(),true);
    assert.equal(await ip.locator('#shared-folder-link').getAttribute('href'),sharedFolderFixture);
    assert.equal(new URL(ip.url()).hash,'');
    assert.equal(await ip.locator('#settings-form').isVisible(),false);
    assert.equal(await ip.locator('#member-link-section').isVisible(),false);
    assert.equal(await ip.locator('#photo-input').isEnabled(),true);
    await ip.reload(); await idle(ip); assert.equal((await state(ip)).carId,'00001');
    assert.equal(await ip.locator('#demo-button').isVisible(),false);
    passed('private member link signs in with preset backend, removes its token from the address and survives reopening without settings');
    await invited.close();
    for (const recovery of ['reload','retry']) {
      const retryContext=await browser.newContext({viewport:{width:390,height:844},serviceWorkers:'block'});
      await retryContext.route('**/config.js*',route=>route.fulfill({contentType:'text/javascript',body:'window.VehiclePhotoConfig=Object.freeze({backendUrl:'+JSON.stringify(endpoint)+'});'}));
      let available=false;
      await retryContext.route(endpoint,async route=>{
        if(!available)return route.abort('failed');
        const req=JSON.parse(route.request().postData());
        return route.fulfill({status:200,headers:{'Access-Control-Allow-Origin':'*','Content-Type':'application/json'},body:JSON.stringify(mock.api(req.action,req.payload,req.accessKey))});
      });
      const rp=await retryContext.newPage();
      await rp.goto(inviteUrl);
      await rp.waitForFunction(()=>VehiclePhotoApp.getState().busy);
      assert.match(await rp.locator('#welcome-title').textContent(),/正在進入/);
      assert.equal(await rp.locator('#connection-welcome [data-open-settings]').isVisible(),false);
      await idle(rp); assert.equal(new URL(rp.url()).hash,'');
      assert.match(await rp.locator('#welcome-title').textContent(),/連線暫時未完成/);
      available=true;
      if(recovery==='reload')await rp.reload();
      else await rp.locator('#retry-button').click();
      await idle(rp);
      assert.equal((await state(rp)).mode,'cloud');
      assert.equal(await rp.locator('html').getAttribute('data-role'),'member');
      assert.equal(await rp.evaluate(()=>sessionStorage.getItem('vehicle-photo-pending-entry')),null);
      await retryContext.close();
      passed('interrupted invitation login recovers through '+recovery+' without needing its original token again');
    }
    const second = await cloud.newPage(); second.on('pageerror', error => errors.push(error.message));
    await second.goto(base); await idle(second); await connect(second,endpoint,mock.member);
    assert.equal((await state(second)).carId,'00001');
    assert.match(await second.locator('#item-select').textContent(), /前 2/);
    assert.equal(await second.locator('#import-input').isDisabled(),false);
    const memberFixture=await second.evaluate(async b64=>{
      const zip=await JSZip.loadAsync(VehiclePhotoData.fromBase64(b64));
      zip.file('word/document.xml',(await zip.file('word/document.xml').async('string')).replaceAll('00001','00003'));
      return zip.generateAsync({type:'base64'});
    },fixture);
    await second.locator('#import-word-button').click();
    assert.equal(await second.locator('#settings-form').isVisible(),false);
    await second.locator('#import-input').setInputFiles({name:'00003.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(memberFixture,'base64')});
    await idle(second);
    assert.equal((await state(second)).carId,'00003',await second.locator('#message-text').textContent());
    assert.equal(mock.okay('getVehicle',{carId:'00003'}).photos.length,0);
    await second.locator('[data-close-dialog="settings-dialog"]').click();
    passed('any member with the shared link can import a Word and create vehicle rows without entering settings');
    await queue(cp,[c],1);
    const inspection = await cp.evaluate(async b64 => VehicleWordEngine.inspectTemplate(VehiclePhotoData.fromBase64(b64),'00001.docx'),fixture);
    // A changed ZIP comment is sufficient to create a new template version while keeping it valid.
    const revised = await cp.evaluate(async b64 => { const zip = await JSZip.loadAsync(VehiclePhotoData.fromBase64(b64)); zip.comment='new version'; return zip.generateAsync({type:'base64'}); },fixture);
    mock.okay('importTemplate',{carId:'00001',filename:'00001.docx',docxBase64:revised,inspection});
    await cp.locator('#item-select').selectOption(cloudItem); await cp.locator('#submit-batch').click(); await idle(cp);
    assert.equal((await state(cp)).queueCount,1); assert.equal((await state(cp)).pendingBatch,false);
    assert.equal((await state(cp)).version,'2'); assert.equal(await cp.locator('#item-select').inputValue(),'');
    await complete(cp,cloudItem,'中');
    const latest = mock.okay('getVehicle',{carId:'00001'});
    assert.equal(latest.photos.length,1); assert.equal(latest.photos[0].stage,'中');
    passed('template version changes preserve pending photos and require a new item selection');
    const otherFixture = await cp.evaluate(async b64 => {
      const zip = await JSZip.loadAsync(VehiclePhotoData.fromBase64(b64));
      zip.file('word/document.xml',(await zip.file('word/document.xml').async('string')).replaceAll('00001','00002'));
      const bytes = await zip.generateAsync({type:'uint8array'});
      return {carId:'00002',filename:'00002.docx',docxBase64:VehiclePhotoData.toBase64(bytes),inspection:await VehicleWordEngine.inspectTemplate(bytes,'00002.docx')};
    },fixture);
    mock.okay('importTemplate',otherFixture);
    await connect(cp,endpoint,mock.admin); await selectCar(cp,'00001'); await queue(cp,[a],1);
    await selectCar(cp,'00002');
    assert.equal((await state(cp)).queueCount,0);
    assert.equal((await cp.evaluate(() => VehiclePhotoApp.auditData())).missing.length,6);
    await queue(cp,[b],1); await complete(cp,cloudItem,'後');
    assert.equal(mock.okay('getVehicle',{carId:'00002'}).photos.length,1);
    assert.equal(mock.okay('getVehicle',{carId:'00001'}).photos.length,1);
    passed('switching cars clears unsubmitted photos after confirmation and keeps their Word counts separate');
    await selectCar(cp,'00001'); await queue(cp,[a],1);
    await cp.evaluate(key => sessionStorage.setItem('vehicle-photo-key',key),mock.member);
    await cp.reload(); await idle(cp); await selectCar(cp,'00001');
    assert.equal((await state(cp)).queueCount,0);
    passed('a different member on the same browser cannot inherit another member pending draft');
    const beforeTrash=mock.okay('getVehicle',{carId:'00001'});
    cp.removeAllListeners('dialog'); cp.once('dialog',dialog=>dialog.dismiss());
    await cp.locator('#delete-vehicle-button').click(); await idle(cp);
    assert.equal((await state(cp)).carId,'00001');
    assert.equal(mock.okay('listDeletedVehicles',{},mock.member).vehicles.length,0);
    cp.on('dialog',dialog=>dialog.accept());
    passed('canceling deletion leaves the selected vehicle and its photos intact');
    await queue(cp,[b],1);
    await cp.locator('#delete-vehicle-button').click(); await idle(cp);
    assert.equal((await state(cp)).carId,''); assert.equal((await state(cp)).queueCount,0);
    assert.equal(mock.api('getVehicle',{carId:'00001'},mock.member).error.code,'VEHICLE_DELETED');
    assert.equal(mock.okay('listDeletedVehicles',{},mock.member).vehicles.length,1);
    await cp.locator('#open-trash-button').click(); await idle(cp);
    assert.equal(await cp.locator('#trash-dialog').evaluate(dialog=>dialog.open),true);
    assert.equal(await cp.locator('.trash-restore').isEnabled(),true);
    passed('whole-vehicle deletion clears the selected data and pending queue and survives a lost response without duplicate trash entries');
    await cp.locator('.trash-restore').click(); await idle(cp);
    assert.equal((await state(cp)).carId,'00001'); assert.equal((await state(cp)).queueCount,0);
    assert.equal(mock.okay('getVehicle',{carId:'00001'}).photos.length,beforeTrash.photos.length);
    assert.ok(mock.okay('getVehicle',{carId:'00001'}).editGeneration);
    passed('restoring a deleted vehicle restores its uploaded photos and keeps old pending drafts out');
    await cp.locator('#delete-vehicle-button').click(); await idle(cp);
    await cp.locator('#import-word-button').click();
    await cp.locator('#import-input').setInputFiles({name:'00001.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(fixture,'base64')});
    await idle(cp); await cp.locator('[data-close-dialog="settings-dialog"]').click();
    assert.equal((await state(cp)).carId,'00001');
    assert.equal(mock.okay('getVehicle',{carId:'00001'}).photos.length,0);
    await cp.locator('#open-trash-button').click(); await idle(cp);
    assert.equal(await cp.locator('.trash-restore:enabled').count(),0);
    await cp.locator('[data-close-dialog="trash-dialog"]').click();
    passed('reimporting the same Word after deletion starts clean and prevents trash restore from overwriting an active car');
    await cloud.close(); assert.deepEqual(errors,[]);
    passed('no unhandled browser errors');
    process.stdout.write(JSON.stringify({passed:report.length,realCloudTested:false,wordFilesWritten:0})+'\n');
  } finally { await browser.close(); }
})().catch(error => { console.error(error.stack || error); process.exitCode=1; });
async function completeDuplicate(page) {
  await page.locator('#submit-batch').click(); await idle(page);
  assert.equal((await state(page)).queueCount,0);
  assert.match(await page.locator('#message-text').textContent(),/沒有重複新增/);
}
