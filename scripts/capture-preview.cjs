const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(path.resolve(path.dirname(process.execPath),'../node_modules/playwright'));
(async () => {
  const browser = await chromium.launch({executablePath:'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe',headless:true});
  try {
    const page = await browser.newPage({viewport:{width:390,height:844},serviceWorkers:'block'});
    await page.goto('http://127.0.0.1:8765/');
    const icons = await page.evaluate(async () => {
      const source = await (await fetch('./icons.svg')).text();
      const url = URL.createObjectURL(new Blob([source], {type:'image/svg+xml'}));
      const image = new Image(); image.src = url; await image.decode();
      const result = {};
      for (const size of [180,192,512]) {
        const canvas = document.createElement('canvas'); canvas.width = canvas.height = size;
        const ctx = canvas.getContext('2d'); ctx.fillStyle='#087c78'; ctx.fillRect(0,0,size,size); ctx.drawImage(image,0,0,size,size);
        result[size] = canvas.toDataURL('image/png').split(',')[1];
      }
      URL.revokeObjectURL(url); return result;
    });
    for (const [size,data] of Object.entries(icons)) fs.writeFileSync(path.resolve(__dirname,'../dist/icon-'+size+'.png'),Buffer.from(data,'base64'));
    await page.locator('#demo-button').click(); await page.waitForFunction(() => VehiclePhotoApp.getState().carId==='00001' && !VehiclePhotoApp.getState().busy);
    const dir = path.resolve(__dirname,'../../../tmp/vehicle-photo-web'); fs.mkdirSync(dir,{recursive:true});
    await page.screenshot({path:path.join(dir,'mobile.png'),fullPage:true});
    await page.setViewportSize({width:1360,height:950}); await page.screenshot({path:path.join(dir,'desktop.png'),fullPage:true});
    process.stdout.write('Icons and local demo screenshots saved.\n');
  } finally { await browser.close(); }
})().catch(error=>{console.error(error);process.exitCode=1;});
