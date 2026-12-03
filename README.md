# 維修照片紀錄網頁

手機、平板、電腦都可使用。同一份預填 Word，每個維修項目占一列，照片依「車號 → 項目 → 維修前／中／後」填入原本的格子。車頭照片另有入口。

## 目前狀態

GitHub Pages 已發布：[開啟維修照片網站](https://wsf10755005-ux.github.io/vehicle-photo/)。同事直接開啟管理員私下提供的專用連結即可使用，不用填網址或金鑰；畫面不提供體驗示範入口。

Google 後端已更新，管理員連線、車輛清單與建立一般成員連結已實測成功，目前為 0 輛車。正式手機照片上傳、預覽與缺照檢查可在匯入預填 Word 後驗收。

本專案不含公司 Word、照片、真實車籍、金鑰或 Google 帳戶資料。Word 預覽是在記憶體中產生，只有使用者按「下載 Word」才會下載檔案。

## 日常操作

1. 管理員先在 Word 填好單位、裝備名稱、申請單編號、裝備序號（車牌）、裝備駐地、類別及每列維修零件項目，照片格留空，另存 `.docx`。
2. 檔名改成車號，例如 `60602.docx`；Word 內車牌要與檔名一致。每份文件對應一台車，檔名不要放兩個不同車號。
3. 管理員開啟自己保存的「管理員入口.html」，在管理頁匯入 Word。程式讀取各列項目，建立共用清單；不用再另外維護 Excel 對照表。
4. 同事開啟自己的專用連結後選車號，可先選項目、階段再加入照片，也可先加入多張再選。照片能分次加入，全部準備好按一次「完成這批」。同一批只對應一個項目與階段。
5. 完成後自動顯示文件預覽，按「下載 Word」取得成品。只有完成的批次會計入缺照檢查，待傳照片不會被誤算成已完成。
6. 「缺照檢查」列出每個項目缺少的前、中、後照片；點其中一列即可切到該項目和階段。車頭照也會檢查。

同名項目用不同列 ID 區分。多張照片會排列在同一項目的照片格，格子不夠時增加續列；不會要求每張照片個別確認。預覽由瀏覽器排版，可能與 Microsoft Word 略有差異，正式交件前仍以下載後的 Word 為準。

## 照片大小與斷線

新照片會先等比例縮至最長邊 1280 像素，轉成 JPEG，品質 75。可在設定選擇提亮 10%；只影響之後加入的照片，不會改動手機或電腦原檔。Word 內依格子寬度等比例放入，單張高度最多 4.2 cm，避免表格截圖；這是新的照片證明文件版型。

每批最多 200 張，可分多批完成。辨識手機瀏覽器可開啟的圖片；遇到不支援的 HEIC 請先用手機轉成 JPEG。原檔大於 50 MB 或超過 8000 萬像素會請使用者先縮小。

尚未完成的照片會暫存在這台瀏覽器，意外重開可恢復。請不要在完成前清除網站資料；無痕模式或儲存空間不足可能無法保存草稿。開始上傳後，批次的車號、項目和階段固定，重試沿用相同照片 ID。公司更新 Word 時會保留待傳照片，要求重新選擇新版本的項目，避免混用舊版格子。

## 既有 Google 後端更新一次

詳細操作在 [Google 設定說明](apps-script/README.md)。由既有 Apps Script 專案擁有者操作，不用重建資料庫：

1. 雙擊資料夾內的「複製Google後端更新.cmd」，把最新 `apps-script/Code.gs` 全文複製到剪貼簿。
2. 打開 <https://script.google.com/> 的原專案，將原程式內容全選、貼上並儲存；保留原有指令碼屬性、Drive 資料夾、Sheets 與金鑰，不用再執行 `setupWorkspace`。
3. 選「部署 → 管理部署 → 編輯鉛筆」，版本選「新增版本」後部署。沿用目前部署和原 `/exec` 網址，執行身分維持自己，存取者維持任何人。
4. 開啟桌面另行保存的「管理員入口.html」，在管理頁填同事名稱，按「建立同事連結」，私下將網站產生的連結傳給本人。
5. 同事直接開啟連結即可使用，此裝置會記住登入。換手機、換瀏覽器或清除網站資料後，再開自己的連結即可。

原 Word、照片、車籍與項目存在私人 Google Drive／Sheets。GitHub 僅放靜態程式及公開後端網址，`dist/config.js` 不包含登入憑證。成員不需要管理員的 Google 密碼，也不需直接共享 Drive 資料夾。

「管理員入口.html」含私人管理員憑證，只由管理員保存，不包含在專案、ZIP 或 GitHub；給同事的是網站產生的成員連結，不是這個 HTML。成員連結也含登入憑證，請私下交付，不要公開或放入公開 QR code。連結的 fragment（`#join=…`）會在進入頁面時立即從網址列清除，但原始連結在撤銷前仍可登入。持有有效連結的人可以使用本工作區所有車輛資料。

## GitHub Pages 發布

1. 建立專用 Public 儲存庫，例如 `vehicle-photo`，預設分支使用 `main`。只上傳本專案的程式，不要拖入公司照片、Word、Excel 或任何金鑰。
2. 把這個專案的檔案放在儲存庫根目錄；包含 `.github/workflows/pages.yml`。不要把整個專案再包進第二層資料夾。
3. 儲存庫的 Settings → Pages → Source 選擇 **GitHub Actions**。
4. 執行 `Publish photo tool` 工作流程。完成後，Pages 會顯示網站網址，通常是 `https://帳號.github.io/儲存庫名稱/`。
5. 用 Android Chrome 和 iPhone Safari 開啟，依 [實際驗收清單](apps-script/QA.md) 測試：兩個成員、兩台車、多張照片、斷線重試、Word 預覽、缺照檢查。通過後再分享給同事。

手機可用瀏覽器「加入主畫面」，以獨立視窗啟動；不用上架 App Store 或 Google Play。iPhone 在 Safari 的分享選單操作。更新程式後，已開啟的頁面會顯示更新提示。

## 免費範圍

不用付費 API、不用 AI、不用綁定信用卡。GitHub Free 的 Pages 可用於 Public 儲存庫；Google 個人免費空間目前最高 15 GB，與 Drive、Gmail、Google Photos 等服務共用。Apps Script 也有執行與每日配額，額滿可能停止，並非無限量。這套程式不會自動購買額度。

- [GitHub Pages 免費方案與部署](https://docs.github.com/en/pages/getting-started-with-github-pages/using-custom-workflows-with-github-pages)
- [Google 儲存空間](https://support.google.com/drive/answer/6374270?hl=zh-Hant)
- [Apps Script 配額](https://developers.google.com/apps-script/guides/services/quotas)

## 本機預覽與維護

日常使用直接開啟自己的私人入口或成員專用連結，不用安裝 Node.js。開發維護時可在本資料夾執行 `npm start`，用瀏覽器開啟 `http://127.0.0.1:8765/` 檢查畫面，不用安裝 npm 套件。此位址只供這台電腦維護預覽，不是交給同事的共用網址。

也可雙擊 `開啟本機預覽.cmd`，它會尋找 Node.js 或這台電腦 Codex 隨附的 Node.js。不要直接雙擊 `dist/index.html`，瀏覽器的檔案模式不支援完整功能。

- 畫面及文字：`dist/index.html`、`dist/styles.css`、`dist/ui.js`
- 選車、照片壓縮、批次與草稿：`dist/main.js`
- 公開後端服務網址：`dist/config.js`（不可放登入憑證）
- 共用 API 與瀏覽器暫存：`dist/data.js`
- Word 表格辨識、填圖與續列：`dist/word-engine.js`
- Google Drive／Sheets、權限與批次：`apps-script/Code.gs`
- 網站快取版本：修改靜態檔後也調整 `dist/sw.js` 的 `CACHE_NAME`

換新的 Word 版型時，先保留「維修零件項目」「維修前」「維修中」「維修後」「車頭照片」等表頭及每項一列的結構。調整欄寬、文字格式、公司預填資料後，以車號命名重新匯入，會建立新版本；舊版照片保留在 Google，不會自動套到新版本。大幅改成不同表格結構時，需要一起修改 Word 辨識規則，無法保證任何版型都能自動辨識。

## 驗證紀錄

2026-12-03：後端模擬 16 項、Word 引擎瀏覽器測試 20 項、手機與共用 API 整合 16 項通過。包含新裝置專用連結登入、自動使用固定後端、清除 fragment、重新開啟免設定及一般成員看不到技術表單。測試 Word 只在記憶體中產生，未輸出公司成品。另已實測既有 Google 後端的 `ping`、`listVehicles` 成功，目前為 0 輛車；管理員與同事的正式自動登入及重新開啟已驗證。

後端測試：`npm test`。整合測試：先 `npm start`，另開終端執行 `node scripts/e2e.cjs`，需 Playwright、pngjs 及 Edge；它使用本機 Google 模擬器。第三方前端函式庫隨附在 `dist/vendor/`，版本及授權放在同一資料夾，執行時不依賴 CDN。
