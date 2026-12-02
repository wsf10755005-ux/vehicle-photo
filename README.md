# 維修照片紀錄網頁

手機、平板、電腦都可使用。同一份預填 Word，每個維修項目占一列，照片依「車號 → 項目 → 維修前／中／後」填入原本的格子。車頭照片另有入口。

## 目前狀態

GitHub Pages 已發布：[開啟維修照片網站](https://wsf10755005-ux.github.io/vehicle-photo/)，可以先按「體驗示範」。網頁、Word 填圖、預覽、缺照檢查及 Google Apps Script 後端已完成本機測試。Google 共用後端仍須由管理員完成下方的一次性設定，正式跨裝置連線尚待驗收。本機示範資料只留在這個瀏覽器，不會上傳至共用資料庫。

本專案不含公司 Word、照片、真實車籍、金鑰或 Google 帳戶資料。Word 預覽是在記憶體中產生，只有使用者按「下載 Word」才會下載檔案。

## 日常操作

1. 管理員先在 Word 填好單位、裝備名稱、申請單編號、裝備序號（車牌）、裝備駐地、類別及每列維修零件項目，照片格留空，另存 `.docx`。
2. 檔名改成車號，例如 `60602.docx`；Word 內車牌要與檔名一致。每份文件對應一台車，檔名不要放兩個不同車號。
3. 管理員在網頁「設定／匯入文件」匯入。程式讀取各列項目，建立共用清單；不用再另外維護 Excel 對照表。
4. 同事選車號，可先選項目、階段再加入照片，也可先加入多張再選。照片能分次加入，全部準備好按一次「完成這批」。同一批只對應一個項目與階段。
5. 完成後自動顯示文件預覽，按「下載 Word」取得成品。只有完成的批次會計入缺照檢查，待傳照片不會被誤算成已完成。
6. 「缺照檢查」列出每個項目缺少的前、中、後照片；點其中一列即可切到該項目和階段。車頭照也會檢查。

同名項目用不同列 ID 區分。多張照片會排列在同一項目的照片格，格子不夠時增加續列；不會要求每張照片個別確認。預覽由瀏覽器排版，可能與 Microsoft Word 略有差異，正式交件前仍以下載後的 Word 為準。

## 照片大小與斷線

新照片會先等比例縮至最長邊 1280 像素，轉成 JPEG，品質 75。可在設定選擇提亮 10%；只影響之後加入的照片，不會改動手機或電腦原檔。Word 內依格子寬度等比例放入，單張高度最多 4.2 cm，避免表格截圖；這是新的照片證明文件版型。

每批最多 200 張，可分多批完成。辨識手機瀏覽器可開啟的圖片；遇到不支援的 HEIC 請先用手機轉成 JPEG。原檔大於 50 MB 或超過 8000 萬像素會請使用者先縮小。

尚未完成的照片會暫存在這台瀏覽器，意外重開可恢復。請不要在完成前清除網站資料；無痕模式或儲存空間不足可能無法保存草稿。開始上傳後，批次的車號、項目和階段固定，重試沿用相同照片 ID。公司更新 Word 時會保留待傳照片，要求重新選擇新版本的項目，避免混用舊版格子。

## 一次性 Google 設定

詳細操作在 [Google 設定說明](apps-script/README.md)。這個步驟由 Google 帳戶擁有者操作：

1. 打開 <https://script.google.com/>，新增專案，把 `apps-script/Code.gs` 內容貼入編輯器並儲存。
2. 選擇 `setupWorkspace` 執行並授權，建立專用私人 Drive 資料夾及 Sheets 資料庫。從執行記錄保存首次顯示的 `adminKey`，不要公開。
3. 部署為「網頁應用程式」；執行身分選自己，存取者選「任何人」。若公司帳戶政策不提供此選項，需要由管理員允許或使用允許部署的帳戶。
4. 複製 `/exec` 部署網址，在本工具設定輸入網址及管理員金鑰，按「儲存並連線」。金鑰只填在網頁設定，不要貼在 GitHub、文件或聊天。
5. 在指令碼屬性設定 `NEW_MEMBER_NAME` 及 `NEW_MEMBER_ROLE=member`，執行 `createMemberKey`，為每位同事建立獨立金鑰。每人輸入同一網址及自己的金鑰即可共用。

原 Word、照片、車籍與項目存在私人 Google Drive／Sheets。GitHub 僅放靜態程式。成員沒有管理員的 Google 密碼，也不需要直接共享 Drive 資料夾；擁有有效成員金鑰即可讀取本工作區所有車輛。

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

已安裝 Node.js 時，在本資料夾執行 `npm start`，用瀏覽器開啟 `http://127.0.0.1:8765/`，按「體驗示範」。不用安裝 npm 套件。這個位址只供這台電腦預覽；正式手機共用請用部署後的 HTTPS 網址。

也可雙擊 `開啟本機預覽.cmd`，它會尋找 Node.js 或這台電腦 Codex 隨附的 Node.js。不要直接雙擊 `dist/index.html`，瀏覽器的檔案模式不支援完整功能。

- 畫面及文字：`dist/index.html`、`dist/styles.css`、`dist/ui.js`
- 選車、照片壓縮、批次與草稿：`dist/main.js`
- 共用 API 與本機示範儲存：`dist/data.js`
- Word 表格辨識、填圖與續列：`dist/word-engine.js`
- Google Drive／Sheets、權限與批次：`apps-script/Code.gs`
- 網站快取版本：修改靜態檔後也調整 `dist/sw.js` 的 `CACHE_NAME`

換新的 Word 版型時，先保留「維修零件項目」「維修前」「維修中」「維修後」「車頭照片」等表頭及每項一列的結構。調整欄寬、文字格式、公司預填資料後，以車號命名重新匯入，會建立新版本；舊版照片保留在 Google，不會自動套到新版本。大幅改成不同表格結構時，需要一起修改 Word 辨識規則，無法保證任何版型都能自動辨識。

## 驗證紀錄

2026-12-03：後端模擬 13 項、Word 引擎瀏覽器測試 20 項、手機與共用 API 整合 13 項通過。測試 Word 只在記憶體中產生，未輸出公司成品，未連接真實 Google 後端。

後端測試：`npm test`。整合測試：先 `npm start`，另開終端執行 `node scripts/e2e.cjs`，需 Playwright、pngjs 及 Edge；它使用本機 Google 模擬器。第三方前端函式庫隨附在 `dist/vendor/`，版本及授權放在同一資料夾，執行時不依賴 CDN。
