# 維修照片 Google Apps Script 後端設定

此後端讓多人用手機共用維修照片。GitHub Pages 只放網頁程式；原始 Word、照片與資料庫放在工作區擁有者的私人 Google Drive。任何有效共用連結使用者都可在主畫面按「匯入 Word」，建立車號與維修項目，再依項目上傳多張照片，整批完成後才納入盤點。

**網站已發布，既有 Google 後端的管理員連線、車輛清單及建立一般成員連結已實測成功。** 本次調整為 `member`、`admin` 均可匯入 Word，需要管理員再將既有 Apps Script 部署新版本一次。正式手機照片操作可在匯入預填 Word 後驗收，沒有上傳公司 Word 或照片。

同事不用填寫後端網址或金鑰，也沒有體驗示範入口。公開後端網址由 `dist/config.js` 提供；所有同事開啟同一個共用連結即可登入、匯入 Word 並整理照片，此裝置會記住登入。

2026-12-04：後端模擬 33 項、Word 引擎瀏覽器測試 23 項、手機與共用 API 整合 20 項通過。這些測試不會取代更新正式部署後的照片操作驗收。

## 費用與容量

程式不使用付費 API，不需要啟用計費或綁定信用卡。免費 Google 個人帳戶目前有最多 15 GB，與 Drive、Gmail 及 Google Photos 等服務共用；已有郵件與照片會占用額度。[Google 儲存空間說明](https://support.google.com/drive/answer/6374270)

Apps Script 有每日及同時執行配額，單次執行目前上限為 6 分鐘，超額可能停止服務；配額可能調整，這不是不限量服務。[Google Apps Script 配額](https://developers.google.com/apps-script/guides/services/quotas)

本工具限制每份 Word 10 MiB、每張 JPEG 或 PNG 3 MiB、每批最多 200 張、每份 Word 最多 500 個項目。手機前端應先縮圖，照片上傳及下載同時最多 2 張。Base64 比檔案本體約多三分之一資料量，因此每次只傳一個檔案，使用者選取一批照片後只需按一次完成。

## 既有工作區：管理員更新一次

1. 雙擊專案資料夾的「複製Google後端更新.cmd」，將最新 `apps-script/Code.gs` 全文複製到剪貼簿。
2. 用工作區擁有者的 Google 帳戶開啟 [Apps Script](https://script.google.com/) 的原專案，將原程式全選、貼上並儲存；不要新建第二套工作區。
3. 保留指令碼屬性，包括 `ROOT_FOLDER_ID`、`DB_SHEET_ID`、`MEMBER_…`，以及原本的 Drive 資料夾、Sheets 和金鑰。這次不用重新執行 `setupWorkspace`。
4. 選「部署 → 管理部署 → 編輯鉛筆」，版本選「新增版本」後部署。沿用原部署與 `/exec` 網址，執行身分維持「自己」，存取者維持「任何人（含未登入者）」。
5. 所有人沿用原本同一個共用連結，即可從主畫面按「匯入 Word」，不用每人建立連結或輸入連線設定。
6. 依 `QA.md` 完成 Android Chrome 與 iPhone Safari 的匯入 Word、多張照片及文件操作驗收後再日常使用。

這次更新不會重建資料庫或更換原金鑰。請勿手動改試算表欄名、排序或刪除資料列。

## 建立成員專用連結與撤銷

大家使用同一個共用成員連結即可。個別成員連結是管理員可選功能，適合需要分開記錄與撤銷時使用，不是同事的使用前提。連結內含本工具的登入憑證，**不是 Google 密碼**。

1. 管理員透過自己的私人入口登入，在管理頁按「建立同事連結」。前端使用 Web Crypto 產生隨機 32 位元組金鑰，再以 `provisionMember` 註冊；只有已驗證的 `admin` 可以呼叫。
2. `provisionMember` 固定建立 `member`，只保存金鑰 SHA-256 雜湊，不回傳或記錄原始金鑰。一般成員可以匯入或更新 Word、查看共用資料、上傳並完成自己的批次；只有建立其他成員連結仍限 `admin`。
3. 管理員私下交付網站產生的 `#join=…` 專用連結。前端進入頁面時立即清除 fragment，再連線並在此裝置記住登入；換裝置或清除網站資料後，重新開啟自己的原連結即可。
4. 撤銷時，在 Apps Script 執行 `listMemberHashes` 找出該人的 `memberHash`，把雜湊填入 `REVOKE_MEMBER_HASH`，再執行 `revokeMemberKey`。撤銷立即生效，不需重新部署；原連結及裝置儲存的憑證均無法再通過驗證，已完成照片保留。

「管理員入口.html」含私人管理員憑證，另存桌面，不包含在專案、ZIP 或 GitHub；只能由管理員自己保存。給同事的是網站產生的成員連結，不是這個私人 HTML。成員連結也請私下交付，不要公開或放入公開 QR code。持有有效連結的人可使用本工作區所有車輛資料，原始連結在被撤銷前可以重複登入。

`ScriptProperties` 的成員資料形如 `MEMBER_<SHA256雜湊> => {"name":"阿明","role":"member"}`，不保存原始金鑰。fragment 不會作為 GitHub 的 HTTP 請求路徑或查詢參數傳送；API 認證仍放在 POST 本文。網址列清除 fragment 不代表原始連結失效。不要將私人入口、原始連結或金鑰放進公開程式、一般查詢參數或錯誤回報。HTTP 記錄僅包含 `requestId` 與錯誤碼，不記錄請求內容或照片。

維護用的 `createMemberKey` 仍可由 Apps Script 編輯器執行：設定 `NEW_MEMBER_NAME`、`NEW_MEMBER_ROLE=member` 後執行，記錄欄位為 `memberKey`。這是備用管理方式，不是同事日常操作。建立全新工作區時才執行 `setupWorkspace`；首次顯示的管理員憑證欄位是 `adminKey`，不是 `adminMemberHash`、資料夾 ID 或試算表 ID。

## 發布 Web App 並連接網頁

既有工作區按上方步驟更新原部署即可。新建或移轉工作區時，完整設定如下：

1. Apps Script 選「部署」→「新增部署」→「網頁應用程式」。
2. 「執行身分」選自己。「誰可以存取」選可讓未登入成員存取的「任何人」。這會開放 API 入口，API 內仍要求成員金鑰；Google Workspace 管理政策可能不提供此選項。[Google Web App 部署與執行身分](https://developers.google.com/apps-script/guides/web)
3. 將以 `/exec` 結尾的部署網址填入 `dist/config.js` 的 `backendUrl`，只放公開服務網址，不放登入憑證。不要使用僅開發者可用的 `/dev` 網址。管理員入口另外保存，不放到網站或下載包。
4. 管理員登入後確認 `ping` 的姓名、`role` 與 `mode: "shared"`。部署更新程式後，需在「管理部署」選擇新版本；沿用原部署可維持原網址。
5. 按 `QA.md` 在 Android Chrome 與 iPhone Safari 完成實際驗收後，才交給其他人日常使用。

Apps Script `ContentService` 官方說明要求 HTTP 客戶端追蹤到 `script.googleusercontent.com` 的一次性重新導向。[Google Content Service 重新導向](https://developers.google.com/apps-script/guides/content#redirects)

此實作以 `text/plain;charset=UTF-8` 的 JSON POST，避免 `application/json` 或自訂認證標頭引發 CORS 預檢；`text/plain` 在符合條件時屬於 CORS 安全請求標頭。[Fetch 標準](https://fetch.spec.whatwg.org/#cors-safelisted-request-header) **避免預檢不代表所有瀏覽器都一定可讀取重新導向後的回應。** 手機、部署權限及 Google 實際回應仍需上述實機測試。不要用 `mode: 'no-cors'`，那會得到無法讀取的回應，可能讓上傳已成功卻誤判失敗。若回應遺失，必須沿用原 `batchId` 與 `photoId` 重試，避免新增重複照片。

## HTTP API

所有 API 都用 POST，不把金鑰或檔案 ID 放到 API URL。私人入口的 fragment 僅由前端取得，隨即從網址列清除：

```js
// endpoint 由公開 config 提供；accessKey 來自私人入口或此裝置，不寫入公開程式。
async function callApi(endpoint, accessKey, action, payload = {}) {
  const requestId = crypto.randomUUID();
  const response = await fetch(endpoint, {
    method: 'POST',
    mode: 'cors',
    credentials: 'omit',
    redirect: 'follow',
    headers: { 'Content-Type': 'text/plain;charset=UTF-8' },
    body: JSON.stringify({ action, accessKey, requestId, payload })
  });
  const result = await response.json();
  if (!result.ok) throw new Error(`${result.error.code}: ${result.error.message}`);
  return result.data;
}
```

成功格式：`{ok:true, requestId, data}`。失敗格式：`{ok:false, requestId, error:{code,message}}`。Google 基礎設施可能直接回傳 HTML 或網路錯誤，因此前端也要捕捉 JSON 解析、逾時及斷線；不要單靠 HTTP 200 判斷成功。`requestId` 用於追蹤，持久化的重試去重使用原檔 SHA256、`batchId` 與 `photoId`。

| action | payload | data 主要內容 |
| --- | --- | --- |
| `ping` | `{}` | `userName, role, mode, apiVersion, limits` |
| `provisionMember` | `{name,memberKey}` | `{userName,role:'member',memberHash,alreadyExists}`；僅 admin，固定建立一般成員，不回傳原始金鑰 |
| `listVehicles` | `{}` | `{vehicles:[{carId,version,templateVersion,filename,itemCount,updatedAt}]}` |
| `importTemplate` | `{carId,filename,docxBase64,inspection}` | 最新 `getVehicle` 資料，另含 `importedVersion,alreadyExists`；member、admin 均可呼叫 |
| `getVehicle` | `{carId,version?}` | `carId,version,templateVersion,filename,inspection,items,photos,counts`；未指定版本取最新 |
| `getTemplate` | `{carId,version?}` | `filename,mime,sha256,docxBase64`；一次只回一份 Word |
| `beginBatch` | `{carId,version,itemId,stage,count,batchId}` | `batchId,state,committed,expectedCount,uploadedCount,photos` |
| `uploadPhoto` | `{batchId,photoId,filename,mime,base64,width,height,sha256}` | `{photo,alreadyExists}` |
| `commitBatch` | `{batchId}` | 批次狀態；重複提交不重複新增 |
| `listPhotos` | `{carId,version?}` | `{carId,version,photos}`，只有已整批完成的 metadata |
| `getPhoto` | `{photoId,carId?,version?}` | `{base64,mime,width,height,name,filename,photo}`；只有已完成照片可讀取 |
| `audit` | `{carId,version?}` | `items[].counts, items[].missing, missing, vehicleFrontCount,totalPhotos,complete` |

車號取 Word 檔名：先移除 `.docx`、NFKC 正規化、去頭尾空白；蒐集獨立 5 位數的不同值，只有一個不同值時取該值（同車號重複出現仍接受）；有兩個以上不同值則拒絕；沒有 5 位數時取整個檔名 stem。比較時轉大寫。例：`12345_維修.docx` → `12345`，`ABC-1234.docx` → `ABC-1234`。`payload.carId`（有提供時）、`inspection.carId` 必須與結果相同，不以 Word 內文的車號替代檔名身份。

`inspection` 由前端解析 Word，後端保存完整結構，不改動 Word 檔案：

```js
{
  carId: '12345',
  items: [{
    id: 't0-r4', title: '更換零件', tableIndex: 0, rowIndex: 4,
    stageCells: { 前: 2, 中: 3, 後: 4 }
  }],
  headSlots: [{ tableIndex: 0, rowIndex: 1, cellIndex: 2 }],
  metadata: { unit: '', equipment: '', applicationNo: '', serial: '',
    location: '', category: '', blankItemRows: [] },
  warnings: []
}
```

一個 `items[]` 代表 Word 的一個維修項目列；不按格子數量拆項目。`stage` 正式值為 `前`、`中`、`後`、`車頭`。車頭批次的 `itemId` 傳空字串或 `__vehicle__`，後端統一為 `__vehicle__`。為兼容舊端，也接受「維修前／中／後」及「施工前／中／後」，但回傳正式值。

使用者選好多張後，前端一次處理整批：

```js
const batchId = crypto.randomUUID(); // 保存在本次重試狀態，失敗不換 ID
await callApi(url, key, 'beginBatch', {
  carId: '12345', version: 1, itemId: 't0-r4', stage: '前', count: selected.length, batchId
});
// 每個 selected 的 photoId 也要固定；sha256 是實際壓縮後位元組的 SHA-256 hex。
for (const photo of selected) {
  await callApi(url, key, 'uploadPhoto', { batchId, ...photo });
}
await callApi(url, key, 'commitBatch', { batchId });
// 完成後重新 getVehicle，即可取得同事跨裝置上傳的已完成照片。
```

只有建立批次的同一把成員金鑰可續傳或完成該批；全體有效成員可查看已完成照片。`UPLOAD_BUSY` 表示相同照片仍在處理，稍後用相同 ID 重試；`VERSION_CONFLICT` 表示已有新版 Word，需重新載入並選擇正確項目，不能自動把舊版照片轉到新列。

## 資料一致性與維護

試算表含 `Cars`、`Templates`、`Items`、`Batches`、`Photos` 五張表。原始 Word、照片只存 Drive。`Cars` 是索引，最新版本以 `Templates.state=READY` 的最高版本為準。

相同車號且 Word 原始位元組 SHA256 相同時沿用既有範本；不同位元組建立新版本，所有照片按車號、版本、項目及階段隔離。重匯入較舊且已有的 Word 不會把最新版本退回；回傳的 `importedVersion` 可能較舊，介面仍取得最新車輛資料。後端保存已登入使用者提交的 Word 解析結果，不在 Apps Script 再次解壓驗證項目；實際 Word 列定位由前端解析器驗收。

照片先保留 `UPLOADING` 記錄，Drive 寫入完成且上傳 token 相符後轉 `READY`；整批達到原先照片數量才轉 `COMMITTED`。只有 COMMITTED 批次的 READY 照片可見，未完成的照片不會減少缺漏數。metadata 更新有 Script Lock，慢速照片寫入在鎖外進行；過期的保留可由相同 photoId 接替，未被 metadata 引用的競爭重複檔案只會清理該次執行自己建立的檔案。

容量檢查會預留同時處理中的照片與 1 MiB 緩衝，但 Google 儲存用量更新或其他程式上傳仍可能使實際寫入失敗，重試時以後端回應為準。一般錯誤不暴露 Google 原始例外、檔案 ID 或金鑰。

中途關閉手機的 PENDING 批次與原始檔會保留，方便相同成員金鑰續傳，不會自動刪除。若需清理，管理員先備份、確認沒有手機還在續傳，再依 `batchId` 在私人 Drive 與試算表處理。車輛資料可透過網頁回收桶刪除與復原，所有操作都需要有效的共用連結。若服務異常留下未被引用的私人檔案，管理員可從執行時間與檔名比對回復；不會因清理讀取失敗而刪除可能已完成的檔案。


## 車輛回收桶

選車號後按「刪除此車資料」，確認後整台車的匯入文件、項目與已上傳照片會移至工具回收桶。使用「回收桶 → 復原」可取回；同車號已有新資料時會阻擋覆蓋。刪除後重新匯入同一份 Word 會建立乾淨資料，舊照片保留在回收桶而不混入新版本。回收桶保留備份，因此不會釋放 Drive 空間。

- `deleteVehicle`：`{carId,version,confirmCarId,operationId}`，版本及車號必須吻合，重試沿用 operationId。
- `listDeletedVehicles`：取得可復原的車輛清單及 canRestore 狀態。
- `restoreVehicle`：`{trashId}`，相同復原操作支援冪等重試。

所有已連線成員皆可操作回收桶。原始共用資料夾的文件由 Google Drive 另行管理。
