# 維修照片 Google Apps Script 後端設定

此後端讓多人用手機共用維修照片。GitHub Pages 只放網頁程式；原始 Word、照片與資料庫放在管理員自己的私人 Google Drive。管理員匯入已預填 Word，成員依同一份 Word 的項目上傳照片，整批完成後才納入盤點。

**目前是可檢查的程式碼與本機模擬測試版本，尚未建立任何真實雲端資料夾或試算表、上傳檔案、建立部署，亦未實測 GitHub Pages 到 Apps Script 的手機跨來源連線。** 以下雲端步驟由管理員確認後親自執行。

## 費用與容量

程式不使用付費 API，不需要啟用計費或綁定信用卡。免費 Google 個人帳戶目前有最多 15 GB，與 Drive、Gmail 及 Google Photos 等服務共用；已有郵件與照片會占用額度。[Google 儲存空間說明](https://support.google.com/drive/answer/6374270)

Apps Script 有每日及同時執行配額，單次執行目前上限為 6 分鐘，超額可能停止服務；配額可能調整，這不是不限量服務。[Google Apps Script 配額](https://developers.google.com/apps-script/guides/services/quotas)

本工具限制每份 Word 10 MiB、每張 JPEG 或 PNG 3 MiB、每批最多 200 張、每份 Word 最多 500 個項目。手機前端應先縮圖，照片上傳及下載同時最多 2 張。Base64 比檔案本體約多三分之一資料量，因此每次只傳一個檔案，使用者選取一批照片後只需按一次完成。

## 管理員首次設定

1. 用自己的 Google 帳戶開啟 [Apps Script](https://script.google.com/)，建立獨立專案，將本資料夾的 `Code.gs` 複製進編輯器並儲存。使用 V8 執行階段。
2. 專案設定的「指令碼屬性」可先填 `ADMIN_NAME`，例如管理員姓名。不要填 Google 密碼，也不要把成員金鑰放入程式碼。
3. 在編輯器選擇 `setupWorkspace`，按「執行」。只有這個手動步驟會向 Google 要求 Drive、Sheets OAuth 授權，並建立一個私人資料夾與一份私人試算表。請確認是自己的專案及帳戶後再授權。
4. 首次成功的執行記錄會列出 `adminKey`、`adminMemberHash`、`rootFolderId`、`dbSheetId`。把 `adminKey` 複製到自己的密碼管理器；它只在產生時顯示，伺服器只保存雜湊。執行記錄仍可能保存原始產生結果，因此不要分享此 Apps Script 專案的編輯權限或金鑰截圖。
5. 檢查 Drive 資料夾與試算表的共用權限為「受限制」，且沒有其他編輯者、檢視者。程式不會開啟「知道連結的任何人」分享。程式屬性會自動寫入 `ROOT_FOLDER_ID` 與 `DB_SHEET_ID`；再次執行會沿用，不會重建或重發既有管理員金鑰。

若已有空白的私人資料夾與試算表，可在步驟 3 之前先填它們的 `ROOT_FOLDER_ID`、`DB_SHEET_ID`；`setupWorkspace` 會建立需要的工作表。請使用專用試算表，勿手動改欄名、排序或刪除資料列。

## 為成員建立與撤銷金鑰

每人用獨立金鑰，才能記錄上傳者並單獨撤銷。金鑰是本工具的存取憑證，**不是 Google 密碼**；成員無需知道管理員的 Google 密碼。

1. 管理員在指令碼屬性填 `NEW_MEMBER_NAME`，例如「阿明」，並填 `NEW_MEMBER_ROLE` 為 `member`。
2. 在編輯器手動執行 `createMemberKey`，從執行記錄複製 `memberKey`，私下交給該成員。`member` 可以查看共用資料、上傳及完成自己的批次；只有 `admin` 可以匯入或更新 Word。
3. 要增設管理員時，使用 `NEW_MEMBER_ROLE=admin`。擁有編輯器的開發者也可在私人腳本呼叫 `createMemberKey('姓名', 'member')`。上述函式沒有公開 HTTP action。
4. 撤銷時，執行 `listMemberHashes` 找出該人的 `memberHash`，把雜湊填入 `REVOKE_MEMBER_HASH`，再手動執行 `revokeMemberKey`。撤銷立即生效，不需重新部署；已完成照片保留。原金鑰無法從雜湊還原，遺失時建立新金鑰即可。

金鑰由兩個隨機 UUID 組成 64 字元 token；不要改成短密碼或電話號碼。這是可撤銷的高熵共享服務憑證，不是 Google 帳戶登入，也不提供永久安全保證。每位持有有效金鑰的成員都可讀取本工作區所有車輛的已完成資料。管理員金鑰應只交給負責匯入 Word 的人。

`ScriptProperties` 的成員資料形如 `MEMBER_<SHA256雜湊> => {"name":"阿明","role":"member"}`，不保存原始金鑰。**不要把任何金鑰放進 GitHub、網址、QR code 網址參數、查詢字串或錯誤回報。** HTTP 記錄僅包含 `requestId` 與錯誤碼，不記錄請求內容或照片。

## 發布 Web App 並連接網頁

在管理員確認要啟用後：

1. Apps Script 選「部署」→「新增部署」→「網頁應用程式」。
2. 「執行身分」選自己。「誰可以存取」選可讓未登入成員存取的「任何人」。這會開放 API 入口，API 內仍要求成員金鑰；Google Workspace 管理政策可能不提供此選項。[Google Web App 部署與執行身分](https://developers.google.com/apps-script/guides/web)
3. 複製以 `/exec` 結尾的部署網址，填入手機網頁的後端網址欄。使用者另外輸入自己的成員金鑰。不要使用僅開發者可用的 `/dev` 網址。
4. 前端呼叫 `ping`，確認姓名、`role` 與 `mode: "shared"`。部署更新程式後，需在「管理部署」選擇新版本。
5. 按 `QA.md` 在 Android Chrome 與 iPhone Safari 完成實際驗收後，才交給其他人日常使用。

Apps Script `ContentService` 官方說明要求 HTTP 客戶端追蹤到 `script.googleusercontent.com` 的一次性重新導向。[Google Content Service 重新導向](https://developers.google.com/apps-script/guides/content#redirects)

此實作以 `text/plain;charset=UTF-8` 的 JSON POST，避免 `application/json` 或自訂認證標頭引發 CORS 預檢；`text/plain` 在符合條件時屬於 CORS 安全請求標頭。[Fetch 標準](https://fetch.spec.whatwg.org/#cors-safelisted-request-header) **避免預檢不代表所有瀏覽器都一定可讀取重新導向後的回應。** 手機、部署權限及 Google 實際回應仍需上述實機測試。不要用 `mode: 'no-cors'`，那會得到無法讀取的回應，可能讓上傳已成功卻誤判失敗。若回應遺失，必須沿用原 `batchId` 與 `photoId` 重試，避免新增重複照片。

## HTTP API

所有 API 都用 POST，不把金鑰或檔案 ID 放到 URL：

```js
// endpoint 與 accessKey 由使用者在介面輸入；不要把真實值寫進程式。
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
| `listVehicles` | `{}` | `{vehicles:[{carId,version,templateVersion,filename,itemCount,updatedAt}]}` |
| `importTemplate` | `{carId,filename,docxBase64,inspection}` | 最新 `getVehicle` 資料，另含 `importedVersion,alreadyExists`；僅 admin |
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

相同車號且 Word 原始位元組 SHA256 相同時沿用既有範本；不同位元組建立新版本，所有照片按車號、版本、項目及階段隔離。重匯入較舊且已有的 Word 不會把最新版本退回；回傳的 `importedVersion` 可能較舊，介面仍取得最新車輛資料。後端信任 admin 提交的 Word 解析結果，不在 Apps Script 再次解壓驗證項目；實際 Word 列定位由前端解析器驗收。

照片先保留 `UPLOADING` 記錄，Drive 寫入完成且上傳 token 相符後轉 `READY`；整批達到原先照片數量才轉 `COMMITTED`。只有 COMMITTED 批次的 READY 照片可見，未完成的照片不會減少缺漏數。metadata 更新有 Script Lock，慢速照片寫入在鎖外進行；過期的保留可由相同 photoId 接替，未被 metadata 引用的競爭重複檔案只會清理該次執行自己建立的檔案。

容量檢查會預留同時處理中的照片與 1 MiB 緩衝，但 Google 儲存用量更新或其他程式上傳仍可能使實際寫入失敗，重試時以後端回應為準。一般錯誤不暴露 Google 原始例外、檔案 ID 或金鑰。

中途關閉手機的 PENDING 批次與原始檔會保留，方便相同成員金鑰續傳，不會自動刪除。若需清理，管理員先備份、確認沒有手機還在續傳，再依 `batchId` 在私人 Drive 與試算表處理。程式沒有公開刪除或公開分享 API。若服務異常留下未被引用的私人檔案，管理員可從執行時間與檔名比對回復；不會因清理讀取失敗而刪除可能已完成的檔案。
