# Google Apps Script 後端驗收

目前只有本機 Node 模擬結果；Google OAuth、真實 Sheets 與 Drive、ContentService 重新導向，以及 GitHub Pages 的 Android Chrome／iPhone Safari 連線尚未測試。不能將下列本機通過結果視為已部署成功。

## 已完成的本機模擬測試

執行方式：

```powershell
node --test ./apps-script/backend.test.cjs
```

以 Node VM 載入原始 `Code.gs`，使用記憶體 Drive、Sheets、ScriptProperties、LockService 與 Utilities，不連網、不讀取真實金鑰、不建立 Google 檔案。

| 情境 | 結果 |
| --- | --- |
| 重跑 owner setup 沿用工作區，不重發 adminKey；只有雜湊入 ScriptProperties | 通過 |
| admin/member 分權、錯誤 key 拒絕、API log 不含 key、GET 不支援 | 通過 |
| 未齊全批次不可提交，未提交不顯示／不計數，重試照片與提交不重複 | 通過 |
| JPEG/PNG、SHA256、大小、批次擁有人、私人資料夾、儲存額度限制 | 通過 |
| 新 Word 版本不混舊照片，相同原始檔不增加範本，舊版仍可讀 | 通過 |
| 車頭單獨計數，缺前／中／後的項目會出現在 audit | 通過 |
| 同時匯入同份 Word 只保留一個被引用檔案 | 通過 |
| 過期照片保留被另一次上傳接替，僅清理輸掉競爭的檔案 | 通過 |
| 照片寫入期間新增 Word 版本，不可把舊照片附上新版 | 通過 |
| batchId/photoId 衝突、重複 itemId、車號不符會拒絕 | 通過 |
| 撤銷成員雜湊立即拒絕 API | 通過 |
| `__proto__`／`constructor` 等 ID 無法繞過已完成批次過濾 | 通過 |
| 10 MiB Base64 有效內容可通過，不會因正規表示式耗盡 V8 stack | 通過 |
| 純數字／前導零的車號、項目、批次與照片 ID 以純文字欄位保留 | 通過 |

共 13 個自動測試，全部通過。模擬涵蓋競爭接替順序，並不等同 Google 平台實際並行壓力測試。公式防護模擬檢查 setValues 不收到以 `=` 開頭的文字，真實 Sheets 的文字往返仍需下列驗收。

## 部署後必要驗收

由管理員完成 README 設定後，以不含私人維修資料的小型測試 Word 與測試照片進行：

1. **帳戶與權限**：Drive 資料夾、資料庫與測試照片皆為受限制且無其他共用對象。登出 Google 的無痕視窗無法用 Drive 分享連結直接讀檔；無有效成員 key 呼叫 API 回 `UNAUTHORIZED`。API 本身以 owner 身分執行。
2. **實際跨來源與手機**：從 GitHub Pages HTTPS 網頁，分別在 Android Chrome、iPhone Safari 使用 `text/plain` POST，`credentials:omit`、`redirect:follow` 呼叫 ping。應可讀取 JSON 姓名與角色，不能出現 Google 登入 HTML、CORS 錯誤或 opaque 回應。若失敗，檢查 `/exec`、部署是否 Anyone、執行身分、瀏覽器控制台與 Apps Script 執行記錄；不要改成 no-cors 或把 key 移到 URL。
3. **兩人跨裝置**：A 用 admin key 匯入 Word；B 用 member key 可看到相同車號與項目，但不能匯入 Word。B 一次選取 3 張前照片，按一次完成。A 重新載入，應看到這 3 張且顯示 B 的姓名。B 再做中、後與車頭，車頭不占維修項目列。
4. **整批中斷與重試**：3 張只傳 1 張後中斷網路，另一台裝置的已完成數仍為 0。回到同一裝置、同一 key，沿用原 batchId/photoId 續傳；全部成功後提交才變 3。重按完成與重送回應不會變 6。若手機頁面未保存批次狀態，不可宣稱關頁後可自動恢復。
5. **範本版本**：原 Word 重匯入不加版本；修改原檔後匯入加版本且新版本照片數為 0，舊版仍保存。另一台仍停在舊版的手機上傳時收到 VERSION_CONFLICT，不能自動移用。
6. **Word 與照片完整性**：getTemplate 下載的 bytes SHA256 與原檔相同；getPhoto 回傳的 bytes 與壓縮後照片 SHA256 相同。前端匯出的 Word 每個維修項目仍占一列，前／中／後照片在各自儲存格，未改動預填基本資料。
7. **公式防護與讀回**：測試檔名／成員姓名以 `=`、`+`、`@` 或 `-` 開頭，資料表不執行公式，API 回傳文字一致。item title 存於 JSON 不執行。
8. **大檔與錯誤**：有效 10 MiB Word、3 MiB JPEG／PNG 在足夠空間下測試；超過大小、錯 hash、假 MIME、超過 200 張的批次要拒絕。不要使用真實已滿的個人帳戶製造容量問題，本機模擬已涵蓋 STORAGE_FULL。
9. **撤銷**：撤銷 B 的 memberHash，B 再呼叫 ping、讀檔及上傳都失敗；A 仍可查看 B 先前已完成的照片。
10. **部署更新**：更新 Code.gs 後建立部署新版本，兩台手機重新載入確認仍指向同一 `/exec` 與工作區，檢查沒有另建公開資料夾。

驗收時只記錄 action、requestId、結果及錯誤碼，金鑰與照片內容不放進 GitHub issue、截圖或測試報告。
