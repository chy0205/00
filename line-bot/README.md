# 00 LINE 聊天機器人：第一階段測試

這是獨立試作分支，不修改 `index.html`、`GS_V2.gs` 或正式資料。此階段確認 LINE 官方帳號一對一聊天室可接收訊息、回覆原生快速選單及位置訊息。並非正式簽到、請假或加分功能。

## 部署選擇：Cloudflare Workers 免費方案

1. 在 Cloudflare Workers & Pages 建立獨立 Worker。先確認免費方案，不啟用付費服務。
2. 在 Worker 程式編輯器貼上本目錄的 `worker.js`（ES module）。
3. 在 Settings → Variables and Secrets 設定 Secret：
   - `LINE_CHANNEL_SECRET`：**Messaging API** Channel secret，不是 LINE Login Channel secret。
   - `LINE_CHANNEL_ACCESS_TOKEN`：Messaging API 的 Channel access token。
   - `LINE_TEST_USER_ID`：同一 Messaging API Channel 的個人測試者 User ID（Basic settings 畫面可查詢自己的 User ID）。
   請勿將以上的值上傳 GitHub、經聊天室傳送或顯示在截圖中。
4. 部署 Worker，記下其網址。
5. 先查 LINE Developers Messaging API 原 Webhook URL 與設定；若已經使用，不覆蓋，需先確認是否有其他服務依賴它。
6. 將 Worker 的 `/webhook` 網址填入 Messaging API Webhook URL，使用 Verify。成功後才啟用 Use webhook。若 LINE OA 自動回應功能本來在使用，不直接關閉。
7. 指定的測試者在官方帳號一對一聊天室輸入「測試」，應收到四項測試快速按鈕。
8. 其他 LINE 帳號與群組聊天不會收到本程式的回覆。測試位置不保留、不驗證、不傳 GS。

## 後續正式整合門檻

- 確認 Messaging API 與既有 LINE Login 的 Provider 是否一致，並確認使用者授權及隱私聲明。
- 比對實際部署 GS 與 repo 版本；以原有角色、組別限制、出席紀錄及加分規則為準。
- 聊天機器人持有經驗證的身分；不得以訊息內指定姓名作為授權依據。
- 自行簽到保留既有 GPS 範圍驗證，任何已有出席紀錄均不得自行覆蓋。LINE 傳送的位置不等同於即時瀏覽器 GPS。
- 請假／出席修改及加分必須先確認目標、狀態或分數，伺服器重新檢核權限，防Webhook重送造成重複寫入。正式資料只寫原有 GS 及原試算表。
- 正式上線前以指定測試帳號與資料驗證，不覆蓋現有網站。

本次在本地使用模擬請求檢查：有效簽章、拒絕無效簽章、缺少設定、非測試者／群組不回覆、原生選單及位置快選、無正式寫入。尚未部署或聯繫 LINE 真實 API。
