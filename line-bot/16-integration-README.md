# 崇華 00 / 16 / 17 LINE 整合部署
此分支不改 HTML；正式服務未自動部署。先保留舊 Worker 版本及 GS 部署版本。16 的完整 GS： https://github.com/chy0205/0116-16/blob/line-16-integration/GS

## 1. Apps Script
- 16：完整 GS 取代現用主程式（若已拆檔，先確認未重複定義）。保留專案屬性及 16 試算表 ID。原始公開程式曾包含 LINE Login 密鑰，應在 LINE Developers 重新產生並更新 16 專案的 LINE_CHANNEL_SECRET；不要公開、不要執行舊 setupLineLogin。
- 16 Script Properties：LINE_BOT_BRIDGE_SECRET = 獨立 64 位小寫十六進位隨機密鑰，LINE_BOT_TEST_USER_ID = 現有測試 LINE user ID。可在 Mac Terminal 執行 openssl rand -hex 32，勿把結果貼到聊天或 GitHub。
- 00、17：只替換現用 LINE adapter，使用本分支的 GS_identity.gs / GS_identity_17.gs；若原本與主 GS 合併，則只替換 lineBotIdentity_ 函式，避免重複。確保原本 v2Post 已有 lineBotIdentity 路由。用原 Apps Script 部署版本的「管理部署」編輯，維持既有 /exec 網址。
- 16 先不開啟正式寫入。作業測試可執行 enableLineHomeworkPilot；設定作業可再執行 enableLineHomeworkManagementPilot。
## 2. Cloudflare D1
既有 LINE_ROUTES 綁定不變。在 chonghua-line-routes 控制台執行 line-routes-v2.sql，確認成功後才部署 Worker。短暫請勿切換班期，避免移轉期間舊路由改變。
## 3. Worker
維持所有原始密鑰與變數，新增 LINE_16_BRIDGE_SECRET（Secret，同 16 GS 值）、LINE_16_ENABLED（Text, true）、LINE_16_PUBLIC_ENABLED（Text, false）。替換 worker-multi.js，儲存並部署。若暫停 16 設 LINE_16_ENABLED=false；不必修改 webhook。
## 4. 驗收
LINE 輸入 切換16、LINE版本、我的帳號、最新公告、簽到；先確認顯示 16-homework-manage-r1 及「正式寫入：未開啟」，確認未寫入其他期。測試加分及請假預覽、組員不能修改出席、舊跨期確認不能轉送。通過後才執行 16 的 enableLineBotPilotWrites。公開讀取須先 GS enableLineBotPublicRead，再 Worker LINE_16_PUBLIC_ENABLED=true。最後才按需要開啟 GS enableLineBotPublicWrites、enableLineHomeworkPublic。
新好友的已綁定平台查詢只有所有已開放 GS 都成功回傳才可自動選單一期；否則顯示選擇，不誤判為未綁定。原路由保留，確認依期別隔離。既有開關與原始 HTML 不需變更。
本次為靜態語法與模擬測試，未對正式試算表執行寫入。
