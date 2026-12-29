# 00／崇華十七期 LINE 交作業試點 r1

本分支為試點，既有正式網站、GS_V2.gs、試算表、D1、Webhook、密鑰不變。
考試狀態按鈕已限定老師／管理員（直接查詢權限維持既有行為）。
兩個平台各自讀取 HomeworkSettings、各自使用原有作業寫入函式及 Drive 資料夾。

## 部署（沿用原部署網址）
1. 00：以本分支 line-bot/GS_identity.gs 完整取代 00 Apps Script 中的同名檔案，儲存，管理部署／編輯既有部署／新版本／部署。
2. 十七期：以 chy0205/0116-17 的 line-homework-pilot 分支中 line-bot/GS_identity_17.gs 完整取代原 LINE 介接檔案，儲存並更新既有部署。
3. Cloudflare Worker chonghua-00-line-pilot：完整取代為 00 本分支 line-bot/worker-multi.js，部署。不要刪除任何既有密鑰、D1 LINE_ROUTES、公開開關或變更 webhook。
4. 在兩個平台的 Apps Script 各執行 enableLineHomeworkPilot（預設不開放）。若只試 00，先只在 00 執行。此時僅 LINE_BOT_TEST_USER_ID 可使用作業；其他 LINE 功能照常。
5. 選單／LINE版本：00-homework-pilot-r1 或 17-homework-pilot-r1。若原 LINE_BOT_WRITE_ENABLED 為 true，確認繳交會寫入正式資料；實際傳附件也會建立 Drive 檔案。請使用可辨識的測試作業。
6. 先測試各平台主題選擇、必填、心得字數、附件上限、附件照片／文件、確認後 Google Sheets 與原網站紀錄，以及跨平台不混寫。實測成功才由擁有者各執行 enableLineHomeworkPublic。正式繳交也須原本公共寫入開關為 true，未開不會寫資料。
7. 要關閉交作業：各平台執行 disableLineHomework。只關閉一般使用者：disableLineHomeworkPublic。可保留其他正式 LINE 功能。

## 限制
- 每個附件 5 MB（網站原本 20 MB），相片／檔案可在聊天室直接送出；題目圖片以原連結顯示。
- 草稿暫存在 ScriptCache，30 分鐘未操作失效，快取可能提早清除。取消或移除附件不自動刪除已建立的 Drive 檔案；不改 Drive 共用權限。
- 作業主題、題目、必填與否、單複選、最低心得字數、附件數沿用原設定。網站仍可操作。
- 測試期間避免大量並行附件上傳；尚未做正式環境壓測。上傳及正式寫入失敗或逾時，應先查資料，勿重複送出。
- 本機模擬檢查：四角色選單、試點開關、單複選、必填與字數、附件上限與重複檢核、確認寫入、取消、平台 HMAC 分流，以及原有加分和路由迴歸測試。沒有觸碰正式試算表或 Drive。

## 回復
- 00：原 line-chat-v2 的 GS_identity.gs（r9）
- 十七期：原 line-chat-v1 的 GS_identity_17.gs（17-public-r3）
- Worker：原 line-multi-17 的 worker-multi.js（public r2）
以既有部署更新舊程式。仍保留所有既有資料。
