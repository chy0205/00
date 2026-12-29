# 00 + 崇華十七期 LINE 試點（r1）
本分支獨立於原有 line-chat-v2 和 main。只允許 LINE_TEST_USER_ID 選擇十七期。其他使用者照原本 00 流程。十七期的正式寫入預設關閉，先測預覽。
## 1. 十七期 Google Apps Script
- 確認十七期網站及 GS 部署是原本的 0116-17。不要修改 00 的 GS。
- 需用十七期現有 GS_V2 程式，加入 dispatch 及將 v2SignIn 的鎖拆為 wrapper + v2SignInLocked_（參考 17 分支的 PATCH_17.md）。不要用 00 的主程式覆蓋。
- 新增 GS_identity_17.gs（完整檔案在 chy0205/0116-17 的 line-chat-v1）。
- 十七期 Script Properties：LINE_BOT_BRIDGE_SECRET（另產生 64 位小寫十六進位密鑰，與 Worker 的 LINE_17_BRIDGE_SECRET 相同）、LINE_BOT_TEST_USER_ID（與 Worker 現有 LINE_TEST_USER_ID 相同）。LINE Login 原本的設定不變。確認 17 LINE Login 與官方帳號 Messaging API 同一 Provider，並先從 17 原網站完成本人綁定。
- 正式寫入先保持關閉；不要執行 enableLineBotPilotWrites。確認 LINE_BOT_WRITE_ENABLED 未設為 true。沿用 17 原本 Web App 部署 ID 更新版本。
## 2. Cloudflare D1
建立 D1 資料庫 chonghua-line-routes，在 Console 執行 route-schema.sql。只儲存 LINE ID 的 SHA-256 雜湊及所選平台，不儲存姓名、分數或請假內容。
到原有 Worker 新增 D1 binding，名稱 LINE_ROUTES，選上面資料庫。保留所有既有變數/密鑰。
新增 Secret LINE_17_BRIDGE_SECRET（17 GAS 專案的獨立密鑰）；新增 Text LINE_17_ENABLED，先設 false。
## 3. Worker 部署
在原有 chonghua-00-line-pilot 貼上本分支 worker-multi.js 完整程式，部署。Webhook 不變。
先維持 LINE_17_ENABLED=false，確認所有 00 原本功能照常操作。再設為 true（目前仍只開放指定試點帳號）。
## 4. 驗證
指定帳號在 LINE 輸入 切換系統 → 選崇華十七期。若未綁定先走 17 原網站。輸入 LINE版本（應見 17-pilot-r1）、我的帳號、最新公告、簽到（原 GPS 網頁）、加分預覽與取消。試點預覽不寫入；不要直接測正式加分。選單或確認按鈕含平台前綴，切換後舊平台按鈕會拒絕。請等切換回覆再送下一則。
輸入 切換系統 → 00，驗證原有功能。若回到舊 Worker，先讓試點帳號切回 00，再關閉 LINE_17_ENABLED，避免使用者把 17 報告誤送至 00。
## 5. 恢復
若 17 有問題，先在 LINE 切回 00，再把 LINE_17_ENABLED 改回 false；可部署 line-chat-v2 的原 worker.js。原 00 GS 沒有任何變更。

## r2：十七期公開使用（另行啟用，預設關閉）
- 17 專案更新 GS_identity_17.gs 至 17-public-r2，重新部署既有 Web App。主程式 GS_V2 不需再更新。
- 更新同一 Worker 的 worker-multi.js 至 public r2。保留 D1、既有密鑰及 LINE_17_ENABLED=true。
- 新增文字變數 LINE_17_PUBLIC_ENABLED，先設 false，部署後確認試點及 00 仍正常。
- 在 17 GS 執行 enableLineBotPublicRead，然後 Cloudflare 設 LINE_17_PUBLIC_ENABLED=true。其他人可切換，需在 17 網站獨立綁定；GS 依原角色驗權。公開寫入仍關閉。
- 確認其他人的正式帳號及預覽後，再於 17 GS 執行 enableLineBotPublicWrites。disableLineBotPublicWrites 可暫停多人寫入，試點寫入不變。disableLineBotPublic 停止多人存取。
- 若停用 LINE_17_PUBLIC_ENABLED，原本停在 17 的其他使用者不會自動回 00，需明確按切回 00；避免誤寫。D1 查詢錯誤時拒絕轉送指令，不默認切回其他平台。勿刪除 LINE_ROUTES 繫結。此版本不能直接用舊 r1 Worker 取代，除非所有 17 使用者已先切回 00。
