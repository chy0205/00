# 第二階段：正式帳號唯讀辨識

目前只更新測試分支，尚未部署。原有正式網站及資料不變。

1. 備份目前 Apps Script 程式，確認原有 `v2Post`、`v2Find`、`v2Roles`、`lineHash_`、`LINE_BIND_PREFIX_` 存在。新增 `GS_identity.gs` 的內容至同一個 Apps Script 專案。
2. 在現有 `v2Post(e)` 中，解析 action 後、`v2Session(p.token)` 前，新增一行：
   `if(action==='lineBotIdentity') return JSONResponse(lineBotIdentity_(p));`
   不要替換原本 doPost 或其他功能。
3. 在安全的本機環境產生獨立的 32-byte 隨機值（例如 `openssl rand -hex 32`），以 Script Properties 和 Worker Secret 各設定同一個 `LINE_BOT_BRIDGE_SECRET`。不要將值貼到 GitHub 或聊天室。GS Script Properties 的 `LINE_BOT_TEST_USER_ID` 設為與現有 Worker 同一測試者 ID。不要更動既有 LINE Login 設定。
4. 更新原 Apps Script 部署版本（保留原網址）；將本分支 worker.js 更新到既有測試 Worker。不要更改 Webhook URL 或覆蓋現有 LINE secrets。
5. 在指定測試帳號聊天室輸入「我的帳號」。應顯示原帳號組別、姓名、角色；解除綁定後不得再辨識（不要為了測試而解除正式綁定，可在隔離環境測試）。
6. 無效簽章、過期請求、非指定測試者應被拒絕。正式寫入未開放；此階段不核發網站 session token。簽章時間容許 60 秒，唯讀請求在窗口內可能重送；正式寫入必須另加防重放與冪等機制。
7. 如需回復，Worker 恢復上一部署版本；GS 恢復上一部署版本或移除新增分支及函式。既有 OA 自動回覆暫不變更，避免影響其他使用者。

本次尚未完成實際部署及端到端測試。
