# 隱私權政策集中管理

本資料夾是各網站隱私權政策的管理中心。訪客開啟各自的 `privacy.html`，會讀取本資料夾的對應 JSON，網址不會跳轉，也不需要登入。

| JSON 檔案 | 網站網址 |
| --- | --- |
| `00.json` | https://chy0205.github.io/00/privacy.html |
| `0116-16.json` | https://chy0205.github.io/0116-16/privacy.html |
| `0116-17.json` | https://chy0205.github.io/0116-17/privacy.html |

## 更新內容
1. 在 GitHub 開啟 `chy0205/00` → `privacy-data`。
2. 選擇要修改的 JSON，點選鉛筆圖示編輯。
3. 只修改該網站的 `name`、`updated`、`sections`（標題 heading、段落 paragraphs），維持 JSON 格式，勿改 `site`。
4. Commit changes，等待 GitHub Pages 部署後重新整理原網址。
5. `linePolicy` 為是否顯示 LINE 隱私權政策連結；`related` 為其他網站政策連結（選用）。`privacy.css` 及 `privacy.js` 由所有網站共用。

各網址的備用版本留在各站的 privacy.html，供中央資料暫時無法使用或 JavaScript 停用時閱讀，會顯示版本提醒；正常更新僅修改中央 JSON。如果政策有重大修改，建議同步更新對應備用版本。

新增網站時，在此資料夾新增對應 JSON，再於新網站建立一次 `privacy.html`（可複製既有檔案、更換 data-privacy-site 並更新備用內容）。請勿將任何帳號、密碼、金鑰或學員個資填入 JSON，這些資料是公開的。
