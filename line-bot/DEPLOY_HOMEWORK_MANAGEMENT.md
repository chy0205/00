# 00／十七期 LINE 作業管理試點

本分支包含前版交作業功能、作業管理、網站顯示開放狀態、網站設定版本檢查。兩個平台各用自己的 HomeworkSettings／作業工作表與 Drive。正式網站、Cloudflare 和試算表尚未被部署或變動。

## 先做 00（十七期之後同樣處理）

1. 備份目前 Apps Script 與網站 index.html。
2. 00：本分支 line-bot/GS_identity.gs 完整覆蓋原 LINE 介接檔。17：其 repo 同分支 line-bot/GS_identity_17.gs。
3. 在既有 GS_V2.gs 依下方逐項修改，**不要把整個 GS_V2 替換成舊版**。保留原有 lineBotCommand_ 分流。兩平台的改法相同。
4. 管理部署 → 編輯原部署 → 新版本 → 部署，網址不變。
5. 將本分支 index.html 更新到正式網站的部署來源（通常是 main；只合併此檔案，不覆蓋其他近期更新）。正式網站管理員須刷新後再編輯設定，否則舊頁面缺少版本憑證，儲存會安全拒絕。
6. Cloudflare 的 chonghua-00-line-pilot：使用 00 本分支 line-bot/worker-multi.js 完整替換原 worker 程式，再部署。所有原本密鑰等設定、D1 LINE_ROUTES、LINE webhook 均保留。
7. Apps Script：確認 enableLineHomeworkPilot 已執行，再執行 enableLineHomeworkManagementPilot。若僅測 00，先只在 00 執行。LINE_HOMEWORK_PUBLIC_ENABLED 未開啟時僅指定測試帳號可使用；若之前已經開啟公開作業，管理功能也會向符合權限者顯示，可先執行 disableLineHomeworkPublic 作為小範圍測試（會暫停一般用戶的 LINE 交作業）。
8. LINE 輸入 LINE版本（00-homework-manage-r1／17-homework-manage-r1），再輸入 設定作業。如果原 LINE_BOT_WRITE_ENABLED 是 true，確認會直接寫正式設定，請先用可識別的測試主題。未開寫入者只預覽。

## GS_V2.gs 同步掛鉤（兩平台相同）

### 1. 搜尋原有的 updateHomeworkSettings case

原本：
```js
case 'updateHomeworkSettings': return JSONResponse(handleUpdateHomeworkSettings(params.config));
```
換成：
```js
case 'updateHomeworkSettings': return JSONResponse(handleUpdateHomeworkSettings(params.config, params.homeworkRevision));
```

### 2. 僅在 getHomeworkConfig() 裡修改兩個 return

原本：
```js
if (cached) return { success: true, data: cached };
```
換成：
```js
if (cached) return lbhwaWebResponse_(cached);
```

原本：
```js
return { success: true, data: config };
```
換成：
```js
return lbhwaWebResponse_(config);
```
不要修改其他功能的同名 return。

### 3. handleUpdateHomeworkSettings 宣告與檢查

原本：
```js
function handleUpdateHomeworkSettings(configStr) {
```
換成：
```js
function handleUpdateHomeworkSettings(configStr, homeworkRevision) {
```
同一函式內找到：
```js
const configs = JSON.parse(configStr);
```
下方加入：
```js
lbhwaWebSettingsGuard_(configs, homeworkRevision);
```
必須在 sheet.clear() 之前。

### 4. handleSubmitHomework 的第一行

```js
function handleSubmitHomework(data) {
  lbhwaCheckSubmission_(data);
  // 原本其他程式全部保留
```

### 5. 檔案最下方新增標記（完成以上掛鉤才加）

```js
function homeworkAvailabilityHookVersion_(){return 1;}
```

以上掛鉤不應重複，亦不要另外新增一個 doPost 或 handleSubmitHomework。

## LINE 使用例

```text
【新增作業】
名稱：測試心得
心得：需要
最低字數：50
附件數量：3
截止時間：2027-01-10 23:59
題目：填答｜必填｜今天的學習收穫？
題目：單選｜選填｜學習狀態｜很好｜普通
題目：複選｜選填｜學習項目｜讀經｜分享
```

```text
【修改作業】
名稱：測試心得
最低字數：100
截止時間：無
```
修改只填要改的欄位；指定題目欄位會取代該作業原有題目。保留舊題目再加一題可使用：
```text
新增題目｜測試心得｜填答｜必填｜請寫下收穫
停止繳交｜測試心得
重新開放｜測試心得
未交名單｜測試心得
繳交紀錄｜測試心得
個人作業紀錄｜測試心得
```
複製作業：
```text
【複製作業】
來源：測試心得
名稱：另一份作業
截止時間：無
```
複製只複製設定，不複製繳交資料。停止及截止均由後端檢查（含原網站）。重新開放若原截止已過，先修改截止時間。

## 注意
- 管理員、老師可修改；組長限本組名單，組員僅本人。名單以既有名冊計算，排除組名等於姓名的團體加分用列；只列各人最新繳交時間，不改既有作業資料。所有修改先預覽確認，設定快取 3 分鐘。
- LINE 設定支援純文字題目及選項，原有圖片題保留；圖片題新增或調整先用網站作業設定。截止／停止設定放在各平台 Script Properties，網站讀取並顯示同一狀態。已由 LINE 管理的作業不允許網站刪除或更名，使用停止繳交保留歷史。
- 啟用管理時舊網站編輯頁會需要重新整理至新版，否則不允許儲存。網站可照常繳交（後端檢查狀態）。
- 既有附件限制 5 MB，取消草稿不會刪除已上傳 Drive 檔案。尚未做正式資料或多人壓測。
- disableLineHomeworkManagement 可關閉 LINE 作業管理選單，先前截止與停止仍會生效。原 LINE 作業功能可獨立關閉。
- 回復舊版前先確認是否應解除既有截止/停止（舊版後端不會檢查），不要直接覆蓋正式資料。原 line-homework-pilot 分支仍保留。

## 測試
兩平台 mock 驗證：角色權限、預覽／重放、新增／修改／複製／加題、關閉／重新開放、截止拒絕、名單分組、網站舊設定拒絕、既有加分與作業功能、Worker 簽章／分流、網站 JS 語法。尚未部署到正式服務。
