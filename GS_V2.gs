/**
 * 崇華十六期整合管理系統 - GAS 後端主程式 (全功能最終整合版)
 * 已修復：getTeamsData 缺失問題、重複函式清理、全成員點名邏輯整合、操作日誌系統
 */

const SPREADSHEET_ID = '1sOH7UWJ6w55FHyHCvW_zW0rbCfrFWKtgzgEapUHj7ZI';

/**
 * 處理 GET 請求：資料讀取
 */
function legacyDoGet(e) {
  const action = e.parameter.action;
  const name = e.parameter.name;
  const group = e.parameter.group;
  const role = e.parameter.role;
  const topic = e.parameter.topic;
  
  try {
    switch (action) {
      case 'getHistory': return JSONResponse(getHistory(group, name));
      case 'getConfig': return JSONResponse(handleGetConfig());
      case 'checkAttendance': return JSONResponse(checkAttendanceStatus(group, name));
      case 'getAttendanceReport': return JSONResponse(getAttendanceReport(role, group, e.parameter.bonusSheetName));
      case 'getAnnouncements': return JSONResponse(getAnnouncements());
      case 'getLocations': return JSONResponse(getLocationsData());
      case 'getHomeworkConfig': 
        if (e.parameter.force === '1') {
          removeFromCache("hw_config");
        }
        return JSONResponse(getHomeworkConfig());
      case 'getHomeworkReport': return JSONResponse(getHomeworkReport(topic));
      case 'getUserHomeworkHistory': return JSONResponse(getUserHomeworkHistory(group, name));
      case 'getBonusStats': return JSONResponse(getBonusStats(e.parameter.sheetName));
      case 'getTeamsData':
        if (e.parameter.force === '1') {
          removeFromCache("teams_data");
        }
        return JSONResponse(getTeamsData());
      case 'getRegionReport': return JSONResponse(getRegionReport());
      default: throw new Error("未定義的讀取動作: " + action);
    }
  } catch (err) {
    return JSONResponse({ success: false, error: err.toString() });
  }
}

/**
 * 處理 POST 請求：資料寫入
 */
function legacyDoPost(e) {
  let params;
  try {
    params = (e.postData && e.postData.contents) ? JSON.parse(e.postData.contents) : e.parameter;
  } catch (err) { params = e.parameter; }

  const action = params.action;
  try {
    switch (action) {
      case 'register': return JSONResponse(handleRegister(params));
      case 'login': return JSONResponse(handleLogin(params));
      case 'signIn': return JSONResponse(handleSignIn(params));
      case 'submitQuiz': return JSONResponse(handleSubmitQuiz(params));
      case 'updateConfig': return JSONResponse(handleUpdateConfig(params.config));
      case 'updateAnnouncement': return JSONResponse(updateAnnouncement(params));
      case 'uploadFile': return JSONResponse(handleFileUpload(params));
      case 'saveTransferRecord': return JSONResponse(handleSaveTransferRecord(params));
      case 'addBonusPoints': return JSONResponse(handleAddBonusPoints(params));
      case 'submitHomework': return JSONResponse(handleSubmitHomework(params));
      case 'updateHomeworkSettings': return JSONResponse(handleUpdateHomeworkSettings(params.config));
      case 'createBonusSheet': return JSONResponse(handleCreateBonusSheet());
      default: throw new Error("未定義的寫入動作: " + action);
    }
  } catch (err) {
    return JSONResponse({ success: false, error: err.message || err.toString() });
  }
}

/**
 * 格式化 JSON 回訊
 */
function JSONResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// 0. 快取輔助模組 (CacheService)
// ==========================================

function getFromCache(key) {
  try {
    const cache = CacheService.getScriptCache();
    const data = cache.get(key);
    return data ? JSON.parse(data) : null;
  } catch (e) {
    return null;
  }
}

function putInCache(key, data, seconds) {
  try {
    const cache = CacheService.getScriptCache();
    const str = JSON.stringify(data);
    if (str.length < 100000) {
      cache.put(key, str, seconds || 21600); // 預設快取 6 小時
    }
  } catch (e) {}
}

function removeFromCache(key) {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove(key);
  } catch (e) {}
}

/**
 * 試算表手動編輯自動觸發器 (Simple Trigger)
 * 當使用者在 Google Sheets / EXCEL 上手動修改工作表時，自動清除對應快取
 */
function onEdit(e) {
  try {
    const sheet = e && e.range ? e.range.getSheet() : null;
    if (sheet) {
      const sheetName = sheet.getName();
      if (sheetName === 'Users') {
        removeFromCache("teams_data");
      } else if (sheetName === 'HomeworkSettings') {
        removeFromCache("hw_config");
      } else if (sheetName === 'Locations') {
        removeFromCache("locations_data");
      } else if (sheetName === 'Bulletin') {
        removeFromCache("announcements_data");
      } else if (sheetName === 'Config') {
        removeFromCache("sys_config");
      }
    }
  } catch (err) {}
}

// ==========================================
// 1. 系統輔助功能 (日誌)
// ==========================================

/**
 * 記錄操作日誌
 * @param {string} user 目標使用者
 * @param {string} group 目標組別
 * @param {string} action 操作項目
 * @param {string} detail 詳細內容
 * @param {string} operator 執行操作的人 (Operator)
 */
function logAction(user, group, action, detail, operator) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Log') || ss.insertSheet('Log');
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['時間', '操作人員 (Operator)', '目標使用者', '組別', '操作項目', '詳細內容']);
      sheet.getRange(1, 1, 1, 6).setBackground('#f1f5f9').setFontWeight('bold');
    }
    sheet.appendRow([new Date(), operator || user, user, group, action, detail || '']);
  } catch (e) {
    console.error("Log Error:", e);
  }
}

// ==========================================
// 2. 使用者與組別管理
// ==========================================


// 兼容既有 Users 與新名稱 USERS；不自動新增或搬移工作表，避免覆蓋既有帳號。
// 帳號正式儲存於 Apps Script Script Properties，僅供後端存取。
// 第一次遷移必須由專案擁有者手動執行 migrateUsersToScriptProperties()。
// 遷移未啟用前仍讀取原 Users/USERS 工作表；成功後完全改由 GS 讀取。
const V3_USER_PREFIX = 'V3_USER_';
const V3_USER_ACTIVE = 'V3_USERS_ACTIVE';
function v2UsersSheet(ss) {
  const sheet = ss.getSheetByName('USERS') || ss.getSheetByName('Users');
  if (!sheet) throw Error('找不到原有 USERS / Users 工作表；若已完成遷移，請確認 V3_USERS_ACTIVE');
  return sheet;
}
function v3UsersEnabled() {
  return PropertiesService.getScriptProperties().getProperty(V3_USER_ACTIVE) === '1';
}
function v3UserKey(group,name) {
  // UTF-8 JSON identity encoded losslessly: distinct (group,name) pairs have distinct keys.
  // Avoid relying on ambiguous digest/charset handling during the one-time migration.
  const identity=JSON.stringify([String(group||'').trim(),String(name||'').trim()]);
  const key=V3_USER_PREFIX + Utilities.base64EncodeWebSafe(Utilities.newBlob(identity,'text/plain','identity').getBytes()).replace(/=+$/,'');
  if(key.length>240) throw Error('組別或姓名過長，無法作為 Script Properties 帳號鍵值');
  return key;
}
function v3AllUsers() {
  if (!v3UsersEnabled()) throw Error('帳號尚未完成遷移');
  const props=PropertiesService.getScriptProperties().getProperties();
  return Object.keys(props).filter(k=>k.startsWith(V3_USER_PREFIX)).map(k=>JSON.parse(props[k]));
}
function v3GetUser(group,name) {
  const raw=PropertiesService.getScriptProperties().getProperty(v3UserKey(group,name));
  if(!raw) return null;
  const record=JSON.parse(raw);
  if(String(record[0]).trim()!==String(group).trim() || String(record[1]).trim()!==String(name).trim()) throw Error('帳號資料驗證失敗');
  return record;
}
function v3SaveUser(record) {
  const key=v3UserKey(record[0],record[1]);
  const value=JSON.stringify(record);
  if(Utilities.newBlob(value).getBytes().length>9000) throw Error('帳號紀錄超過 Script Properties 單筆容量限制');
  PropertiesService.getScriptProperties().setProperty(key,value);
}
// 此函式只供 Apps Script 編輯器手動執行，不提供任何 HTTP 入口。
// 不刪除原始工作表；先驗證全部資料成功複製，再啟用新儲存模式。
// 遷移前檢查：只輸出重複的組別、姓名與來源列號，不輸出密碼。
// 依遷移使用的實際儲存鍵檢查，僅輸出姓名、組別、列號，不輸出密碼。
function inspectDuplicateUsersForMigration() {
  if(v3UsersEnabled()) return {success:false,message:'已啟用 GS 帳號儲存，無須檢查原表'};
  const sheet=v2UsersSheet(SpreadsheetApp.openById(SPREADSHEET_ID));
  const rows=sheet.getDataRange().getValues();
  const byKey=new Map(),byIdentity=new Map();
  let validRows=0;
  for(let i=1;i<rows.length;i++) {
    const group=String(rows[i][0]||'').trim(),name=String(rows[i][1]||'').trim();
    if(!group||!name||group==='組別') continue;
    validRows++;
    const identity=JSON.stringify([group,name]),key=v3UserKey(group,name);
    for(const [map,id] of [[byKey,key],[byIdentity,identity]]) {
      if(!map.has(id)) map.set(id,[]);
      map.get(id).push({row:i+1,group,name});
    }
  }
  const duplicates=[];
  for(const entries of byKey.values()) {
    if(entries.length>1) duplicates.push({group:entries[0].group,name:entries[0].name,rows:entries.map(e=>e.row),distinctIdentities:new Set(entries.map(e=>JSON.stringify([e.group,e.name]))).size});
  }
  const result={success:true,sheet:sheet.getName(),validRows,uniqueKeys:byKey.size,uniqueIdentities:byIdentity.size,duplicateGroups:duplicates.length,duplicates};
  Logger.log(JSON.stringify(result));
  return result;
}
function migrateUsersToScriptProperties() {
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if(v3UsersEnabled()) throw Error('已完成遷移，為避免覆蓋線上帳號，禁止重複執行');
    const sheet=v2UsersSheet(SpreadsheetApp.openById(SPREADSHEET_ID));
    const rows=sheet.getDataRange().getValues().slice(1);
    const records=rows.filter(r=>String(r[0]||'').trim() && String(r[1]||'').trim() && String(r[0]).trim()!=='組別')
      .map(r=>[String(r[0]).trim(),String(r[1]).trim(),String(r[2]||''),String(r[3]||'學員'),r[4] instanceof Date?r[4].toISOString():String(r[4]||'')]);
    if(!records.length) throw Error('來源工作表沒有帳號，已取消遷移');
    const keys=records.map(r=>v3UserKey(r[0],r[1]));
    if(new Set(keys).size!==keys.length) {
      const diagnostic=inspectDuplicateUsersForMigration();
      throw Error('遷移鍵值重複，來源工作表：'+sheet.getName()+'；有效帳號：'+records.length+'；唯一鍵值：'+new Set(keys).size+'；請查看執行記錄中的診斷結果：'+JSON.stringify(diagnostic));
    }
    const props=PropertiesService.getScriptProperties();
    const existing=props.getProperties();
    if(Object.keys(existing).some(k=>k.startsWith(V3_USER_PREFIX))) throw Error('偵測到先前未完成的遷移資料，請先人工核對，避免覆蓋');
    // Script Properties 具有總容量上限；預估超量時直接停止，不啟用新模式。
    const bytes=records.reduce((n,r)=>n+Utilities.newBlob(JSON.stringify(r)).getBytes().length,0);
    if(bytes>350000) throw Error('帳號資料量過大，不適合 Script Properties，請改用獨立受限存取的帳號資料庫');
    records.forEach(v3SaveUser);
    const copied=records.every(r=>JSON.stringify(v3GetUser(r[0],r[1]))===JSON.stringify(r));
    if(!copied || v3CountStoredUsers()!==records.length) throw Error('帳號資料複製驗證失敗，未切換新模式');
    props.setProperty('V3_USERS_MIGRATED_AT',new Date().toISOString());
    props.setProperty('V3_USERS_COUNT',String(records.length));
    props.setProperty(V3_USER_ACTIVE,'1');
    removeFromCache('teams_data');
    return {success:true,migrated:records.length,active:true,message:'遷移完成。請先測試登入、註冊與報表，再自行備份並移除原工作表。'};
  } finally {lock.releaseLock();}
}
function v3CountStoredUsers() {
  return Object.keys(PropertiesService.getScriptProperties().getProperties()).filter(k=>k.startsWith(V3_USER_PREFIX)).length;
}
function verifyUsersMigration() {
  if(!v3UsersEnabled()) return {success:false,active:false,message:'尚未遷移'};
  const count=v3CountStoredUsers();
  return {success:count===Number(PropertiesService.getScriptProperties().getProperty('V3_USERS_COUNT')),active:true,count:count};
}
function getTeamsData() {
  const cached=getFromCache('teams_data');
  if(cached) return {success:true,data:cached};
  try {
    const rows=v3UsersEnabled()?v3AllUsers():v2UsersSheet(SpreadsheetApp.openById(SPREADSHEET_ID)).getDataRange().getValues().slice(1);
    const teams={};
    rows.forEach(r=>{
      const group=String(r[0]||'').trim(),name=String(r[1]||'').trim();
      if(!group||!name||group==='組別') return;
      if(!teams[group]) teams[group]=[];
      if(!teams[group].includes(name)) teams[group].push(name);
    });
    putInCache('teams_data',teams,21600);
    return {success:true,data:teams};
  } catch(err) {return {success:false,error:String(err)};}
}

function legacyHandleRegister(data) { return v2Register(data); }

function legacyHandleLogin(data) { return v2Login(data); }

// ==========================================
// 3. 簽到系統
// ==========================================

function legacyHandleSignIn(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const dateStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy/MM/dd");
  const sheetName = '簽到' + dateStr;
  let sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['時間', '組別', '姓名', '狀態', '備註']);
    sheet.getRange(1, 1, 1, 5).setBackground('#e2f3e7').setFontWeight('bold');
  }
  sheet.appendRow([new Date(), data.group, data.name, data.leaveType || '正常出席', data.reason || '']);
  logAction(data.name, data.group, "簽到", `狀態: ${data.leaveType || '正常出席'}, 備註: ${data.reason || '無'}`, data.admin || data.name);
  return { success: true };
}

// 以組別＋姓名識別學員，避免同名學員混用紀錄。日期由每日簽到表決定。
function attendanceKey_(group, name) {
  return JSON.stringify([String(group||'').trim(),String(name||'').trim()]);
}
function attendanceLatestRow_(sheet, group, name) {
  if (!sheet || sheet.getLastRow() < 2) return null;
  const rows=sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
  const key=attendanceKey_(group,name);
  for(let i=rows.length-1;i>=0;i--) {
    if(attendanceKey_(rows[i][1],rows[i][2])===key) return {row:i+2,data:rows[i]};
  }
  return null;
}
function attendanceTime_(value) {
  if(!value) return '';
  const time=new Date(value);
  return isNaN(time.getTime())?'':Utilities.formatDate(time,"GMT+8","HH:mm");
}
function attendanceText_(value) {
  const s=String(value==null?'':value);
  return s.startsWith('=')?"'"+s:s; // 將備註中的公式開頭視為純文字。
}
function checkAttendanceStatus(group, name) {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet=ss.getSheetByName('簽到'+Utilities.formatDate(new Date(),"GMT+8","yyyy/MM/dd"));
  const found=attendanceLatestRow_(sheet,group,name);
  return {signedIn:!!found,time:found?attendanceTime_(found.data[0]):''};
}

function getAttendanceReport(role, userGroup, bonusSheetName) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheets = ss.getSheets();
    const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy/MM/dd");
    const attendanceSheet = ss.getSheetByName('簽到' + todayStr);
    const userRows = v3UsersEnabled()?v3AllUsers():v2UsersSheet(ss).getDataRange().getValues().slice(1);
    
    // 1. 獲取所有使用者 (過濾名單，徹底去除前後空格與大小寫容錯)
    const safeRole = (role || '').toString().toUpperCase();
    const safeUserGroup = (userGroup || '').toString().trim();
    const isFullAccess = ['admin','teacher'].includes(v2Role(safeRole));

    const allUsers = userRows
      .map(u => ({
        group: u[0] ? u[0].toString().trim() : "",
        name: u[1] ? u[1].toString().trim() : ""
      }))
      .filter(u => {
        if (!u.group || !u.name || u.group === "組別") return false;
        if (isFullAccess) return true;
        return u.group === safeUserGroup;
      });

    // 2. 獲取今日簽到紀錄；按列順序以同組同名的最後一筆為有效狀態
    const attendanceMap = {};
    if (attendanceSheet) {
      const rows = attendanceSheet.getDataRange().getValues();
      rows.slice(1).forEach(r => {
        let extractedTime = "";
        try {
          if (r[0]) extractedTime = Utilities.formatDate(new Date(r[0]), "GMT+8", "HH:mm");
        } catch (e) {}
        const aName = r[2] ? r[2].toString().trim() : "";
        if (aName) {
          attendanceMap[attendanceKey_(r[1],aName)] = { time: extractedTime || "", note: r[3] ? r[3].toString().trim() : "", reason:String(r[4] == null ? '' : r[4]) };
        }
      });
    }

    // 3. 獲取累計加分 (單表與全期總計)
    const bonusMap = {};
    const totalBonusMap = {};
    const allBonusSheets = sheets.filter(s => s.getName().startsWith("加分_"));
    
    let targetBonusSheet = allBonusSheets.sort((a,b) => b.getName().localeCompare(a.getName()))[0];
    if (bonusSheetName) {
      const found = allBonusSheets.find(s => s.getName() === bonusSheetName);
      if (found) targetBonusSheet = found;
    }

    allBonusSheets.forEach(s => {
      const bRows = s.getDataRange().getValues();
      for(let i=1; i<bRows.length; i++) {
        const bName = bRows[i][2] ? bRows[i][2].toString().trim() : "";
        const bPts = parseFloat(bRows[i][3] || 0);
        if (bName) {
           const key=attendanceKey_(bRows[i][1],bName);
           totalBonusMap[key] = (totalBonusMap[key] || 0) + bPts;
           if (s.getName() === targetBonusSheet?.getName()) {
              bonusMap[key] = (bonusMap[key] || 0) + bPts;
           }
        }
      }
    });

    // 4. 獲取累計作業繳交次數 (掃描所有作業表)
    const hwCountMap = {};
    sheets.filter(s => s.getName().startsWith("作業_")).forEach(s => {
      const hRows = s.getDataRange().getValues();
      for(let i=1; i<hRows.length; i++) {
        const hName = hRows[i][2] ? hRows[i][2].toString().trim() : "";
        if (hName) {
          const key=attendanceKey_(hRows[i][1],hName);
          hwCountMap[key] = (hwCountMap[key] || 0) + 1;
        }
      }
    });

    // 5. 整合資料：以所有使用者為基礎
    const result = allUsers.map(user => {
      const key = attendanceKey_(user.group,user.name);
      const sign = attendanceMap[key];
      return {
        group: user.group,
        name: user.name,
        time: sign ? sign.time : "",
        note: sign ? sign.note : "",
        reason: sign ? sign.reason : "",
        pts: bonusMap[key] || 0,
        totalPts: totalBonusMap[key] || 0,
        hwCount: hwCountMap[key] || 0
      };
    });

    return { success: true, data: result };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// ==========================================
// 4. 加分功能模組
// ==========================================

function handleCreateBonusSheet(operator) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const now = new Date();
  const dateStr = Utilities.formatDate(now, "GMT+8", "yyyy/MM/dd");
  let sheetName = '加分_' + dateStr;
  
  let finalName = sheetName;
  let counter = 1;
  while (ss.getSheetByName(finalName)) {
    finalName = sheetName + "_" + counter;
    counter++;
  }
  
  const sheet = ss.insertSheet(finalName);
  sheet.appendRow(['時間', '組別', '姓名', '加分分值', '原因', '操作人']);
  sheet.getRange(1, 1, 1, 6).setBackground('#fef3c7').setFontWeight('bold');
  logAction("管理員", "ADMIN", "建立加分頁", `分頁名稱: ${finalName}`, operator || "管理員");
  return { success: true, sheetName: finalName };
}

function handleAddBonusPoints(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheets = ss.getSheets();
  const bonusSheets = sheets
    .filter(s => s.getName().indexOf('加分_') === 0)
    .sort((a, b) => b.getName().localeCompare(a.getName()));
    
  let sheet;
  if (bonusSheets.length > 0) {
    sheet = bonusSheets[0];
  } else {
    const res = handleCreateBonusSheet(data.admin);
    sheet = ss.getSheetByName(res.sheetName);
  }
  
  sheet.appendRow([new Date(), data.group, data.name, data.points, data.reason || '無備註', data.admin || '管理員']);
  logAction(data.name, data.group, "加分", `分數: ${data.points}, 原因: ${data.reason}`, data.admin || '管理員');
  return { success: true };
}

const BONUS_DEFAULT_GROUPS = ["第一組","第二組","第三組","第四組","第五組","第六組","第七組","馬來西亞"];
function bonusGroupSettings_(groups) {
  const raw=PropertiesService.getScriptProperties().getProperty('BONUS_VISIBLE_GROUPS');
  const selected=raw===null?BONUS_DEFAULT_GROUPS:JSON.parse(raw);
  return groups.filter(g=>selected.includes(g));
}
function getBonusStats(targetSheetName, admin) {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheets=ss.getSheets().filter(s=>s.getName().indexOf('加分_')===0).sort((a,b)=>b.getName().localeCompare(a.getName()));
  const roster=getTeamsData();
  if(!roster.success) throw Error(roster.error||'無法讀取組別');
  const groups=new Set([...BONUS_DEFAULT_GROUPS,...Object.keys(roster.data)]);
  const target=sheets.find(s=>s.getName()===targetSheetName)||sheets[0];
  const latest=Object.create(null),total=Object.create(null);
  sheets.forEach(s=>s.getDataRange().getValues().slice(1).forEach(row=>{
    const g=String(row[1]||'').trim(), pts=parseFloat(row[3])||0;
    if(!g)return;
    groups.add(g);total[g]=(total[g]||0)+pts;
    if(s===target)latest[g]=(latest[g]||0)+pts;
  }));
  const all=[...groups].sort((a,b)=>a.localeCompare(b,'zh-Hant',{numeric:true}));
  const order=['第一組','第二組','第三組','第四組','第五組','第六組','第七組','第八組','第九組','第十組','孟加拉','德國','印尼','馬來西亞','神州','主領班','特助'];
  all.sort((a,b)=>(order.includes(a)?order.indexOf(a):999)-(order.includes(b)?order.indexOf(b):999));
  const labels=bonusGroupSettings_(all);
  return {success:true,labels,latest:Object.fromEntries(labels.map(g=>[g,latest[g]||0])),total:Object.fromEntries(labels.map(g=>[g,total[g]||0])),sheetName:target?target.getName():'',availableSheets:sheets.map(s=>s.getName()),...(admin?{allGroups:all}:{})};
}
function saveBonusGroups_(groups) {
  if(!Array.isArray(groups)||!groups.length||groups.some(g=>typeof g!=='string'))throw Error('請至少選擇一個組別');
  const all=getBonusStats('',true).allGroups;
  if(groups.some(g=>!all.includes(g)))throw Error('組別已更新，請重新整理');
  PropertiesService.getScriptProperties().setProperty('BONUS_VISIBLE_GROUPS',JSON.stringify([...new Set(groups)]));
  return {success:true};
}

// ==========================================
// 5. 作業管理模組
// ==========================================

function getHomeworkConfig() {
  const cached = getFromCache("hw_config");
  if (cached) return { success: true, data: cached };

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('HomeworkSettings') || ss.insertSheet('HomeworkSettings');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['作業主題', '最低字數', '題目資料JSON', '是否顯示心得', '允許上傳檔案數']);
    sheet.getRange(1,1,1,5).setBackground('#e0e7ff').setFontWeight('bold');
    const defaultQs = JSON.stringify([{ q: "今日學習狀態", opts: ["法喜充滿", "收穫良多", "還在消化"], img: "" }]);
    sheet.appendRow(['預設心得作業', 200, defaultQs, 'Y', 1]);
  }
  const data = sheet.getDataRange().getValues();
  
  // 自動檢查並更新標題列以容納新欄位
  if (data.length > 0) {
    const headers = data[0];
    if (headers.length < 5 || headers.indexOf('允許上傳檔案數') === -1) {
      sheet.getRange(1, 5).setValue('允許上傳檔案數');
      sheet.getRange(1, 1, 1, 5).setBackground('#e0e7ff').setFontWeight('bold');
    }
  }
  
  const config = data.slice(1).map(row => {
    let questions = [];
    try { questions = row[2] ? JSON.parse(row[2].toString()) : []; } catch (e) {}
    return { 
      topic: row[0] != null ? row[0].toString().trim() : "", 
      minChars: parseInt(row[1]) || 0, 
      questions: questions,
      showReflection: row[3] !== 'N', // 預設為 Y
      maxFiles: (row[4] !== undefined && row[4] !== "") ? parseInt(row[4]) : 1
    };
  }).filter(c => c.topic !== "");
  
  putInCache("hw_config", config, 21600); // 快取 6 小時
  return { success: true, data: config };
}

function handleUpdateHomeworkSettings(configStr) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('HomeworkSettings') || ss.insertSheet('HomeworkSettings');
  const configs = JSON.parse(configStr);
  lbhwaWebSettingsGuard_(configs);
  sheet.clear();
  sheet.appendRow(['作業主題', '最低字數', '題目資料JSON', '是否顯示心得', '允許上傳檔案數']);
  sheet.getRange(1, 1, 1, 5).setBackground('#e0e7ff').setFontWeight('bold');
  configs.forEach(cfg => {
    const maxFiles = cfg.maxFiles !== undefined ? parseInt(cfg.maxFiles) : 1;
    sheet.appendRow([cfg.topic, cfg.minChars, JSON.stringify(cfg.questions || []), cfg.showReflection ? 'Y' : 'N', maxFiles]);
  });
  removeFromCache("hw_config"); // 清除快取
  return { success: true };
}

function handleSubmitHomework(data) {
  lbhwaCheckSubmission_(data);
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = '作業_' + (data.topic || '').toString().trim();
  let sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  let headers = ['時間戳記', '組別', '姓名', '作業主題', '心得內容', '參考網址'];
  let answersArr = [];
  if (data.answersJson) { try { answersArr = JSON.parse(data.answersJson); } catch (e) {} }
  answersArr.forEach(ans => { if (headers.indexOf(ans.question) === -1) headers.push(ans.question); });
  
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setBackground('#e0e7ff').setFontWeight('bold');
  } else {
    let existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let headerUpdated = false;
    headers.forEach(h => { if (existingHeaders.indexOf(h) === -1) { existingHeaders.push(h); headerUpdated = true; } });
    if (headerUpdated) {
      sheet.getRange(1, 1, 1, existingHeaders.length).setValues([existingHeaders]);
      sheet.getRange(1, 1, 1, existingHeaders.length).setBackground('#e0e7ff').setFontWeight('bold');
    }
  }
  
  const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const rowData = new Array(finalHeaders.length).fill('');
  rowData[0] = new Date();
  rowData[1] = (data.group || '').toString().trim();
  rowData[2] = (data.name || '').toString().trim();
  rowData[3] = (data.topic || '').toString().trim();
  rowData[4] = data.reflection || '';
  rowData[5] = data.url || '';
  answersArr.forEach(ans => {
     const colIndex = finalHeaders.indexOf(ans.question);
     if (colIndex !== -1) rowData[colIndex] = ans.answer;
  });
  sheet.appendRow(rowData);
  logAction(data.name, data.group, "繳交作業", `主題: ${data.topic}`, data.name);
  return { success: true, time: Utilities.formatDate(rowData[0], "GMT+8", "yyyy/MM/dd HH:mm:ss") };
}

function getHomeworkReport(topic) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const safeTopic = (topic || '').toString().trim();
    const sheet = ss.getSheetByName('作業_' + safeTopic);
    if (!sheet) return { success: true, data: [] };
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return { success: true, data: [] };
    const list = data.slice(1)
      .filter(row => row && (row[1] || row[2]))
      .map(row => ({
        group: row[1] != null ? row[1].toString().trim() : "",
        name: row[2] != null ? row[2].toString().trim() : "",
        reflection: row[4] != null ? row[4].toString() : "",
        url: row[5] != null ? row[5].toString() : "",
        time: row[0] instanceof Date ? Utilities.formatDate(row[0], "GMT+8", "MM/dd HH:mm") : (row[0] ? row[0].toString() : "")
      }));
    return { success: true, data: list };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function getUserHomeworkHistory(group, name) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const history = [];
    const safeGroup = (group || '').toString().trim();
    const safeName = (name || '').toString().trim();

    ss.getSheets().forEach(s => {
      const sName = s.getName();
      if (sName.indexOf('作業_') === 0) {
        const topic = sName.replace('作業_', '');
        const data = s.getDataRange().getValues();
        if (data.length >= 2) {
          const headers = data[0];
          data.slice(1).forEach(row => {
            const rowGroup = row[1] != null ? row[1].toString().trim() : "";
            const rowName = row[2] != null ? row[2].toString().trim() : "";
            if (rowGroup === safeGroup && rowName === safeName) {
              const answers = [];
              if (headers.length > 6) {
                for (let i = 6; i < headers.length; i++) {
                  if (headers[i]) {
                    answers.push({ question: headers[i], answer: row[i] != null ? row[i].toString() : "" });
                  }
                }
              }
              history.push({
                topic: topic,
                time: row[0] instanceof Date ? Utilities.formatDate(row[0], "GMT+8", "yyyy/MM/dd HH:mm") : (row[0] ? row[0].toString() : ""),
                reflection: row[4] != null ? row[4].toString() : "",
                url: row[5] != null ? row[5].toString() : "",
                answers: answers
              });
            }
          });
        }
      }
    });
    return { success: true, data: history.sort((a,b) => new Date(b.time) - new Date(a.time)) };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ==========================================
// 6. 測驗與成績
// ==========================================


// Single scoring source for receipt and official results.
function quizGrade_(p) {
  const ua = JSON.parse(p.userAnswersJson), qd = JSON.parse(p.quizDataJson);
  let score = 0;
  
  const details = ua.map((u, i) => {
    const q = qd[i];
    const isCorrect = u.isBonus ? (u.userAnswer !== '未作答') : [].concat(q.answer).some(a => a.toString().trim().toLowerCase() === u.userAnswer.toString().trim().toLowerCase());
    if (isCorrect) score += (parseFloat(q.score) || 0);
    return { question: q.question, userAnswer: u.userAnswer, correctAnswer: [].concat(q.answer).join(','), isCorrect, photo: q.photo };
  });

  return {score,details};
}

function handleSubmitQuiz(p, trustedReceipt) {
  const receivedAt = trustedReceipt && p.receivedAt ? new Date(p.receivedAt) : new Date();
  const submittedAt = isNaN(receivedAt.getTime()) ? new Date() : receivedAt;
  const monthStr = trustedReceipt && p.recovery && /^\d{4}\/(0[1-9]|1[0-2])$/.test(p.recovery.month) ? p.recovery.month : Utilities.formatDate(submittedAt, "GMT+8", "yyyy/MM");
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = '結果' + monthStr;
  let sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  let headers = ['時間戳記', '組別', '姓名', '科目', '分數', '詳情', '測驗梯次編號', '提交編號'];
  const roundId=String(p.roundId||'');
  if(!trustedReceipt && (!roundId || roundId!==v4QuizRound())) throw Error('測驗梯次已變更，請重新載入考卷');
  if(!trustedReceipt && !v4QuizWindow(handleGetConfig())) throw Error('測驗已關閉，無法提交');
  if(p.submissionId && quizOfficialById_(p.submissionId)) return {status:'success',score:quizGrade_(p).score};
  const {score,details}=quizGrade_(p);
  details.forEach((d, index) => {
    const qPrefix = `[Q${index + 1}]`;
    const h1 = `${qPrefix} 正確答案`, h2 = `${qPrefix} 學員作答`, h3 = `${qPrefix} 是否答對`;
    if (headers.indexOf(h1) === -1) headers.push(h1);
    if (headers.indexOf(h2) === -1) headers.push(h2);
    if (headers.indexOf(h3) === -1) headers.push(h3);
  });

  if (sheet.getLastRow() === 0) {
    if(sheet.getMaxColumns()<headers.length)sheet.insertColumnsAfter(sheet.getMaxColumns(),headers.length-sheet.getMaxColumns());
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setBackground('#e0e7ff').setFontWeight('bold');
  } else {
    let existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let headerUpdated = false;
    headers.forEach(h => { if (existingHeaders.indexOf(h) === -1) { existingHeaders.push(h); headerUpdated = true; } });
    if (headerUpdated) {
      if(sheet.getMaxColumns()<existingHeaders.length)sheet.insertColumnsAfter(sheet.getMaxColumns(),existingHeaders.length-sheet.getMaxColumns());
      sheet.getRange(1, 1, 1, existingHeaders.length).setValues([existingHeaders]);
      sheet.getRange(1, 1, 1, existingHeaders.length).setBackground('#e0e7ff').setFontWeight('bold');
    }
  }

  const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const rowData = new Array(finalHeaders.length).fill('');
  rowData[0] = submittedAt;
  rowData[1] = p.group; rowData[2] = p.name; rowData[3] = p.quizType; rowData[4] = score; rowData[5] = JSON.stringify(details);
  rowData[finalHeaders.indexOf('測驗梯次編號')] = roundId;
  rowData[finalHeaders.indexOf('提交編號')] = String(p.submissionId||'');

  details.forEach((d, index) => {
     const qPrefix = `[Q${index + 1}]`;
     const idx1 = finalHeaders.indexOf(`${qPrefix} 正確答案`), idx2 = finalHeaders.indexOf(`${qPrefix} 學員作答`), idx3 = finalHeaders.indexOf(`${qPrefix} 是否答對`);
     if (idx1 !== -1) rowData[idx1] = d.correctAnswer;
     if (idx2 !== -1) rowData[idx2] = p.recovery && /^[\s]*[=+\-@]/.test(String(d.userAnswer)) ? "'"+d.userAnswer : d.userAnswer;
     if (idx3 !== -1) rowData[idx3] = d.isCorrect ? '⭕ 是' : '❌ 否';
  });
  sheet.appendRow(rowData);
  logAction(p.name, p.group, "提交測驗", `科目: ${p.quizType}, 分數: ${score}`, p.name);
  return { status: 'success', score };
}

function getHistory(group, name) {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  const history=[], officialIds=new Set(), legacyRounds=new Set();
  ss.getSheets().forEach(sh=>{
    if(!sh.getName().startsWith('結果')||sh.getLastRow()<2)return;
    const rows=sh.getDataRange().getValues();
    const headers=rows[0],roundCol=headers.indexOf('測驗梯次編號'),idCol=headers.indexOf('提交編號');
    rows.slice(1).forEach(r=>{
      if(!r[0]||String(r[1]).trim()!==String(group).trim()||String(r[2]).trim()!==String(name).trim())return;
      const roundId=roundCol>=0?String(r[roundCol]||''):'';
      const submissionId=idCol>=0?String(r[idCol]||''):'';
      if(submissionId)officialIds.add(submissionId);else if(roundId)legacyRounds.add(roundId);
      history.push({
        timestamp:r[0] instanceof Date?Utilities.formatDate(r[0],'GMT+8','yyyy-MM-dd HH:mm'):String(r[0]),
        quizType:r[3],score:r[4],details:r[5],roundId,status:'已完成'
      });
    });
  });
  const backup=ss.getSheetByName(QUIZ_RECEIPTS_SHEET);
  if(backup&&backup.getLastRow()>1){
    const rows=backup.getRange(2,1,backup.getLastRow()-1,11).getValues();
    rows.forEach(r=>{
      if(String(r[3]).trim()!==String(group).trim()||String(r[4]).trim()!==String(name).trim())return;
      const roundId=String(r[2]||'');
      if(officialIds.has(String(r[1])))return;
      if(String(r[7])==='已完成'&&legacyRounds.has(roundId)){legacyRounds.delete(roundId);return;}
      let details='[]';
      try{
        const p=JSON.parse(String(r[8]||'{}'));
        details=JSON.stringify(quizGrade_(p).details);
      }catch(err){console.error('考卷備份明細讀取失敗',err);}
      history.push({
        timestamp:r[0] instanceof Date?Utilities.formatDate(r[0],'GMT+8','yyyy-MM-dd HH:mm'):String(r[0]),
        quizType:String(r[5]||''),score:Number(r[6]),details,
        roundId,status:String(r[7]||'待補寫')
      });
    });
  }
  history.sort((a,b)=>new Date(b.timestamp.replace(' ','T'))-new Date(a.timestamp.replace(' ','T')));
  return {success:true,data:history};
}

// ==========================================
// 7. 系統配置、公告與地點
// ==========================================

function handleGetConfig() {
  const cached = getFromCache("sys_config");
  if (cached) return cached;

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Config') || ss.insertSheet('Config');
  const data = sheet.getDataRange().getValues();
  const config = {};
  data.slice(1).forEach(r => { if(r[0]) config[r[0].toString().trim()] = { start: r[1] instanceof Date ? Utilities.formatDate(r[1], "GMT+8", "yyyy-MM-dd HH:mm") : r[1].toString(), end: r[2] ? (r[2] instanceof Date ? Utilities.formatDate(r[2], "GMT+8", "yyyy-MM-dd HH:mm") : r[2].toString()) : "" }; });
  putInCache("sys_config", config, 600); // 快取 10 分鐘
  return config;
}

function v4QuizRound() {
  const props=PropertiesService.getScriptProperties();
  let id=props.getProperty('V4_QUIZ_ROUND_ID');
  if(!id) {
    id=Utilities.getUuid();
    props.setProperty('V4_QUIZ_ROUND_ID',id);
  }
  return id;
}
function v4QuizWindow(config) {
  const c=config['隨堂']||{};
  const parse=v=>{
    if(v instanceof Date)return v.getTime();
    if(!v)return NaN;
    const m=String(v).trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})[ T](\d{1,2}):(\d{1,2})$/);
    return m?Date.UTC(+m[1],+m[2]-1,+m[3],+m[4]-8,+m[5]):NaN;
  };
  const now=Date.now(),start=parse(c.start),end=parse(c.end);
  return Number.isFinite(start)&&Number.isFinite(end)&&end>start&&now>=start&&now<end;
}
function v4QuizSubmitted(group,name,roundId) {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  for(const sh of ss.getSheets()) {
    if(!sh.getName().startsWith('結果')||sh.getLastRow()<2)continue;
    const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
    const col=headers.indexOf('測驗梯次編號')+1;
    if(!col)continue;
    const data=sh.getRange(2,1,sh.getLastRow()-1,Math.max(3,col)).getValues();
    if(data.some(row=>String(row[1]).trim()===String(group).trim()&&String(row[2]).trim()===String(name).trim()&&String(row[col-1])===roundId))return true;
  }
  return false;
}
function handleUpdateConfig(configStr) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Config') || ss.insertSheet('Config');
  const updates = JSON.parse(configStr);
  if(sheet.getLastRow()===0)sheet.appendRow(['項目','開始','結束']);
  const data = sheet.getDataRange().getValues();
  for (let key in updates) {
    let found = false;
    for(let i=1; i<data.length; i++) { if(data[i][0] == key) { sheet.getRange(i+1, 2, 1, 2).setValues([[updates[key].start, updates[key].end || ""]]); found = true; break; } }
    if(!found) sheet.appendRow([key, updates[key].start, updates[key].end || ""]);
  }
  // 只有由關閉轉為開放時才建立新梯次；修改結束時間不會重設已提交資格。
  if(updates['隨堂']) {
    const previous={};
    data.slice(1).forEach(r=>{if(r[0])previous[String(r[0])]={start:r[1],end:r[2]};});
    const next=Object.assign({},previous,updates);
    if(!v4QuizWindow(previous)&&v4QuizWindow(next))
      PropertiesService.getScriptProperties().setProperty('V4_QUIZ_ROUND_ID',Utilities.getUuid());
  }
  removeFromCache("sys_config"); // 清除快取
  return { success: true };
}

function getAnnouncements() {
  const cached = getFromCache("announcements_data");
  if (cached) return { success: true, data: cached };

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Bulletin') || ss.insertSheet('Bulletin');
  const data = sheet.getDataRange().getValues();
  const list = data.slice(1).map((r, i) => ({ id: i+2, time: r[0] instanceof Date ? Utilities.formatDate(r[0], "GMT+8", "yyyy/MM/dd HH:mm") : r[0].toString(), title: r[1], content: r[2], link: r[3], visible: r[4] || 'Y' })).reverse();
  putInCache("announcements_data", list, 600); // 快取 10 分鐘
  return { success: true, data: list };
}

function updateAnnouncement(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Bulletin');
  const vals = [[new Date(), p.title, p.content, p.link, p.visible]];
  if (p.id) sheet.getRange(parseInt(p.id), 1, 1, 5).setValues(vals); else sheet.appendRow(vals[0]);
  removeFromCache("announcements_data"); // 清除快取
  return { success: true };
}

function getLocationsData() {
  const cached = getFromCache("locations_data");
  if (cached) return { success: true, data: cached };

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Locations') || ss.insertSheet('Locations');
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return { success: true, data: [{ name: "中心地點", lat: 24.13388, lng: 120.71792, radius: 500 }] };
  const locs = data.slice(1).map(row => ({ name: row[0].toString(), lat: parseFloat(row[1]), lng: parseFloat(row[2]), radius: parseFloat(row[3]) || 500 })).filter(loc => !isNaN(loc.lat));
  putInCache("locations_data", locs, 21600); // 快取 6 小時
  return { success: true, data: locs };
}

// ==========================================
// 8. 檔案系統
// ==========================================


/**
 * 改進：自動從 Config 工作表讀取 DRIVE_FOLDER_ID
 */
function handleFileUpload(p) {
  try {
    const config = handleGetConfig();
    const targetFolderId = (config['DRIVE_FOLDER_ID'] && config['DRIVE_FOLDER_ID'].start) ? config['DRIVE_FOLDER_ID'].start : PropertiesService.getScriptProperties().getProperty('V2_UPLOAD_FOLDER_ID');
    if (!targetFolderId) throw Error('尚未設定 DRIVE_FOLDER_ID 或 V2_UPLOAD_FOLDER_ID');
    
    const folder = DriveApp.getFolderById(targetFolderId);
    const blob = Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType, p.fileName);
    const file = folder.createFile(blob);
    //file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { success: true, url: file.getUrl() };
  } catch (err) {
    return { success: false, error: "上傳失敗。請確認資料夾 ID 是否正確，並已共用給後端帳號。錯誤資訊: " + err.toString() };
  }
}

function handleSaveTransferRecord(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('圖傳') || ss.insertSheet('圖傳');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['時間戳記', '組別', '上傳者', '原始檔名', '圖片網址']);
    sheet.getRange(1, 1, 1, 5).setBackground('#f1f5f9').setFontWeight('bold');
  }
  sheet.appendRow([new Date(), p.group, p.name, p.fileName, p.url]);
  return { success: true };
}

// ==========================================
// 9. 額外報表與區域統計
// ==========================================

function getRegionReport() {
  try {
    const targetSSId = '157JOJsLvrUlNVwZ93D4D0awO4KKIyM_G8sbXbKufuK4';
    const ss = SpreadsheetApp.openById(targetSSId);
    const sheet = ss.getSheetByName('區域');
    if (!sheet) return { success: false, error: '找不到工作表: 區域' };
    
    const data = sheet.getRange('F1:O84').getDisplayValues();
    return { success: true, data: data };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}


// ================================================================
// V2 安全與相容層：新增於原有後端，不刪除或清空任何既有工作表
// ================================================================
const V2_TZ = 'Asia/Taipei';
const V2_SESSION_SECONDS = 3 * 60 * 60;
// Multiple roles use one canonical comma-separated cell; exact aliases only.
// Primary role keeps the old scope checks compatible; permission checks use the full set.
const V2_ROLE_ORDER=['admin','teacher','leader','student','publisher','password_reset'];
const V2_ROLE_NAMES={admin:'ADMIN',teacher:'TEACHER',leader:'LEADER',student:'學員',publisher:'發布員',password_reset:'重設密碼'};
function v2RoleParse_(value) {
  const aliases={ADMIN:'admin','管理員':'admin',TEACHER:'teacher','老師':'teacher','教師':'teacher',LEADER:'leader','組長':'leader',STUDENT:'student',MEMBER:'student','學員':'student','組員':'student',PUBLISHER:'publisher','發布員':'publisher','發佈員':'publisher',PASSWORD_RESET:'password_reset',RESET_PASSWORD:'password_reset','重設密碼':'password_reset','重設密碼權限':'password_reset'};
  const parts=(Array.isArray(value)?value:[value]).flatMap(v=>String(v==null?'':v).split(/[,，、/／|｜+＋;；&＆\r\n]+/)).map(v=>v.trim().toUpperCase()).filter(Boolean);
  const invalid=parts.filter(v=>!Object.prototype.hasOwnProperty.call(aliases,v));
  const roles=V2_ROLE_ORDER.filter(k=>parts.some(v=>aliases[v]===k));
  return {roles,invalid};
}
function v2Roles(role) {
  const parsed=v2RoleParse_(role);
  // Fail closed for an invalid legacy field: never grant a partial privileged role.
  if(parsed.invalid.length||!parsed.roles.length)return ['student'];
  return parsed.roles.length===1&&parsed.roles[0]==='password_reset'?['student','password_reset']:parsed.roles;
}
function v2Role(role) {
  const levels=v2Roles(role);
  return ['admin','teacher','leader','publisher','student'].find(k=>levels.includes(k))||'student';
}
function v2CanonicalRoles_(role) {
  const parsed=v2RoleParse_(role);
  if(parsed.invalid.length||!parsed.roles.length)throw Error('請至少選擇一個有效的使用者權限');
  const roles=parsed.roles.length===1&&parsed.roles[0]==='password_reset'?['student','password_reset']:parsed.roles;
  return roles.map(k=>V2_ROLE_NAMES[k]).join(',');
}
function v2B64(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/,''); }
function v2Bytes(s) { return Utilities.newBlob(String(s)).getBytes(); }
function v2Secret() {
  const p = PropertiesService.getScriptProperties();
  let secret = p.getProperty('V2_SESSION_SECRET');
  if (!secret) {
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try { secret = p.getProperty('V2_SESSION_SECRET'); if (!secret) { secret = Utilities.getUuid()+Utilities.getUuid(); p.setProperty('V2_SESSION_SECRET',secret); } }
    finally { lock.releaseLock(); }
  }
  return secret;
}
function v2Digest(password,salt) {
  // SHA-256 with per-account salt; upgrade to dedicated identity provider for high-risk deployments.
  let v = String(salt)+':'+String(password);
  for (let i=0;i<1500;i++) v = v2B64(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v));
  return 'v2$'+salt+'$'+v;
}
function v2Compare(a,b) {
  a=String(a); b=String(b);
  let d=a.length ^ b.length;
  for (let i=0;i<Math.max(a.length,b.length);i++) d |= (a.charCodeAt(i)||0) ^ (b.charCodeAt(i)||0);
  return d===0;
}
function v2Find(group,name) {
  if(v3UsersEnabled()) {
    const data=v3GetUser(group,name);
    return data?{data:data,source:'script-properties'}:null;
  }
  const sh=v2UsersSheet(SpreadsheetApp.openById(SPREADSHEET_ID)),values=sh.getDataRange().getValues();
  const i=values.findIndex((r,j)=>j>0&&String(r[0]).trim()===String(group).trim()&&String(r[1]).trim()===String(name).trim());
  return i<0?null:{sheet:sh,row:i+1,data:values[i],source:'sheet'};
}

function v5PasswordStamp_(stored) {
  return v2B64(Utilities.computeHmacSha256Signature(String(stored),v2Secret()));
}
function v5RevokedKey_(sid) { return 'V5_REVOKED_'+sid; }
function v5Logout_(user) {
  return v2WithLock(()=>{
    const props=PropertiesService.getScriptProperties(), now=Math.floor(Date.now()/1000);
    const all=props.getProperties();
    Object.keys(all).filter(k=>k.startsWith('V5_REVOKED_') && Number(all[k])<=now).forEach(k=>props.deleteProperty(k));
    props.setProperty(v5RevokedKey_(user.sid),String(user.exp));
    logAction(user.name,user.group,'登出','登入憑證已撤銷',user.name);
    return {success:true};
  });
}
function v2Issue(user,stored,lineBinding) {
  const payload=v2B64(v2Bytes(JSON.stringify({g:String(user.group),n:String(user.name),sid:Utilities.getUuid(),iat:Math.floor(Date.now()/1000),pwd:v5PasswordStamp_(stored),line:lineBinding||null,exp:Math.floor(Date.now()/1000)+(v2Role(user.role)==='admin'?7200:V2_SESSION_SECONDS)})));
  const sig=v2B64(Utilities.computeHmacSha256Signature(payload,v2Secret()));
  return payload+'.'+sig;
}
function v2Session(token) {
  const parts=String(token||'').split('.');
  if(parts.length!==2) throw Error('請重新登入');
  const expected=v2B64(Utilities.computeHmacSha256Signature(parts[0],v2Secret()));
  if(!v2Compare(expected,parts[1])) throw Error('登入憑證無效');
  const payload=JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  if(!payload.sid || !payload.iat || !payload.pwd || !payload.exp || payload.exp<=Math.floor(Date.now()/1000)) throw Error('登入已逾時，請重新登入');
  const found=v2Find(payload.g,payload.n);
  if(!found || !found.data[2]) throw Error('使用者不存在或未註冊');
  if(PropertiesService.getScriptProperties().getProperty(v5RevokedKey_(payload.sid))) throw Error('登入已登出，請重新登入');
  if(!v2Compare(payload.pwd,v5PasswordStamp_(found.data[2]))) throw Error('密碼已變更，請重新登入');
  if(payload.line) {
    const binding=JSON.parse(PropertiesService.getScriptProperties().getProperty(payload.line.key)||'null');
    if(!binding || binding.id!==payload.line.id || binding.group!==String(found.data[0]) || binding.name!==String(found.data[1])) throw Error('LINE 綁定已解除，請重新登入');
  }
  if(v2Role(found.data[3])==='admin' && payload.iat+7200<=Math.floor(Date.now()/1000)) throw Error('管理員登入已逾時，請重新登入');
  return {group:String(found.data[0]),name:String(found.data[1]),role:String(found.data[3]||'學員'),roles:v2Roles(found.data[3]),level:v2Role(found.data[3]),sid:payload.sid,exp:payload.exp};
}
function v2HasAny_(user,roles) { return !!user && (user.role!=null?v2Roles(user.role):[user.level]).some(k=>roles.includes(k)); }
function v2Require(user,roles) { if(!v2HasAny_(user,roles)) throw Error('權限不足，無法執行此操作'); }
function v2Register(data) {
  const code=PropertiesService.getScriptProperties().getProperty('V2_REGISTRATION_CODE');
  if(!code) return {success:false,error:'首次註冊尚未啟用，請管理員先設定 V2_REGISTRATION_CODE'};
  if(!v2Compare(String(data.registrationCode||''),code)) return {success:false,error:'註冊驗證碼錯誤'};
  const pw=String(data.password||'');
  if(pw.length<8 || pw.length>128) return {success:false,error:'密碼請設定 8 至 128 個字元'};
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const u=v2Find(data.group,data.name);
    if(!u) return {success:false,error:'名單查無此人'};
    if(String(u.data[2]||'').trim()) return {success:false,error:'此帳號已註冊'};
    if(v3UsersEnabled()) {
      const updated=u.data.slice();
      updated[2]=pw; updated[4]=new Date().toISOString();
      v3SaveUser(updated);
    } else {
      u.sheet.getRange(u.row,3).setValue(pw);
      u.sheet.getRange(u.row,5).setValue(new Date());
    }
    logAction(data.name,data.group,'註冊','V2 安全註冊',data.name);
    return {success:true};
  } finally { lock.releaseLock(); }
}
function v2Login(data) {
  // Initialize secret outside lock to avoid nested lock on first deployment.
  v2Secret();
  return v2WithLock(()=>v5LoginLocked_(data));
}
function v5LoginLocked_(data) {
  const u=v2Find(data.group,data.name);
  if(!u) return {success:false,error:'帳號或密碼錯誤'};
  const key='V5_FAIL_'+v2B64(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify([String(u.data[0]).trim(),String(u.data[1]).trim()])));
  const props=PropertiesService.getScriptProperties(),now=Date.now();
  let state=JSON.parse(props.getProperty(key)||'null');
  if(!state || state.until<=now) state={count:0,until:now+300000};
  if(state.count>=5) return {success:false,error:'登入失敗次數過多，請於 '+Math.ceil((state.until-now)/60000)+' 分鐘後再試'};
  const pw=String(data.password||''), stored=String(u.data[2]||'');
  // 保留原有 Users C 欄密碼格式，不自動轉換、不改寫。
  // 兼容先前測試版可能已產生的 v2$ 密碼紀錄。
  let valid=false;
  if(stored.startsWith('v2$')) {
    const parts=stored.split('$');
    valid=parts.length===3 && v2Compare(v2Digest(pw,parts[1]),stored);
  } else {
    valid=!!stored && v2Compare(stored,pw);
  }
  if(!valid) {
    state.count++; if(state.count>=5) state.until=now+300000;
    props.setProperty(key,JSON.stringify(state));
    logAction(String(u.data[1]),String(u.data[0]),'登入失敗',state.count>=5?'暫時限制登入 5 分鐘':'密碼驗證失敗','系統');
    return {success:false,error:state.count>=5?'登入失敗達 5 次，請於 5 分鐘後再試':'帳號或密碼錯誤'};
  }
  props.deleteProperty(key);
  const user={name:String(u.data[1]),group:String(u.data[0]),role:String(u.data[3]||'學員')};
  logAction(user.name,user.group,'登入','V2 登入成功',user.name);
  return {success:true,...user,roles:v2Roles(user.role),token:v2Issue(user,stored)};
}
function v2WithLock(fn) {
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {return fn();} finally {lock.releaseLock();}
}
function v2SignIn(p,user) {
  return v2WithLock(()=>v2SignInLocked_(p,user));
}
function v2SignInLocked_(p,user) {
    const group=String(p.group||user.group).trim(),name=String(p.name||user.name).trim();
    const manual=Object.prototype.hasOwnProperty.call(p,'leaveType');
    const proxy=manual||attendanceKey_(group,name)!==attendanceKey_(user.group,user.name);
    if(proxy) v2Require(user,['admin','teacher','leader']);
    if(user.level==='leader' && group!==String(user.group).trim()) throw Error('組長只能處理自己的組別');
    if(!v2Find(group,name)) throw Error('簽到名單不存在');
    const status=manual?String(p.leaveType||'').trim():'正常出席';
    if(!['正常出席','晚到','公假','事假','病假'].includes(status)) throw Error('不支援的出席狀態');
    const hasReason=Object.prototype.hasOwnProperty.call(p,'reason');
    const reason=manual&&hasReason?String(p.reason==null?'':p.reason):'';
    if(reason.length>1000)throw Error('備註請勿超過 1000 字');
    const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet=ss.getSheetByName('簽到'+Utilities.formatDate(new Date(),"GMT+8","yyyy/MM/dd"));
    const found=attendanceLatestRow_(sheet,group,name);
    if(found) {
      // 學員正常簽到仍防重複；只有經驗證的管理人員可修正現有紀錄。
      if(!manual) return {success:false,error:'今日已有簽到紀錄，請勿重複提交'};
      const oldStatus=String(found.data[3]||''),oldReason=String(found.data[4]||'');
      const nextReason=hasReason?reason:oldReason;
      const changed=oldStatus!==status||oldReason!==nextReason;
      // 更正採追加方式：原始紀錄完整保留。A 欄沿用原簽到時間，
      // 更正發生的時間、操作人及修改前後狀態由 Log 另外記錄。
      const originalTime=attendanceTime_(found.data[0])?found.data[0]:new Date();
      if(changed) {
        sheet.appendRow([originalTime,group,name,status,attendanceText_(nextReason)]);
        SpreadsheetApp.flush();
        logAction(name,group,'更正出席（新增紀錄）','狀態：'+oldStatus+' → '+status+'；備註：'+oldReason+' → '+nextReason,user.name);
      }
      // 重送完全相同的狀態與備註，不必再新增內容相同的一筆。
      return {success:true,updated:true,appended:changed,unchanged:!changed,attendance:{group,name,time:attendanceTime_(originalTime),note:status,reason:nextReason}};
    }
    // 沒有現有紀錄才補登，仍使用原簽到格式與操作日誌。
    const result=legacyHandleSignIn({group,name,leaveType:status,reason:attendanceText_(reason),admin:user.name});
    SpreadsheetApp.flush();
    return {...result,updated:false};
}
// V3.2 使用者管理：僅管理員可透過已驗證的工作階段操作。
// 只回傳公開管理欄位，永不回傳密碼或雜湊。
function v3UserPublic(r) {
  return {group:String(r[0]||''),name:String(r[1]||''),role:String(r[3]||'學員'),roles:v2Roles(r[3]),registeredAt:String(r[4]||''),registered:!!String(r[2]||'')};
}
function v3AdminUsersList(user) {
  v2Require(user,['admin']);
  if(!v3UsersEnabled()) throw Error('請先完成 USERS 遷移，才能使用帳號管理');
  const bound=new Set(lineBindings_().map(b=>JSON.stringify([b.group,b.name])));
  return {success:true,data:v3AllUsers().map(v3UserPublic).map(u=>({...u,lineBound:bound.has(JSON.stringify([u.group,u.name]))})).sort((a,b)=>a.group.localeCompare(b.group,'zh-Hant')||a.name.localeCompare(b.name,'zh-Hant'))};
}
// V3.3：USERS/Users A、B 欄增量同步。C/D/E 永不讀取或覆寫。
// 同步只新增 GS 中不存在的 (組別,姓名)；既有記錄完全不變。
function v3GetImportSheet() {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh=ss.getSheetByName('USERS')||ss.getSheetByName('Users');
  if(!sh) {
    sh=ss.insertSheet('USERS');
    sh.getRange(1,1,1,2).setValues([['組別','姓名']]);
  }
  return sh;
}
function v3ImportABPreview() {
  if(!v3UsersEnabled()) throw Error('請先完成 USERS 帳號遷移');
  const sh=v3GetImportSheet(), last=sh.getLastRow();
  const rows=last>1?sh.getRange(2,1,last-1,2).getDisplayValues():[];
  const props=PropertiesService.getScriptProperties().getProperties();
  const seen=new Set(),pending=[],duplicates=[],invalid=[];
  let existing=0,blank=0;
  rows.forEach((r,i)=>{
    const group=String(r[0]||'').trim(),name=String(r[1]||'').trim(),row=i+2;
    if(!group&&!name){blank++;return;}
    if(!group||!name){invalid.push(row);return;}
    if(group==='組別'&&name==='姓名') {invalid.push(row);return;}
    if(group.length>80||name.length>80){invalid.push(row);return;}
    let key;
    try {key=v3UserKey(group,name);} catch(e) {invalid.push(row);return;}
    if(seen.has(key)){duplicates.push(row);return;}
    seen.add(key);
    if(Object.prototype.hasOwnProperty.call(props,key)) {existing++;return;}
    pending.push({row,group,name});
  });
  return {success:true,sheet:sh.getName(),scanned:rows.length,existing,blank,duplicates,invalid,
    newCount:pending.length,pending:pending.slice(0,30),_pending:pending};
}
function v3SyncImportAB() {
  return v2WithLock(()=>{
    const plan=v3ImportABPreview();
    if(plan.invalid.length||plan.duplicates.length) throw Error('A/B 名單有不完整或重複資料，請先修正。缺漏列：'+plan.invalid.join(',')+'；重複列：'+plan.duplicates.join(','));
    // 容量及筆數保守限制；超過時不寫入任何新資料。
    if(plan._pending.length>500) throw Error('單次新增超過 500 筆，請分批匯入');
    const props=PropertiesService.getScriptProperties();
    const original=props.getProperties();
    const toWrite={};
    plan._pending.forEach(p=>{
      const key=v3UserKey(p.group,p.name);
      if(Object.prototype.hasOwnProperty.call(original,key)) return;
      toWrite[key]=JSON.stringify([p.group,p.name,'','學員','']);
    });
    const currentBytes=Object.keys(original).reduce((n,k)=>n+Utilities.newBlob(k+original[k]).getBytes().length,0);
    const addedBytes=Object.keys(toWrite).reduce((n,k)=>n+Utilities.newBlob(k+toWrite[k]).getBytes().length,0);
    if(currentBytes+addedBytes>420000) throw Error('Script Properties 儲存容量接近上限，請停止匯入並評估資料庫');
    if(Object.keys(toWrite).length) props.setProperties(toWrite,false);
    removeFromCache('teams_data');
    return {success:true,sheet:plan.sheet,added:Object.keys(toWrite).length,skippedExisting:plan.existing,blank:plan.blank,message:'已新增未註冊帳號，既有密碼、權限與註冊日期完全未修改'};
  });
}
function v3AdminImportPreview(user) {
  v2Require(user,['admin']);
  const p=v3ImportABPreview();
  delete p._pending;
  return p;
}
// Apps Script 編輯器也可手動執行，須由有專案編輯權的人操作。
function syncUsersABToScriptProperties() {
  const result=v3SyncImportAB();
  Logger.log(JSON.stringify(result));
  return result;
}
// 重設密碼是獨立授權：委派者可重設既有非管理員帳號，不可修改身分、權限或 LINE 綁定。
function v3PasswordResetActor_(user,adminOnly=false) {
  const allowed=adminOnly?['admin']:['admin','password_reset'];
  v2Require(user,allowed);
  const actor=v3GetUser(user.group,user.name);
  if(!actor||!actor[2])throw Error('登入帳號不存在或未註冊');
  const current={...user,group:String(actor[0]),name:String(actor[1]),role:String(actor[3]||'學員'),level:v2Role(actor[3])};
  v2Require(current,allowed);
  return current;
}
function v3PasswordResetAllowed_(user,record) {
  if(!record||!user)return false;
  if(v2HasAny_(user,['admin']))return true;
  if(!v2HasAny_(user,['password_reset']))return false;
  const target=v2RoleParse_(record[3]||'學員');
  // 不明權限一律交由管理員；任何含 ADMIN 的複合角色都禁止被委派者重設。
  return !target.invalid.length&&target.roles.length>0&&!target.roles.includes('admin');
}
function v3PasswordResetList_(user) {
  if(!v3UsersEnabled())throw Error('請先完成 USERS 遷移');
  const actor=v3PasswordResetActor_(user);
  return {success:true,data:v3AllUsers().filter(row=>v3PasswordResetAllowed_(actor,row)).map(row=>({
    group:String(row[0]),name:String(row[1]),role:String(row[3]||'學員'),registered:!!String(row[2]||'')
  })).sort((a,b)=>a.group.localeCompare(b.group,'zh-Hant')||a.name.localeCompare(b.name,'zh-Hant'))};
}
function v3PasswordReset_(p,user,adminOnly=false) {
  v2Require(user,adminOnly?['admin']:['admin','password_reset']);
  if(!v3UsersEnabled())throw Error('請先完成 USERS 遷移');
  const group=String(p.group||'').trim(),name=String(p.name||'').trim();
  if(!group||!name||group.length>80||name.length>80)throw Error('組別及姓名必填，且不得超過 80 字');
  if(typeof p.password!=='string'||p.password.length<8||p.password.length>128)throw Error('新密碼須為 8 至 128 字');
  return v2WithLock(()=>{
    // 鎖內重新確認操作人的即時權限及目標的現行角色，不信任前端提供的角色。
    const actor=v3PasswordResetActor_(user,adminOnly);
    const existing=v3GetUser(group,name);
    if(!existing||!v3PasswordResetAllowed_(actor,existing))throw Error('無權重設此帳號，管理員或權限不明帳號僅限管理員處理');
    const updated=existing.slice();
    updated[2]=v2Digest(p.password,Utilities.getUuid());
    updated[4]=updated[4]||new Date().toISOString();
    v3SaveUser(updated);
    logAction(name,group,'密碼重設','原登入憑證將失效',actor.name);
    removeFromCache('teams_data');
    return {success:true,message:'密碼已重設'};
  });
}
function v3AdminUserMutation(p,user) {
  v2Require(user,['admin']);
  if(!v3UsersEnabled()) throw Error('請先完成 USERS 遷移');
  const action=String(p.action||'');
  if(action==='adminResetUserPassword')return v3PasswordReset_(p,user,true);
  const group=String(p.group||'').trim(),name=String(p.name||'').trim();
  if(!group||!name||group.length>80||name.length>80) throw Error('組別及姓名必填，且不得超過 80 字');
  const role=v2CanonicalRoles_(p.roles!=null?p.roles:(p.role==null?'學員':p.role));
  return v2WithLock(()=>{
    const existing=v3GetUser(group,name);
    const props=PropertiesService.getScriptProperties();
    if(action==='adminCreateUser') {
      if(existing) throw Error('此組別與姓名已存在');
      const password=String(p.password||'');
      if(password && (password.length<8||password.length>128)) throw Error('初始密碼須為 8 至 128 字');
      const stored=password?v2Digest(password,Utilities.getUuid()):'';
      const record=[group,name,stored,role,password?new Date().toISOString():''];
      v3SaveUser(record);
      logAction(name,group,'新增帳號','權限：'+role,user.name);
    } else if(action==='adminUpdateUser') {
      const oldGroup=String(p.oldGroup||'').trim(),oldName=String(p.oldName||'').trim();
      const old=v3GetUser(oldGroup,oldName);
      if(!old) throw Error('找不到原使用者');
      if(oldGroup===user.group&&oldName===user.name && (group!==oldGroup||name!==oldName||v2Role(role)!=='admin')) throw Error('不能變更自己的帳號識別或取消自己的管理員權限');
      if((oldGroup!==group||oldName!==name)&&existing) throw Error('新組別與姓名已有帳號');
      const updated=old.slice();updated[0]=group;updated[1]=name;updated[3]=role;
      v3SaveUser(updated);
      if(String(old[3]||'學員')!==role)logAction(name,group,'調整使用者權限',String(old[3]||'學員')+' → '+role,user.name);
      if(oldGroup!==group||oldName!==name) {
        lineUnbind_(oldGroup,oldName,user);
        props.deleteProperty(v3UserKey(oldGroup,oldName));
      }
    } else throw Error('不支援的管理操作');
    removeFromCache('teams_data');
    return {success:true,message:'使用者資料已更新'};
  });
}
function v2Get(e) {
  try {
    const p=e&&e.parameter||{}, action=String(p.action||'');
    const publicActions=['getTeamsData'];
    const session=publicActions.includes(action)?null:v2Session(p.token);
    if(action==='adminListUsers') return JSONResponse(v3AdminUsersList(session));
    if(action==='listPasswordResetUsers')return JSONResponse(v3PasswordResetList_(session));
    if(action==='adminPreviewABImport') return JSONResponse(v3AdminImportPreview(session));
    if(action==='validateSession') return JSONResponse({success:true,name:session.name,group:session.group,role:session.role,roles:session.roles});
    if(action==='getQuizReceipt') {
      const rec=quizReceiptById_(String(p.submissionId||''));
      if(!rec)return JSONResponse({success:true,received:false});
      if(String(rec.data[3])!==session.group||String(rec.data[4])!==session.name)throw Error('無權查詢此考卷');
      return JSONResponse(quizReceiptStatus_(rec));
    }
    if(action==='getQuizStatus') {
      const roundId=v4QuizRound();
      return JSONResponse({success:true,roundId,open:v4QuizWindow(handleGetConfig()),submitted:false});
    }
    if(action==='getQuizQuestions' || action==='getQuizLiveUpdate') {
      v2Require(session,['admin','teacher','leader','student','publisher']);
      if(action==='getQuizLiveUpdate'||String(p.live)==='1') {
        const roundId=v4QuizRound();
        if(String(p.roundId||'')!==roundId)return JSONResponse({success:true,liveSupported:true,roundChanged:true,roundId});
        if(action==='getQuizQuestions'&&!v4QuizWindow(handleGetConfig()))throw Error('測驗目前未開放');
        const view=quizLiveView_(String(p.quizType||''),roundId,action==='getQuizQuestions');
        return JSONResponse({...view,liveSupported:true,roundId,data:String(p.revision||'')===view.revision?undefined:view.data});
      }
      return JSONResponse({success:true,data:v2QuizQuestions(String(p.quizType||''))});
    }
    if(action==='getAnnouncements' && !v2HasAny_(session,['admin','teacher','publisher'])) {
      const result=getAnnouncements();
      if(result.success)result.data=(result.data||[]).filter(a=>String(a.visible||'Y').toUpperCase()!=='N');
      return JSONResponse(result);
    }
    if(action==='getAttendanceReport') {v2Require(session,['admin','teacher','leader']); p.role=session.role;p.group=session.group;}
    if(action==='getHomeworkReport') {
      v2Require(session,['admin','teacher','leader']);
      // 先以登入憑證判定權限，再於伺服器端過濾，不能信任前端傳來的組別。
      if(session.level==='leader') {
        const report=getHomeworkReport(p.topic);
        if(report.success) report.data=(report.data||[]).filter(row=>String(row.group||'').trim()===String(session.group||'').trim());
        return JSONResponse(report);
      }
    }
    if(action==='getBonusStats') {
      v2Require(session,['admin','teacher','leader']);
      const result=getBonusStats(session.level==='leader'?'':p.sheetName,session.level==='admin');
      if(session.level==='leader')result.availableSheets=[];
      return JSONResponse(result);
    }
    // 測驗開放時間由所有已登入使用者共用；不能只允許管理員讀取 Config。
    if(action==='getRegionReport') v2Require(session,['admin','teacher']);
    if(action==='getConfig') v2Require(session,['admin','teacher','leader','student','publisher']);
    if(['getHistory','getUserHomeworkHistory','checkAttendance'].includes(action)) {
      const targetGroup=String(p.group||''),targetName=String(p.name||'');
      if(targetGroup!==session.group || targetName!==session.name) {
        v2Require(session,['admin','teacher','leader']);
        if(session.level==='leader' && targetGroup!==session.group) throw Error('不可查看其他組別');
      }
    }
    if(action==='getLocations') v2Require(session,['admin','teacher','leader','student','publisher']);
    return legacyDoGet({parameter:p});
  } catch(err) {return JSONResponse({success:false,error:err.message||String(err)});}
}

function v2QuizQuestions(type) {
  const ids={'隨堂':0,'論語':1250135497,'性理':1342680959,'道德經':1246480043,'六祖':1302889740};
  if(!Object.prototype.hasOwnProperty.call(ids,type)) throw Error('不支援的測驗科目');
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  function read(gid) {
    const sh=ss.getSheets().find(x=>x.getSheetId()===gid);
    if(!sh) throw Error('找不到題庫工作表 gid='+gid);
    return sh.getDataRange().getValues().map(r=>{
      const cells=r.map(x=>String(x===null?'':x));
      const c0=(cells[0]||'').trim(),c1=(cells[1]||'').trim();
      const offset=(c0.length>0 && c0.length<=5 && /^[Qq\d\.\s]+$/.test(c0) && c1.length>c0.length)?1:0;
      const question=(cells[offset]||'').trim();
      // 排除中文／英文題庫欄位標題，避免把 question/options 當成第一題。
      const normalizedQuestion=question.toLowerCase().replace(/\s+/g,'').replace(/[：:]/g,'');
      if(!question || ['題目','題目內容','question','questions','questiontext'].includes(normalizedQuestion)) return null;
      const split=x=>String(x||'').split(/[,，\n;]+/).map(v=>v.trim()).filter(Boolean);
      return {question,type:(cells[offset+1]||'single').toLowerCase().trim(),options:split(cells[offset+2]),answer:split(cells[offset+3]),score:parseFloat(cells[offset+4])||0,
        photo:(cells[offset+5]||'').trim(),isBonus:['是','yes','true','y','1'].includes((cells[offset+6]||'').toLowerCase().trim())};
    }).filter(Boolean);
  }
  return [...read(ids['隨堂']),...read(ids[type])];
}
// Live quiz: the browser gets display-only data; the server always grades by the latest bank.
function quizLiveUnique_(values) {
  return [...new Set([].concat(values||[]).map(String).map(v=>v.trim()).filter(Boolean))];
}
function quizLivePublic_(q) {
  return {question:String(q.question||''),type:String(q.type||'single').toLowerCase().trim(),options:quizLiveUnique_(q.options),photo:String(q.photo||''),isBonus:!!q.isBonus};
}
function quizLiveLayoutSame_(sent,actual) {
  const x=quizLivePublic_(sent),y=quizLivePublic_(actual);
  return x.question===y.question&&x.type===y.type&&x.isBonus===y.isBonus&&JSON.stringify(x.options.slice().sort())===JSON.stringify(y.options.slice().sort());
}
function quizLiveView_(type,roundId,fresh) {
  if(!['隨堂','論語','性理','道德經','六祖'].includes(type))throw Error('不支援的測驗科目');
  const key='QUIZ_LIVE_DISPLAY_V1_'+roundId+'_'+type,cache=CacheService.getScriptCache();
  if(!fresh){
    try{const saved=cache.get(key);if(saved)return JSON.parse(saved);}catch(_){}
  }
  const data=v2QuizQuestions(type).map(quizLivePublic_);
  if(!data.length)throw Error('題庫沒有可用題目');
  const revision=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(data),Utilities.Charset.UTF_8).map(x=>('0'+(x&255).toString(16)).slice(-2)).join('');
  const result={success:true,data,revision};
  try{cache.put(key,JSON.stringify(result),15);}catch(_){}
  return result;
}
function v2VerifyQuiz(p) {
  const sent=JSON.parse(p.quizDataJson||'[]'),answers=JSON.parse(p.userAnswersJson||'[]');
  const actual=v2QuizQuestions(String(p.quizType||''));
  if(!Array.isArray(sent)||!Array.isArray(answers)||sent.length!==actual.length||answers.length!==actual.length||!actual.length)throw Error('題庫題數已變更，原作答已保留於本機；請勿重新整理，聯絡管理員核對');
  actual.forEach((q,i)=>{
    const a=sent[i],u=answers[i];
    // 題目、題型、加分旗標及不同選項內容必須一致；圖片、正解、配分、重複選項或答案不影響收件。
    if(!a||!quizLiveLayoutSame_(a,q))throw Error('題目結構已變更（第 '+(i+1)+' 題），原作答已保留於本機，請聯絡管理員核對');
    if(!u||typeof u.userAnswer!=='string'||u.userAnswer.length>10000||(u.question!=null&&String(u.question)!==q.question))throw Error('作答資料格式不符：第 '+(i+1)+' 題');
  });
  // 使用伺服器真實最新答案、配分及圖片；去除同題完全相同的答案與選項。
  const normalized=actual.map(q=>({...q,answer:quizLiveUnique_(q.answer),options:quizLiveUnique_(q.options)}));
  p.quizDataJson=JSON.stringify(normalized);
  p.userAnswersJson=JSON.stringify(answers.map((u,i)=>({question:normalized[i].question,userAnswer:u.userAnswer.trim()||'未作答',isBonus:normalized[i].isBonus,photo:normalized[i].photo})));
  // 認證憑證只用於驗證，不應寫進收件備份。
  delete p.token;
}

const QUIZ_RECEIPTS_SHEET='考卷收件備份';
function quizReceipts_() {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh=ss.getSheetByName(QUIZ_RECEIPTS_SHEET);
  if(!sh) {
    sh=ss.insertSheet(QUIZ_RECEIPTS_SHEET);
    sh.appendRow(['收件時間','提交編號','梯次編號','組別','姓名','科目','分數','狀態','完整提交資料','完成時間','錯誤訊息']);
    sh.setFrozenRows(1);
  }
  return sh;
}
function quizReceiptById_(id) {
  const sh=quizReceipts_(),last=sh.getLastRow();
  if(last<2)return null;
  const rows=sh.getRange(2,1,last-1,11).getValues();
  const i=rows.findIndex(r=>String(r[1])===String(id));
  return i<0?null:{sh,row:i+2,data:rows[i]};
}
function quizReceiptByPerson_(group,name,roundId) {
  const sh=quizReceipts_(),last=sh.getLastRow();
  if(last<2)return null;
  const rows=sh.getRange(2,1,last-1,8).getValues();
  const i=rows.findIndex(r=>String(r[2])===roundId&&String(r[3])===group&&String(r[4])===name);
  return i<0?null:{sh,row:i+2,data:rows[i]};
}
function quizReceiptStatus_(record) {
  return {success:true,received:true,submissionId:String(record.data[1]),score:Number(record.data[6]),status:String(record.data[7])};
}
function quizReceive_(p,user) {
  delete p.recovery; // Reserved for ADMIN import.
  if(String(p.group)!==user.group||String(p.name)!==user.name)throw Error('只能提交自己的考卷');
  const id=String(p.submissionId||'');
  if(!/^[a-zA-Z0-9_-]{8,128}$/.test(id))throw Error('提交編號無效');
  const existing=quizReceiptById_(id);
  if(existing) {
    if(String(existing.data[3])!==user.group||String(existing.data[4])!==user.name)throw Error('無權存取此提交');
    return quizReceiptStatus_(existing);
  }
  if(String(p.roundId||'')!==v4QuizRound())throw Error('測驗梯次已變更');
  if(!v4QuizWindow(handleGetConfig()))throw Error('測驗已關閉');
  v2VerifyQuiz(p);
  const score=quizGrade_(p).score;
  const sh=quizReceipts_();
  sh.appendRow([new Date(),id,p.roundId,user.group,user.name,p.quizType,score,'待寫入',JSON.stringify(p),'','']);
  SpreadsheetApp.flush();
  const record=quizReceiptById_(id);
  // Durable receipt confirmed. Official write is handled by the scheduled repair job.
  return quizReceiptStatus_(record);
}
function quizOfficialById_(id) {
  if(!id)return false;
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  for(const sh of ss.getSheets()){
    if(!sh.getName().startsWith('結果')||sh.getLastRow()<2)continue;
    const col=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].indexOf('提交編號')+1;
    if(col&&sh.getRange(2,col,sh.getLastRow()-1,1).getValues().some(r=>String(r[0])===String(id)))return true;
  }
  return false;
}
function quizFinalize_(record) {
  if(!record)throw Error('找不到考卷備份');
  if(String(record.data[7])==='已完成')return;
  try {
    const p=JSON.parse(String(record.data[8]));
    p.receivedAt=record.data[0] instanceof Date?record.data[0].toISOString():String(record.data[0]);
    if(!quizOfficialById_(p.submissionId)) {
      const result=handleSubmitQuiz(p,true);
      if(result.status!=='success')throw Error(result.error||'成績寫入失敗');
    }
    record.sh.getRange(record.row,8).setValue('已完成');
    record.sh.getRange(record.row,10).setValue(new Date());
    record.sh.getRange(record.row,11).clearContent();
  } catch(err) {
    record.sh.getRange(record.row,8).setValue('待補寫');
    record.sh.getRange(record.row,11).setValue(String(err.message||err));
  }
}
function quizInstallRepairTrigger() {
  const fn='quizRepairPending';
  if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===fn))
    ScriptApp.newTrigger(fn).timeBased().everyMinutes(1).create();
}
function quizRepairPending() {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return;
  try {
    const sh=quizReceipts_(),last=sh.getLastRow();
    if(last<2)return;
    const rows=sh.getRange(2,1,last-1,8).getValues();
    let n=0;
    for(let i=0;i<rows.length&&n<10;i++) {
      if(!['待寫入','待補寫'].includes(String(rows[i][7])))continue;
      quizFinalize_({sh,row:i+2,data:sh.getRange(i+2,1,1,11).getValues()[0]});
      n++;
    }
  } finally {lock.releaseLock();}
}

function v2Post(e) {
  try {
    const p=JSON.parse(e.postData.contents||'{}'),action=String(p.action||'');
    if(action==='lineBotIdentity') return JSONResponse(lineBotIdentity_(p));
    if(action==='lineBotCommand') return JSONResponse(lineBotCommand_(p));
    if(action==='read') return v2Get({parameter:{...p.params,token:p.token}});
    if(action==='login') return JSONResponse(v2Login(p));
    if(action==='register') return JSONResponse(v2Register(p));
    if(action==='lineStart') return JSONResponse(lineStart_());
    if(action==='lineCallback') return JSONResponse(lineCallback_(p));
    if(action==='lineBind') return JSONResponse(lineBind_(p));
    if(action==='lineLiffMatch') return JSONResponse(lineLiffMatch_(p));
    const user=v2Session(p.token);
    if(['adminRegradeMonths','adminPreviewMonthRegrade','adminApplyMonthRegrade'].includes(action)) {
      v2Require(user,['admin']);
      if(action==='adminRegradeMonths')return JSONResponse(regradeMonths_());
      if(action==='adminPreviewMonthRegrade')return JSONResponse(regradePreview_(p));
      return JSONResponse(v2WithLock(()=>regradeApply_(p,user)));
    }
    if(['adminPreviewRecoveryBank','adminImportRecoveredQuizCurrent'].includes(action)) return JSONResponse(recoveryV3Action_(p,user));
    if(action==='logout') return JSONResponse(v5Logout_(user));
    if(action==='lineStatus') return JSONResponse({success:true,bound:!!lineFindAccount_(user.group,user.name)});
    if(action==='lineUnbind') return JSONResponse(v2WithLock(()=>lineUnbind_(user.group,user.name,user)));
    if(action==='adminLineUnbind') {v2Require(user,['admin']);return JSONResponse(v2WithLock(()=>lineUnbind_(String(p.group),String(p.name),user)));}
    if(action==='saveBonusGroups') {v2Require(user,['admin']);return JSONResponse(v2WithLock(()=>saveBonusGroups_(p.groups)));}
    if(action==='adminImportRecoveredQuiz') {v2Require(user,['admin']);return JSONResponse(v2WithLock(()=>adminImportRecoveredQuiz_(p.record,user)));}
    if(action==='receiveQuiz') return JSONResponse(v2WithLock(()=>quizReceive_(p,user)));
    if(action==='retryQuizReceipt') return JSONResponse(v2WithLock(()=>quizReceive_(p,user)));
    if(action==='adminSyncABImport') {v2Require(user,['admin']);return JSONResponse(v3SyncImportAB());}
    if(action==='resetUserPassword')return JSONResponse(v3PasswordReset_(p,user));
    if(['adminCreateUser','adminUpdateUser','adminResetUserPassword'].includes(action)) return JSONResponse(v3AdminUserMutation(p,user));
    const admin=['admin'],staff=['admin','teacher'],lead=['admin','teacher','leader'];
    const permissions={updateConfig:staff,updateAnnouncement:[...staff,'publisher'],updateHomeworkSettings:staff,createBonusSheet:admin,addBonusPoints:lead,uploadFile:['admin','teacher','leader','publisher','student'],saveTransferRecord:['admin','teacher','leader','publisher','student'],signIn:lead};
    if(permissions[action] && action!=='signIn') v2Require(user,permissions[action]);
    if(action==='updateConfig' && user.level==='teacher') {
      const config=JSON.parse(p.config);
      const allowed=['隨堂','論語','性理','道德經','六祖'];
      if(!config || typeof config!=='object' || Array.isArray(config) || Object.keys(config).some(k=>!allowed.includes(k)))
        throw Error('老師僅可修改測驗時段，其他系統設定限管理員');
    }
    if(action==='signIn') return JSONResponse(v2SignIn(p,user));
    if(action==='addBonusPoints' && user.level==='leader' && String(p.group)!==user.group) throw Error('組長只能為自己組別加分');
    if(['submitHomework','submitQuiz'].includes(action)) {
      if(String(p.group)!==user.group || String(p.name)!==user.name) throw Error('只能提交自己的資料');
    }
    if(['addBonusPoints','saveTransferRecord'].includes(action)) p.admin=user.name;
    if(action==='submitQuiz') {
      if(!p.roundId || String(p.roundId)!==v4QuizRound()) throw Error('測驗梯次已變更，請重新載入考卷');
      p.submissionId=String(p.submissionId||Utilities.getUuid());
      return JSONResponse(v2WithLock(()=>quizReceive_(p,user)));
    }
    if(action==='createBonusSheet') return JSONResponse(v2WithLock(()=>handleCreateBonusSheet(user.name)));
    if(['addBonusPoints','submitHomework','submitQuiz','updateConfig','updateAnnouncement','updateHomeworkSettings'].includes(action))
      return v2WithLock(()=>legacyDoPost({postData:{contents:JSON.stringify(p)}}));
    return legacyDoPost({postData:{contents:JSON.stringify(p)}});
  } catch(err) {return JSONResponse({success:false,error:err.message||String(err)});}
}
function doGet(e) {return v2Get(e);}
function doPost(e) {return v2Post(e);}

// LINE Login 2.1 — 00 only. No provider access tokens or secrets persisted in browser.
const LINE_REDIRECT_='https://chy0205.github.io/00/';
const LINE_BIND_PREFIX_='V6_LINE_BIND_';
function lineConfig_(){
  const p=PropertiesService.getScriptProperties();
  const id=p.getProperty('LINE_CHANNEL_ID'),secret=p.getProperty('LINE_CHANNEL_SECRET');
  if(!id||!secret)throw Error('LINE 登入尚未設定');
  return {id,secret};
}
function lineRandom_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}
function lineHash_(s){return v2B64(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s));}
function lineStart_(){
  const cfg=lineConfig_(),state=lineRandom_(),nonce=lineRandom_(),verifier=lineRandom_();
  CacheService.getScriptCache().put('LINE_STATE_'+state,JSON.stringify({nonce,verifier}),600);
  const args={response_type:'code',client_id:cfg.id,redirect_uri:LINE_REDIRECT_,state,scope:'openid',nonce,code_challenge:lineHash_(verifier),code_challenge_method:'S256'};
  return {success:true,state,url:'https://access.line.me/oauth2/v2.1/authorize?'+Object.keys(args).map(k=>k+'='+encodeURIComponent(args[k])).join('&')};
}
function lineTake_(prefix,key){
  if(!/^[a-f0-9]{64}$/.test(String(key)))throw Error('LINE 驗證資料無效');
  return v2WithLock(()=>{
    const cache=CacheService.getScriptCache(),k=prefix+key,raw=cache.get(k);
    if(!raw)throw Error('LINE 驗證已逾時或已使用，請重新登入');
    cache.remove(k);return JSON.parse(raw);
  });
}
function lineProviderPost_(url,payload){
  const r=UrlFetchApp.fetch(url,{method:'post',payload,muteHttpExceptions:true});
  if(r.getResponseCode()!==200)throw Error('LINE 驗證失敗，請重新登入');
  return JSON.parse(r.getContentText());
}
function lineBindings_(){
  const all=PropertiesService.getScriptProperties().getProperties();
  return Object.keys(all).filter(k=>k.startsWith(LINE_BIND_PREFIX_)).map(k=>({...JSON.parse(all[k]),key:k}));
}
function lineFindAccount_(group,name){return lineBindings_().find(b=>b.group===group&&b.name===name);}
function lineLoginResult_(b){
  const u=v2Find(b.group,b.name);
  if(!u||!u.data[2])throw Error('原帳號不存在或尚未註冊');
  const user={group:String(u.data[0]),name:String(u.data[1]),role:String(u.data[3]||'學員')};
  return {success:true,...user,roles:v2Roles(user.role),token:v2Issue(user,u.data[2],{key:b.key,id:b.id})};
}
function lineCallback_(p){
  const cfg=lineConfig_(),flow=lineTake_('LINE_STATE_',p.state);
  if(typeof p.code!=='string'||!p.code||p.code.length>2048)throw Error('LINE 授權碼無效');
  const token=lineProviderPost_('https://api.line.me/oauth2/v2.1/token',{grant_type:'authorization_code',code:p.code,redirect_uri:LINE_REDIRECT_,client_id:cfg.id,client_secret:cfg.secret,code_verifier:flow.verifier});
  if(!token.id_token)throw Error('LINE 未回傳身分憑證');
  const verified=lineProviderPost_('https://api.line.me/oauth2/v2.1/verify',{id_token:token.id_token,client_id:cfg.id,nonce:flow.nonce});
  if(verified.iss!=='https://access.line.me'||String(verified.aud)!==cfg.id||verified.nonce!==flow.nonce||!verified.sub||Number(verified.exp)<=Date.now()/1000)throw Error('LINE 身分驗證失敗');
  const key=LINE_BIND_PREFIX_+lineHash_(cfg.id+':'+verified.sub);
  v2Secret();
  const result=v2WithLock(()=>{
    const b=JSON.parse(PropertiesService.getScriptProperties().getProperty(key)||'null');
    if(b)return lineLoginResult_({...b,key});
    const ticket=lineRandom_();
    CacheService.getScriptCache().put('LINE_TICKET_'+ticket,JSON.stringify({key}),600);
    return {success:true,needsBinding:true,ticket};
  });
  if(!result.needsBinding)logAction(result.name,result.group,'LINE 登入','LINE 身分驗證成功',result.name);
  return result;
}
// LIFF identity comparison only: no binding changes or new session issuance.
function lineLiffMatch_(p){
  const user=v2Session(p.token);
  const cfg=lineConfig_();
  if(typeof p.idToken!=='string'||!p.idToken||p.idToken.length>8192)throw Error('LINE 身分憑證無效');
  const verified=lineProviderPost_('https://api.line.me/oauth2/v2.1/verify',{id_token:p.idToken,client_id:cfg.id});
  if(verified.iss!=='https://access.line.me'||String(verified.aud)!==String(cfg.id)||typeof verified.sub!=='string'||!verified.sub||!(Number(verified.exp)>Date.now()/1000))throw Error('LINE 身分驗證失敗');
  const key=LINE_BIND_PREFIX_+lineHash_(cfg.id+':'+verified.sub);
  const raw=PropertiesService.getScriptProperties().getProperty(key);
  const binding=raw?JSON.parse(raw):null;
  return {success:true,matched:!!binding&&binding.group===user.group&&binding.name===user.name};
}
function lineBind_(p){
  if(!/^[a-f0-9]{64}$/.test(String(p.ticket)))throw Error('請重新進行 LINE 授權');
  v2Secret();
  const result=v2WithLock(()=>{
    const cache=CacheService.getScriptCache(),tk='LINE_TICKET_'+p.ticket,raw=cache.get(tk);
    if(!raw)throw Error('LINE 綁定已逾時，請重新授權');
    const {key}=JSON.parse(raw),props=PropertiesService.getScriptProperties();
    if(props.getProperty(key))throw Error('此 LINE 帳號已綁定');
    const login=v5LoginLocked_(p);
    if(!login.success)return login;
    if(lineFindAccount_(login.group,login.name))throw Error('原帳號已綁定 LINE，請先解除');
    const b={group:login.group,name:login.name,id:lineRandom_()};
    props.setProperty(key,JSON.stringify(b));cache.remove(tk);
    return lineLoginResult_({...b,key});
  });
  if(result.success)logAction(result.name,result.group,'LINE 綁定','原帳號驗證成功',result.name);
  return result;
}
function lineUnbind_(group,name,operator){
  const b=lineFindAccount_(group,name);
  if(b){
    PropertiesService.getScriptProperties().deleteProperty(b.key);
    logAction(name,group,'LINE 解除綁定','LINE 登入憑證失效',operator.name);
  }
  return {success:true};
}

/** ADMIN only. Never trust browser-provided scores or question keys. */
function adminImportRecoveredQuiz_(r,user) {
  if(!r || !['pending','draft'].includes(r.source)) throw Error('救援來源不正確');
  const group=String(r.group||'').trim(),name=String(r.name||'').trim(),roundId=String(r.roundId||''),quizType=String(r.quizType||''),id=String(r.submissionId||''),ref=String(r.referenceSubmissionId||'');
  if(!group||!name||!roundId||!['隨堂','論語','性理','道德經','六祖'].includes(quizType)||! /^[A-Za-z0-9_-]{8,128}$/.test(id)||! /^[A-Za-z0-9_-]{8,128}$/.test(ref)) throw Error('救援欄位不完整');
  if(!v2Find(group,name)) throw Error('00 找不到此組別與姓名');
  if(!Array.isArray(r.details)||!r.details.length||r.details.length>2000||r.details.some(d=>!d||typeof d.question!=='string'||typeof d.userAnswer!=='string'||d.userAnswer.length>10000)) throw Error('作答內容不完整');
  if(r.source==='pending' && String(r.originalSubmissionId||'')!==id) throw Error('原提交編號不符');
  if(r.source==='draft'){
    if(r.originalSubmissionId)throw Error('草稿不得有原提交編號');
    const sig=JSON.stringify([group,name,roundId,quizType,r.details.map(d=>[d.question,d.userAnswer])]);
    const expected='recovery-'+Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,sig,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
    if(id!==expected)throw Error('草稿救援編號不符');
  }
  if(quizOfficialById_(id))return {success:true,status:'duplicate',message:'正式成績已有此提交編號，未新增'};
  const old=quizReceiptById_(id);
  if(old){
    if(String(old.data[2])!==roundId||String(old.data[3])!==group||String(old.data[4])!==name||String(old.data[5])!==quizType)throw Error('提交編號與既有收件衝突');
    return {success:false,status:'existing_receipt',error:'已有收件，請先處理原收件備份，不重複新增'};
  }
  const sh=quizReceipts_(),rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,11).getValues():[];
  const matches=[];
  for(const row of rows){
    if(String(row[2])!==roundId||String(row[5])!==quizType)continue;
    try{
      const p=JSON.parse(String(row[8])),q=JSON.parse(p.quizDataJson);
      if(p.recovery)continue;
      if(String(p.submissionId)!==String(row[1])||String(p.roundId)!==roundId||String(p.quizType)!==quizType||String(p.group)!==String(row[3])||String(p.name)!==String(row[4]))continue;
      if(!Array.isArray(q)||q.length!==r.details.length||!q.every((x,i)=>x&&x.question===r.details[i].question&&x.answer!=null&&Number.isFinite(Number(x.score))&&Number(x.score)>=0))continue;
      matches.push({row,q,sig:JSON.stringify(q.map(x=>[x.question,[].concat(x.answer).map(String),Number(x.score),!!x.isBonus]))});
    }catch(_){}
  }
  const snap=matches.find(x=>String(x.row[1])===ref);
  if(!snap||new Set(matches.map(x=>x.sig)).size!==1)throw Error('00 找不到唯一相符的原始評分快照');
  const date=new Date(snap.row[0]);
  if(isNaN(date.getTime()))throw Error('參考收件日期無效');
  const month=Utilities.formatDate(date,'GMT+8','yyyy/MM');
  if(matches.some(x=>{const d=new Date(x.row[0]);return isNaN(d.getTime())||Utilities.formatDate(d,'GMT+8','yyyy/MM')!==month;}))throw Error('相符原始收件跨月份，須人工確認歸檔月份');
  const now=new Date(),q=snap.q;
  const p={group,name,roundId,quizType,submissionId:id,quizDataJson:JSON.stringify(q),userAnswersJson:JSON.stringify(r.details.map((d,i)=>({question:q[i].question,userAnswer:d.userAnswer,isBonus:!!q[i].isBonus}))),recovery:{month,source:r.source,referenceSubmissionId:ref,operator:user.name,reviewedAt:now.toISOString(),originalSubmittedAt:null}};
  const score=quizGrade_(p).score;
  if(!Number.isFinite(score)||Number(r.score)!==score)throw Error('伺服器重新計分與審核分數不符，請重新核對');
  const payload=JSON.stringify(p);
  if(payload.length>49000)throw Error('考卷超過試算表單格容量，請人工處理');
  sh.appendRow([now,id,roundId,group,name,quizType,score,'待寫入',payload,'','']);
  SpreadsheetApp.flush();
  logAction(name,group,'救援考卷補登','提交編號: '+id+'；歸檔月份: '+month+'；原交卷時間未知',user.name);
  const record=quizReceiptById_(id);
  quizFinalize_(record);
  const final=quizReceiptById_(id);
  return {success:true,status:String(final.data[7])==='已完成'?'imported':'pending',score,month,message:String(final.data[7])==='已完成'?'已寫入正式成績':'已安全收件，待補寫'};
}

/** 最新修正題庫救援補登（ADMIN only）。
 * 17 期須合併到現行已部署的 V2 GS；不得覆蓋現有 doPost 或改用舊版 GS。
 * 在 v2Post(e) 完成 const user=v2Session(p.token); 後加入：
 * if(['adminPreviewRecoveryBank','adminImportRecoveredQuizCurrent'].includes(action)) return JSONResponse(recoveryV3Action_(p,user));
 */
function recoveryV3Action_(p,user) {
  v2Require(user,['admin']);
  if(p.action==='adminPreviewRecoveryBank'){
    if(p.siteSpreadsheetId!==SPREADSHEET_ID)throw Error('期別不符');
    const q=recoveryV3Bank_(String(p.quizType||''));
    return {success:true,spreadsheetId:SPREADSHEET_ID,questions:q,bankFingerprint:recoveryV3Fingerprint_(q)};
  }
  if(p.action==='adminImportRecoveredQuizCurrent')return v2WithLock(()=>recoveryV3Import_(p.record,user));
  throw Error('不支援的救援操作');
}
function recoveryV3Bank_(type) {
  if(!['隨堂','論語','性理','道德經','六祖'].includes(type))throw Error('科目不正確');
  const q=v2QuizQuestions(type);
  if(!Array.isArray(q)||!q.length||q.some(x=>!x||typeof x.question!=='string'||!x.question||!Array.isArray(x.answer)||!Number.isFinite(Number(x.score))||Number(x.score)<0||(!x.isBonus&&!x.answer.length)))throw Error('最新題庫資料不完整');
  return q;
}
function recoveryV3Hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
}
function recoveryV3Fingerprint_(q) {
  return recoveryV3Hash_(JSON.stringify(q.map(x=>[String(x.question),[].concat(x.answer).map(String),Number(x.score),!!x.isBonus,String(x.photo||'')])));
}
function recoveryV3Literal_(s) {
  const value=String(s==null?'':s);
  return /^[\s]*[=+\-@]|^[\t\r\n]/.test(value)?"'"+value:value;
}
function recoveryV3Response_(status,message,extra) {
  return Object.assign({success:true,status,message,spreadsheetId:SPREADSHEET_ID},extra||{});
}
function recoveryV3FindOfficial_(ss,id) {
  for(const sh of ss.getSheets()){
    if(!sh.getName().startsWith('結果')||sh.getLastRow()<2)continue;
    const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],col=headers.indexOf('提交編號')+1;
    if(col&&sh.getRange(2,col,sh.getLastRow()-1,1).getValues().some(r=>String(r[0])===id))return true;
  }
  return false;
}
function recoveryV3Finish_(ss,sh,row,p) {
  const info=p.recovery,month=String(info.month);
  if(!/^\d{4}\/(0[1-9]|1[0-2])$/.test(month)||info.bankMode!=='current')throw Error('原救援收件歸檔資訊不完整');
  const graded=quizGrade_(p),details=graded.details;
  if(!Number.isFinite(graded.score)||!Array.isArray(details))throw Error('後端評分失敗');
  if(!recoveryV3FindOfficial_(ss,p.submissionId)){
    const target=ss.getSheetByName('結果'+month)||ss.insertSheet('結果'+month);
    const base=['時間戳記','組別','姓名','科目','分數','詳情','測驗梯次編號','提交編號'];
    const needed=base.slice();
    details.forEach((_,i)=>['正確答案','學員作答','是否答對'].forEach(k=>needed.push('[Q'+(i+1)+'] '+k)));
    const hasRows=target.getLastRow()>0;
    const headers=hasRows?target.getRange(1,1,1,target.getLastColumn()).getValues()[0].map(String):[];
    if(hasRows&&(base.slice(0,6).some(h=>!headers.includes(h))||new Set(headers.filter(Boolean)).size!==headers.filter(Boolean).length))throw Error('正式結果表欄位不相容，請管理員核對');
    needed.forEach(h=>{if(!headers.includes(h))headers.push(h);});
    if(target.getMaxColumns()<headers.length)target.insertColumnsAfter(target.getMaxColumns(),headers.length-target.getMaxColumns());
    target.getRange(1,1,1,headers.length).setValues([headers]);
    if(!hasRows)target.setFrozenRows(1);
    const vals=new Array(headers.length).fill(''),put=(k,v)=>{vals[headers.indexOf(k)]=v;};
    const stamp=new Date(info.reviewedAt);
    if(isNaN(stamp.getTime()))throw Error('救援審核時間無效');
    put('時間戳記',stamp);put('組別',recoveryV3Literal_(p.group));put('姓名',recoveryV3Literal_(p.name));put('科目',p.quizType);put('分數',graded.score);
    const json=JSON.stringify(details);
    if(json.length>49000)throw Error('正式成績詳情超過單格容量');
    put('詳情',json);put('測驗梯次編號',p.roundId);put('提交編號',p.submissionId);
    details.forEach((d,i)=>{const k='[Q'+(i+1)+'] ';put(k+'正確答案',recoveryV3Literal_(d.correctAnswer));put(k+'學員作答',recoveryV3Literal_(d.userAnswer));put(k+'是否答對',d.isCorrect?'⭕ 是':'❌ 否');});
    target.appendRow(vals);SpreadsheetApp.flush();
    if(!recoveryV3FindOfficial_(ss,p.submissionId))throw Error('未確認正式成績寫入');
  }
  sh.getRange(row,8).setValue('已完成');
  sh.getRange(row,10).setValue(new Date());sh.getRange(row,11).clearContent();
  SpreadsheetApp.flush();
  return recoveryV3Response_('imported','已寫入正式成績',{score:graded.score,month});
}
function recoveryV3TryFinish_(ss,sh,row,p) {
  try{return recoveryV3Finish_(ss,sh,row,p);}
  catch(err){
    // 與一般「待補寫」區隔，避免舊版定時器依錯誤月份寫入；管理員可重試同編號。
    sh.getRange(row,8).setValue('救援待補寫');
    sh.getRange(row,11).setValue(recoveryV3Literal_(String(err.message||err)));SpreadsheetApp.flush();
    return recoveryV3Response_('pending','已安全收件，正式寫入尚待重試：'+String(err.message||err),{month:p.recovery.month});
  }
}
function recoveryV3Import_(r,user) {
  if(!r||r.bankMode!=='current'||r.siteSpreadsheetId!==SPREADSHEET_ID||!['pending','draft'].includes(r.source))throw Error('救援來源或期別不正確');
  const group=String(r.group||'').trim(),name=String(r.name||'').trim(),roundId=String(r.roundId||''),quizType=String(r.quizType||''),id=String(r.submissionId||''),ref=String(r.referenceSubmissionId||'');
  const validId=x=>/^[A-Za-z0-9_-]{8,128}$/.test(x);
  if(!group||!name||!validId(roundId)||!validId(id)||!validId(ref)||!['隨堂','論語','性理','道德經','六祖'].includes(quizType)||!/^[a-f0-9]{64}$/.test(String(r.bankFingerprint)))throw Error('救援欄位不完整');
  if(!v2Find(group,name))throw Error('本期找不到此組別與姓名');
  if(!Array.isArray(r.details)||!r.details.length||r.details.length>2000||r.details.some(d=>!d||typeof d.question!=='string'||typeof d.userAnswer!=='string'||d.userAnswer.length>10000))throw Error('作答內容不完整');
  const answers=r.details.map(d=>[d.question,d.userAnswer]);
  if(r.source==='pending'&&String(r.originalSubmissionId||'')!==id)throw Error('原提交編號不符');
  if(r.source==='draft'&&(r.originalSubmissionId||id!=='recovery-'+recoveryV3Hash_(JSON.stringify([group,name,roundId,quizType,answers]))))throw Error('草稿救援編號不符');
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID),sh=ss.getSheetByName('考卷收件備份');
  if(!sh||sh.getLastColumn()<11||sh.getLastRow()<2)throw Error('找不到完整原始收件備份');
  const headers=sh.getRange(1,1,1,11).getValues()[0].map(String);
  if(JSON.stringify(headers.slice(0,9))!==JSON.stringify(['收件時間','提交編號','梯次編號','組別','姓名','科目','分數','狀態','完整提交資料'])||headers[10]!=='錯誤訊息')throw Error('收件備份欄位不相容');
  // J1 可能被舊資料覆蓋；不改動第一列，完成時間仍依既有欄位 J 寫入。
  const rows=sh.getRange(2,1,sh.getLastRow()-1,11).getValues(),found=rows.map((x,i)=>({x,row:i+2})).filter(o=>String(o.x[1])===id);
  if(found.length>1)throw Error('相同提交編號已有多筆收件，請人工核對');
  if(found.length){
    const old=found[0],x=old.x;
    if(String(x[2])!==roundId||String(x[3])!==group||String(x[4])!==name||String(x[5])!==quizType)throw Error('提交編號與既有收件衝突');
    if(String(x[7])==='救援待補寫'){
      const p=JSON.parse(String(x[8])),u=JSON.parse(p.userAnswersJson);
      if(!p.recovery||p.recovery.bankMode!=='current'||String(p.recovery.bankFingerprint)!==r.bankFingerprint||JSON.stringify(u.map(d=>[d.question,d.userAnswer]))!==JSON.stringify(answers))throw Error('已核准待補寫的考卷版本不一致，請保留原收件並人工核對');
      return recoveryV3TryFinish_(ss,sh,old.row,p);
    }
    if(String(x[7])==='已完成'&&recoveryV3FindOfficial_(ss,id))return recoveryV3Response_('duplicate','正式成績已有此提交編號，未新增');
    throw Error('已存在原收件，請先處理原收件備份，不重複新增');
  }
  if(recoveryV3FindOfficial_(ss,id))return recoveryV3Response_('duplicate','正式成績已有此提交編號，未新增');
  // 題庫經修正時允許多種舊答案版本；但仍須有同梯次、同科目、原始題目完整相符的收件。
  const matches=[];
  for(const row of rows){
    if(String(row[2])!==roundId||String(row[5])!==quizType)continue;
    try{
      const p=JSON.parse(String(row[8])),q=JSON.parse(p.quizDataJson);
      if(p.recovery||String(p.submissionId)!==String(row[1])||String(p.roundId)!==roundId||String(p.quizType)!==quizType||String(p.group)!==String(row[3])||String(p.name)!==String(row[4]))continue;
      if(Array.isArray(q)&&q.length===answers.length&&q.every((x,i)=>x&&x.question===answers[i][0]))matches.push(row);
    }catch(_){}
  }
  const reference=matches.find(row=>String(row[1])===ref);
  if(!reference)throw Error('找不到原梯次相符的原始收件');
  const date=new Date(reference[0]);if(isNaN(date.getTime()))throw Error('參考收件日期無效');
  const month=Utilities.formatDate(date,'GMT+8','yyyy/MM');
  if(matches.some(row=>{const d=new Date(row[0]);return isNaN(d.getTime())||Utilities.formatDate(d,'GMT+8','yyyy/MM')!==month;}))throw Error('原始收件跨月份，須人工確認歸檔月份');
  // 永遠重新讀取本期實際最新題庫，不信任瀏覽器的正解與配分。
  const q=recoveryV3Bank_(quizType);
  if(q.length!==answers.length||!q.every((x,i)=>x.question===answers[i][0]))throw Error('最新題庫題目或順序已變更');
  if(recoveryV3Fingerprint_(q)!==r.bankFingerprint)throw Error('最新題庫已變更或 CSV 版本不符，請重新試算及審核');
  const now=new Date();
  const p={group,name,roundId,quizType,submissionId:id,quizDataJson:JSON.stringify(q),userAnswersJson:JSON.stringify(answers.map((d,i)=>({question:q[i].question,userAnswer:d[1],isBonus:!!q[i].isBonus}))),recovery:{month,source:r.source,referenceSubmissionId:ref,bankMode:'current',bankFingerprint:r.bankFingerprint,operator:user.name,reviewedAt:now.toISOString(),originalSubmittedAt:null}};
  const graded=quizGrade_(p),max=q.reduce((n,x)=>n+Number(x.score),0);
  if(!Number.isFinite(graded.score)||Number(r.score)!==graded.score||Number(r.maxScore)!==max)throw Error('伺服器最新題庫重新計分與審核分數不符，請重新核對');
  const payload=JSON.stringify(p);if(payload.length>49000)throw Error('考卷超過試算表單格容量，請人工處理');
  sh.appendRow([now,id,roundId,group,name,quizType,graded.score,'救援待補寫',payload,'','']);SpreadsheetApp.flush();
  const row=sh.getLastRow();
  if(String(sh.getRange(row,2).getValue())!==id)throw Error('未確認救援收件，請重新核對');
  try{logAction(name,group,'最新題庫救援補登','提交編號: '+id+'；歸檔: '+month+'；最新題庫校驗: '+r.bankFingerprint,user.name);}catch(_){/* 操作者與時間已一併持久儲存於收件 JSON。 */}
  return recoveryV3TryFinish_(ss,sh,row,p);
}


// ADMIN monthly regrade. Official scores stay untouched until explicit confirmation.
// Original receipts are immutable; each committed row is logged with before/after details.
function regradeMonths_() {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  return {success:true,months:ss.getSheets().map(s=>s.getName()).filter(n=>/^結果\d{4}\/(0[1-9]|1[0-2])$/.test(n)).map(n=>n.slice(2)).sort().reverse()};
}
function regradeMonthSheet_(ss,month) {
  if(!/^\d{4}\/(0[1-9]|1[0-2])$/.test(month))throw Error('請選擇有效月份');
  const sh=ss.getSheetByName('結果'+month);
  if(!sh||!sh.getLastRow())throw Error('此月份沒有正式結果表');
  return sh;
}
function regradeBuild_(p,limitIds) {
  const month=String(p.month||''),round=String(p.round||''),subject=String(p.subject||'');
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID),sh=regradeMonthSheet_(ss,month);
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  if(new Set(headers.filter(Boolean)).size!==headers.filter(Boolean).length)throw Error('正式結果表欄位重複，請先核對');
  const col={};
  ['組別','姓名','科目','分數','詳情','測驗梯次編號','提交編號'].forEach(k=>col[k]=headers.indexOf(k));
  if(['組別','姓名','科目','分數','詳情'].some(k=>col[k]<0))throw Error('正式結果表缺少必要欄位');
  const width=Math.max(...Object.values(col))+1,last=sh.getLastRow();
  const all=last>1?sh.getRange(2,1,last-1,width).getValues().map((r,i)=>({r,row:i+2})):[];
  const idOf=x=>col['提交編號']<0?'':String(x.r[col['提交編號']]||'');
  const roundOf=x=>col['測驗梯次編號']<0?'':String(x.r[col['測驗梯次編號']]||'');
  const subjectOf=x=>String(x.r[col['科目']]||'');
  const roundIds=[...new Set(all.map(roundOf).filter(Boolean))],subjects=[...new Set(all.map(subjectOf).filter(Boolean))];
  const idCounts=new Map();all.forEach(x=>{const id=idOf(x);if(id)idCounts.set(id,(idCounts.get(id)||0)+1);});
  const targets=all.filter(x=>String(x.r[col['姓名']]||'')&&(!round||roundOf(x)===round)&&(!subject||subjectOf(x)===subject)&&(!limitIds||limitIds.has(idOf(x))));
  if(targets.length>500)throw Error('此範圍超過 500 筆，請依梯次或科目縮小範圍');
  const lookup=new Set(targets.map(idOf).filter(Boolean)),receipt=ss.getSheetByName('考卷收件備份'),receipts=new Map(),receiptCounts=new Map();
  if(receipt&&receipt.getLastRow()>1&&receipt.getLastColumn()>=9){
    const rh=receipt.getRange(1,1,1,9).getValues()[0].map(String);
    if(rh[1]!=='提交編號'||rh[8]!=='完整提交資料')throw Error('收件備份欄位不相容');
    const ids=receipt.getRange(2,2,receipt.getLastRow()-1,1).getValues();
    const positions=[];
    for(let i=0;i<ids.length;i++){const id=String(ids[i][0]);if(lookup.has(id)){positions.push(i+2);receiptCounts.set(id,(receiptCounts.get(id)||0)+1);}}
    // Read only the required nearby receipt rows in bounded chunks.
    let j=0;
    while(j<positions.length){
      const first=positions[j];let k=j;
      while(k+1<positions.length&&positions[k+1]-first<40)k++;
      const end=positions[k],values=receipt.getRange(first,1,end-first+1,9).getValues();
      for(let m=j;m<=k;m++){const r=values[positions[m]-first];receipts.set(String(r[1]),r);}
      j=k+1;
    }
  }
  const banks=new Map(),items=[];
  for(const x of targets){
    const r=x.r,id=idOf(x),roundId=roundOf(x),quizType=subjectOf(x),group=String(r[col['組別']]||''),name=String(r[col['姓名']]||''),rawScore=r[col['分數']],oldScore=Number(rawScore),oldText=String(r[col['詳情']]||'');
    const item={row:x.row,submissionId:id,roundId,quizType,group,name,oldScore:rawScore===''?null:oldScore,newScore:null,delta:null,status:'blocked',reason:'',changed:0};
    items.push(item);
    const block=reason=>{item.reason=reason;};
    if(!id||!roundId){block('缺少原提交編號或梯次，無法可靠核對');continue;}
    if(idCounts.get(id)!==1||receiptCounts.get(id)!==1){block('正式成績或原收件編號重複／缺少');continue;}
    const rec=receipts.get(id);
    if(!rec||String(rec[7])!=='已完成'||String(rec[2])!==roundId||String(rec[3])!==group||String(rec[4])!==name||String(rec[5])!==quizType){block('原始收件不存在或身份、狀態不符');continue;}
    if(rawScore===''||!Number.isFinite(oldScore)){block('原成績格式不正確');continue;}
    try{
      const original=JSON.parse(String(rec[8])),oldQs=JSON.parse(original.quizDataJson),answers=JSON.parse(original.userAnswersJson),official=JSON.parse(oldText);
      if(String(original.submissionId)!==id||String(original.roundId)!==roundId||String(original.group)!==group||String(original.name)!==name||String(original.quizType)!==quizType||!Array.isArray(oldQs)||!Array.isArray(answers)||!Array.isArray(official)||oldQs.length!==answers.length||answers.length!==official.length||!oldQs.length||!answers.every((u,i)=>u&&typeof u.userAnswer==='string'&&official[i]&&String(official[i].question)===String(oldQs[i].question)&&String(official[i].userAnswer)===u.userAnswer)){
        block('正式原始作答與收件不符，請人工核對');continue;
      }
      if(!banks.has(quizType)){
        try{banks.set(quizType,{q:recoveryV3Bank_(quizType)});}catch(err){banks.set(quizType,{error:String(err.message||err)});}
      }
      const bank=banks.get(quizType);if(bank.error){block('最新題庫不完整：'+bank.error);continue;}
      const q=bank.q;
      if(q.length!==oldQs.length||!q.every((v,i)=>quizLiveLayoutSame_(oldQs[i],v))){block('新舊題目、題型或選項內容不符，不自動重判');continue;}
      const normalized=q.map(v=>({...v,answer:quizLiveUnique_(v.answer),options:quizLiveUnique_(v.options)}));
      const payload={quizDataJson:JSON.stringify(normalized),userAnswersJson:JSON.stringify(answers.map((u,i)=>({question:normalized[i].question,userAnswer:u.userAnswer,isBonus:normalized[i].isBonus})))};
      const graded=quizGrade_(payload),newText=JSON.stringify(graded.details);
      if(!Number.isFinite(graded.score)||newText.length>49000||oldText.length>49000){block('分數或詳情資料超出可處理範圍');continue;}
      item.newScore=graded.score;item.delta=graded.score-oldScore;
      item.changed=graded.details.filter((v,i)=>String(v.correctAnswer)!==String(official[i].correctAnswer)||!!v.isCorrect!==!!official[i].isCorrect||String(v.photo||'')!==String(official[i].photo||'')).length;
      item.status=item.delta!==0||item.changed>0?'ready':'same';
      item.reason=item.status==='same'?'分數與詳情皆相同':'已按最新題庫重新試算';
      item.previewHash=recoveryV3Hash_(JSON.stringify([month,x.row,id,roundId,group,name,quizType,oldScore,oldText,recoveryV3Fingerprint_(q),graded.score,newText]));
      item._oldText=oldText;item._newText=newText;item._details=graded.details;
    }catch(err){block('原始資料無法核對：'+String(err.message||err));}
  }
  return {ss,sh,headers,col,month,items,rounds:roundIds,subjects};
}
function regradePreview_(p) {
  const out=regradeBuild_(p,null);
  return {success:true,month:out.month,rounds:out.rounds,subjects:out.subjects,rows:out.items.map(x=>{const {_oldText,_newText,_details,...safe}=x;return safe;})};
}
function regradeAudit_(ss) {
  const name='考卷重判紀錄',sh=ss.getSheetByName(name)||ss.insertSheet(name);
  const expected=['時間','管理員','月份','梯次','組別','姓名','科目','提交編號','原成績','新成績','原詳情','新詳情','狀態','錯誤'];
  if(!sh.getLastRow()){sh.appendRow(expected);sh.setFrozenRows(1);}
  else if(JSON.stringify(sh.getRange(1,1,1,expected.length).getValues()[0].map(String))!==JSON.stringify(expected))throw Error('重判紀錄表欄位不符');
  return sh;
}
function regradeApply_(p,user) {
  if(p.confirmed!==true||!Array.isArray(p.records)||!p.records.length||p.records.length>10)throw Error('請先試算、勾選並確認，每批最多 10 筆');
  const req=new Map();
  for(const x of p.records){
    const id=String(x&&x.submissionId||''),hash=String(x&&x.previewHash||'');
    if(!id||!/^[a-f0-9]{64}$/.test(hash)||req.has(id))throw Error('審核資料不完整或重複');
    req.set(id,hash);
  }
  const out=regradeBuild_(p,new Set(req.keys())),{ss,sh,headers,col,month}=out,results=[];
  const audit=regradeAudit_(ss);
  for(const item of out.items){
    if(!req.has(item.submissionId))continue;
    if(item.status!=='ready'||req.get(item.submissionId)!==item.previewHash){
      results.push({submissionId:item.submissionId,status:'skipped',message:'資料或題庫已變更，請重新試算'});req.delete(item.submissionId);continue;
    }
    let auditRow=0;
    try{
      const range=sh.getRange(item.row,1,1,headers.length),values=range.getValues()[0],formulas=range.getFormulas()[0],changes=new Map();
      if(String(values[col['提交編號']])!==item.submissionId||Number(values[col['分數']])!==item.oldScore||String(values[col['詳情']])!==item._oldText)throw Error('原始資料已變更，請重新試算');
      changes.set(col['分數'],item.newScore);changes.set(col['詳情'],item._newText);
      item._details.forEach((d,i)=>{
        const prefix='[Q'+(i+1)+'] ';
        const k1=headers.indexOf(prefix+'正確答案'),k3=headers.indexOf(prefix+'是否答對');
        if(k1>=0)changes.set(k1,String(d.correctAnswer||''));
        if(k3>=0)changes.set(k3,d.isCorrect?'⭕ 是':'❌ 否');
      });
      if([...changes.keys()].some(k=>formulas[k]))throw Error('目標成績欄含公式，不覆蓋');
      const cellLiteral=v=>typeof v==='string'&&/^[=']/.test(v)?"'"+v:v;
      // Preserve every other cell, formula and existing row order. Do not change student answers or timestamps.
      const output=values.map((v,i)=>changes.has(i)?cellLiteral(changes.get(i)):(formulas[i]||cellLiteral(v)));
      audit.appendRow([new Date(),recoveryV3Literal_(user.name),month,item.roundId,recoveryV3Literal_(item.group),recoveryV3Literal_(item.name),item.quizType,item.submissionId,item.oldScore,item.newScore,item._oldText,item._newText,'待確認','']);
      auditRow=audit.getLastRow();SpreadsheetApp.flush();
      range.setValues([output]);SpreadsheetApp.flush();
      const verify=sh.getRange(item.row,1,1,headers.length).getValues()[0];
      if(String(verify[col['提交編號']])!==item.submissionId||Number(verify[col['分數']])!==item.newScore||String(verify[col['詳情']])!==item._newText)throw Error('更新後讀回未確認，請查看重判紀錄');
      audit.getRange(auditRow,13).setValue('已完成');SpreadsheetApp.flush();
      results.push({submissionId:item.submissionId,status:'updated',message:'已更新 '+item.oldScore+' → '+item.newScore});
    }catch(err){
      if(auditRow){try{audit.getRange(auditRow,13,1,2).setValues([['需核對',recoveryV3Literal_(String(err.message||err))]]);SpreadsheetApp.flush();}catch(_){}}
      results.push({submissionId:item.submissionId,status:'error',message:String(err.message||err)});
    }
    req.delete(item.submissionId);
  }
  req.forEach((_,id)=>results.push({submissionId:id,status:'skipped',message:'未找到唯一相符的正式成績'}));
  return {success:true,results};
}

// LINE 作業管理：已接上原網站的設定及繳交檢查。
function homeworkAvailabilityHookVersion_(){return 1;}
