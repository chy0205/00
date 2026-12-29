/**
 * 崇華 00 LINE Messaging API — 第一階段：原生聊天室連線測試。
 * 帳號唯讀驗證，不記錄位置或個資、不寫入出席或加分資料。
 * 僅限指定測試者的一對一聊天室；只使用 Reply API。
 */
const encoder = new TextEncoder();
const ID = /^U[0-9a-f]{32}$/;
const labels = ["我的帳號", "測試簽到", "測試請假", "測試修改出席", "測試加分"];
const menu = () => ({type:"text",text:"崇華整合管理系統｜聊天室連線測試\n請選擇功能。此階段僅開放帳號唯讀驗證，不會新增出席或加分紀錄。",quickReply:{items:labels.map(label=>({type:"action",action:{type:"message",label,text:label}}))}});
const back = () => ({type:"action", action:{type:"message",label:"返回測試選單",text:"測試選單"}});
function result(text, items=[]) {
  return {type:"text",text,quickReply:{items:[...items,back()]}};
}
function getReply(event) {
  if(event.type==="follow") return menu();
  if(event.type!=="message") return null;
  if(event.message?.type==="location") return result("已收到 LINE 原生位置訊息。這只是連線測試，不驗證 GPS 範圍，不儲存位置，不會正式簽到。");
  if(event.message?.type!=="text") return null;
  switch(event.message.text.trim()) {
    case "測試": case "測試選單": return menu();
    case "測試簽到": return result("簽到測試｜LINE 可接收位置訊息。你可選擇傳送位置測試（非正式簽到）。",[{type:"action",action:{type:"location",label:"傳送測試位置"}}]);
    case "測試請假": return result("請假測試｜正式上線後，會依 GS 權限顯示可管理組員、假別與原因，送出前請你確認。現在不寫入資料。");
    case "測試修改出席": return result("出席修改測試｜正式上線後，只有組長以上可依 GS 權限修改；以最新紀錄為準，學員不能自行覆蓋晚到或請假。現在不寫入資料。");
    case "測試加分": return result("加分測試｜正式上線後，會依 GS 權限選擇組員、分數與原因，確認後同步正確的加分表。現在不寫入資料。");
    default:return null;
  }
}
async function verifySignature(secret, signature, raw) {
  if(!signature || !/^[A-Za-z0-9+/]{43}=$/.test(signature)) return false;
  try {
    const bytes=Uint8Array.from(atob(signature),x=>x.charCodeAt(0));
    const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["verify"]);
    return await crypto.subtle.verify("HMAC",key,bytes,raw);
  }catch{return false;}
}
async function identityReply(event,env) {
  const secret=env.LINE_BOT_BRIDGE_SECRET||"";
  if(!/^[a-f0-9]{64}$/.test(secret))return result("正式帳號驗證尚未設定。");
  const userId=event.source.userId,timestamp=Date.now();
  try {
    const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["sign"]);
    const mac=await crypto.subtle.sign("HMAC",key,encoder.encode("00|lineBotIdentity|"+timestamp+"|"+userId));
    const signature=Array.from(new Uint8Array(mac),b=>b.toString(16).padStart(2,"0")).join("");
    const response=await fetch("https://script.google.com/macros/s/AKfycbwedFl24sNWaDIEJkJ5AHVkbw6yQTwFswawpfn1i1xvJLX8_Nw0PHr5pHWT9zcyIAfS/exec",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({action:"lineBotIdentity",userId,timestamp,signature}),signal:AbortSignal.timeout(10000)});
    if(!response.ok)throw Error("http");
    const r=await response.json();
    if(r.success!==true)throw Error("identity");
    if(r.bound===false)return result("目前 LINE 尚未找到有效的正式帳號綁定，請先至 00 正式網站確認。");
    if(r.bound!==true||typeof r.group!=="string"||typeof r.name!=="string"||!Array.isArray(r.roles)||!r.roles.length||r.roles.some(x=>typeof x!=="string"))throw Error("format");
    const names={admin:"管理員",teacher:"講師",leader:"組長",student:"學員",publisher:"公告發布者",password_reset:"密碼重設授權"};
    return result("正式帳號驗證成功（唯讀）\n組別："+r.group+"\n姓名："+r.name+"\n權限："+r.roles.map(x=>names[x]||"其他權限").join("、")+"\n尚未開放正式資料寫入。");
  }catch{return result("暫時無法完成正式帳號驗證，請稍後再試。");}
}
async function handleEvent(event, env) {
  if(event?.source?.type!=="user" || event.source.userId!==env.LINE_TEST_USER_ID || event.mode==="standby" || typeof event.replyToken!=="string" || !event.replyToken) return;
  const reply=event.type==="message"&&event.message?.type==="text"&&event.message.text.trim()==="我的帳號"?await identityReply(event,env):getReply(event); if(!reply)return;
  try {
    const res=await fetch("https://api.line.me/v2/bot/message/reply",{method:"POST",headers:{"Content-Type":"application/json","Authorization":"Bearer "+env.LINE_CHANNEL_ACCESS_TOKEN},body:JSON.stringify({replyToken:event.replyToken,messages:[reply]})});
    if(!res.ok) console.warn("LINE reply rejected; HTTP",res.status);
  }catch{console.warn("LINE reply network failure");}
}
export default {
  async fetch(request, env, ctx) {
    const path=new URL(request.url).pathname;
    const response=(text,status=200)=>new Response(text,{status,headers:{"Cache-Control":"no-store","Content-Type":"text/plain; charset=utf-8"}});
    if(request.method==="GET"&&path==="/")return response("Chung Hua 00 LINE bot pilot");
    if(path!=="/webhook")return response("Not found",404);
    if(request.method!=="POST")return response("Method not allowed",405);
    if(!env.LINE_CHANNEL_SECRET||!env.LINE_CHANNEL_ACCESS_TOKEN||!ID.test(env.LINE_TEST_USER_ID||""))return response("Not configured",503);
    const length=Number(request.headers.get("content-length")||0);
    if(length>1024*1024)return response("Too large",413);
    const raw=await request.arrayBuffer();
    if(raw.byteLength>1024*1024)return response("Too large",413);
    if(!await verifySignature(env.LINE_CHANNEL_SECRET,request.headers.get("x-line-signature"),raw))return response("Invalid signature",401);
    let data;try{data=JSON.parse(new TextDecoder().decode(raw));}catch{return response("Invalid JSON",400);}
    if(!data||!Array.isArray(data.events))return response("Invalid events",400);
    // LINE console Verify 時 events 為空。有效簽章才回傳 200。
    if(data.events.length)ctx.waitUntil(Promise.allSettled(data.events.map(e=>handleEvent(e,env))));
    return response("OK");
  },
};
