/**
 * 崇華 00 LINE Messaging API — 多人模式預設關閉，開放後仍沿用 GS 綁定與權限。
 * 原生聊天室；GPS 簽到仍走 00 正式網站；只用 Reply API。
 */
const encoder=new TextEncoder();
const ID=/^U[0-9a-f]{32}$/;
const GS="https://script.google.com/macros/s/AKfycbwedFl24sNWaDIEJkJ5AHVkbw6yQTwFswawpfn1i1xvJLX8_Nw0PHr5pHWT9zcyIAfS/exec";
const COMMANDS=new Set(["選單","測試","測試選單","功能","我的帳號","出席狀態","簽到","組員名單","組別清單","最新公告","考試狀態","請假","修改出席","加分","發布公告","設定考試","立即開考","考試時間","關閉考試","選組","選人","選狀態","選備註","原因"]);
const TEST_ALIASES={"測試簽到":"簽到","測試請假":"請假","測試修改出席":"修改出席","測試加分":"加分"};
const WEBSITE="https://chy0205.github.io/00/";
const PLATFORMS=Object.freeze({
  "00":{name:"00 平台",gs:GS,site:WEBSITE,secret:"LINE_BOT_BRIDGE_SECRET"},
  "16":{name:"崇華十六期",gs:"https://script.google.com/macros/s/AKfycbx5y9O6ZDMobGdY7qkgFDqvE6qT9ZEN4PSv0SzkIrUR3mTxKs6OLsri0w9GNT_RH_ys4A/exec",site:"https://chy0205.github.io/0116-16/",secret:"LINE_16_BRIDGE_SECRET"},
  "17":{name:"崇華十七期",gs:"https://script.google.com/macros/s/AKfycbzfMs_aayDbZLM3ZpGHofVkb17WuHXf8easyIdBx1JHd7zioTIlNF0mNuT6OpxzKdBk6g/exec",site:"https://chy0205.github.io/0116-17/",secret:"LINE_17_BRIDGE_SECRET"}
});
const knownPlatform=p=>Object.prototype.hasOwnProperty.call(PLATFORMS,p);
const canPlatform=(event,env,p)=>{
  if(!knownPlatform(p))return false;
  const tester=event.source.userId===env.LINE_TEST_USER_ID;
  return p==="00"?(tester||env.LINE_BOT_PUBLIC_ENABLED==="true"):
    env["LINE_"+p+"_ENABLED"]==="true"&&(tester||env["LINE_"+p+"_PUBLIC_ENABLED"]==="true");
};
const available=(event,env)=>["00","16","17"].filter(p=>canPlatform(event,env,p));
const routeKey=async uid=>Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",encoder.encode(uid))),b=>b.toString(16).padStart(2,"0")).join("");
async function getRoute(event,env){
  if(!env.LINE_ROUTES)throw Error("route database unavailable");
  const row=await env.LINE_ROUTES.prepare("SELECT platform, switchable FROM line_routes_v2 WHERE user_key = ?").bind(await routeKey(event.source.userId)).first();
  if(row&&!knownPlatform(row.platform))throw Error("invalid platform");
  return row||null;
}
async function activePlatform(event,env){return (await getRoute(event,env))?.platform||null;}
async function setPlatform(event,env,platform,switchable=true){
  if(!canPlatform(event,env,platform)||!env.LINE_ROUTES)throw Error("route unavailable");
  await env.LINE_ROUTES.prepare("INSERT INTO line_routes_v2(user_key,platform,switchable) VALUES (?,?,?) ON CONFLICT(user_key) DO UPDATE SET platform=excluded.platform,switchable=excluded.switchable").bind(await routeKey(event.source.userId),platform,switchable?1:0).run();
}
function platformMenu(current,choices,message){
  return result(message||(current?"目前系統："+PLATFORMS[current].name+"\n請選擇要使用的系統。":"歡迎使用崇華整合管理系統，請選擇您的班期。"),choices.map(p=>({label:PLATFORMS[p].name,text:"切換"+p})),"",null,false);
}
async function probeBinding(event,env,platform){
  try{
    const secret=env[PLATFORMS[platform].secret]||"";
    if(!/^[a-f0-9]{64}$/.test(secret))return null;
    const userId=event.source.userId,timestamp=Date.now();
    const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["sign"]);
    const mac=await crypto.subtle.sign("HMAC",key,encoder.encode(platform+"|lineBotIdentity|"+timestamp+"|"+userId));
    const signature=Array.from(new Uint8Array(mac),b=>b.toString(16).padStart(2,"0")).join("");
    const resp=await fetch(PLATFORMS[platform].gs,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({action:"lineBotIdentity",userId,timestamp,signature}),signal:AbortSignal.timeout(9000)});
    if(!resp.ok)return null;
    const r=await resp.json();return r.success===true&&typeof r.bound==="boolean"?r.bound:null;
  }catch{return null;}
}
async function bindingChoices(event,env,choices){
  const states=await Promise.all(choices.map(p=>probeBinding(event,env,p)));
  return {bound:choices.filter((p,i)=>states[i]===true),unknown:states.some(s=>s===null)};
}
const quick=(label,text)=>({type:"action",action:{type:"message",label,text}});
const GREEN="#28684F";
function cardButton(label,action,{primary=false,neutral=false}={}){
  // Padding plus lg text creates a large tap target without a fixed height that could clip long labels.
  return {type:"box",layout:"vertical",flex:1,justifyContent:"center",alignItems:"center",
    paddingAll:"14px",cornerRadius:"12px",backgroundColor:primary?GREEN:neutral?"#EEF1EF":"#E6F2E9",
    action,contents:[{type:"text",text:label,weight:"bold",size:"lg",color:primary?"#FFFFFF":neutral?"#35463D":GREEN,align:"center",wrap:true}]};
}
function isConfirm(b){return /^(?:(?:00|16|17)｜)?(?:確認|確認作業|確認設定作業) [a-f0-9]{32}$/.test(b.text)}
function isNavigation(b){return /^(?:(?:00|16|17)｜)?選單$/.test(b.text)||/^(?:(?:00|16|17)｜)?取消 [a-f0-9]{32}$/.test(b.text)||["上一頁","下一頁","其他組別","返回上一步","取消","切換系統"].includes(b.label)}
function singleRow(b){return isConfirm(b)||isNavigation(b)||b.label.length>7;}
// Native Flex bar charts: no external image service or disclosure of spreadsheet data.
function chartComponents(chart){
  if(!Array.isArray(chart)||chart.length>6)return [];
  const palette={green:"#16805C",amber:"#E9B34F",blue:"#72A8D5",red:"#B34A4A",gray:"#DCE4DF"};
  const out=[];
  for(const row of chart){
    if(!row||typeof row.label!=="string"||typeof row.detail!=="string"||!Array.isArray(row.segments)||row.segments.length>5)return [];
    if(row.segments.some(s=>!s||typeof s.value!=="number"||!Number.isFinite(s.value)||s.value<0||!Object.hasOwn(palette,s.color)))return [];
    const total=row.segments.reduce((sum,s)=>sum+s.value,0);
    if(!Number.isFinite(total))return [];
    const bars=total>0?row.segments.filter(s=>s.value>0).map(s=>({type:"box",layout:"vertical",flex:Math.max(1,Math.round(100*s.value/total)),height:"12px",backgroundColor:palette[s.color],contents:[]})):[{type:"box",layout:"vertical",flex:1,height:"12px",backgroundColor:palette.gray,contents:[]}];
    out.push({type:"box",layout:"vertical",spacing:"xs",margin:"md",contents:[
      {type:"text",text:row.label.slice(0,100)||"統計",weight:"bold",wrap:true,color:"#25382D",size:"md"},
      {type:"box",layout:"horizontal",height:"12px",spacing:"none",cornerRadius:"5px",contents:bars},
      {type:"text",text:row.detail.slice(0,180)||"無資料",size:"sm",wrap:true,color:"#35463D"}
    ]});
  }
  return out;
}
function result(message,buttons=[],url="",platform="00",switchable=false,chart=null,chartTitle=""){
  const safe=buttons.filter(b=>b&&typeof b.label==="string"&&typeof b.text==="string"&&b.label.length>0&&b.label.length<=20&&b.text.length>0&&b.text.length<=(platform?297:300)).slice(0,16).map(b=>({...b,text:platform?platform+"｜"+b.text:b.text}));
  if(switchable)safe.push({label:"切換系統",text:"切換系統"});
  if(platform&&!safe.some(b=>b.text==="選單"||b.text===platform+"｜選單"))safe.push({label:"返回選單",text:platform+"｜選單"});
  const actual=((switchable?"目前系統："+PLATFORMS[platform].name+"\n":"")+String(message)).slice(0,4800)||"請選擇功能。";
  const site=platform?PLATFORMS[platform].site:null;
  const hasSite=!!site&&url===site;
  const tail=hasSite?"\n\n正式網站："+site:"";
  const fallback={type:"text",text:(actual+tail+(safe.length>13?"\n可直接輸入："+safe.map(b=>b.text).filter(t=>!t.includes("確認 ")&&!t.includes("取消 ")).join("、"):"")).slice(0,5000),quickReply:{items:safe.map(b=>quick(b.label,b.text)).slice(0,13)}};
  const navigation=[],normal=[];
  for(const b of safe)(isNavigation(b)?navigation:normal).push(b);
  const contents=[];
  const make=b=>cardButton(b.label,{type:"message",label:b.label,text:b.text},{primary:isConfirm(b)||/(?:^|｜)簽到$/.test(b.text),neutral:isNavigation(b)});
  for(let i=0;i<normal.length;){
    const b=normal[i++];
    if(singleRow(b)||i===normal.length||singleRow(normal[i])){contents.push(make(b));continue;}
    contents.push({type:"box",layout:"horizontal",spacing:"sm",contents:[make(b),make(normal[i++])]});
  }
  if(hasSite)contents.push(cardButton("開啟正式網站",{type:"uri",label:"開啟正式網站",uri:site},{primary:true}));
  for(let i=0;i<navigation.length;i++){
    const b=navigation[i];
    if(b.label==="上一頁"&&navigation[i+1]?.label==="下一頁"){
      contents.push({type:"box",layout:"horizontal",spacing:"sm",contents:[make(b),make(navigation[++i])]});
    }else contents.push(make(b));
  }
  // Keep lengthy announcements/list text in a standard LINE text message so paragraphs/links are retained.
  const visual=chartComponents(chart);
  const isLong=!visual.length&&(actual.length>700||actual.split("\n").length>16);
  const body=[{type:"text",text:"崇華整合管理系統",size:"lg",weight:"bold",color:GREEN,wrap:true},
    {type:"separator",margin:"md"}];
  if(!isLong)body.push({type:"text",text:visual.length&&typeof chartTitle==="string"&&chartTitle?((switchable?"目前系統："+PLATFORMS[platform].name+"\n":"")+chartTitle).slice(0,700):actual,wrap:true,size:"md",color:"#25382D",margin:"md"});
  if(visual.length)body.push(...visual);
  body.push({type:"box",layout:"vertical",spacing:"md",margin:"lg",contents});
  const alt=(actual.slice(0,260)+(hasSite?"\n"+site:"")+"\n操作："+safe.map(b=>b.label).join("、")).slice(0,400);
  const flex={type:"flex",altText:alt,contents:{type:"bubble",size:"giga",body:{type:"box",layout:"vertical",paddingAll:"16px",backgroundColor:"#F3F8F4",contents:body}}};
  return {messages:isLong?[{type:"text",text:actual+tail},flex]:[flex],fallback:[fallback]};
}
async function verifySignature(secret,signature,raw){
  if(!signature||!/^[A-Za-z0-9+/]{43}=$/.test(signature))return false;
  try{
    const bytes=Uint8Array.from(atob(signature),x=>x.charCodeAt(0));
    const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["verify"]);
    return await crypto.subtle.verify("HMAC",key,bytes,raw);
  }catch{return false;}
}
async function bridgeRequest(event,env,text,platform,extra={},timeout=18000){
  const secret=env[PLATFORMS[platform].secret]||"";
  if(!/^[a-f0-9]{64}$/.test(secret))throw Error("not configured");
  const userId=event.source.userId,timestamp=Date.now();
  const payload=JSON.stringify({text,eventTime:event.timestamp,...extra});
  const domain=extra.groupId?"lineBotGroupCommand":"lineBotCommand";
  const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["sign"]);
  const mac=await crypto.subtle.sign("HMAC",key,encoder.encode(platform+"|"+domain+"|"+timestamp+"|"+userId+"|"+payload));
  const signature=Array.from(new Uint8Array(mac),b=>b.toString(16).padStart(2,"0")).join("");
  const response=await fetch(PLATFORMS[platform].gs,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({action:"lineBotCommand",userId,timestamp,signature,payload}),signal:AbortSignal.timeout(timeout)});
  if(!response.ok)throw Error("http");
  const r=await response.json();
  if(r.success!==true)throw Error("command");
  return r;
}

async function imageTable(env){
  if(!env.LINE_ROUTES)throw Error("image database unavailable");
  await env.LINE_ROUTES.prepare("CREATE TABLE IF NOT EXISTS line_reply_images_v1 (id TEXT PRIMARY KEY, mime TEXT NOT NULL, data TEXT NOT NULL, expires INTEGER NOT NULL)").run();
}
async function imageMessage(img,env,origin){
  if(!img||typeof img!=="object")return null;
  if(typeof img.url==="string"){
    const u=new URL(img.url);
    if(u.protocol!=="https:"||u.username||u.password||img.url.length>2000)return null;
    return {type:"image",originalContentUrl:img.url,previewImageUrl:img.url};
  }
  if(!["image/jpeg","image/png"].includes(img.mime)||typeof img.data!=="string"||img.data.length>1333340||!/^[A-Za-z0-9+/]+={0,2}$/.test(img.data))return null;
  const bytes=atob(img.data);
  if(img.mime==="image/jpeg"&&(bytes.charCodeAt(0)!==255||bytes.charCodeAt(1)!==216))return null;
  if(img.mime==="image/png"&&bytes.slice(0,8)!=="\x89PNG\r\n\x1a\n")return null;
  if(!origin||new URL(origin).protocol!=="https:")return null;
  await imageTable(env);
  const now=Date.now(),id=crypto.randomUUID().replace(/-/g,"")+crypto.randomUUID().replace(/-/g,"");
  await env.LINE_ROUTES.prepare("DELETE FROM line_reply_images_v1 WHERE expires < ?").bind(now).run();
  await env.LINE_ROUTES.prepare("INSERT INTO line_reply_images_v1(id,mime,data,expires) VALUES(?,?,?,?)").bind(id,img.mime,img.data,now+86400000).run();
  const url=origin+"/line-image/"+id+(img.mime==="image/jpeg"?".jpg":".png");
  return {type:"image",originalContentUrl:url,previewImageUrl:url};
}
async function serveReplyImage(path,env){
  const m=/^\/line-image\/([a-f0-9]{64})\.(jpg|png)$/.exec(path);
  if(!m)return new Response("Not found",{status:404});
  try{
    const row=await env.LINE_ROUTES.prepare("SELECT mime,data FROM line_reply_images_v1 WHERE id=? AND expires>?").bind(m[1],Date.now()).first();
    if(!row||row.mime!==(m[2]==="jpg"?"image/jpeg":"image/png"))return new Response("Not found",{status:404});
    return new Response(Uint8Array.from(atob(row.data),c=>c.charCodeAt(0)),{headers:{"Content-Type":row.mime,"Cache-Control":"private, max-age=300","X-Content-Type-Options":"nosniff","Referrer-Policy":"no-referrer"}});
  }catch{return new Response("Not found",{status:404});}
}
async function renderRichResponse(r,platform,switchable,env,origin){
  const base=renderResponse(r,platform,switchable);
  if(!base)return base;
  if(r.bonusJpeg){
    try{
      const image=await imageMessage(r.bonusJpeg,env,origin);
      if(image)return {messages:[image],fallback:base.fallback};
    }catch{}
    return base;
  }
  if(Array.isArray(r.announcementLinks)){
    const links=r.announcementLinks.slice(0,2).map(String).join("\n\n");
    const text=links?{type:"text",text:("公告附件\n"+links).slice(0,5000)}:null;
    const images=[];
    for(const img of (r.announcementImages||[]).slice(0,2)){
      try{const m=await imageMessage(img,env,origin);if(m)images.push(m);}catch{}
    }
    return {messages:[...base.messages,...(text?[text]:[]),...images].slice(0,5),fallback:[...base.fallback,...(text?[text]:[])]};
  }
  return base;
}

function renderResponse(r,platform,switchable){
  if(r.silent===true)return null;
  if(typeof r.message!=="string"||!Array.isArray(r.buttons))throw Error("command format");
  return result(r.message,r.buttons,r.url,platform,switchable,r.chart,r.chartTitle);
}
async function commandReply(event,env,text,platform="00",switchable=false){
  const secret=env[PLATFORMS[platform].secret]||"";
  if(!/^[a-f0-9]{64}$/.test(secret))return result("正式帳號驗證尚未設定。",[],"",platform,switchable);
  try{return await renderRichResponse(await bridgeRequest(event,env,text,platform),platform,switchable,env,event.__imageOrigin);}
  catch{return result(/^(確認|確認作業|確認設定作業) /.test(text)?"本次操作結果尚未確認，請先查詢正式網站，勿重複送出。":"暫時無法完成操作，請稍後再試。",[],"",platform,switchable);}
}
const HW_MAX_BYTES=5*1024*1024;
async function mediaReply(event,env,platform,switchable){
  const say=m=>result(m,[],"",platform,switchable);
  const msg=event.message;
  if(!/^\d{1,40}$/.test(msg.id||""))return say("附件編號無效。");
  let uploading=false;
  try{
    const pre=await bridgeRequest(event,env,"__HW_MEDIA_CHECK__",platform,{},7000);
    if(!pre.uploadAllowed)return renderResponse(pre,platform,switchable);
    if(!/^[a-f0-9]{32}$/.test(pre.draftId||""))throw Error("invalid draft");
    if(Number(msg.fileSize||0)>HW_MAX_BYTES)return say("單一檔案上限 5 MB；請縮小檔案後再傳送。");
    const r=await fetch("https://api-data.line.me/v2/bot/message/"+msg.id+"/content",{headers:{Authorization:"Bearer "+env.LINE_CHANNEL_ACCESS_TOKEN},signal:AbortSignal.timeout(7000)});
    if(!r.ok||!r.body)throw Error("media unavailable");
    if(Number(r.headers.get("content-length")||0)>HW_MAX_BYTES){await r.body.cancel();return say("單一檔案上限 5 MB。");}
    const reader=r.body.getReader(),chunks=[];let total=0;
    for(;;){
      const {done,value}=await reader.read();if(done)break;
      total+=value.byteLength;if(total>HW_MAX_BYTES){await reader.cancel();return say("單一檔案上限 5 MB。");}
      chunks.push(value);
    }
    if(!total)return say("附件內容為空，請重新傳送。");
    const bytes=new Uint8Array(total);let offset=0;for(const c of chunks){bytes.set(c,offset);offset+=c.byteLength;}
    let binary="";for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
    const mime=(r.headers.get("content-type")||"application/octet-stream").split(";")[0].trim();
    const name=msg.type==="file"?String(msg.fileName||"LINE_"+msg.id).slice(0,180):"LINE_"+msg.id+(mime==="image/png"?".png":mime==="image/webp"?".webp":".jpg");
    if(await activePlatform(event,env)!==platform)return say("使用中的平台已切換，本次附件未上傳。");
    uploading=true;
    const out=await bridgeRequest(event,env,"__HW_MEDIA__",platform,{media:{draftId:pre.draftId,messageId:msg.id,name,mime,data:btoa(binary)}},12000);
    return renderResponse(out,platform,switchable);
  }catch{return say(uploading?"附件處理結果尚未確認，請輸入「交作業」核對，勿重複傳送。":"附件暫時無法讀取，未送往作業後端。");}
}
// Group mode uses an explicit term prefix and never reads or updates the private route.
const GROUP_ID=/^C[0-9a-f]{32}$/;
function groupEnabled(env,id){
  return String(env.LINE_GROUP_IDS||"").split(/[\s,;]+/).includes(id);
}
function groupResult(message,platform,buttons=[]){
  return result("目前系統："+PLATFORMS[platform].name+"（群組）\n"+message,buttons,"",platform,false);
}
async function handleGroupEvent(event,env){
  const source=event.source;
  if(event.mode==="standby"||event.type!=="message"||event.message?.type!=="text"||
     !ID.test(source.userId||"")||!GROUP_ID.test(source.groupId||"")||
     typeof event.replyToken!=="string"||!event.replyToken||!Number.isSafeInteger(event.timestamp))return;
  const raw=String(event.message.text||"").trim();
  let reply;
  if(raw==="群組代碼"&&source.userId===env.LINE_TEST_USER_ID){
    reply=result("此群組代碼：\n"+source.groupId+"\n請由管理員設定 LINE_GROUP_IDS。",[],"",null,false);
  }else{
    const m=/^(00|16|17)(?:期)?(?:[ \t\u3000]+|[｜|][ \t\u3000]*)([\s\S]+)$/.exec(raw);
    const cn=/^(十六期|十七期|崇華十六期|崇華十七期)(?:[ \t\u3000]+|[｜|][ \t\u3000]*)([\s\S]+)$/.exec(raw);
    if(!m&&!cn)return;
    const platform=m?m[1]:cn[1].includes("十六")?"16":"17";
    let text=(m||cn)[2].trim().replace(/^[｜|][ \t\u3000]*/,"");
    if(!text)return;
    if(/^(00|16|17)(?:期)?(?:[ \t\u3000]+|[｜|])/.test(text))return; // One term per message; never route ambiguous reports.
    if(!groupEnabled(env,source.groupId)){
      if(source.userId!==env.LINE_TEST_USER_ID)return;
      reply=groupResult("此群組尚未授權。請先設定群組代碼。",platform);
    }else if(!canPlatform(event,env,platform)){
      reply=groupResult("此班期尚未開放，未送出。",platform);
    }else if(text.length>3000){
      reply=groupResult("訊息太長，請縮短後重試。",platform);
    }else{
      const aliases={"加分統計":"加分圖表","出席統計":"出席圖表","作業統計":"作業圖表","未繳作業":"未交名單"};
      if(Object.prototype.hasOwnProperty.call(aliases,text))text=aliases[text];
      try{
        const r=await bridgeRequest(event,env,text,platform,{groupId:source.groupId});
        if(r.groupMode!==true)throw Error("group backend not ready");
        if(r.silent===true)return;
        const prefix="目前系統："+PLATFORMS[platform].name+"（群組）\n";
        reply=await renderRichResponse({...r,message:prefix+r.message,chartTitle:r.chartTitle?prefix+r.chartTitle:r.chartTitle},platform,false,env,event.__imageOrigin);
        // A generated chart has no Flex title, so label the term in a separate message.
        if(reply?.messages?.length===1&&reply.messages[0].type==="image")reply.messages.unshift({type:"text",text:prefix+"加分統計"});
      }catch{
        reply=groupResult(/^(確認|確認作業|確認設定作業) /.test(text)?"操作結果尚未確認，請先查詢正式網站，勿重複送出。":"群組操作尚未完成，請確認此班期後端已更新並開放。",platform);
      }
    }
  }
  if(reply)await sendLineReply(event,env,reply);
}
async function sendLineReply(event,env,reply){
  try{
    const res=await fetch("https://api.line.me/v2/bot/message/reply",{method:"POST",headers:{"Content-Type":"application/json","Authorization":"Bearer "+env.LINE_CHANNEL_ACCESS_TOKEN},body:JSON.stringify({replyToken:event.replyToken,messages:reply.messages})});
    if(res.status===400){
      const fallback=await fetch("https://api.line.me/v2/bot/message/reply",{method:"POST",headers:{"Content-Type":"application/json","Authorization":"Bearer "+env.LINE_CHANNEL_ACCESS_TOKEN},body:JSON.stringify({replyToken:event.replyToken,messages:reply.fallback})});
      if(!fallback.ok)console.warn("LINE group fallback rejected; HTTP",fallback.status);
    }else if(!res.ok)console.warn("LINE group reply rejected; HTTP",res.status);
  }catch{console.warn("LINE group reply network failure");}
}
async function handleEvent(event,env){
  if(event?.source?.type==="group")return handleGroupEvent(event,env);
  if(event?.source?.type!=="user"||!ID.test(event.source.userId||"")||event.mode==="standby"||typeof event.replyToken!=="string"||!event.replyToken||!Number.isSafeInteger(event.timestamp))return;
  const choices=available(event,env);if(!choices.length)return;
  let reply,platform=null,switchable=false;
  try{
    const row=await getRoute(event,env);platform=row?.platform||null;
    switchable=choices.length>1&&row?.switchable!==0;
    let text=event.type==="message"&&event.message?.type==="text"?event.message.text.trim():"";
    if(Object.prototype.hasOwnProperty.call(TEST_ALIASES,text))text=TEST_ALIASES[text];
    const tagged=/^(00|16|17)[｜|]([\s\S]+)$/.exec(text);
    const select=/^切換(00|16|17)$/.exec(text);
    const chooser=["切換系統","平台選單","選擇系統"].includes(text);
    const entry=event.type==="follow"||["選單","功能","測試","測試選單"].includes(text)||tagged?.[2]==="選單";
    if(select){
      const next=select[1];
      if(!choices.includes(next)||!/^[a-f0-9]{64}$/.test(env[PLATFORMS[next].secret]||"")){
        reply=platformMenu(platform,choices,"此平台尚未開放或完成連線設定，原平台未變更。");
      }else{
        const found=await bindingChoices(event,env,choices);
        switchable=choices.length>1&&(found.unknown||found.bound.length!==1||found.bound[0]!==next);
        await setPlatform(event,env,next,switchable);platform=next;
        reply=await commandReply(event,env,"選單",platform,switchable);
      }
    }else if(chooser){
      reply=platformMenu(platform,choices);
    }else if(tagged&&tagged[1]!==platform){
      reply=platformMenu(platform,choices,"此按鈕屬於其他班期；本次未送出，請先選擇正確班期。");
    }else if(!platform){
      if(entry){
        const found=await bindingChoices(event,env,choices);
        if(found.bound.length===1&&!found.unknown){
          platform=found.bound[0];switchable=false;await setPlatform(event,env,platform,false);
          reply=await commandReply(event,env,"選單",platform,false);
        }else{
          reply=platformMenu(null,found.bound.length&&!found.unknown?found.bound:choices,
            found.bound.length>1&&!found.unknown?"已找到多個已綁定平台，請選擇。":undefined);
        }
      }else reply=platformMenu(null,choices,"請先選擇班期，本次指令未送出。");
    }else if(!choices.includes(platform)){
      reply=platformMenu(platform,choices,"目前班期暫停使用，本次未轉送，請選擇其他班期。");
    }else if(entry){
      if(!tagged||event.type==="follow"){
        const found=await bindingChoices(event,env,choices);
        // Only a fresh untagged menu/follow may auto-correct a stale unbound route.
        // Never redirect an existing tagged button, media, or write command.
        if(!found.unknown&&found.bound.length===1&&!found.bound.includes(platform))platform=found.bound[0];
        switchable=choices.length>1&&(found.unknown||found.bound.length!==1||found.bound[0]!==platform);
        await setPlatform(event,env,platform,switchable);
      }
      reply=await commandReply(event,env,"選單",platform,switchable);
    }else if(event.type==="message"&&event.message?.type==="location"){
      reply=result("LINE 位置可手動選擇，不作為正式簽到憑證。請點選簽到，沿用網站 GPS 驗證。",[{label:"簽到",text:"簽到"}],"",platform,switchable);
    }else if(event.type==="message"&&["image","file"].includes(event.message?.type)){
      reply=await mediaReply(event,env,platform,switchable);
    }else if(text){
      if(tagged)text=tagged[2];
      if(text.length>3000)reply=result("訊息太長，請縮短後重試。",[],"",platform,switchable);
      else reply=await commandReply(event,env,text,platform,switchable);
    }else return;
  }catch{
    reply=result("目前無法確認使用中的平台，未將本次指令轉送。請稍後重試或聯絡管理員。",[],"",null,false);
  }
  if(!reply)return;
  try{
    const res=await fetch("https://api.line.me/v2/bot/message/reply",{method:"POST",headers:{"Content-Type":"application/json","Authorization":"Bearer "+env.LINE_CHANNEL_ACCESS_TOKEN},body:JSON.stringify({replyToken:event.replyToken,messages:reply.messages})});
    if(res.status===400){
      // A validation rejection has not confirmed delivery; try the original plain text format once.
      const fallback=await fetch("https://api.line.me/v2/bot/message/reply",{method:"POST",headers:{"Content-Type":"application/json","Authorization":"Bearer "+env.LINE_CHANNEL_ACCESS_TOKEN},body:JSON.stringify({replyToken:event.replyToken,messages:reply.fallback})});
      if(!fallback.ok)console.warn("LINE fallback rejected; HTTP",fallback.status);
    }else if(!res.ok)console.warn("LINE reply rejected; HTTP",res.status);
  }catch{console.warn("LINE reply network failure");}
}
export default {
  async fetch(request,env,ctx){
    const path=new URL(request.url).pathname;
    const response=(text,status=200)=>new Response(text,{status,headers:{"Cache-Control":"no-store","Content-Type":"text/plain; charset=utf-8"}});
    if(request.method==="GET"&&path==="/")return response("Chung Hua LINE multi-platform 00/16/17 routing group-r1");
    if(request.method==='GET'&&path.startsWith('/line-image/'))return serveReplyImage(path,env);
    if(path!=="/webhook")return response("Not found",404);
    if(request.method!=="POST")return response("Method not allowed",405);
    if(!env.LINE_CHANNEL_SECRET||!env.LINE_CHANNEL_ACCESS_TOKEN||!ID.test(env.LINE_TEST_USER_ID||""))return response("Not configured",503);
    if(Number(request.headers.get("content-length")||0)>1024*1024)return response("Too large",413);
    const raw=await request.arrayBuffer();
    if(raw.byteLength>1024*1024)return response("Too large",413);
    if(!await verifySignature(env.LINE_CHANNEL_SECRET,request.headers.get("x-line-signature"),raw))return response("Invalid signature",401);
    let data;try{data=JSON.parse(new TextDecoder().decode(raw));}catch{return response("Invalid JSON",400);}
    if(!data||!Array.isArray(data.events))return response("Invalid events",400);
    if(data.events.length){
      const chains=new Map();
      for(const event of data.events){
        event.__imageOrigin=new URL(request.url).origin;
        const key=event?.source?.userId||"";
        const prior=chains.get(key)||Promise.resolve();
        chains.set(key,prior.catch(()=>{}).then(()=>handleEvent(event,env)));
      }
      ctx.waitUntil(Promise.allSettled([...chains.values()]));
    }
    return response("OK");
  }
};

