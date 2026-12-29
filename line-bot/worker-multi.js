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
const PLATFORMS=Object.freeze({"00":{name:"00 平台",gs:GS,site:WEBSITE},"17":{name:"崇華十七期",gs:"https://script.google.com/macros/s/AKfycbzfMs_aayDbZLM3ZpGHofVkb17WuHXf8easyIdBx1JHd7zioTIlNF0mNuT6OpxzKdBk6g/exec",site:"https://chy0205.github.io/0116-17/"}});
const can17=(event,env)=>env.LINE_17_ENABLED==="true"&&(event.source.userId===env.LINE_TEST_USER_ID||env.LINE_17_PUBLIC_ENABLED==="true");
const routeKey=async uid=>Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",encoder.encode(uid))),b=>b.toString(16).padStart(2,"0")).join("");
async function activePlatform(event,env){
  if(!env.LINE_ROUTES){if(env.LINE_17_ENABLED==="true"||env.LINE_17_PUBLIC_ENABLED==="true")throw Error("route database unavailable");return "00";}
  const row=await env.LINE_ROUTES.prepare("SELECT platform FROM line_routes WHERE user_key = ?").bind(await routeKey(event.source.userId)).first();
  if(!row)return "00";
  if(!Object.prototype.hasOwnProperty.call(PLATFORMS,row.platform))throw Error("invalid platform");
  return row.platform;
}
async function setPlatform(event,env,platform){
  if(!Object.prototype.hasOwnProperty.call(PLATFORMS,platform)||!env.LINE_ROUTES||(platform==="17"&&!can17(event,env)))throw Error("route unavailable");
  await env.LINE_ROUTES.prepare("INSERT INTO line_routes(user_key,platform) VALUES (?,?) ON CONFLICT(user_key) DO UPDATE SET platform=excluded.platform").bind(await routeKey(event.source.userId),platform).run();
}
function platformMenu(current){
  return result("目前系統："+PLATFORMS[current].name+"\n請選擇要使用的系統。",[{label:"00 平台",text:"切換00"},{label:"崇華十七期",text:"切換17"}]);
}
const quick=(label,text)=>({type:"action",action:{type:"message",label,text}});
const GREEN="#28684F";
function cardButton(label,action,{primary=false,neutral=false}={}){
  // Padding plus lg text creates a large tap target without a fixed height that could clip long labels.
  return {type:"box",layout:"vertical",flex:1,justifyContent:"center",alignItems:"center",
    paddingAll:"14px",cornerRadius:"12px",backgroundColor:primary?GREEN:neutral?"#EEF1EF":"#E6F2E9",
    action,contents:[{type:"text",text:label,weight:"bold",size:"lg",color:primary?"#FFFFFF":neutral?"#35463D":GREEN,align:"center",wrap:true}]};
}
function isConfirm(b){return /^(?:(?:00|17)｜)?(?:確認|確認作業|確認設定作業) [a-f0-9]{32}$/.test(b.text)}
function isNavigation(b){return /^(?:(?:00|17)｜)?選單$/.test(b.text)||/^(?:(?:00|17)｜)?取消 [a-f0-9]{32}$/.test(b.text)||["上一頁","下一頁","其他組別","返回上一步","取消","切換系統"].includes(b.label)}
function singleRow(b){return isConfirm(b)||isNavigation(b)||b.label.length>7;}
function result(message,buttons=[],url="",platform="00",switchable=false){
  const safe=buttons.filter(b=>b&&typeof b.label==="string"&&typeof b.text==="string"&&b.label.length>0&&b.label.length<=20&&b.text.length>0&&b.text.length<=(switchable?297:300)).slice(0,14).map(b=>({...b,text:switchable?platform+"｜"+b.text:b.text}));
  if(switchable)safe.push({label:"切換系統",text:"切換系統"});
  if(!safe.some(b=>b.text==="選單"||b.text===platform+"｜選單"))safe.push({label:"返回選單",text:switchable?platform+"｜選單":"選單"});
  const actual=((switchable?"目前系統："+PLATFORMS[platform].name+"\n":"")+String(message)).slice(0,4800)||"請選擇功能。";
  const site=PLATFORMS[platform].site;
  const hasSite=url===site;
  const tail=hasSite?"\n\n正式網站："+site:"";
  const fallback={type:"text",text:actual+tail,quickReply:{items:safe.map(b=>quick(b.label,b.text)).slice(0,13)}};
  const navigation=[],normal=[];
  for(const b of safe)(isNavigation(b)?navigation:normal).push(b);
  const contents=[];
  const make=b=>cardButton(b.label,{type:"message",label:b.label,text:b.text},{primary:isConfirm(b)||b.text==="簽到",neutral:isNavigation(b)});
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
  const isLong=actual.length>700||actual.split("\n").length>16;
  const body=[{type:"text",text:"崇華整合管理系統",size:"lg",weight:"bold",color:GREEN,wrap:true},
    {type:"separator",margin:"md"}];
  if(!isLong)body.push({type:"text",text:actual,wrap:true,size:"md",color:"#25382D",margin:"md"});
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
  const secret=(platform==="17"?env.LINE_17_BRIDGE_SECRET:env.LINE_BOT_BRIDGE_SECRET)||"";
  if(!/^[a-f0-9]{64}$/.test(secret))throw Error("not configured");
  const userId=event.source.userId,timestamp=Date.now();
  const payload=JSON.stringify({text,eventTime:event.timestamp,...extra});
  const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["sign"]);
  const mac=await crypto.subtle.sign("HMAC",key,encoder.encode(platform+"|lineBotCommand|"+timestamp+"|"+userId+"|"+payload));
  const signature=Array.from(new Uint8Array(mac),b=>b.toString(16).padStart(2,"0")).join("");
  const response=await fetch(PLATFORMS[platform].gs,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({action:"lineBotCommand",userId,timestamp,signature,payload}),signal:AbortSignal.timeout(timeout)});
  if(!response.ok)throw Error("http");
  const r=await response.json();
  if(r.success!==true)throw Error("command");
  return r;
}
function renderResponse(r,platform,switchable){
  if(r.silent===true)return null;
  if(typeof r.message!=="string"||!Array.isArray(r.buttons))throw Error("command format");
  return result(r.message,r.buttons,r.url,platform,switchable);
}
async function commandReply(event,env,text,platform="00",switchable=false){
  const secret=(platform==="17"?env.LINE_17_BRIDGE_SECRET:env.LINE_BOT_BRIDGE_SECRET)||"";
  if(!/^[a-f0-9]{64}$/.test(secret))return result("正式帳號驗證尚未設定。",[],"",platform,switchable);
  try{return renderResponse(await bridgeRequest(event,env,text,platform),platform,switchable);}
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
async function handleEvent(event,env){
  if(event?.source?.type!=="user"||(!ID.test(event.source.userId||"")||(event.source.userId!==env.LINE_TEST_USER_ID&&env.LINE_BOT_PUBLIC_ENABLED!=="true"&&!can17(event,env)))||event.mode==="standby"||typeof event.replyToken!=="string"||!event.replyToken||!Number.isSafeInteger(event.timestamp))return;
  let reply,platform="00",switchable=can17(event,env);
  try{
    platform=await activePlatform(event,env);
    if(platform==="17"&&!switchable){
      if(event.type==="message"&&event.message?.type==="text"&&event.message.text.trim()==="切換00"){
        await setPlatform(event,env,"00");platform="00";reply=await commandReply(event,env,"選單","00",false);
      }else reply=result("十七期目前暫停使用，為避免誤寫，本次指令未送出。請選擇切回 00。",[{label:"切回 00",text:"切換00"}]);
    }else
    if(event.type==="follow"){reply=await commandReply(event,env,"選單",platform,switchable);}
    else if(event.type==="message"&&event.message?.type==="location"){
      reply=result("LINE 位置可手動選擇，不作為正式簽到憑證。請點選簽到，沿用網站 GPS 驗證。",[{label:"簽到",text:"簽到"}],"",platform,switchable);
    }else if(event.type==="message"&&["image","file"].includes(event.message?.type)){
      reply=await mediaReply(event,env,platform,switchable);
    }else if(event.type==="message"&&event.message?.type==="text"){
      let text=event.message.text.trim();
      if(Object.prototype.hasOwnProperty.call(TEST_ALIASES,text))text=TEST_ALIASES[text];
      if(!text)return;
      const tagged=/^(00|17)｜([\s\S]+)$/.exec(text);
      if(tagged&&(!switchable||tagged[1]!==platform)){
        reply=result("這是其他系統的操作按鈕，請先切換至正確系統再重新操作。",[],"",platform,switchable);
      }else if(switchable&&["切換系統","平台選單","選擇系統"].includes(text)){
        reply=platformMenu(platform);
      }else if(switchable&&["切換00","切換17"].includes(text)){
        const next=text.slice(2);
        if(next==="17"&&!/^[a-f0-9]{64}$/.test(env.LINE_17_BRIDGE_SECRET||"")){
          reply=result("十七期尚未設定連線密鑰，目前系統未變更。",[],"",platform,switchable);
        }else{
          await setPlatform(event,env,next);
          platform=next;
          reply=await commandReply(event,env,"選單",platform,switchable);
        }
      }else if(!switchable&&["切換系統","平台選單","選擇系統","切換00","切換17"].includes(text)){
        reply=result("其他期別目前尚未開放，仍使用 00 平台。");
      }else{
        if(tagged)text=tagged[2];
        if(text.length>3000)reply=result("訊息太長，請縮短後重試。",[],"",platform,switchable);
        else reply=await commandReply(event,env,text,platform,switchable);
      }
    }else return;
  }catch{
    // Never silently default to 00 if active routing failed; a report may belong to 17.
    reply=result("目前無法確認使用中的平台，未將本次指令轉送。請稍後重試或聯絡管理員。");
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
    if(request.method==="GET"&&path==="/")return response("Chung Hua LINE multi-platform 00/17 homework management pilot r1");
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
        const key=event?.source?.userId||"";
        const prior=chains.get(key)||Promise.resolve();
        chains.set(key,prior.catch(()=>{}).then(()=>handleEvent(event,env)));
      }
      ctx.waitUntil(Promise.allSettled([...chains.values()]));
    }
    return response("OK");
  }
};

