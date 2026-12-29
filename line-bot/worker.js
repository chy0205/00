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
const quick=(label,text)=>({type:"action",action:{type:"message",label,text}});
const GREEN="#28684F";
function cardButton(label,action,{primary=false,neutral=false}={}){
  // Padding plus lg text creates a large tap target without a fixed height that could clip long labels.
  return {type:"box",layout:"vertical",flex:1,justifyContent:"center",alignItems:"center",
    paddingAll:"14px",cornerRadius:"12px",backgroundColor:primary?GREEN:neutral?"#EEF1EF":"#E6F2E9",
    action,contents:[{type:"text",text:label,weight:"bold",size:"lg",color:primary?"#FFFFFF":neutral?"#35463D":GREEN,align:"center",wrap:true}]};
}
function isConfirm(b){return /^確認 [a-f0-9]{32}$/.test(b.text)}
function isNavigation(b){return b.text==="選單"||/^取消 [a-f0-9]{32}$/.test(b.text)||["上一頁","下一頁","其他組別","返回上一步","取消"].includes(b.label)}
function singleRow(b){return isConfirm(b)||isNavigation(b)||b.label.length>7;}
function result(message,buttons=[],url=""){
  const safe=buttons.filter(b=>b&&typeof b.label==="string"&&typeof b.text==="string"&&b.label.length>0&&b.label.length<=20&&b.text.length>0&&b.text.length<=300).slice(0,12);
  if(!safe.some(b=>b.text==="選單"))safe.push({label:"返回選單",text:"選單"});
  const actual=String(message).slice(0,4800)||"請選擇功能。";
  const hasSite=url===WEBSITE;
  const tail=hasSite?"\n\n00 正式網站："+WEBSITE:"";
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
  if(hasSite)contents.push(cardButton("開啟 00 正式網站",{type:"uri",label:"開啟正式網站",uri:WEBSITE},{primary:true}));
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
  const alt=(actual.slice(0,260)+(hasSite?"\n"+WEBSITE:"")+"\n操作："+safe.map(b=>b.label).join("、")).slice(0,400);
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
async function commandReply(event,env,text){
  const secret=env.LINE_BOT_BRIDGE_SECRET||"";
  if(!/^[a-f0-9]{64}$/.test(secret))return result("正式帳號驗證尚未設定。");
  const userId=event.source.userId,timestamp=Date.now();
  const payload=JSON.stringify({text,eventTime:event.timestamp});
  try{
    const key=await crypto.subtle.importKey("raw",encoder.encode(secret),{name:"HMAC",hash:"SHA-256"},false,["sign"]);
    const mac=await crypto.subtle.sign("HMAC",key,encoder.encode("00|lineBotCommand|"+timestamp+"|"+userId+"|"+payload));
    const signature=Array.from(new Uint8Array(mac),b=>b.toString(16).padStart(2,"0")).join("");
    const response=await fetch(GS,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({action:"lineBotCommand",userId,timestamp,signature,payload}),signal:AbortSignal.timeout(18000)});
    if(!response.ok)throw Error("http");
    const r=await response.json();
    if(r.success===true&&r.silent===true)return null;
    if(r.success!==true||typeof r.message!=="string"||!Array.isArray(r.buttons))throw Error("command");
    return result(r.message,r.buttons,r.url);
  }catch{
    return result(/^確認 /.test(text)?"本次操作結果尚未確認，請先查詢正式網站，勿重複送出。":"暫時無法完成操作，請稍後再試。");
  }
}
async function handleEvent(event,env){
  if(event?.source?.type!=="user"||(!ID.test(event.source.userId||"")||(event.source.userId!==env.LINE_TEST_USER_ID&&env.LINE_BOT_PUBLIC_ENABLED!=="true"))||event.mode==="standby"||typeof event.replyToken!=="string"||!event.replyToken||!Number.isSafeInteger(event.timestamp))return;
  let reply;
  if(event.type==="follow"){reply=await commandReply(event,env,"選單");}
  else if(event.type==="message"&&event.message?.type==="location"){
    reply=result("LINE 位置可手動選擇，不作為正式簽到憑證。請點選簽到，沿用網站 GPS 驗證。",[{label:"簽到",text:"簽到"}]);
  }else if(event.type==="message"&&event.message?.type==="text"){
    let text=event.message.text.trim();
    if(Object.prototype.hasOwnProperty.call(TEST_ALIASES,text))text=TEST_ALIASES[text];
    // Free text is interpreted only by GS when a verified per-user draft is active.
    if(!text)return;
    if(text.length>3000)reply=result("訊息太長，請縮短後重試。");
    else reply=await commandReply(event,env,text);
  }else return;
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
    if(request.method==="GET"&&path==="/")return response("Chung Hua 00 LINE bot v2.3");
    if(path!=="/webhook")return response("Not found",404);
    if(request.method!=="POST")return response("Method not allowed",405);
    if(!env.LINE_CHANNEL_SECRET||!env.LINE_CHANNEL_ACCESS_TOKEN||!ID.test(env.LINE_TEST_USER_ID||""))return response("Not configured",503);
    if(Number(request.headers.get("content-length")||0)>1024*1024)return response("Too large",413);
    const raw=await request.arrayBuffer();
    if(raw.byteLength>1024*1024)return response("Too large",413);
    if(!await verifySignature(env.LINE_CHANNEL_SECRET,request.headers.get("x-line-signature"),raw))return response("Invalid signature",401);
    let data;try{data=JSON.parse(new TextDecoder().decode(raw));}catch{return response("Invalid JSON",400);}
    if(!data||!Array.isArray(data.events))return response("Invalid events",400);
    if(data.events.length)ctx.waitUntil(Promise.allSettled(data.events.map(e=>handleEvent(e,env))));
    return response("OK");
  }
};
