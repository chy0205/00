// 00 LINE chatbot identity pilot — read only; no session token issuance.
// Add inside v2Post(e), immediately after action is parsed and before v2Session:
// if(action==='lineBotIdentity') return JSONResponse(lineBotIdentity_(p));
// Set LINE_BOT_BRIDGE_SECRET (64 lowercase hex chars, independent random secret)
// and LINE_BOT_TEST_USER_ID in Script Properties; same values in Worker secrets.
function lineBotIdentity_(p) {
  const props=PropertiesService.getScriptProperties();
  const secret=props.getProperty('LINE_BOT_BRIDGE_SECRET')||'';
  const allowed=props.getProperty('LINE_BOT_TEST_USER_ID')||'';
  const uid=p.userId, ts=p.timestamp, sig=p.signature;
  const denied={success:false,error:'LINE 身分驗證未通過'};
  if(!/^[a-f0-9]{64}$/.test(secret)||!/^U[0-9a-f]{32}$/.test(allowed)||
     typeof uid!=='string'||uid!==allowed||!Number.isSafeInteger(ts)||
     Math.abs(Date.now()-ts)>60000||typeof sig!=='string'||!/^[a-f0-9]{64}$/.test(sig))return denied;
  const canonical='00|lineBotIdentity|'+ts+'|'+uid;
  const expected=Utilities.computeHmacSha256Signature(canonical,secret,Utilities.Charset.UTF_8)
    .map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
  let diff=0;for(let i=0;i<64;i++)diff|=expected.charCodeAt(i)^sig.charCodeAt(i);
  if(diff!==0)return denied;
  // Same LINE Provider was checked during setup; binding key uses existing Login channel ID.
  const channel=props.getProperty('LINE_CHANNEL_ID');
  if(!channel)return {success:false,error:'LINE Login 尚未設定'};
  const key=LINE_BIND_PREFIX_+lineHash_(channel+':'+uid);
  const raw=props.getProperty(key);
  if(!raw)return {success:true,bound:false};
  const binding=JSON.parse(raw);
  if(!binding||!binding.id||typeof binding.group!=='string'||typeof binding.name!=='string')return denied;
  const user=v2Find(binding.group,binding.name);
  if(!user||!user.data[2])return {success:true,bound:false};
  const role=String(user.data[3]||'學員');
  return {success:true,bound:true,group:String(user.data[0]),name:String(user.data[1]),role,roles:v2Roles(role)};
}
