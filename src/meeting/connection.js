const gasUrl='https://script.google.com/macros/s/AKfycbwttWkKjfUM42Ng6Q_FXQj4c7Kq6rii4qfBAHuBEsqkAzHpiX_mEXy4pPbKbkvXDpiPJw/exec';
/* V1.1.1: bind every request to its own peer; reconnect closed popup; foreground mobile sync. */
'use strict';
export function createConnection(){
 let active=null,connecting=null,sequence=0,actionActive=false;
 const pending=new Map();
 const connectionError=message=>Object.assign(new Error(message),{mcConnection:true});
 function url(channel){const u=new URL(gasUrl);if(u.origin!=='https://script.google.com'||!/^\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(u.pathname)||u.pathname.includes('YOUR_'))throw connectionError('meeting/connection.jsにApps Scriptの /exec URLを設定してください。');u.searchParams.set('client','qc4');u.searchParams.set('bridge','1');u.searchParams.set('channel',channel);return u.href;}
 function googleOrigin(origin){try{const u=new URL(origin);return u.protocol==='https:'&&(u.hostname==='script.googleusercontent.com'||u.hostname.endsWith('-script.googleusercontent.com'));}catch{return false;}}
 function alive(s){if(!s||s.disposed)return false;try{return !(s.kind==='popup'&&(!s.host||s.host.closed))&&!(s.peer&&s.peer.closed);}catch{return false;}}
 function status(text){window.dispatchEvent(new CustomEvent('mc-connection',{detail:text}));}
 function dispose(s){if(!s)return;s.disposed=true;clearTimeout(s.timer);s.reject?.(connectionError('Google接続を再確認しています。'));if(s.kind==='frame')s.host?.remove();}
 function start(kind){
  const channel=crypto.randomUUID(),src=url(channel);
  dispose(connecting);if(active&&pending.size===0)dispose(active);active=null;
  const s={channel,kind,generation:++sequence,disposed:false,peer:null,origin:null};
  s.promise=new Promise((resolve,reject)=>{s.resolve=resolve;s.reject=reject;});s.promise.catch(()=>{});connecting=s;
  s.timer=setTimeout(()=>{if(connecting===s)connecting=null;dispose(s);status('Google未接続');},30000);
  if(kind==='popup'){
   s.host=window.open(src,'QC4_GOOGLE_CONNECT','width=640,height=650');
   if(!s.host){connecting=null;dispose(s);throw connectionError('Google接続用の画面を開けません。ポップアップを許可して再度押してください。');}
  }else{const f=document.createElement('iframe');f.hidden=true;f.title='Google Master接続';s.host=f;f.src=src;document.body.append(f);}
  return s;
 }
 window.addEventListener('message',e=>{
  const m=e.data;if(!m||!googleOrigin(e.origin))return;
  const s=connecting;
  if(m.type==='mc-ready'&&s&&!s.disposed&&m.channel===s.channel&&alive(s)){
   s.peer=e.source;s.origin=e.origin;clearTimeout(s.timer);active=s;connecting=null;s.resolve();return;
  }
  const p=pending.get(m.id);if(!p||m.channel!==p.session.channel||e.source!==p.session.peer||e.origin!==p.session.origin)return;
  if(m.type!=='mc-result'&&m.type!=='mc-pong')return;
  pending.delete(m.id);clearTimeout(p.timer);
  if(m.error)p.reject(new Error(m.error));else p.resolve(m.type==='mc-pong'?true:m.value);
 });
 async function session(){
  if(!navigator.onLine)throw connectionError('オフラインです。端末に一時保存して、通信復旧後に同期してください。');
  if(alive(active)&&active.peer)return active;
  if(connecting&&alive(connecting)){await connecting.promise;if(alive(active))return active;}
  // A popup can only be opened synchronously from a user action, never from a delayed RPC.
  const s=start('frame');await s.promise;if(!alive(s))throw connectionError('Google接続画面が閉じられました。もう一度同期を押してください。');return s;
 }
 function rpc(s,type,name,args,timeout){
  return new Promise((resolve,reject)=>{
   if(!alive(s)||!s.peer){reject(connectionError('Google接続画面が閉じられました。もう一度同期を押してください。'));return;}
   const id=crypto.randomUUID();const timer=setTimeout(()=>{
    pending.delete(id);if(active===s){active=null;status('Google接続の再確認が必要です');}
    reject(connectionError(type==='mc-ping'?'Google接続の応答がありません。「Google接続」で接続画面を開き直してください。':'保存結果の応答を確認できませんでした。端末データを保持しています。Google接続画面を閉じずに再度同期してください。'));
   },timeout);
   pending.set(id,{resolve,reject,timer,session:s});
   try{s.peer.postMessage({type,channel:s.channel,id,name,args},s.origin);}catch(e){clearTimeout(timer);pending.delete(id);reject(connectionError('Google接続が切れました。もう一度同期を押してください。'));}
  });
 }
 async function call(name,...args){
  const s=await session();
  // Verify the live bridge before writes. A successful login is not a liveness check.
  if(name==='saveMeeting'||name==='generatePdf')await rpc(s,'mc-ping',null,[],12000);
  return rpc(s,'mc-call',name,args,90000);
 }
 function beginAction(){
  if(!navigator.onLine)return;
  actionActive=true;
  try{
   if(alive(active)&&active.peer&&active.kind==='frame')return;
   if(alive(active)&&active.peer&&active.kind==='popup'){
    // This runs directly in the button event so mobile browsers may foreground the tab.
    const w=window.open('','QC4_GOOGLE_CONNECT');if(w)w.focus();return;
   }
   if(connecting&&alive(connecting)&&connecting.kind==='popup'){connecting.host.focus();return;}
   start('popup');
  }catch(e){status(e.message);}
 }
 function endAction(){actionActive=false;const s=active;if(alive(s)&&s.peer)s.peer.postMessage({type:'mc-idle',channel:s.channel},s.origin);}
 function connectInteractive(){if(pending.size)return;try{start('popup');}catch(e){status(e.message);}}
 function reconnect(){if(pending.size||actionActive)return;dispose(connecting);connecting=null;dispose(active);active=null;status('Google接続を確認中');}
 window.addEventListener('focus',()=>{if(active&&!alive(active)){active=null;status('Google接続画面を閉じました。次の同期時に再接続します。');}});
 return {call,reconnect,connectInteractive,beginAction,endAction};
}
