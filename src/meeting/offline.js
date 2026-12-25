/* MEETING CONTROL V1.1 – durable outbox, no automatic network writes */
'use strict';
export const MCOffline=(()=>{
 const DB='meeting-control-v1',STORE='records';let opening;
 const copy=v=>v===undefined?undefined:JSON.parse(JSON.stringify(v));
 const uuid=()=>crypto.randomUUID();
 const content=d=>{const c=copy(d);delete c.id;delete c.revision;delete c.updated;return JSON.stringify(c);};
 const sameContent=(a,b)=>content(a)===content(b);
 function database(){
  if(!opening)opening=new Promise((resolve,reject)=>{const r=indexedDB.open(DB,1);r.onupgradeneeded=()=>r.result.createObjectStore(STORE,{keyPath:'key'});r.onsuccess=()=>resolve(r.result);r.onerror=()=>reject(r.error);r.onblocked=()=>reject(new Error('端末保存を開けません。他のタブを閉じてください。'));}).catch(e=>{opening=null;throw e;});return opening;
 }
 async function read(key){const db=await database();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readonly'),r=tx.objectStore(STORE).get(key);tx.oncomplete=()=>resolve(r.result?.value);tx.onerror=tx.onabort=()=>reject(tx.error);});}
 // mutate one record inside one IDB transaction, including compare-and-update after a network response.
 async function change(key,fn){const db=await database();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readwrite'),s=tx.objectStore(STORE),r=s.get(key);let result; r.onsuccess=()=>{try{result=fn(r.result?.value);if(result===undefined)s.delete(key);else s.put({key,value:result});}catch(e){reject(e);tx.abort();}};tx.oncomplete=()=>resolve(copy(result));tx.onerror=tx.onabort=()=>reject(tx.error||new Error('端末保存に失敗しました。'));});}
 const set=(key,value)=>change(key,()=>copy(value));
 async function listQueue(){const db=await database();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readonly'),r=tx.objectStore(STORE).getAll();tx.oncomplete=()=>resolve(r.result.filter(x=>x.key.startsWith('queue:')).map(x=>x.value).sort((a,b)=>a.savedAt.localeCompare(b.savedAt)));tx.onerror=tx.onabort=()=>reject(tx.error);});}
 async function listCached(){const db=await database();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readonly'),r=tx.objectStore(STORE).getAll();tx.oncomplete=()=>resolve(r.result.filter(x=>x.key.startsWith('meeting:')).map(x=>x.value));tx.onerror=tx.onabort=()=>reject(tx.error);});}
 async function discard(key){const db=await database();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readwrite'),s=tx.objectStore(STORE),r=s.get('sync-lease');r.onsuccess=()=>{if(r.result?.value.expires>Date.now()){reject(new Error('同期中です。完了後に削除してください。'));tx.abort();return;}s.delete('queue:'+key);};tx.oncomplete=resolve;tx.onerror=tx.onabort=()=>reject(tx.error||new Error('未同期データを削除できません。'));});}
 async function enqueue(data){
  if(!data?.title?.trim())throw new Error('打合せ名称を入力してください。');
  if(data.topics.length>100||data.topics.some(t=>t.contents.length>100))throw new Error('議題・内容は各100件までです。');
  if(JSON.stringify(data).length>40000)throw new Error('1会議40,000文字を超えています。会議を分けてください。');
  return change('queue:'+data.key,old=>({key:data.key,data:copy(data),savedAt:new Date().toISOString(),token:uuid(),attempt:old?.attempt||null,error:old?.error||''}));
 }
 async function acknowledge(key,entry,result){
  const db=await database();return new Promise((resolve,reject)=>{
   const tx=db.transaction(STORE,'readwrite'),s=tx.objectStore(STORE);let remaining;
   const r=s.get('queue:'+key);r.onsuccess=()=>{try{
    const old=r.result?.value;
    if(!old||old.attempt?.requestId!==entry.attempt.requestId)throw new Error('同期状態が変わりました。端末内容を確認してください。');
    s.put({key:'meeting:'+key,value:copy(result)});
    if(old.token===entry.attempt.token||sameContent(old.data,entry.attempt.data)){s.delete('queue:'+key);}
    else{old.data={...old.data,id:result.id,revision:result.revision,updated:result.updated};old.attempt=null;old.error='';remaining=old;s.put({key:'queue:'+key,value:old});}
    const d=s.get('draft');d.onsuccess=()=>{if(d.result?.value.key===key)s.put({key:'draft',value:{...d.result.value,id:result.id,revision:result.revision,updated:result.updated}});};
   }catch(e){reject(e);tx.abort();}};
   tx.oncomplete=()=>resolve(copy(remaining));tx.onerror=tx.onabort=()=>reject(tx.error||new Error('同期結果を端末に記録できません。再度同期してください。'));
  });
 }
 async function syncOne(key,send){
  // lease is transactional across all tabs; held across retries and renewed during network requests.
  const owner=uuid();let timer;
  await change('sync-lease',old=>{if(old&&old.expires>Date.now())throw new Error('別のタブで同期中です。しばらくしてから再実行してください。');return {owner,expires:Date.now()+180000};});
  timer=setInterval(()=>change('sync-lease',old=>old?.owner===owner?{owner,expires:Date.now()+180000}:old).catch(()=>{}),30000);
  try{
   let result;
   // A saved snapshot with an uncertain reply is retried with the same request ID first.
   // Newer locally saved changes are then submitted against the acknowledged revision.
   for(let round=0;round<10;round++){
    const entry=await change('queue:'+key,old=>{if(!old)throw new Error('未同期データが見つかりません。');if(!old.attempt)old.attempt={data:copy(old.data),requestId:uuid(),token:old.token};old.error='';return old;});
    try{result=await send(copy(entry.attempt.data),entry.attempt.requestId);}catch(e){await change('queue:'+key,old=>{if(old)old.error=e.message;return old;});throw e;}
    const remaining=await acknowledge(key,entry,result);
    if(!remaining)return result;
   }
   throw new Error('保存内容が続けて変更されています。入力を終えてから再度同期してください。');
  }finally{clearInterval(timer);await change('sync-lease',old=>old?.owner===owner?undefined:old);}
 }
 return {enqueue,listQueue,listCached,discard,syncOne,sameContent,getQueue:key=>read('queue:'+key),putDraft:d=>set('draft',d),getDraft:()=>read('draft'),cacheMeeting:d=>set('meeting:'+d.key,d),getCached:key=>read('meeting:'+key),setMeta:(k,v)=>set('meta:'+k,v),getMeta:k=>read('meta:'+k)};
})();
