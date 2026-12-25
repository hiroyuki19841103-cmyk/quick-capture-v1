// Receive one snapshot from a specific tab. No meeting content in URL or log.
export function receiveMeeting(apply,fail){
 const sender='https://happy-coast-06fe13f10.5.azurestaticapps.net';
 const key=/^#mc=([a-f0-9-]{36})$/.exec(location.hash)?.[1];
 if(!key)return;
 const peer=window.opener;
 const message=type=>peer?.postMessage({type,key},sender);
 function receive(e){
  if(e.source!==peer||e.origin!==sender||e.data?.type!=='mc-note'||e.data.key!==key)return;
  const {title,notes}=e.data;
  if(typeof title!=='string'||typeof notes!=='string'||!title||!notes||title.length>320||notes.length>100000)return;
  clearTimeout(timer);window.removeEventListener('message',receive);
  history.replaceState(null,'',location.pathname);
  apply({title,notes,message});
  message('qc-loaded');
 }
 window.addEventListener('message',receive);
 const timer=setTimeout(()=>{window.removeEventListener('message',receive);fail()},15000);
 if(peer)message('qc-ready');
}

export async function queueMeeting(record,save,list){
 const bytes=new TextEncoder().encode(JSON.stringify([record.accountId,record.oneNoteSection.id,record.title,record.notes]));
 const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),v=>v.toString(16).padStart(2,'0')).join('');
 const marker='qc-meeting:'+hash;
 if((await list()).some(r=>r.meetingHash===hash))throw Error('同じ内容が未保存一覧にあります。そちらから送信してください。');
 if(localStorage.getItem(marker)&&!confirm('このブラウザで同じ内容を受付済みです。OneNoteを確認しましたか？ 続行すると新しいページが作成されます。'))throw Error('再登録を中止しました。');
 record.meetingHash=hash;
 await save(record);
 try{localStorage.setItem(marker,String(Date.now()))}catch{}
}
