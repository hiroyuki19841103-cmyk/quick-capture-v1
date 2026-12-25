import markup from './view.html?raw';
import css from './meeting.css?raw';
import {compose} from './compose.js';
import {createConnection} from './connection.js';
import {MCOffline} from './offline.js';
export function mountMeeting(host,exit,sendNote){
 const root=host.attachShadow({mode:'open'});
 root.innerHTML='<style>'+css+'</style>'+markup;
 const MCConnection=createConnection();
'use strict';
const $=id=>root.getElementById(id),STORE='MC_V1_DRAFT',uuid=()=>globalThis.crypto?.randomUUID?.()||'m_'+Date.now()+'_'+Math.random().toString(36).slice(2),escapeHtml=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let model=null,templates=[],busy=false,dirty=false,pdfUrl=null,pendingRequest=null;
const cloneData=v=>JSON.parse(JSON.stringify(v));
const fields=['title','date','party','place','purpose','orientation','freePages','confirmed'];
function call(name,...args){return MCConnection.call(name,...args);}
function say(s,error=false){if($('editor').hidden)notify(s);$('status').textContent=s;$('status').className='status '+(error?'error':'ok');}
function notify(s){$('notice').textContent=s;}
function draft(){try{const raw=localStorage.getItem(STORE);return raw?JSON.parse(raw):null;}catch(e){return null;}}
function persist(){if(model)MCOffline.putDraft(model).catch(()=>{$('localStatus').textContent='端末保存できません。JSON退避してください。';});try{localStorage.setItem(STORE,JSON.stringify(model));$('localStatus').textContent='この端末に下書き保存済み';}catch(e){$('localStatus').textContent='端末保存できません。JSON退避を使用してください。';}}
function changed(){clearPdf();dirty=true;pendingRequest=null;model.confirmed=false;$('confirmed').checked=false;$('download').replaceChildren();$('retryPdf').hidden=true;persist();say('編集中：Masterへは未反映');}
function setBusy(v){busy=v;root.querySelectorAll('button,input,textarea,select').forEach(el=>el.disabled=v);$('master').style.pointerEvents=v?'none':'';}
async function run(fn){if(busy)return;setBusy(true);try{await fn();}catch(e){say(e.message+'\n端末保存・未同期件数を確認してください。',true);}finally{setBusy(false);await updateQueue();}}
function onlineRun(fn){if(busy)return;MCConnection.beginAction();return run(fn).finally(()=>MCConnection.endAction());}
function topic(){return {title:'',question:'',size:'M',contents:[]};}
function fresh(mode){return {key:uuid(),id:'',revision:0,title:'',date:'',party:'',place:'',purpose:'',mode,orientation:'landscape',freePages:0,confirmed:false,topics:[topic()]};}
function openModel(d){window.scrollTo(0,0);$('noteState').textContent='';model=d;dirty=false;pendingRequest=null;clearPdf();$('home').hidden=true;$('editor').hidden=false;fields.forEach(f=>{if(f==='confirmed')$(f).checked=!!d[f];else $(f).value=d[f]??'';});render();persist();say(d.revision?'保存済みの会議を開きました':'打合せ名称を入力し、＋で内容を追加できます。');}
function render(){const prep=model.mode==='prep';$('modeTitle').textContent=prep?'GOODNOTES6 準備モード':'そのまま議事録モード';$('identity').textContent=(model.id||'新規作成')+' / '+(model.revision?'第'+model.revision+'版':'未登録');$('topicsTitle').textContent=prep?'確認したいこと':'議事録';$('register').textContent=prep?'登録してGOODNOTES用PDF作成':'登録して議事録PDF作成';
 $('topics').innerHTML=model.topics.map((t,i)=>`<article class="topic" data-i="${i}" draggable="true"><div class="row between"><h3>${String(i+1).padStart(2,'0')}</h3><div class="tools"><button data-action="up" aria-label="上へ">↑</button><button data-action="down" aria-label="下へ">↓</button><button data-action="delete" class="danger">削除</button></div></div><label>議題<input data-field="title" value="${escapeHtml(t.title)}" placeholder="議題名（省略可）"></label><label>事前の確認事項<textarea data-field="question" placeholder="確認したいこと">${escapeHtml(t.question)}</textarea></label>${prep?`<label>手書きスペース<select data-field="size">${['S','M','L','XL'].map(s=>`<option ${t.size===s?'selected':''}>${s}</option>`).join('')}</select></label>`:`<div>${t.contents.map((c,j)=>`<div class="entry"><textarea data-content="${j}" aria-label="内容 ${j+1}" placeholder="話したことをそのまま入力">${escapeHtml(c)}</textarea><button data-action="removeContent" data-j="${j}" aria-label="内容を削除">×</button></div>`).join('')}</div><button data-action="content">＋ 内容を追加</button>`}</article>`).join('');}
const MCPreview=function(d){
 const e=escapeHtml,lines=v=>e(v).replace(/\n/g,'<br>');
 let html='<!DOCTYPE html><html><head><meta charset="UTF-8"><style>@page{size:A4 '+d.orientation+';margin:14mm}body{font-family:Arial,"Noto Sans CJK JP",sans-serif;font-size:11pt;color:#173c4a}h1{font-size:20pt;margin:0 0 10px}h2{font-size:13pt;background:#eaf2f3;padding:9px}table{width:100%;border-collapse:collapse;margin-bottom:14px}td{border:1px solid #cdd9dd;padding:7px;vertical-align:top}p{line-height:1.6;overflow-wrap:anywhere;word-wrap:break-word}small{color:#60757b}.topic{page-break-inside:avoid;margin-bottom:16px}.writing{border:1px solid #cdd9dd;background:#fafcfc}.free{page-break-before:always}</style></head><body><small>MEETING CONTROL V1.1.1 / '+e(d.id||'PREVIEW')+' / '+(d.mode==='prep'?'GOODNOTES6 準備シート':'議事録')+'</small><h1>'+e(d.title)+'</h1><table><tr><td>日時：'+e(d.date.replace('T',' '))+'</td><td>相手・参加者：'+lines(d.party)+'</td></tr><tr><td>場所：'+lines(d.place)+'</td><td>目的：'+lines(d.purpose)+'</td></tr></table>';
 d.topics.forEach((t,i)=>{html+='<div class="topic"><h2>'+String(i+1).padStart(2,'0')+'｜'+e(t.title||'議題')+'</h2>'+(t.question?'<p><b>確認事項</b><br>'+lines(t.question)+'</p>':'');if(d.mode==='prep'){const heights={S:45,M:85,L:140,XL:210};html+='<small>打合せ記録（手書き）</small><div class="writing" style="height:'+heights[t.size]+'px"></div>';}else{html+=(t.contents.length?t.contents:['（記録なし）']).map(c=>'<p>'+lines(c)+'</p>').join('');}html+='</div>';});
 for(let i=0;i<d.freePages;i++)html+='<div class="free"><h2>自由記録 '+(i+1)+'｜追加議題・気付き</h2><div class="writing" style="height:'+(d.orientation==='portrait'?760:440)+'px"></div></div>';
 return html+'</body></html>';
}

function clearPdf(){if(pdfUrl)URL.revokeObjectURL(pdfUrl);pdfUrl=null;$('download').replaceChildren();$('retryPdf').hidden=true;}
function offerDownload(blob,name,target){const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;a.target='_blank';a.rel='noopener';a.textContent='PDFを開く・保存 ↗';a.className='btn';target.replaceChildren(a);return url;}
async function save(){
 const key=model.key;
 await MCOffline.enqueue(model);await updateQueue();
 say('端末に保存済み。Masterへ保存中…');
 const d=await MCOffline.syncOne(key,(data,id)=>call('saveMeeting',data,id));
 model=d;dirty=false;pendingRequest=null;persist();render();await updateQueue();
 say('✓ Master登録完了（'+d.id+' / 第'+d.revision+'版）');return d;
}
async function pdf(){say('✓ Master登録完了\nPDF生成中…');$('retryPdf').hidden=false;const r=await call('generatePdf',model.key,model.revision,model.mode);const bytes=Uint8Array.from(atob(r.base64),c=>c.charCodeAt(0));clearPdf();pdfUrl=offerDownload(new Blob([bytes],{type:'application/pdf'}),r.filename,$('download'));say('✓ Master登録完了\n✓ PDF生成完了：右の「PDFを開く・保存」から保存してください。');}
function showDialog(title){$('dialogTitle').textContent=title;$('dialogBody').replaceChildren();$('modal').showModal();}
function confirmReplace(){return !(model||draft())||confirm('現在の入力はこの端末に下書き保存されています。別の会議へ移りますか？ 必要なら先に「端末に一時保存」、Master保存またはJSON退避してください。');}
fields.forEach(f=>$(f).addEventListener('input',()=>{model[f]=f==='confirmed'?$(f).checked:f==='freePages'?Number($(f).value):$(f).value;if(f==='confirmed'){dirty=true;pendingRequest=null;persist();say('確認状態を変更しました。Master保存で反映してください。');}else changed();}));
$('topics').addEventListener('input',e=>{const card=e.target.closest('[data-i]');if(!card)return;const t=model.topics[Number(card.dataset.i)];if(e.target.dataset.field)t[e.target.dataset.field]=e.target.value;if(e.target.dataset.content!==undefined)t.contents[Number(e.target.dataset.content)]=e.target.value;changed();});
$('topics').addEventListener('click',e=>{const b=e.target.closest('button'),card=e.target.closest('[data-i]');if(!b||!card)return;const i=Number(card.dataset.i),t=model.topics[i],a=b.dataset.action;if(a==='delete'){if(!confirm('この議題を削除しますか？'))return;model.topics.splice(i,1);}if(a==='up'&&i>0)[model.topics[i-1],model.topics[i]]=[t,model.topics[i-1]];if(a==='down'&&i<model.topics.length-1)[model.topics[i+1],model.topics[i]]=[t,model.topics[i+1]];if(a==='content')t.contents.push('');if(a==='removeContent')t.contents.splice(Number(b.dataset.j),1);changed();render();if(a==='content')$('topics').querySelector(`[data-i="${i}"] .entry:last-of-type textarea`)?.focus();});
let dragIndex=null;$('topics').addEventListener('dragstart',e=>{if(e.target.matches('input,textarea,select')){e.preventDefault();return;}dragIndex=Number(e.target.closest('[data-i]')?.dataset.i);});$('topics').addEventListener('dragover',e=>e.preventDefault());$('topics').addEventListener('drop',e=>{e.preventDefault();const card=e.target.closest('[data-i]');if(card&&dragIndex!==null){const to=Number(card.dataset.i);model.topics.splice(to,0,model.topics.splice(dragIndex,1)[0]);changed();render();}dragIndex=null;});
$('addTopic').onclick=()=>{if(model.topics.length>=100){say('議題は100件までです。',true);return;}const t=topic();if(model.mode==='notes')t.contents=[''];model.topics.push(t);changed();render();$('topics').lastElementChild.querySelector('input').focus();};
$('startPrep').onclick=()=>{if(confirmReplace())openModel(fresh('prep'));};$('startNotes').onclick=()=>{if(confirmReplace()){const d=fresh('notes');d.topics[0].contents=[''];openModel(d);}};
$('switchMode').onclick=()=>{model.mode=model.mode==='prep'?'notes':'prep';changed();render();};$('clone').onclick=()=>{if(!confirm('現在の内容を新規会議として複製しますか？'))return;const d=JSON.parse(JSON.stringify(model));d.key=uuid();d.id='';d.revision=0;d.confirmed=false;d.title+='（複製）';delete d.updated;openModel(d);};
function home(){window.scrollTo(0,0);if(model)persist();$('home').hidden=false;$('editor').hidden=true;const d=draft();$('resumeBox').hidden=!d;$('draftTitle').textContent=d?.title||'名称未入力の下書き';} $('goHome').onclick=home;$('resume').onclick=()=>{const d=draft();if(d)openModel(d);};
$('save').onclick=()=>onlineRun(save);$('register').onclick=()=>onlineRun(async()=>{await save();await pdf();});$('retryPdf').onclick=()=>onlineRun(async()=>{if(dirty)throw new Error('編集中です。「登録してPDF作成」で現在の内容を保存してください。');await pdf();});
$('preview').onclick=()=>run(async()=>{const html=MCPreview(model);showDialog('出力プレビュー（改ページはPDF出力後に確認）');const f=document.createElement('iframe');f.title='PDFレイアウトのプレビュー';f.setAttribute('sandbox','');f.srcdoc=html;$('dialogBody').append(f);});
$('template').onclick=()=>{showDialog('テンプレートから確認事項を追加');if(!templates.length)$('dialogBody').textContent='テンプレートがありません。MasterのMEETING_TEMPLATEへ追加してください。';templates.forEach(t=>{const wrap=document.createElement('div');wrap.className='listitem';const b=document.createElement('button');b.textContent=t.category+' / '+t.theme+'｜'+t.question;b.onclick=()=>{if(model.topics.length>=100)return;model.topics.push({title:t.theme,question:t.question,size:t.size,contents:[]});changed();render();b.textContent='追加済み：'+t.question;};wrap.append(b);$('dialogBody').append(wrap);});};
$('closeDialog').onclick=()=>$('modal').close();
$('history').onclick=()=>onlineRun(async()=>{let list;try{list=await call('listMeetings');await MCOffline.setMeta('history',list);}catch(e){list=await MCOffline.getMeta('history')||[];const known=await MCOffline.listCached();const byKey=new Map(list.map(x=>[x.key,x]));known.forEach(d=>byKey.set(d.key,d));list=[...byKey.values()];notify('端末に取得済みの一覧を表示しています。未取得の会議はオンラインで開いてください。');}showDialog('保存済みの打合せ');const search=document.createElement('input');search.placeholder='名称・相手・会議IDを検索';const results=document.createElement('div');$('dialogBody').append(search,results);const draw=()=>{results.replaceChildren();list.filter(x=>(x.title+' '+x.party+' '+x.id).toLowerCase().includes(search.value.toLowerCase())).forEach(x=>{const el=document.createElement('div');el.className='listitem';const b=document.createElement('button');b.textContent=x.id+'｜'+x.title+'｜'+x.date.replace('T',' ');b.onclick=()=>onlineRun(async()=>{if(!confirmReplace())return;const pending=await MCOffline.getQueue(x.key);let d;if(pending){d=pending.data;}else{try{d=await call('loadMeeting',x.key);await MCOffline.cacheMeeting(d);}catch(e){d=await MCOffline.getCached(x.key);if(!d)throw e;}}$('modal').close();openModel(d);});el.append(b);results.append(el);});if(!results.children.length)results.textContent='該当する会議がありません。';};search.oninput=draw;draw();});
function downloadJson(data){const b=new Blob([JSON.stringify(data,null,2)],{type:'application/json'}),u=URL.createObjectURL(b),a=document.createElement('a');a.href=u;a.download='MEETING_CONTROL_backup_'+(data.id||'draft')+'.json';a.click();setTimeout(()=>URL.revokeObjectURL(u),60000);}
$('exportJson').onclick=()=>downloadJson(model);
$('importJson').onclick=()=>$('jsonFile').click();$('jsonFile').onchange=async e=>{try{const file=e.target.files[0];if(!file)return;if(file.size>500000)throw new Error('ファイルが大きすぎます。');const d=JSON.parse(await file.text());if(typeof d.key!=='string'||!d.key||typeof d.title!=='string'||!Array.isArray(d.topics)||!['notes','prep'].includes(d.mode)||d.topics.some(t=>!t||!Array.isArray(t.contents)))throw new Error('MEETING CONTROLの退避JSONではありません。');if(confirmReplace()){openModel(d);say('退避データを開きました。既にMasterに登録済みの場合は重複にご注意ください。');}}catch(err){say(err.message,true);}finally{e.target.value='';}};
window.addEventListener('beforeunload',e=>{if(dirty||busy){e.preventDefault();e.returnValue='';}});
async function updateQueue(){try{$('queueCount').textContent='未同期 '+(await MCOffline.listQueue()).length+'件';}catch(e){$('queueCount').textContent='端末保存エラー';notify(e.message);}}
$('saveOffline').onclick=()=>run(async()=>{if(!model.title.trim())throw new Error('打合せ名称を入力してください。');await MCOffline.enqueue(model);await updateQueue();dirty=false;say('✓ この端末に一時保存しました。Masterには未同期です。');});
$('queueList').onclick=()=>run(async()=>{
 const entries=await MCOffline.listQueue();showDialog('この端末の未同期会議');
 if(!entries.length)$('dialogBody').textContent='未同期の会議はありません。';
 entries.forEach(x=>{const row=document.createElement('div');row.className='listitem';const b=document.createElement('button');b.textContent=(x.data.title||'名称未入力')+'｜'+x.savedAt.replace('T',' ').slice(0,19);b.onclick=()=>{if(confirmReplace()){$('modal').close();openModel(cloneData(x.data));say('端末の未同期データを開きました。');}};const p=document.createElement('p');p.className='quiet';p.textContent=x.error||'Masterへ未同期';const backup=document.createElement('button');backup.textContent='JSON退避';backup.onclick=()=>downloadJson(x.data);
 const remove=document.createElement('button');remove.textContent='未同期から削除';remove.className='danger';remove.onclick=()=>run(async()=>{if(!confirm('この端末の未同期データを削除します。必要な内容は先にJSON退避してください。Masterは削除されません。よろしいですか？'))return;await MCOffline.discard(x.key);row.remove();await updateQueue();});
 row.append(b,p,backup,remove);$('dialogBody').append(row);});
});
$('syncQueue').onclick=()=>onlineRun(async()=>{
 const list=await MCOffline.listQueue();if(!list.length){say('未同期の会議はありません。');return;}
 let ok=0;const failed=[];
 for(const entry of list){try{const d=await MCOffline.syncOne(entry.key,(data,id)=>call('saveMeeting',data,id));ok++;if(model?.key===entry.key){
 // 未同期保存後の入力があれば、内容を維持して保存済みのID・版だけ追従。
 const same=MCOffline.sameContent(model,entry.data);Object.assign(model,{id:d.id,revision:d.revision,updated:d.updated});dirty=!same;persist();render();
 }}catch(e){failed.push((entry.data.title||'名称未入力')+'：'+e.message);if(e.mcConnection){await updateQueue();break;}}await updateQueue();}
 say((dirty?'編集中の追加変更は未反映です。必要なら端末に一時保存してください。\n':'')+'同期完了 '+ok+'件 / 未同期 '+(await MCOffline.listQueue()).length+'件'+(failed.length?'\n'+failed.join('\n'):''),!!failed.length);
});
function network(){ $('networkState').textContent=navigator.onLine?'オンライン':'オフライン';if(!navigator.onLine)notify('オフライン：入力・端末保存ができます。同期は通信復旧後にボタンで実行してください。'); }
async function refreshBootstrap(){
 try{const r=await call('bootstrap');await MCOffline.setMeta('bootstrap',r);templates=r.templates;$('master').href=r.masterUrl;$('master').hidden=false;notify('Google接続済み。同期は手動で実行してください。');}
 catch(e){notify(navigator.onLine?'Google未接続：入力・端末保存は利用できます。同期する際は「Google接続」を押してください。':'オフライン：入力・端末保存できます。');}
}
window.addEventListener('mc-connection',e=>notify(e.detail));
$('connectGoogle').onclick=()=>{MCConnection.connectInteractive();refreshBootstrap();};
window.addEventListener('offline',network);window.addEventListener('online',()=>{network();MCConnection.reconnect();refreshBootstrap();});
window.addEventListener('focus',updateQueue);
(async()=>{
 network();home();
 try{const d=await MCOffline.getDraft();if(d&&!model){localStorage.setItem(STORE,JSON.stringify(d));home();}const r=await MCOffline.getMeta('bootstrap');if(r){templates=r.templates;$('master').href=r.masterUrl;$('master').hidden=false;}await updateQueue();}
 catch(e){notify('端末保存の初期化に失敗しました。JSON退避を使用してください。');}
 if(navigator.onLine)refreshBootstrap();
 if('serviceWorker' in navigator){try{await navigator.serviceWorker.ready;$('offlineReady').textContent='✓ オフライン起動準備完了（この端末・ブラウザ）';}catch(e){$('offlineReady').textContent='オフライン起動の準備に失敗しました。HTTPSのAzure側URLから開いてください。';}}
 else $('offlineReady').textContent='このブラウザではオフライン起動を準備できません。';
})();

 $('exit').onclick=()=>{if(!busy){if(model)persist();exit()}};
 $('restore').onclick=()=>$('jsonFile').click();
 $('toNote').onclick=()=>{
  if(busy)return;
  try{
   const data=compose(model);
   if(model.mode==='prep'&&!confirm('準備用の議題・確認事項を送ります。議事録本文と手書きは含みません。'))return;
   persist();
   sendNote({...data,message:(type,detail)=>{
    if(type==='result'){
     $('noteState').textContent='OneNote ｜ '+detail+(detail.includes('オンライン登録完了')?'':'　未送信分は「← QUICK CAPTURE」から確認できます。');
     return;
    }
    $('noteState').textContent=type==='qc-sent'?'✓ OneNote登録完了（送信時の内容）':'OneNote用の控えを端末に保存しました。QUICK CAPTUREの未保存一覧から確認できます。';
   }});
  }catch(e){$('noteState').textContent=e.message}
 };
 return {refresh:updateQueue};
}
