import {mountReset} from './reset.js'
import './reset.css'
import {MCOffline} from "./meeting/offline.js";
import {mountMeeting} from "./meeting/editor.js";
import {receiveMeeting,queueMeeting} from "./meeting.js";
import {setupNotes} from "./capture-notes.js";
import{PublicClientApplication,InteractionRequiredAuthError}from"@azure/msal-browser";
import{appendTaskRecord,readQuickCaptureTemplates,DEFAULT_QUICK_CAPTURE_TEMPLATES,WORKBOOK_FILE_NAME,WORKBOOK_MIME}from"./workbook-append.js";
import{syncMicrosoft,linkedRecords}from"./microsoft-sync.js";
import{TRELLO_LIST_OPTIONS,TRELLO_LISTS,trelloSettings,saveTrelloSettings,clearTrelloSettings,trelloConfigured,testTrelloConnection,trelloDescriptionDefault,syncTrello,trelloLinkedRecords}from"./trello-sync.js";
import"./app-config.js";
import"./styles.css";
import{putRecord,removeRecord,listRecords,migrateLegacy}from"./offline-queue.js";
import{ONE_NOTE_SCOPES,createOneNotePage}from"./onenote.js";
import{createNoltyAuth,memoTarget,appendNoltyMemo}from"./nolty-sync.js";

const CONFIG=window.QUICK_CAPTURE_CONFIG,SCOPES=CONFIG.GRAPH_SCOPES||["Files.ReadWrite.AppFolder"],DRAFT_KEY="quick-capture-pending-v1",DEVICE_KEY="quick-capture-device-v1",LOGIN_HINT_KEY="quick-capture-login-hint-v1",TEMPLATE_CACHE_KEY="quick-capture-template-cache-v12";
const CATEGORIES=["防衛","収益","能力","構造","探索","ルーティン","その他"],PRIORITIES=["🔥HOT","🟠WARM","🧊COLD"];
// An MSAL silent iframe / popup callback must not start another app instance.
if(window.self===window.top && !(window.opener && /(?:^|[&#])(code|error|state)=/.test(location.hash))){
const state={msal:null,account:null,mode:"",busy:false,templateBusy:false,pending:[],queueReady:false,templates:readTemplateCache(),templateSource:"cache"};
const $=id=>document.getElementById(id);

document.querySelector("#app").innerHTML=`<main class="app-shell"><header><div class="brand-mark">QC</div><div><h1>QUICK CAPTURE <small>V5.0</small></h1><p>TASK CONTROL / Digital NOLTY / OneNote</p></div><button id="accountBtn" class="account-btn" type="button">Microsoftログイン</button></header><div class="connection-bar"><button id="trelloSettingsBtn" type="button">Trello接続設定</button><span id="trelloConnectionState">未設定</span></div><section class="offline-panel"><div class="offline-info"><span id="networkState"></span><span id="offlineReady">オフライン起動準備中</span></div><div class="offline-actions"><button id="queueCount" type="button">オンライン未保存：確認中</button><button id="retryBtn" type="button">オンライン保存</button></div><p id="queueStatus" class="status" role="status"></p></section><section id="choice" class="choice"><button type="button" data-mode="memo"><span class="mode-icon">▤</span><b>メモ</b><small>外部メモとして送る</small></button><button type="button" data-mode="task"><span class="mode-icon">✓</span><b>タスク</b><small>必要項目を入力して送る</small></button></section><section id="capture" class="capture hidden"><div class="capture-head"><button id="backBtn" type="button" aria-label="戻る">←</button><div><h2 id="modeTitle"></h2><p id="modeGuide"></p></div></div><form id="captureForm"><div id="memoFields" class="memo-fields hidden"><label>メモ<textarea name="memo" rows="12" maxlength="2000" placeholder="ここにメモを入力"></textarea></label><section class="template-panel" aria-labelledby="templateTitle"><div class="template-heading"><h3 id="templateTitle">定形</h3><span id="templateStatus">Excel Master</span></div><div id="templateButtons" class="template-buttons"></div></section></div><div id="taskFields" class="task-fields hidden"><label class="wide">タイトル<input name="title" maxlength="160"></label><label>分類<select name="category">${CATEGORIES.map(v=>`<option>${v}</option>`).join("")}</select></label><label>温度感<select name="priority">${PRIORITIES.map(v=>`<option>${v}</option>`).join("")}</select></label><label>担当<input name="owner" maxlength="80" placeholder="任意"></label><label>開始日<input name="startDate" type="date"></label><label>期日<input name="dueDate" type="date"></label><label>次に触る日<input name="nextTouchDate" type="date"></label><label>想定所要時間（h）<input name="expectedHours" type="number" min="0" max="10000" step="0.25" inputmode="decimal" placeholder="例：1.5"></label><section class="wide integration-panel"><label class="continuous"><input name="calendarEnabled" type="checkbox"> Outlookカレンダーへ予定登録</label><div id="calendarFields" class="task-fields hidden"><label>予定開始（日本時間）<input name="calendarStart" type="datetime-local"></label><label>予定終了（日本時間）<input name="calendarEnd" type="datetime-local"></label></div></section><label class="wide">次の一手<textarea name="nextAction" rows="2" maxlength="500"></textarea></label><label class="wide">内容・備考<textarea name="notes" rows="4" maxlength="2000"></textarea></label><section class="wide integration-panel"><label class="continuous"><input name="trelloEnabled" type="checkbox"> Trelloに共有</label><div id="trelloFields" class="task-fields hidden"><label class="wide">共有先リスト<select name="trelloList">${TRELLO_LIST_OPTIONS.map(([id,label])=>`<option value="${id}">${label}</option>`).join("")}</select></label><label class="wide">Trelloカードタイトル<input name="trelloTitle" maxlength="160" placeholder="空欄ならタスク名"></label><label class="wide">共有する説明<textarea name="trelloDescription" rows="3" maxlength="2000" placeholder="Trelloで共有する内容"></textarea></label><label>担当者<input name="trelloOwner" maxlength="120"></label><label>期日<input name="trelloDueDate" type="date"></label><label>区分（ラベル）<select name="trelloLabel"><option value="">指定なし</option><option value="external">外部（赤）</option><option value="internal">社内（青）</option></select></label><label class="continuous"><input name="trelloDueCopy" type="checkbox"> 納期 / 期日管理にも共有</label><p class="wide integration-guide">チェックしたタスクだけ共有します。タイトル・説明はTrello用に編集できます。</p></div></section></div><label class="continuous"><input name="continuous" type="checkbox" checked> 登録後も同じモードで続ける</label><button id="submitBtn" class="submit-btn" type="submit">登録して同期</button><button id="offlineBtn" class="offline-save" type="button">オフラインで一旦保存</button><p id="syncStatus" class="status" role="status">入力後、登録ボタンを押してください</p></form></section></main><dialog id="queueDialog"><div class="settings-head"><h2>オンライン未保存</h2><button id="queueClose" type="button">×</button></div><div class="settings-body" id="queueList"></div></dialog><dialog id="trelloDialog"><div class="settings-head"><h2>Trello接続設定</h2><button id="trelloCloseBtn" type="button" aria-label="設定を閉じる">×</button></div><div class="settings-body"><label>API Key<input id="trelloApiKey" type="password" autocomplete="off" autocapitalize="none" spellcheck="false"></label><label>User Token<input id="trelloToken" type="password" autocomplete="off" autocapitalize="none" spellcheck="false"></label><p class="integration-guide">TASK CONTROLで使用中のAPI Key / User Tokenを入力してください。このブラウザ内に保存します。Secretは入力しません。</p><p id="trelloSettingsResult" class="status" role="status"></p><div class="settings-actions"><button id="trelloClearBtn" type="button">設定を消去</button><button id="trelloTestBtn" type="button">接続確認</button><button id="trelloSaveBtn" type="button">保存して閉じる</button></div></div></dialog>`;

const form=$("captureForm");
$("choice").insertAdjacentHTML("beforeend",'<button type="button" data-mode="nolty"><span class="mode-icon">▦</span><b>Digital NOLTYメモ</b><small>Weekly / Dailyへ追記</small></button>');
$("taskFields").insertAdjacentHTML("afterend",'<section id="noltyFields" class="nolty-fields hidden"><fieldset><legend>メモの登録先</legend><div class="nolty-options"><label><input type="radio" name="noltyMode" value="weekly" checked> Weekly</label><label><input type="radio" name="noltyMode" value="daily"> Daily</label></div></fieldset><label>対象日<input name="noltyDate" type="date" disabled></label><p id="noltyTarget" class="integration-guide"></p><label>メモ<textarea name="noltyMemo" rows="12" maxlength="2000" placeholder="Digital NOLTYに追記するメモ" disabled></textarea></label></section>');
$("trelloConnectionState").insertAdjacentHTML("afterend",'<button id="noltyConnectBtn" type="button">NOLTY接続</button><span id="noltyConnectionState" role="status">未確認</span>');
$("choice").insertAdjacentHTML("beforeend",'<button type="button" data-mode="onenote"><span class="mode-icon">▤</span><b>OneNoteメモ</b><small>指定セクションに新規ページを作成</small></button>');
$("choice").insertAdjacentHTML("beforeend", `
  <button type="button" id="openMeeting" class="meeting-link">
    <svg aria-hidden="true" width="34" height="34" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">
      <rect x="4" y="3" width="16" height="18" rx="3"/><path d="M8 8h8M8 12h8M8 16h4"/>
    </svg>
    <span><b>打合せ・議事録</b><small>MEETING CONTROL</small></span>
    <span class="meeting-open"><span id="meetingBadge">開く</span><span aria-hidden="true">→</span></span>
  </button>`);
const notesUI=setupNotes($,form,state,token,tokyoDate);
function updateOneNoteFields(){notesUI.show(state.mode==="onenote")}
function storedOneNoteDestination(){return notesUI.destination()}
const noltyAuth=createNoltyAuth(CONFIG,()=>state.account,()=>updateAccount());
function updateNoltyConnection(){const b=$("noltyConnectBtn"),s=$("noltyConnectionState");b.disabled=state.busy||!!authTask||noltyAuth.busy||!navigator.onLine||!state.account;s.textContent=!navigator.onLine?"オフライン":noltyAuth.busy?"認証中…":noltyAuth.connected?"接続済":noltyAuth.message?"再認証が必要":"未接続";s.title=noltyAuth.message||"";}
function updateNoltyTarget(){const active=state.mode==="nolty";for(const field of [form.elements.noltyDate,form.elements.noltyMemo,...form.querySelectorAll('[name="noltyMode"]')])field.disabled=!active;form.elements.noltyDate.required=active;form.elements.noltyMemo.required=active;const mode=form.elements.noltyMode.value; $("noltyTarget").textContent=mode==="weekly"?"週間画面：指定日の下部メモへ追記":"Daily画面：指定日の下部メモへ追記";}
function tryNoltyAuth(force=false){if(navigator.onLine&&state.account&&(force||!noltyAuth.connected)&&!noltyAuth.busy)void noltyAuth.silent();}
$("noltyConnectBtn").onclick=async()=>{try{if(await noltyAuth.connect())setStatus("success","✓ Digital NOLTY接続完了");else if(noltyAuth.message)setStatus("error","NOLTY認証失敗："+noltyAuth.message+"｜EntraのリダイレクトURIをご確認ください");}catch(e){setStatus("error","NOLTY接続失敗："+e.message);}};
for(const radio of form.querySelectorAll('[name="noltyMode"]'))radio.onchange=updateNoltyTarget;


function readTemplateCache(){try{const raw=localStorage.getItem(TEMPLATE_CACHE_KEY);if(raw===null)return DEFAULT_QUICK_CAPTURE_TEMPLATES.map(item=>({...item}));const value=JSON.parse(raw);return Array.isArray(value)?value:DEFAULT_QUICK_CAPTURE_TEMPLATES.map(item=>({...item}));}catch{return DEFAULT_QUICK_CAPTURE_TEMPLATES.map(item=>({...item}));}}
function saveTemplateCache(){localStorage.setItem(TEMPLATE_CACHE_KEY,JSON.stringify(state.templates));}
function renderTemplates(){const buttons=$("templateButtons");if(!buttons)return;buttons.innerHTML=state.templates.length?state.templates.map(item=>`<button type="button" data-template-id="${String(item.id).replaceAll('"','&quot;')}">${String(item.name).replaceAll("&","&amp;").replaceAll("<","&lt;")}</button>`).join(""):`<p class="template-empty">有効な定形はありません</p>`;$("templateStatus").textContent=state.templateSource==="master"?"Excel Masterと同期済":"内蔵／保存済み定形";}
function insertTemplate(item){const field=form.elements.memo,current=String(field.value||"");if(current.trim()===item.body.trim()){field.focus();return;}const separator=current&&!current.endsWith("\n")?"\n\n":"";field.value=`${current}${separator}${item.body}`.slice(0,field.maxLength||2000);field.focus();const firstBlank=field.value.indexOf("：")+1;const cursor=firstBlank>0?firstBlank:field.value.length;field.setSelectionRange(cursor,cursor);document.querySelectorAll("[data-template-id]").forEach(button=>button.classList.toggle("active",button.dataset.templateId===item.id));}
const channel=typeof BroadcastChannel!=="undefined"?new BroadcastChannel("qc-outbox-v16"):null;
async function refreshQueue(){state.pending=await listRecords();updateRetry();}
async function savePending(record){await putRecord(record);channel?.postMessage("changed");await refreshQueue().catch(e=>setStatus("error",e.message));}
async function initQueue(){await migrateLegacy(DRAFT_KEY);await refreshQueue();state.queueReady=true;updateRetry();}
channel?.addEventListener("message",()=>refreshQueue().catch(e=>setStatus("error",e.message)));
window.addEventListener("focus",()=>{if(state.queueReady)refreshQueue().catch(e=>setStatus("error",e.message));});
function deviceId(){let id=localStorage.getItem(DEVICE_KEY);if(!id){id=`quick-${crypto.randomUUID?.()||Math.random().toString(36).slice(2)}`;localStorage.setItem(DEVICE_KEY,id);}return id;}
function tokyoDate(){return new Intl.DateTimeFormat("sv-SE",{timeZone:"Asia/Tokyo"}).format(new Date());}
function newId(){const stamp=new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Tokyo",year:"numeric",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",second:"2-digit",hourCycle:"h23"}).formatToParts(new Date()),p=Object.fromEntries(stamp.map(x=>[x.type,x.value])),suffix=(crypto.randomUUID?.()||Math.random().toString(36).slice(2)).replaceAll("-","").slice(0,8).toUpperCase();return`TSK-${p.year}${p.month}${p.day}-${p.hour}${p.minute}${p.second}-${suffix}`;}
function setStatus(type,text){for(const id of ["syncStatus","queueStatus"]){$(id).className="status "+(type||"");$(id).textContent=text;}}
function updateRetry(){ $("queueCount").textContent=state.queueReady?"オンライン未保存："+state.pending.length+"件":"オンライン未保存：確認中";$("queueCount").classList.toggle("has-pending",state.pending.length>0);$("retryBtn").disabled=state.busy||!state.queueReady||!state.pending.length||!navigator.onLine;$("offlineBtn").disabled=state.busy||!state.queueReady;$("submitBtn").disabled=state.busy||!state.queueReady;}
function updateNetwork(){ $("networkState").textContent=navigator.onLine?"● ONLINE":"● OFFLINE";$("networkState").className=navigator.onLine?"online":"offline";updateRetry();}
async function setupWorker(){if(!("serviceWorker" in navigator)||!import.meta.env.PROD){$("offlineReady").textContent="オフライン起動未準備";return;}try{const reg=await navigator.serviceWorker.register("/sw.js",{updateViaCache:"none"});const show=()=>{$("offlineReady").textContent=reg.waiting?"更新あり：全タブを閉じて再起動":navigator.serviceWorker.controller?"オフライン起動準備完了":"オフライン起動準備中";};show();navigator.serviceWorker.addEventListener("controllerchange",show);reg.addEventListener("updatefound",()=>reg.installing?.addEventListener("statechange",show));navigator.serviceWorker.ready.then(show);if(navigator.onLine)reg.update().catch(()=>{});}catch{$("offlineReady").textContent=navigator.serviceWorker.controller?"オフライン起動準備完了":"オフライン起動準備失敗";}}
function setMode(mode,expand=false){if(mode==="onenote"&&!state.meetingSend)notesUI.switchEditor(expand);state.mode=mode;$("toReset").hidden=!expand;updateOneNoteFields();$("choice").classList.add("hidden");$("capture").classList.remove("hidden");$("memoFields").classList.toggle("hidden",mode!=="memo");$("taskFields").classList.toggle("hidden",mode!=="task");$("noltyFields").classList.toggle("hidden",mode!=="nolty");form.elements.noltyDate.value=form.elements.noltyDate.value||tokyoDate();updateNoltyTarget();$("modeTitle").textContent=mode==="onenote"?"OneNoteメモ":mode==="memo"?"外部メモ":mode==="nolty"?"Digital NOLTYメモ":"タスク登録";$("modeGuide").textContent=mode==="onenote"?"1件につき1ページ作成します":mode==="memo"?"TASK CONTROLへ外部メモとして登録します":mode==="nolty"?"既存のメモを残して指定日のメモ欄へ追記します":"TASK CONTROLの通常タスクとして登録します";form.elements.startDate.value=form.elements.startDate.value||tokyoDate();updateIntegrationEditor();setStatus("","入力後、登録ボタンを押してください");if(mode==="memo")refreshTemplates();if(mode==="nolty")tryNoltyAuth();if(state.mode==="onenote")return;setTimeout(()=>form.elements[mode==="memo"?"memo":mode==="nolty"?"noltyMemo":state.mode==="onenote"?"oneNoteBody":"title"].focus(),30);}
function updateIntegrationEditor(){updateTrelloEditor();for(const [toggle,fields,names]of[["calendarEnabled","calendarFields",["calendarStart","calendarEnd"]]]){const enabled=state.mode==="task"&&form.elements[toggle].checked;$(fields).classList.toggle("hidden",!enabled);for(const name of names){form.elements[name].disabled=!enabled;form.elements[name].required=enabled;}}}
function updateTrelloEditor(){const enabled=state.mode==="task"&&form.elements.trelloEnabled.checked;$("trelloFields").classList.toggle("hidden",!enabled);for(const name of ["trelloList","trelloTitle","trelloDescription","trelloOwner","trelloDueDate","trelloLabel","trelloDueCopy"])form.elements[name].disabled=!enabled;}
function resetEntry(){if(state.mode==="onenote"){notesUI.clear();form.elements.oneNoteTitle.value="";form.elements.oneNoteBody.value="";}else if(state.mode==="memo")form.elements.memo.value="";else if(state.mode==="nolty")form.elements.noltyMemo.value="";else{const continuous=form.elements.continuous.checked,category=form.elements.category.value,priority=form.elements.priority.value,owner=form.elements.owner.value;for(const x of $("taskFields").querySelectorAll("input,textarea,select")){if(x.type==="checkbox")x.checked=x.defaultChecked;else if(x.tagName==="SELECT")x.selectedIndex=0;else x.value=x.defaultValue;}form.elements.continuous.checked=continuous;form.elements.category.value=category;form.elements.priority.value=priority;form.elements.owner.value=owner;form.elements.startDate.value=tokyoDate();}updateIntegrationEditor();if(state.mode==="onenote")return;setTimeout(()=>form.elements[state.mode==="memo"?"memo":state.mode==="nolty"?"noltyMemo":state.mode==="onenote"?"oneNoteBody":"title"].focus(),30);}
function makeRecord(){const now=new Date().toISOString();
 if(state.mode==="onenote"){
  const destination=storedOneNoteDestination();
  if(!destination?.id||!destination.accountId)throw new Error("OneNote保存先を設定してください");
  if(state.account&&state.account.homeAccountId!==destination.accountId)throw new Error("現在のMicrosoftアカウントでOneNote保存先を設定してください");
  const template=state.meetingSend?null:notesUI.readTemplate();
  if(template)return {id:newId(),kind:"onenoteMemo",...template,tags:destination.tags,now,device:deviceId(),
   accountId:destination.accountId,oneNoteSection:{id:destination.id,label:destination.label}};
  const notes=(state.meetingSend?$("mcText"):form.elements.oneNoteBody).value.trim();
  if(!notes)throw new Error("本文を入力してください");
  const title=Array.from((state.meetingSend?$("mcTitle"):form.elements.oneNoteTitle).value.trim()||notes.split(/\r\n?|\n/)[0]).slice(0,160).join("");
  return {id:newId(),kind:"onenoteMemo",category:"OneNoteメモ",title,tags:destination.tags,notes,now,device:deviceId(),
   accountId:destination.accountId,oneNoteSection:{id:destination.id,label:destination.label}};
 }
 if(state.mode==="nolty"){const noltyMode=form.elements.noltyMode.value,noltyDate=form.elements.noltyDate.value;memoTarget(noltyMode,noltyDate);const notes=form.elements.noltyMemo.value.trim();if(!notes)throw new Error("メモを入力してください");return{id:newId(),kind:"noltyMemo",category:"Digital NOLTYメモ",title:notes.split(/\r?\n/).find(Boolean).slice(0,160),noltyMode,noltyDate,notes,now,device:deviceId()};}if(state.mode==="memo"){const memo=String(form.elements.memo.value||"").trim();if(!memo)throw new Error("メモを入力してください");return{id:newId(),category:"外部メモ",title:(memo.split(/\r?\n/).find(Boolean)||memo).slice(0,160),status:"未着手",priority:"🟠WARM",owner:"",startDate:tokyoDate(),dueDate:"",expectedMinutes:0,nextAction:"",notes:memo.slice(0,2000),now,device:deviceId()};}const title=String(form.elements.title.value||"").trim();if(!title)throw new Error("タイトルを入力してください");const startDate=form.elements.startDate.value,dueDate=form.elements.dueDate.value;if(startDate&&dueDate&&startDate>dueDate)throw new Error("期日は開始日以降を選択してください");const calendarEnabled=form.elements.calendarEnabled.checked,calendarStart=calendarEnabled?form.elements.calendarStart.value:"",calendarEnd=calendarEnabled?form.elements.calendarEnd.value:"";if(calendarEnabled&&(!calendarStart||!calendarEnd||calendarStart>=calendarEnd))throw new Error("予定終了は予定開始より後に設定してください");const trelloEnabled=form.elements.trelloEnabled.checked;const trello=trelloEnabled?{enabled:true,listId:form.elements.trelloList.value,title:String(form.elements.trelloTitle.value||"").trim()||title,description:String(form.elements.trelloDescription.value||"").trim(),owner:String(form.elements.trelloOwner.value||"").trim(),dueDate:form.elements.trelloDueDate.value,label:form.elements.trelloLabel.value,dueCopy:form.elements.trelloDueCopy.checked,cardId:"",dueCardId:"",status:"共有中",error:""}:undefined;return{trello,calendarEnabled,calendarStart,calendarEnd,calendarTransactionId:crypto.randomUUID(),id:newId(),category:form.elements.category.value||"その他",title,status:"未着手",priority:form.elements.priority.value||"🟠WARM",owner:String(form.elements.owner.value||"").trim(),startDate,dueDate,nextTouchDate:form.elements.nextTouchDate.value,expectedMinutes:Math.max(0,Math.round((Number(form.elements.expectedHours.value)||0)*4)*15),nextAction:String(form.elements.nextAction.value||"").trim(),notes:String(form.elements.notes.value||"").trim(),now,device:deviceId()};}

let msalReady=null,authTask=null,authVerified=false,authRequired=false;
const requestedScopes=new Set(SCOPES);
function rememberAccount(account){if(!account)return;state.account=account;if(meeting)notesUI.show(true);state.msal.setActiveAccount(account);localStorage.setItem(LOGIN_HINT_KEY,account.username||"");}
function initMsal(){if(msalReady)return msalReady;msalReady=(async()=>{if(!CONFIG?.CLIENT_ID||CONFIG.CLIENT_ID.includes("YOUR_"))throw new Error("Microsoft設定未完了");state.msal=new PublicClientApplication({auth:{clientId:CONFIG.CLIENT_ID,authority:CONFIG.AUTHORITY,redirectUri:CONFIG.REDIRECT_URI,navigateToLoginRequestUrl:false},cache:{cacheLocation:"localStorage",storeAuthStateInCookie:true}});await state.msal.initialize();let redirect=null;try{redirect=await state.msal.handleRedirectPromise();}catch{}const hint=localStorage.getItem(LOGIN_HINT_KEY);const accounts=state.msal.getAllAccounts();const account=redirect?.account||state.msal.getActiveAccount()||accounts.find(a=>a.username===hint)||(!hint&&accounts.length===1?accounts[0]:null);if(account)rememberAccount(account);})().catch(error=>{msalReady=null;state.msal=null;throw error;});return msalReady;}
function restoreAuth(){if(authTask)return authTask;if(!navigator.onLine)return Promise.resolve(false);authRequired=false;authTask=(async()=>{await initMsal();if(!navigator.onLine)return false;let response;if(state.account){try{response=await state.msal.acquireTokenSilent({account:state.account,scopes:SCOPES});}catch(error){if(!(error instanceof InteractionRequiredAuthError))throw error;response=await state.msal.ssoSilent({account:state.account,scopes:SCOPES});}}else{const hint=localStorage.getItem(LOGIN_HINT_KEY);response=await state.msal.ssoSilent({scopes:SCOPES,...(hint?{loginHint:hint}:{})});}rememberAccount(response.account);authVerified=true;return true;})().catch(()=>{authVerified=false;authRequired=true;return false;}).finally(()=>{authTask=null;updateAccount();});updateAccount();return authTask;}
async function login(){if(!navigator.onLine||authTask)return;if(!state.msal){if(await restoreAuth())refreshTemplates();return;}authRequired=false;authTask=(async()=>{const hint=localStorage.getItem(LOGIN_HINT_KEY);const response=await state.msal.loginPopup({scopes:[...requestedScopes],redirectUri:CONFIG.REDIRECT_URI,...(hint?{loginHint:hint}:{})});rememberAccount(response.account);authVerified=true;return true;})().catch(()=>{authVerified=false;authRequired=true;return false;}).finally(()=>{authTask=null;updateAccount();});updateAccount();if(await authTask){notesUI.restore();refreshTemplates();tryNoltyAuth();}}
async function token(scopes=SCOPES,interactive=true){if(!navigator.onLine)throw new Error("オフラインです");if(authTask)await authTask;if(!state.account||!state.msal){if(interactive){scopes.forEach(s=>requestedScopes.add(s));authRequired=true;updateAccount();}return null;}try{const response=await state.msal.acquireTokenSilent({account:state.account,scopes});return response.accessToken;}catch(error){if(interactive&&error instanceof InteractionRequiredAuthError){scopes.forEach(s=>requestedScopes.add(s));authRequired=true;authVerified=false;updateAccount();return null;}throw error;}}
function updateAccount(){notesUI.badge();const button=$("accountBtn");button.disabled=state.busy||Boolean(authTask)||noltyAuth.busy||!navigator.onLine;button.textContent=!navigator.onLine?"Microsoft：オフライン":authTask?"Microsoft認証中…":authRequired?"Microsoft再認証":authVerified?(state.account?.username||"Microsoft接続済"):"Microsoftログイン";updateNoltyConnection();}
function graphError(response){const error=new Error(`OneDrive同期に失敗しました（HTTP ${response.status}）`);error.code=`GRAPH_${response.status}`;return error;}
function metaUrl(){return`https://graph.microsoft.com/v1.0/me/drive/special/approot:/${encodeURIComponent(WORKBOOK_FILE_NAME)}?$select=id,name,eTag,lastModifiedDateTime`;}
async function refreshTemplates(){if(!navigator.onLine||!state.account||state.templateBusy)return;state.templateBusy=true;try{const access=await token(SCOPES,false);if(!access)return;const metaResponse=await fetch(metaUrl(),{headers:{Authorization:`Bearer ${access}`,Accept:"application/json"}});if(!metaResponse.ok)return;const meta=await metaResponse.json(),content=await fetch(`https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(meta.id)}/content`,{headers:{Authorization:`Bearer ${access}`}});if(!content.ok)return;state.templates=await readQuickCaptureTemplates(await content.arrayBuffer());state.templateSource="master";saveTemplateCache();renderTemplates();}catch{}finally{state.templateBusy=false;}}
async function uploadRecord(record){const access=await token();if(!access)return false;for(let attempt=0;attempt<4;attempt++){const metaResponse=await fetch(metaUrl(),{headers:{Authorization:`Bearer ${access}`,Accept:"application/json"}});if(metaResponse.status===404)throw new Error("TASK_CONTROL_Master.xlsxがAppFolderにありません。先にTASK CONTROLでOneDrive同期してください");if(!metaResponse.ok)throw graphError(metaResponse);const meta=await metaResponse.json(),content=await fetch(`https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(meta.id)}/content`,{headers:{Authorization:`Bearer ${access}`}});if(!content.ok)throw graphError(content);const bytes=await content.arrayBuffer();state.templates=await readQuickCaptureTemplates(bytes);state.templateSource="master";saveTemplateCache();renderTemplates();const next=await appendTaskRecord(bytes,record,[...linkedRecords(record),...trelloLinkedRecords(record)]),upload=await fetch(`https://graph.microsoft.com/v1.0/me/drive/items/${encodeURIComponent(meta.id)}/content`,{method:"PUT",headers:{Authorization:`Bearer ${access}`,"Content-Type":WORKBOOK_MIME,"If-Match":meta.eTag},body:next});if(upload.ok)return true;if(upload.status===409||upload.status===412)continue;throw graphError(upload);}throw new Error("同時更新が続いたため登録できませんでした。再同期してください");}
async function queueRecord(record){if(state.account&&!record.accountId)record.accountId=state.account.homeAccountId;await savePending(record);}
async function processRecord(record){
 if(!navigator.onLine)throw new Error("オフラインです");
 if(authTask)await authTask;
 if(!state.account){authRequired=true;updateAccount();return false;}
 if(record.accountId&&record.accountId!==state.account.homeAccountId)throw new Error("保存時のMicrosoftアカウントでログインしてください");
 record.accountId=state.account.homeAccountId;await savePending(record);
 if(record.kind==="onenoteMemo"){
  if(record.oneNoteAttempt==="uncertain")throw new Error("OneNoteの送信結果を未保存一覧から確認してください");
  if(record.oneNoteAttempt!=="sent"){
   const access=await token(ONE_NOTE_SCOPES);
   if(!access)throw new Error("Microsoft再認証でOneNoteへのアクセスを許可してください");
   setStatus("working","OneNoteへ登録中…");
   await createOneNotePage(record,access,savePending);
  }
  await removeRecord(record.id);await refreshQueue();channel?.postMessage("changed");return true;
 }
 if(record.kind==="noltyMemo"){setStatus("working","Digital NOLTYメモ同期中…");const access=await noltyAuth.silent();if(!access)throw new Error("Digital NOLTY接続ボタンから認証してください");await appendNoltyMemo(record,access,savePending);await removeRecord(record.id);await refreshQueue();channel?.postMessage("changed");return true;}
 const access=await token();if(!access)return false;
 const meta=await fetch(metaUrl(),{headers:{Authorization:"Bearer "+access}});if(meta.status===404)throw new Error("先にTASK CONTROLでOneDrive同期し、Masterを作成してください");if(!meta.ok)throw graphError(meta);
 if(record.trello?.enabled&&!record.trelloDone&&!trelloConfigured())throw new Error("Trello接続設定にAPI Key / User Tokenを保存してください");
 if(!await syncMicrosoft(record,token,()=>savePending(record),text=>setStatus("working",text)))return false;
 await syncTrello(record,()=>savePending(record),text=>setStatus("working",text));
 setStatus("working","OneDrive同期中…");if(!await uploadRecord(record))return false;
 await removeRecord(record.id);await refreshQueue();channel?.postMessage("changed");return true;
}
async function withSyncLock(action){if(!navigator.locks)throw new Error("安全な同期ロック非対応のブラウザです");return navigator.locks.request("qc-sync-v16",{ifAvailable:true},async lock=>{if(!lock)throw new Error("別のタブで同期中です。完了後に再試行してください");return action();});}
async function retryPending(){
 if(state.busy||!state.queueReady)return;state.busy=true;setBusy(true);
 try{await withSyncLock(async()=>{await refreshQueue();let success=0,lastError="";for(const record of [...state.pending]){try{if(!await processRecord(record)){setStatus("working","認証後、オンライン保存を押してください");return;}success++;}catch(error){lastError=error.message;if(!navigator.onLine)break;}}await refreshQueue();setStatus(state.pending.length?"error":"success",state.pending.length?"同期成功："+success+"件／残り："+state.pending.length+"件｜"+lastError:"✓ 未保存をすべて同期しました");});}
 catch(error){setStatus("error",error.message+"｜端末内に保持しています");}finally{state.busy=false;setBusy(false);}
}
function setBusy(busy){$("openMeeting").disabled=busy;notesUI.busy(busy);for(const id of ["backBtn","trelloSettingsBtn"])$(id).disabled=busy;document.querySelectorAll("[data-mode]").forEach(button=>button.disabled=busy);updateAccount();updateRetry();}
async function captureEntry(offline){
 if(state.busy||!state.queueReady||!form.reportValidity())return;
 let record;try{record=makeRecord();}catch(error){setStatus("error",error.message);return;}
 state.busy=true;setBusy(true);let saved=false;
 try{
  if(meeting){
   if(record.kind!=="onenoteMemo"||record.sheet)throw Error("議事録の送信画面を開き直してください");
   if(!confirm("次の保存先に新規ページを1件作成します。\n"+(state.account?.username||"")+"\n"+record.oneNoteSection.label+"\n"+record.title+"\n"+(offline||!navigator.onLine?"端末で送信待ちにします。":"登録しますか？")))return;
   await withSyncLock(()=>queueMeeting(record,queueRecord,listRecords));
  }else await queueRecord(record);
  saved=true;
  meeting?.message("qc-queued");
  if(navigator.storage?.persist)navigator.storage.persist().catch(()=>{});
  if(offline||!navigator.onLine){setStatus("success","✓ 端末内に一時保存しました");}
  else{await withSyncLock(async()=>{const current=(await listRecords()).find(r=>r.id===record.id);if(!current||await processRecord(current)){setStatus("success","✓ オンライン登録完了");if(current)meeting?.message("qc-sent");}else setStatus("working","認証後、オンライン保存を押してください");});}
 }catch(error){setStatus("error",error.message+(meeting&&!saved?"":saved?"｜端末内に保持しています。オンライン保存で再試行できます。":"｜端末内保存に失敗しました。入力は消去していません。"));}
 finally{state.busy=false;setBusy(false);if(saved&&meeting){
   if(state.meetingSend){meeting.message("result",$("queueStatus").textContent);finishSend();return;}
   notesUI.clear();$("capture").classList.add("hidden");
   $("choice").classList.add("hidden");
   $("returnMeeting").hidden=false;
   meeting=null;
  }else if(saved){if(form.elements.continuous.checked)resetEntry();else {if(state.mode==="onenote")notesUI.clear();$("backBtn").click();}}}
}
$("queueCount").onclick=async()=>{try{await refreshQueue();const list=$("queueList");list.replaceChildren();if(!state.pending.length)list.textContent="未保存データはありません";for(const r of state.pending){const row=document.createElement("div");row.className="queue-row";const title=document.createElement("b");title.textContent=r.title;const detail=document.createElement("small");detail.textContent=r.category+(r.kind==="noltyMemo"?"｜"+(r.noltyMode==="weekly"?"Weekly":"Daily")+" "+r.noltyDate:"")+"｜"+new Date(r.now).toLocaleString("ja-JP",{timeZone:"Asia/Tokyo"})+"｜"+(r.calendarDone?"Outlook済 ":"")+(r.trelloDone?"Trello済 ":"")+"OneDrive未確認";if(r.kind==="onenoteMemo")detail.textContent="OneNote｜"+(r.sheet?r.sheet.name+(r.sheet.empty?"（空）":"（入力済）")+"｜":"")+r.oneNoteSection.label+(r.oneNoteAttempt==="uncertain"?"｜送信結果を確認してください":"");
 row.append(title,detail);
 if(r.kind==="onenoteMemo"&&r.oneNoteAttempt==="uncertain"){
  for(const [label,sent] of [["OneNoteで登録済みを確認",true],["OneNoteで未登録を確認",false]]){
   const button=document.createElement("button");button.type="button";button.textContent=label;
   button.onclick=async()=>{
    if(state.busy)return;
    const message=sent?"OneNoteの保存先に同じ本文のページがあることを確認しましたか？":"OneNoteの保存先にページがないことを確認しましたか？ 次のオンライン保存で再送します。";
    if(!window.confirm(message))return;
    state.busy=true;setBusy(true);
    try{
     await withSyncLock(async()=>{
      const current=(await listRecords()).find(item=>item.id===r.id);
      if(!current||current.oneNoteAttempt!=="uncertain")return;
      if(sent)await removeRecord(current.id);
      else{delete current.oneNoteAttempt;await savePending(current);}
      await refreshQueue();channel?.postMessage("changed");
     });
     $("queueDialog").close();
     setStatus("success",sent?"OneNoteの登録確認を反映しました":"オンライン保存から再送できます");
    }catch(e){setStatus("error",e.message);}
    finally{state.busy=false;setBusy(false);}
   };
   row.append(button);
  }
 }
 list.append(row);}$("queueDialog").showModal();}catch(e){setStatus("error",e.message);}};
$("queueClose").onclick=()=>$("queueDialog").close();
document.querySelectorAll("[data-mode]").forEach(button=>button.onclick=()=>setMode(button.dataset.mode));
$("templateButtons").onclick=event=>{const button=event.target.closest("[data-template-id]");if(!button)return;const item=state.templates.find(template=>template.id===button.dataset.templateId);if(item)insertTemplate(item);};
$("backBtn").onclick=()=>{$("capture").classList.add("hidden");$("choice").classList.remove("hidden");state.mode="";updateNoltyTarget();updateOneNoteFields();};
$("accountBtn").onclick=login;$("retryBtn").onclick=retryPending;
form.onsubmit=event=>{event.preventDefault();captureEntry(false);};
$("offlineBtn").onclick=()=>captureEntry(true);
form.elements.calendarEnabled.onchange=updateIntegrationEditor;
function updateTrelloConnectionState(){$("trelloConnectionState").textContent=trelloConfigured()?"設定済み":"未設定";}
function openTrelloSettings(){const value=trelloSettings();$("trelloApiKey").value=value.key;$("trelloToken").value=value.token;$("trelloSettingsResult").textContent="";$("trelloDialog").showModal();}
function storeTrelloForm(){saveTrelloSettings({key:$("trelloApiKey").value,token:$("trelloToken").value});updateTrelloConnectionState();}
function clearTrelloInputs(){$("trelloApiKey").value="";$("trelloToken").value="";}
$("trelloSettingsBtn").onclick=openTrelloSettings;$("trelloCloseBtn").onclick=()=>$("trelloDialog").close();$("trelloDialog").addEventListener("close",clearTrelloInputs);
$("trelloSaveBtn").onclick=()=>{storeTrelloForm();$("trelloDialog").close();};
$("trelloClearBtn").onclick=()=>{if(!confirm("このブラウザのTrello接続設定を消去しますか？"))return;clearTrelloSettings();clearTrelloInputs();updateTrelloConnectionState();$("trelloSettingsResult").textContent="設定を消去しました";};
$("trelloTestBtn").onclick=async()=>{storeTrelloForm();const buttons=["trelloTestBtn","trelloSaveBtn","trelloClearBtn"].map($);buttons.forEach(button=>button.disabled=true);$("trelloSettingsResult").textContent="確認中…";try{const me=await testTrelloConnection();$("trelloSettingsResult").textContent=`接続成功｜${me.fullName||me.username||"Trello"}`;}catch(error){$("trelloSettingsResult").textContent=error.message;}finally{buttons.forEach(button=>button.disabled=false);}};
form.elements.trelloEnabled.onchange=()=>{if(form.elements.trelloEnabled.checked){if(!form.elements.trelloTitle.value.trim())form.elements.trelloTitle.value=form.elements.title.value.trim();if(!form.elements.trelloOwner.value.trim())form.elements.trelloOwner.value=form.elements.owner.value.trim();if(!form.elements.trelloDueDate.value)form.elements.trelloDueDate.value=form.elements.dueDate.value;if(!form.elements.trelloDescription.value.trim())form.elements.trelloDescription.value=trelloDescriptionDefault({nextAction:form.elements.nextAction.value,notes:form.elements.notes.value});}updateTrelloEditor();};
updateTrelloConnectionState();
window.addEventListener("online",()=>{updateNetwork();updateAccount();restoreAuth().then(ok=>{if(ok){notesUI.restore();refreshTemplates();tryNoltyAuth(true);}});});
window.addEventListener("offline",()=>{authVerified=false;updateNetwork();updateAccount();});
let meeting=null,editor=null,meetingScroll=0;
const host=document.createElement("section");
host.id="meetingApp";host.hidden=true;
document.body.append(host);
async function refreshMeetingCount(){
 try{
  const count=(await MCOffline.listQueue()).length;
  $("meetingBadge").textContent=count?"未同期 "+count+"件":"開く";
  $("openMeeting").classList.toggle("pending",count>0);
 }catch{$("meetingBadge").textContent="保存領域を確認"}
}
refreshMeetingCount();
window.addEventListener("focus",refreshMeetingCount);
function switchView(active){
 if(!active)refreshMeetingCount();
 $("app").hidden=active;
 host.hidden=!active;
 window.scrollTo(0,active?meetingScroll:0);
}
function showEditor(){
 if(state.busy)return;
 if(!editor)editor=mountMeeting(host,()=>{
   meetingScroll=window.scrollY;
   switchView(false);$("openMeeting").focus({preventScroll:true});
 },startSend);
 switchView(true);
 editor.refresh();
}
$("openMeeting").onclick=showEditor;
const regularBack=$("backBtn").onclick;
const continuousLabel=form.elements.continuous.closest("label");
const notePanel=$("noteSummary").parentElement;
notePanel.insertAdjacentHTML("beforeend",'<div id="mcSend" hidden><label>ページタイトル<input id="mcTitle" maxlength="320" disabled></label><label>送信用の本文<textarea id="mcText" maxlength="100000" rows="15" required disabled></textarea></label></div>');
function startSend(data){
 if(state.busy)throw Error("同期が終わってから操作してください。");
 meetingScroll=window.scrollY;
 meeting=data;
 state.meetingSend=true;
 notesUI.meeting(true);
 $("mcTitle").value=data.title;$("mcText").value=data.notes;
 $("mcSend").hidden=false;
 continuousLabel.classList.add("hidden");
 setMode("onenote");
 $("modeTitle").textContent="議事録をOneNoteへ";
 $("modeGuide").textContent="送信用の控えを編集できます。議事録の原本は変わりません。";
 $("backBtn").onclick=()=>{
  if(state.busy)return;
  if(($("mcText").value!==data.notes||$("mcTitle").value!==data.title)&&!confirm("送信用の変更を破棄して議事録へ戻りますか？"))return;
  finishSend();
 };
 switchView(false);
 setStatus("","保存先を選択してください。Master保存は別操作です。");
}
function finishSend(){
 meeting=null;
 state.meetingSend=false;
 $("mcSend").hidden=true;
 $("mcTitle").value=$("mcText").value="";
 continuousLabel.classList.remove("hidden");
 $("backBtn").onclick=regularBack;
 regularBack();
 notesUI.meeting(false);
 switchView(true);
}

receiveMeeting(data=>{
 meeting=data;
 setMode("onenote");
 $("modeTitle").textContent="議事録をOneNoteへ";
 $("modeGuide").textContent="保存先を選び、内容を確認してください。ここでの編集は送信分だけに反映されます。";
 $("sheetType").closest("label").hidden=true;
 form.elements.continuous.closest("label").classList.add("hidden");
 form.elements.oneNoteTitle.maxLength=320;
 form.elements.oneNoteTitle.value=data.title;
 form.elements.oneNoteBody.maxLength=100000;
 form.elements.oneNoteBody.value=data.notes;
 $("backBtn").onclick=()=>{if(!state.busy&&confirm("送信せずに閉じますか？"))window.close()};
 $("capture").insertAdjacentHTML("afterend",'<section id="returnMeeting" hidden><p>送信結果は上のステータスと未保存件数で確認できます。未送信分は「オンライン保存」で送信してください。</p><button type="button" class="submit-btn">閉じて打合せに戻る</button></section>');
 $("returnMeeting").querySelector("button").onclick=()=>{if(!state.busy)window.close()};
 setStatus("","OneNoteに新規ページを作成します。Master保存は別操作です。");
},()=>setStatus("error","議事録を受け取れませんでした。元の画面から開き直してください。"));
renderTemplates();updateNoltyTarget();updateNetwork();updateAccount();noltyAuth.init().catch(()=>{});initQueue().catch(e=>setStatus("error","端末内保存の準備失敗："+e.message));setupWorker();if(navigator.onLine)restoreAuth().then(ok=>{if(ok){notesUI.restore();refreshTemplates();tryNoltyAuth();}});else initMsal().catch(()=>{});

$("modeGuide").insertAdjacentHTML("afterend",'<button type="button" id="toReset" hidden>◎ 入力した内容を瞬間整理術へ</button>')
$("toReset").onclick=()=>{
 if(state.busy)return
 const lines=[...$("sheetPages").querySelectorAll("textarea")].flatMap(x=>x.value.split(/\r?\n/)).map(t=>t.trim()).filter(Boolean)
 if(!lines.length&&!form.elements.oneNoteTitle.value.trim())return alert("タイトルか、思考の内容を入力してください。")
 if(!$("origin").value)$("origin").value=form.elements.oneNoteTitle.value
 $("thoughts").value=[$("thoughts").value,...lines].filter(Boolean).join("\n")
 regularBack()
 $("focusNow").click()
}
const menu=$("choice")
menu.insertAdjacentHTML('afterbegin','<div class="groupTitle">CAPTURE　記録する</div>')
menu.insertAdjacentHTML('beforeend',`<div class="groupTitle">THINKING　思考を整える</div>
<button id="expand"><span>✳　EXPAND</span><b>思考起動装置</b><small>気付きから広げる</small></button>
<button id="focusNow"><span>◎　RESET</span><b>瞬間整理術</b><small>今の一点に絞る</small></button>`)
function expandNote(seed=''){
 if(state.busy)return
 setMode('onenote',true)
 $('modeTitle').textContent='思考起動装置'
 $('modeGuide').textContent='気になる問いから自由に。残すときにOneNoteの保存先を選択してください。'
 const first=$('sheetPages').querySelector('textarea')
 if(seed&&first){
  if(first.disabled||first.value||form.elements.oneNoteTitle.value||[...$('sheetPages').querySelectorAll('textarea')].some(x=>x.value)){
   alert('入力中の内容を保持しました。整理項目は転記していません。')
  }else first.value=seed
 }
 $('capture').scrollIntoView()
}
$('expand').onclick=()=>expandNote()
mountReset($,({kind,text,body})=>{
 if(state.busy)return false
 const f=form.elements
 if(kind==='expand'){expandNote(text);return true}
 if(kind==='task'){
  if(f.title.value||f.notes.value||f.nextAction.value||f.calendarEnabled.checked||f.trelloEnabled.checked||f.dueDate.value||f.nextTouchDate.value||f.expectedHours.value){
   alert('入力中のタスクがあります。先にトップからタスクを確認してください。');return false
  }
  setMode('task')
  f.title.value=text.slice(0,160)
  f.notes.value=body
  f.startDate.value=tokyoDate()
  updateIntegrationEditor()
 }else{
  notesUI.switchEditor(false)
  if(f.oneNoteTitle.value||f.oneNoteBody.value||$('sheetType').value){
   alert('OneNoteメモの入力欄を先に確認してください。');return false
  }
  setMode('onenote')
  f.oneNoteTitle.value=text.slice(0,160)
  f.oneNoteBody.value=body
 }
 setStatus('','転記しました。登録先と内容をご確認ください。まだ送信していません。')
 return true
},()=>state.busy)
}
