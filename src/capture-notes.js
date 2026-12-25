import {setupTemplates} from './note-templates.js'
import {listOneNoteSections,ONE_NOTE_SCOPES} from './onenote.js'
const books=['MYSELF','全景','LOCAL'], pages='📝 記録・事実|💡 気付き・違和感|❓ 問い|🧪 仮説|🌱 構想・アイデア|🔍 検討・分析|⚖️ 判断・決定|📐 知識・原理|🛠️ 手順・方法|🎯 結果・検証|🪞 振り返り|📚 資料・参照|📂 案件'.split('|'), goals='🛡️ 防衛|💰 収益|💪 能力|🏗️ 構造|🔭 探索|🔄 ルーティン|📦 その他'.split('|')
const num=n=>String(n).padStart(2,'0'), codes=b=>b===2?['00']:[...Array.from({length:12+b},(_,i)=>num(i)),'90','99']
const cloud='https://graph.microsoft.com/v1.0/me/drive/special/approot:/QuickCapture-OneNote-v3.json'
export function setupNotes($,form,state,token,date){
 document.querySelector('.connection-bar').insertAdjacentHTML('beforeend','<button type="button" id="noteConfig">OneNote接続設定</button><span id="noteBadge">未設定</span>')
 $('noltyFields').insertAdjacentHTML('afterend',`<section id="oneNoteFields" class="hidden">
 <div><div class="ntHead">01　ノートブック</div><div class="ntGrid" id="books"></div>
 <div class="ntHead">02　セクション</div><select aria-label="セクション" id="dest"></select>
 <div id="pageBox"><div class="ntHead">03　ページタグ <small>任意・再タップで解除</small></div><div class="ntGrid" id="pageTags"></div></div>
 <div id="goalBox"><div class="ntHead">04　目的タグ <small>必須・単一選択</small></div><div class="ntGrid" id="goalTags"></div></div></div>
 <div><div id="noteSummary" role="status"></div><label>タイトル（省略時は本文の１行目）<input name="oneNoteTitle" maxlength="160"></label>
 <label>本文<textarea name="oneNoteBody" rows="12" maxlength="20000" placeholder="ここにメモを入力"></textarea></label></div></section>`)
 $('app').insertAdjacentHTML('beforeend',`<dialog id="oneNoteDialog"><div class="settings-head"><h2>OneNote接続設定</h2><button id="noteClose">閉じる</button></div>
 <p>初回は一覧を取得し、各ノートを選択してください。番号の重複や欠番は個別に指定できます。</p>
 <button id="fetchNotes">一覧取得・自動紐付け</button> <button id="pullNotes">OneDriveから設定を取得</button>
 <p role="status" id="noteMsg"></p><div id="mapping"></div><div id="saveBar" hidden><p id="total"></p><button id="saveNotes">OneDriveと端末に保存</button> <button id="localNotes">端末だけに保存</button></div></dialog>`)
 const account=()=>state.account?.homeAccountId,key=id=>'qc-v3-map:'+id
 let b=-1,p=0,g=0,config=null,rows=[],draft=[],owner='',working=false
 const msg=t=>$('noteMsg').textContent=t
 function read(){try{return JSON.parse(localStorage.getItem(key(account())))}catch{return null}}
 function badge(){const c=read();$('noteBadge').textContent=c?c.maps.reduce((n,m)=>n+Object.keys(m.links).length,0)+'/30':'未設定'}
 function grid(id,labels,click){labels.forEach((label,i)=>{const el=document.createElement('button');el.type='button';el.textContent=label;el.onclick=()=>{click(i);draw()};$(id).append(el)})}
 function selectBook(i){b=i;p=g=0;const el=$('dest');el.replaceChildren()
 if(b<0){el.add(new Option('ノートブックを選択',''));el.disabled=true;return}
 const links=config?.maps[b].links||{}
 for(const c of codes(b))if(links[c])el.add(new Option(links[c].name,c))
 if(!links['00'])el.add(new Option('送信先を選択（INBOX未設定）',''),0)
 el.selectedIndex=0;el.disabled=!Object.keys(links).length||b===2}
 grid('books',['🧠 MYSELF','🌐 全景','📥 LOCAL'],i=>{if(i!==b)selectBook(i)})
 grid('pageTags',pages,i=>{p=p===i+1?0:i+1;g=0})
 grid('goalTags',goals,i=>g=i+1)
 const required=()=>b===1&&p===13
 function destination(){
 const c=$('dest').value,d=config?.maps[b]?.links[c]
 if(!d)throw Error('ノートと設定済みのセクションを選択してください')
 if(required()&&!g)throw Error('目的を１つ選択してください。迷ったら「その他」へ')
 const tags=[books[b],c+' '+d.name.replace(/^\d{2}[ _＿｜-]*/,''),p?'P'+num(p)+' '+pages[p-1]:'',required()?'G'+num(g)+' '+goals[g-1]:''].filter(Boolean).join(' ｜ ')
 return {...d,accountId:config.accountId,tags}
 }
 function draw(){
 if(!state.meetingSend){
 sheets.allowLocal(b===2)
 sheets.allowProject(required()&&!!g&&$("dest").value==="08")}
 $('pageBox').hidden=b<0||b===2;$('goalBox').hidden=!required()
 ;['books','pageTags','goalTags'].forEach((id,j)=>Array.from($(id).children).forEach((el,i)=>el.setAttribute('aria-pressed',i===[b,p-1,g-1][j])))
 let text;try{text=destination().tags}catch(e){text=!config?'上部の「OneNote接続設定」で送信先を設定してください':e.message}
 $('noteSummary').textContent=text
 }
 $('dest').onchange=draw
 const sheets=setupTemplates($,form,date)
 function clear(){sheets.clear();form.elements.oneNoteTitle.value=form.elements.oneNoteBody.value='';selectBook(-1);draw()}
 function show(active){
 $('oneNoteFields').classList.toggle('hidden',!active);document.querySelector('.app-shell').classList.toggle('wideNote',active)
 sheets.show(active&&!state.meetingSend)
 for(const id of ["mcTitle","mcText"])if($(id))$(id).disabled=!active||!state.meetingSend
 if(active){if(b>=0)$('dest').disabled=b===2||!Object.keys(config?.maps[b].links||{}).length;const latest=read();if(JSON.stringify(config)!==JSON.stringify(latest)||b<0){config=latest;selectBook(-1)}draw();badge()}
 }
 function busy(flag){$('noteConfig').disabled=flag;for(const el of $('oneNoteFields').querySelectorAll('button,input,textarea'))el.disabled=flag||(el.tagName!=='BUTTON'&&state.mode!=='onenote');if(flag)$('dest').disabled=true;else if(b>=0)$('dest').disabled=b===2||!config?.maps[b].links[$('dest').value]&&!$('dest').value&&$('dest').length===1;sheets.busy(flag);for(const id of ["mcTitle","mcText"])if($(id))$(id).disabled=flag||!state.meetingSend}
 show(false)
 function check(id){if(!id||id!==account())throw Error('Microsoftログイン後に再取得してください')}
 async function request(id,data){
 check(id);const access=await token();check(id)
 if(!access)throw Error('Microsoft再認証後に再試行してください')
 const headers={Authorization:'Bearer '+access},signal=AbortSignal.timeout(18000)
 if(data){const r=await fetch(cloud+':/content',{method:'PUT',headers:{...headers,'Content-Type':'application/json'},body:JSON.stringify(data),signal});if(!r.ok)throw Error('設定の共有に失敗しました HTTP '+r.status);return}
 const r=await fetch(cloud+'?$select=id,@microsoft.graph.downloadUrl',{headers,signal,cache:'no-store'})
 if(!r.ok)throw Error(r.status===404?'共有設定がありません。初回は一覧を取得してください':'共有設定の取得失敗 HTTP '+r.status)
 const url=(await r.json())['@microsoft.graph.downloadUrl']
 if(!url?.startsWith('https://'))throw Error('設定データを取得できません')
 const file=await fetch(url,{signal,cache:'no-store',credentials:'omit'})
 if(!file.ok)throw Error('設定ファイルの読み込み失敗')
 return file.json()
 }
 function apply(id,c){
 check(id)
 if(c?.accountId!==id||c.version!==3||c.maps?.length!==3)throw Error('設定の形式またはアカウントが異なります')
 const seen=new Set()
 c.maps.forEach((m,i)=>{for(const [k,s] of Object.entries(m.links)){
 if(!codes(i).includes(k)||!s.id||!s.name||!s.label||!m.bookId||s.bookId!==m.bookId||seen.has(s.id))throw Error('設定に不整合があります');seen.add(s.id)}})
 localStorage.setItem(key(id),JSON.stringify(c));badge()
 if(state.mode==='onenote'){config=c;selectBook(-1);draw()}
 }
 async function restore(){badge();let id=account();if(!id||read())return
 try{const c=await request(id);if(!read()&&!working&&!$('oneNoteDialog').open&&!state.busy)apply(id,c)}catch{}}
 function auto(i,bookId,old){
 const list=rows.filter(r=>r.bookId===bookId),links={}
 for(const c of codes(i)){
 const prior=list.find(r=>r.id===old?.links[c]?.id)
 const matches=list.filter(r=>{const name=r.name.normalize('NFKC').trim(),n=name.match(/^(\d{2})(?!\d)/);return n?n[1]===c:c==='00'&&/INBOX/i.test(name)})
 if(prior)links[c]=prior
 else if(matches.length===1&&!old?.links[c])links[c]=matches[0]
 }
 return {bookId,links}
 }
 function total(){
 const ids=draft.flatMap(m=>Object.values(m.links).map(s=>s.id)),dup=new Set(ids).size!==ids.length
 const selected=draft.map(m=>m.bookId).filter(Boolean)
 const invalid=dup||new Set(selected).size!==selected.length||!ids.length
 $('total').textContent=ids.length+'/30　'+(invalid?'重複を解消し、送信先を指定してください':ids.length===30?'全件紐付け済み':'未設定の送信先は選択できません')
 $('saveNotes').disabled=$('localNotes').disabled=invalid
 }
 function render(){
 const box=$('mapping');box.replaceChildren();$('saveBar').hidden=false
 draft.forEach((m,i)=>{
 const h=document.createElement('h3'),sel=document.createElement('select')
 h.textContent=books[i];sel.setAttribute('aria-label',books[i]);sel.add(new Option('ノートを選択',''))
 const options=new Map(rows.map(s=>[s.bookId,s.book]))
 for(const [id,name] of options)sel.add(new Option(name+([...options.values()].filter(x=>x===name).length>1?' …'+id.slice(-8):''),id))
 sel.value=m.bookId;sel.onchange=()=>{draft[i]=auto(i,sel.value);render()}
 box.append(h,sel);if(!m.bookId)return
 const details=document.createElement('details'),head=document.createElement('summary')
 const count=()=>head.textContent=Object.keys(m.links).length+' / '+codes(i).length+'　セクションを確認・修正'
 count();details.open=Object.keys(m.links).length!==codes(i).length;details.append(head)
 for(const c of codes(i)){
 const line=document.createElement('label'),el=document.createElement('select')
 line.textContent=c;el.add(new Option('未設定',''))
 for(const r of rows.filter(r=>r.bookId===m.bookId))el.add(new Option(r.label.slice(r.book.length+3),r.id))
 el.value=m.links[c]?.id||'';el.onchange=()=>{if(el.value)m.links[c]=rows.find(r=>r.id===el.value);else delete m.links[c];count();total()}
 line.append(el);details.append(line)
 }
 box.append(details)
 });total()
 }
 const dialog=$('oneNoteDialog')
 $('noteConfig').onclick=()=>{owner=account();$('mapping').replaceChildren();$('saveBar').hidden=true;msg(read()?'設定済み。別端末で変更した場合はOneDriveから取得してください。':'Microsoftログイン後に設定してください');dialog.showModal()}
 $('noteClose').onclick=()=>dialog.close();dialog.oncancel=e=>{if(working)e.preventDefault()}
 function action(name,fn){$(name).onclick=async()=>{
 if(working)return;working=true;dialog.inert=true;msg('処理中…')
 try{check(owner);await fn()}catch(e){msg(e.message)}finally{working=false;dialog.inert=false}
 }}
 action('fetchNotes',async()=>{
 const access=await token(ONE_NOTE_SCOPES)
 if(!access)throw Error('閉じてMicrosoft再認証後に再取得してください')
 const result=await listOneNoteSections(access);check(owner)
 if(!result.length)throw Error('ノートとセクションをOneNoteで作成してから再取得してください')
 rows=result;const saved=read()
 draft=books.map((book,i)=>{
 const old=saved?.maps[i],ids=[...new Set(rows.filter(r=>r.book.trim().toUpperCase()===book).map(r=>r.bookId))]
 return auto(i,old?.bookId?(rows.some(r=>r.bookId===old.bookId)?old.bookId:''):ids.length===1?ids[0]:'',old)
 });render();msg('番号で候補を照合しました。保存前に送信先を確認してください。')
 })
 action('pullNotes',async()=>{
 const c=await request(owner)
 if(read()&&!confirm('端末の送信先設定を共有設定で置き換えますか？')){msg('変更しませんでした');return}
 apply(owner,c);dialog.close()
 })
 for(const share of [true,false])action(share?'saveNotes':'localNotes',async()=>{
 const c={version:3,accountId:owner,maps:draft}
 if(!confirm($('total').textContent+'\n'+(share?'OneDriveの共有設定と端末の設定を上書きしますか？':'この端末の設定のみ更新しますか？'))){msg('保存を取り消しました');return}
 if(share)await request(owner,c)
 apply(owner,c);dialog.close()
 })
 let previous=null
 function meeting(on){
  const el=$('dest')
  if(on){
   previous={b,p,g,code:el.value,owner:config?.accountId}
   selectBook(-1)
  }else if(previous){
   if(previous.owner===config?.accountId){
    selectBook(previous.b);p=previous.p;g=previous.g;el.value=previous.code
   }else selectBook(-1)
   previous=null
   draw()
  }
  $('oneNoteFields').classList.toggle('meeting-send',on)
 }
 return {switchEditor:sheets.switchEditor,meeting,busy,show,restore,destination,clear,badge,readTemplate:sheets.read}
}
