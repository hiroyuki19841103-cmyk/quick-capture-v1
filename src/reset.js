const types=[
 ['義務','今やらないと何が起こる？'],
 ['義務感','誰が必要としている？ 自分の役割？'],
 ['欲求','今、時間を使いたい？'],
 ['抵抗','どこに負担を感じる？'],
 ['違和感','何と何が一致していない？'],
 ['懸念','今、打てる手はある？'],
 ['残留','今から変えられることは？']]
const actions=['今やる','後でやる','考える','委ねる','寝かせる','手放す']
const roles=['認識','観察','共有','支援','介入','責任']
const escape=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
const options=(list,val)=>list.map(x=>'<option '+(x===val?'selected':'')+'>'+x+'</option>').join('')
export function mountReset($,transfer,busy){
 const box=document.createElement('section')
 box.id='resetBox';box.hidden=true
 $('choice').after(box)
 box.innerHTML=`<div class="rline"><button id="pauseReset">← トップ</button><b>◎ 瞬間整理術</b></div>
 <label class="origin">そもそも、何をしようとしていた？<input id="origin" maxlength="240" placeholder="例　明日の会議で決めることを絞る"></label>
 <div id="dump"><label>頭にあることを、1行にひとつずつ<textarea id="thoughts" rows="4" placeholder="工程会議の準備&#10;あの発言が気になる"></textarea></label>
 <button id="split" class="primary">追加して仕分ける ↓</button></div>
 <div id="summary" role="status"></div><div id="items"></div>
 <p>この画面の内容は更新・終了で消えます。転記した控えは別に残ります。</p>
 <button id="finish">整理を終える・保存せず破棄</button>`
 let rows=[]
 const home=()=>{box.hidden=true;$('choice').classList.remove('hidden');window.scrollTo(0,0)}
 $('pauseReset').onclick=home
 $('focusNow').onclick=()=>{
  if(busy())return
  $('choice').classList.add('hidden');box.hidden=false
  box.scrollIntoView()
 }
 function summary(){
  const now=rows.find(x=>x.action===actions[0])
  $('summary').innerHTML=rows.length?`<small>現在地　／　全${rows.length}件　未処置 ${rows.filter(x=>!x.action).length}件</small>
  <h3>${now?'今やる　'+escape(now.text):'今やることは未選択'}</h3>
  ${actions.map(a=>a+' '+rows.filter(x=>x.action===a).length).join('　')}`:''
  $('focusNow').querySelector('small').textContent=rows.length?'整理中　'+rows.length+'件':'今の一点に絞る'
 }
 function draw(){
  summary()
  $('items').innerHTML=rows.map((x,i)=>`<article>
   <div class="rline"><small>ITEM　${i+1}</small><button data-do="delete">削除</button></div>
   <input aria-label="項目 ${i+1}" maxlength="800" value="${escape(x.text)}">
   <div class="pair"><label>分類<select>${options(['未分類',...types.map(t=>t[0])],x.type)}</select></label>
   <label>関与（任意）<select>${options(['未選択',...roles],x.role)}</select></label></div>
   <p class="prompt"></p>
   <div class="actions">${actions.map(a=>`<button aria-pressed="${x.action===a}">${a}</button>`).join('')}</div>
   <input aria-label="次の一手" maxlength="400" value="${escape(x.next)}" placeholder="次の一手・委ねる相手・いつ見直す？（任意）">
   <div class="send"><small>この1件を転記</small><button data-do="task">タスク</button><button data-do="note">OneNote</button><button data-do="expand">思考起動装置</button></div>
  </article>`).join('')
  Array.from($('items').children).forEach((card,i)=>{
   const x=rows[i], [type,role]=card.querySelectorAll('select'),[name,next]=card.querySelectorAll('input')
   name.oninput=()=>{x.text=name.value;summary()}
   next.oninput=()=>x.next=next.value
   type.onchange=()=>{x.type=type.value;card.querySelector('.prompt').textContent=types.find(t=>t[0]===x.type)?.[1]||'何が気になっている？'}
   type.onchange()
   role.onchange=()=>x.role=role.value
   card.onclick=e=>{
    const btn=e.target.closest('button')
    if(!btn)return
    const kind=btn.dataset.do
    if(kind==='delete'){
     if(confirm('この項目を削除しますか？')){rows.splice(i,1);draw()}
    }else if(!x.text.trim())alert('項目を入力してください。')
    else if(!kind){
     const a=btn.textContent
     const prior=rows.find(r=>r!==x&&r.action===actions[0])
     if(a===actions[0]&&prior){
      if(!confirm('「'+prior.text+'」を未処置に戻し、今やることを切り替えますか？'))return
      prior.action=''
     }
     x.action=x.action===a?'':a;draw()
    }else{
     const body=[x.text,$('origin').value&&'起点：'+$('origin').value,'分類：'+x.type,x.role&&x.role!=='未選択'&&'関与：'+x.role,x.action&&'処置：'+x.action,x.next&&'次の一手：'+x.next].filter(Boolean).join('\n')
     if(transfer({kind,text:x.text,body})){box.hidden=true;window.scrollTo(0,0)}
    }
   }
  })
 }
 $('split').onclick=()=>{
  const lines=$('thoughts').value.split('\n').map(x=>x.trim()).filter(Boolean)
  if(!lines.length)return $('thoughts').focus()
  if(lines.some(x=>x.length>800))return alert('1行800文字以内に分けてください。')
  const index=rows.length
  rows.push(...lines.map(text=>({text,next:'',action:''})))
  $('thoughts').value='';draw()
  $('items').children[index].scrollIntoView({block:'center'})
 }
 $('finish').onclick=()=>{
  if((rows.length||$('origin').value||$('thoughts').value)&&!confirm('整理画面の内容をすべて破棄しますか？ 転記済みの控えは消えません。'))return
  rows=[];$('origin').value=$('thoughts').value='';draw();home()
 }
}
