const templates=[
 ["通常メモ","#cce4fa","メモ",["次にやること",2]],
 ["思考物・問い・仮説","#eadbfc","問い","仮説","別の見方","現時点の考え"],
 ["経営・組織運営","#bcece3","目指す姿",["現状","課題",1],"打ち手","担当・期限"],
 ["技術","#bfdfff","条件","現象","原因仮説",["検証項目","結果",3],"考察"],
 ["人材育成","#d3efc5","目標","観察した事実","本人の振り返り","次に任せること","次回確認日"],
 ["構想・アイデア","#ffedb5","きっかけ","アイデア","期待する効果","小さく試すなら"],
 ["意思決定・判断根拠","#f8d4d5","決定事項",["選択肢","利点","懸念",2],"判断根拠","見直す条件"]
].map(([name,color,...blocks])=>({name,color,blocks:blocks.map(b=>typeof b==="string"?{labels:[b],count:1}:{labels:b.slice(0,-1),count:b.at(-1)})}));

export function setupTemplates($,form,date){
 const title=form.elements.oneNoteTitle,body=form.elements.oneNoteBody
 $('noteSummary').insertAdjacentHTML('afterend',`<label>入力テンプレート<select id="sheetType">
 <option value="">なし（自由入力）</option>
 ${templates.map((t,i)=>`<option value="${i}">${String(i)===thinkingKey?t.name:`0${i+1}　${t.name}`}</option>`).join('')}</select></label>
 <div id="sheetOptions" hidden><div class="nolty-options">
 <label><input type="radio" name="sheetMode" value="fill" checked>入力して送る</label>
 <label><input type="radio" name="sheetMode" value="blank">空のまま送る</label></div>
 <small id="sheetHint"></small></div>`)
 body.closest('label').insertAdjacentHTML('afterend','<div id="sheetPages"></div>')
 const choice=$('sheetType'),pages=$('sheetPages'),mode=form.elements.sheetMode
 let selected='',active=false,locked=false
 let allowed=false,local=false
 const thinking=()=>selected===thinkingKey
 const thinkingOption=choice.querySelector('[value="'+thinkingKey+'"]')
 thinkingOption.hidden=thinkingOption.disabled=true
 const project=()=>selected===projectKey
 const option=choice.querySelector('[value="'+projectKey+'"]')
 option.hidden=option.disabled=true
 const warning='案件登録は「全景 → 08 → P13 案件 → 目的タグ」を選択してください。'
 const fields=()=>Array.from(pages.querySelectorAll('textarea'))
 const blank=()=>selected!==''&&mode.value==='blank'
 function render(){
  const t=templates[selected]
  pages.replaceChildren()
  if(t){
   pages.style.setProperty('--band',t.color)
   if(project()||thinking()){
    if(thinking()){const guide=document.createElement("section");guide.className="thinkingTrigger";guide.textContent=trigger;pages.append(guide)}
    for(const {heading,hint,labels} of t.blocks){
     const section=document.createElement('section')
     const head=document.createElement('h3')
     head.textContent=heading
     section.append(head)
     if(thinking())section.className="thinkingBlock"
     if(hint){
      const guide=document.createElement('small')
      guide.style.whiteSpace='pre-line'
      guide.textContent=hint
      section.append(guide)
     }
     for(const label of labels){
      const cell=document.createElement('label'),text=document.createElement('textarea')
      cell.textContent=label
      text.rows=thinking()?2:label?1:3
      text.style.minHeight=thinking()?'56px':label?'44px':'88px'
      text.maxLength=20000
      text.setAttribute('aria-label',label||heading)
      cell.append(text)
      section.append(cell)
     }
     pages.append(section)
    }
   }else for(const {labels,count} of t.blocks){
    for(let n=1;n<=count;n++){
     const line=document.createElement('div');line.className='sheetRow'
     for(const label of labels){
      const cell=document.createElement('label'),head=document.createElement('span'),text=document.createElement('textarea')
      head.textContent=label+(count>1?' '+n:'')
      text.rows=count>1?2:3;text.maxLength=20000
      cell.append(head,text);line.append(cell)
     }
     pages.append(line)
    }
   }
  }
  refresh()
 }
 function refresh(){
  const free=selected==='',off=!active||locked
  choice.disabled=off;choice.value=selected
  $('sheetOptions').hidden=free
  for(const radio of mode)radio.disabled=off||free
  title.disabled=off;title.placeholder=free?'':templates[selected].name+'　'+date()
  title.closest('label').firstChild.nodeValue=free?'タイトル（省略時は本文の１行目）':'タイトル（省略時はテンプレート名＋日付）'
  body.closest('label').hidden=!free;body.disabled=off||!free;body.required=active&&free
  for(const field of fields())field.disabled=off||blank()
  $('sheetHint').textContent=blank()?'タイトルとタグを付けて、入力欄を空のまま送ります。':'必要な項目だけ入力してください。空欄はOneNoteで追記できます。'
  if(selected!==''&&(local?!thinking():thinking()))$('sheetHint').textContent='送信先に対応するテンプレートへ切り替えるか、元の送信先へ戻してください。入力内容は保持されています。'
  title.required=active&&project()
  if(project()){
   title.closest('label').firstChild.nodeValue='案件名（必須）'
   title.placeholder='例　A社　新規ガスタービン部品立上げ'
   $('sheetHint').textContent=allowed?'案件名だけで登録できます。空欄も含めて全11項目と概要を送信します。':warning
  }
  $('submitBtn').textContent=active&&blank()?'空のテンプレートを送信':'登録して同期'
 }
 const dirty=()=>fields().some(el=>el.value.trim())
 choice.onchange=()=>{
  if(choice.value===selected)return
  if(dirty()&&!confirm('入力したテンプレートの内容を破棄して切り替えますか？')){choice.value=selected;return}
  if(selected===''&&body.value.trim()){
   if(!confirm(choice.value===projectKey?'本文を「02 背景・経緯」に移しますか？':'自由入力の本文をテンプレートの先頭欄へ移しますか？')){choice.value='';return}
  }
  selected=choice.value;mode.value='fill';render()
  if(selected!==''&&body.value){fields()[project()?6:0].value=body.value;body.value=''}
 }
 for(const radio of mode)radio.onchange=()=>{
  if(blank()&&dirty()){
   if(!confirm('入力済みの各欄を消去し、空のテンプレートに切り替えますか？'))mode.value='fill'
   else fields().forEach(el=>el.value='')
  }
  refresh()
 }
 return {
  allowLocal(on){
   local=on
   for(const opt of choice.options){if(opt.value===''||opt.value===projectKey)continue;const enabled=opt.value===thinkingKey?on:!on;opt.hidden=opt.disabled=!enabled}
   if(selected!==''&&(on?!thinking():thinking())){
    if(dirty()){refresh();return}
    selected='';mode.value='fill';render()
   }
   refresh()
  },
  allowProject(on){
   allowed=on
   option.hidden=option.disabled=!on||local
   if(project())refresh()
  },
  show(on){active=on;refresh()},
  busy(flag){locked=flag;refresh()},
  clear(){selected='';mode.value='fill';render()},
  read(){
   if(selected==='')return null
   if((local&&!thinking())||(!local&&thinking()))throw Error('送信先に対応する入力テンプレートを選択してください。入力内容は保持されています。')
   if(project()&&!allowed)throw Error(warning)
   if(project()&&!title.value.trim())throw Error('案件名を入力してください')
   const {name,color,blocks}=templates[selected],empty=blank()
   const values=fields().map(el=>empty?'':el.value.trim())
   if(!empty&&!values.some(Boolean)&&!title.value.trim())throw Error('入力するか「空のまま送る」を選択してください')
   if(values.join('').length>20000)throw Error('本文は合計20,000文字以内にしてください')
   return {title:title.value.trim()||name+'　'+date(),category:'OneNoteテンプレート',notes:name,sheet:{name,color,blocks,values,empty,...(project()?{kind:'project08'}:thinking()?{kind:'thinking31',trigger}:{})}}
  }
 }
}

const projectKey=String(templates.length)
templates.push({name:'案件登録',color:'#d4e8f6',blocks:[
 ['01｜📋 基本情報','',['発生日','起点・依頼元','関係者・関係部門','推進責任者','期限・目標時期','工番・管理番号']],
 ['02｜🌳 背景・経緯','何が起こり、なぜこの案件が発生したのか。'],
 ['03｜🎯 目的・到達点','何のために取り組むのか。\n何をもって完了とするのか。'],
 ['04｜📍 現状・事実','現時点で確認できていること。'],
 ['05｜⚠️ 課題・制約条件','解決すべきこと、障壁、守るべき条件。'],
 ['06｜🧭 方針・推進方法','どのような考え方で、どのように進めるか。'],
 ['07｜⚖️ 判断・決定事項','何を決めたのか。\nなぜそう決めたのか。'],
 ['08｜🔗 関連情報・リンク','',['関連OneNoteページ','OneDrive資料','関連案件','メール・議事録','その他']],
 ['09｜🕒 経過記録','YYYY/MM/DD'],
 ['10｜🏁 結果・着地','最終的にどうなったのか。'],
 ['11｜💎 振り返り・再利用資産','得られた知見、今後に活かせること。']
].map(([heading,hint,labels])=>({heading,hint,labels:labels||[''],count:1}))})

const thinkingKey=String(templates.length)
const trigger="【思考起動トリガー】\n何の話？ ／ なぜ今？\nそもそも何のため？ ／ 本当にその論点？\n全体から見ると？ ／ 何を成立させる？\n他の可能性は？ ／ この先どうなる？\n何を決める？ ／ 何を確認する？"
templates.push({name:"思考起動装置",color:"#d4e8f6",blocks:[{"heading": "00｜受信", "hint": "誰から？／何の話？／何を求められている？", "labels": [""], "count": 1}, {"heading": "01｜現在地", "hint": "今、何が起きている？／事実と認識の違いは？／何が分かっていない？", "labels": [""], "count": 1}, {"heading": "02｜背景・因果", "hint": "なぜ？／なぜ今？／何が起点？／何とつながっている？", "labels": [""], "count": 1}, {"heading": "03｜目的・論点", "hint": "そもそも何のため？／本当にその論点？／何を成立させたい？／どこが着地点？", "labels": [""], "count": 1}, {"heading": "04｜全景・視座", "hint": "全体の中での位置付けは？／誰に、何に影響する？／立場を変えて見ると？／時間軸を変えて見ると？", "labels": [""], "count": 1}, {"heading": "05｜成立条件", "hint": "何があれば成立する？／何が成立を妨げている？／制約・前提条件は？／誰が判断する？", "labels": [""], "count": 1}, {"heading": "06｜思考拡張", "hint": "他の選択肢は？／逆から考えると？／何を守り、何を捨てる？／過去の知識・経験との接続は？／見落としている可能性は？", "labels": [""], "count": 1}, {"heading": "07｜未来・リスク", "hint": "このまま進むと？／何もしなければ？／失敗パターンは？／次に何が起きる？", "labels": [""], "count": 1}, {"heading": "08｜意思決定", "hint": "今、決めるべきことは？／今、決めなくてよいことは？／判断・回答・方向性／判断根拠", "labels": [""], "count": 1}, {"heading": "09｜着地", "hint": "相互認識・合意事項／追加確認事項／誰が・何を・いつまでに？／未解決・保留事項", "labels": [""], "count": 1}, {"heading": "10｜振り返り・自己更新", "hint": "開き切らなかった引き出しは？／後から気付いたことは？／次回に活かすことは？", "labels": [""], "count": 1}]})
