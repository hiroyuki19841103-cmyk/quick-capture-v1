const templates=[
 ["通常メモ","#cce4fa","メモ",["次にやること",2]],
 ["思考物・問い・仮説","#eadbfc","問い","仮説","別の見方","現時点の考え"],
 ["経営・組織運営","#bcece3","目指す姿",["現状","課題",1],"打ち手","担当・期限"],
 ["技術","#bfdfff","条件","現象","原因仮説",["検証項目","結果",3],"考察"],
 ["人材育成","#d3efc5","目標","観察した事実","本人の振り返り","次に任せること","次回確認日"],
 ["構想・アイデア","#ffedb5","きっかけ","アイデア","期待する効果","小さく試すなら"],
 ["意思決定・判断根拠","#f8d4d5","決定事項",["選択肢","利点","懸念",2],"判断根拠","見直す条件"]
].map(([name,color,...blocks])=>({name,color,blocks:blocks.map(b=>typeof b==="string"?{labels:[b],count:1}:{labels:b.slice(0,-1),count:b.at(-1)})}));

export function setupTemplates($,date){
 $("choice").insertAdjacentHTML("beforeend",'<button type="button" data-mode="sheet"><span class="mode-icon">▥</span><b>OneNoteテンプレート</b><small>空のまま送る／入力して送る</small></button>');
 $("oneNoteFields").insertAdjacentHTML("beforeend",`<fieldset id="sheetPanel" disabled hidden>
 <label>テンプレート<select id="sheetType">${templates.map((t,i)=>`<option value="${i}">0${i+1}　${t.name}</option>`).join("")}</select></label>
 <div class="nolty-options"><label><input type="radio" name="sheetMode" value="blank" checked>空のまま送る</label><label><input type="radio" name="sheetMode" value="fill">入力して送る</label></div>
 <p id="sheetHint"></p><div id="sheetPages"></div></fieldset>`);
 const panel=$("sheetPanel"),choice=$("sheetType");
 const pages=templates.map(({blocks,color})=>{
  const page=document.createElement("div");
  page.style.setProperty("--band",color);
  page.innerHTML='<label>ページタイトル（省略可）<input maxlength="160"></label>'+blocks.map(({labels,count})=>
   Array.from({length:count},(_,i)=>`<div class="sheetRow">${labels.map(l=>`<label><span>${l}${count>1?" "+(i+1):""}</span><textarea maxlength="20000" rows="${count>1?2:3}"></textarea></label>`).join("")}</div>`).join("")).join("");
  $("sheetPages").append(page);
  return page;
 });
 const blank=()=>panel.querySelector(":checked[type=radio]").value==="blank";
 const current=()=>pages[choice.value];
 function refresh(){
  if(panel.disabled)return;
  const empty=blank();
  pages.forEach(p=>{
   p.hidden=p!==current();
   p.querySelectorAll("input,textarea").forEach(el=>el.disabled=p.hidden||empty);
  });
  current().querySelector("input").placeholder=templates[choice.value].name+"　"+date();
  $("sheetHint").textContent=empty?"項目の確認用です。入力済みのタイトル・内容は送信しません。":"必要な項目だけ入力できます。空欄はOneNoteで追記できます。";
  $("submitBtn").textContent=empty?"空のテンプレートを送信":"入力内容を送信";
 }
 panel.onchange=refresh;
 return {
  show(active){
   panel.hidden=panel.disabled=!active;
   if(active)refresh();else $("submitBtn").textContent="登録して同期";
  },
  clear(){if(!blank())current().querySelectorAll("input,textarea").forEach(el=>el.value="");refresh();},
  read(){
   const {name,color,blocks}=templates[choice.value];
   const empty=blank(),page=current();
   const title=(!empty&&page.querySelector("input").value.trim())||name+"　"+date();
   const values=Array.from(page.querySelectorAll("textarea"),el=>empty?"":el.value.trim());
   if(!empty&&!values.some(Boolean)&&!page.querySelector("input").value.trim())throw Error("入力するか「空のまま送る」を選択してください");
   if(values.join("").length>20000)throw Error("本文は合計20,000文字以内にしてください");
   return {title,category:"OneNoteテンプレート",notes:name,sheet:{name,color,blocks,values,empty}};
  }
 };
}
