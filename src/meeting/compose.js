const text=v=>String(v??'').trim();
export function compose(d){
  const name=text(d.title);
  if(!name)throw Error('打合せ名称を入力してください。');
  const prep=d.mode==='prep',kind=prep?'打合せ準備':'議事録';
  const date=text(d.date).replace('T',' ');
  const title=[date.slice(0,10),kind,name].filter(Boolean).join('｜');
  const lines=['【'+kind+'】'+name];
  for(const [label,value] of [['日時',date],['相手・参加者',d.party],['場所',d.place],['目的',d.purpose]]){
   if(text(value))lines.push(label+'：'+text(value));
  }
  let n=0;
  for(const t of d.topics){
   const entries=prep?[]:t.contents.map(text).filter(Boolean);
   if(!text(t.title)&&!text(t.question)&&!entries.length)continue;
   lines.push('','■ '+String(++n).padStart(2,'0')+'｜'+(text(t.title)||'議題'));
   if(text(t.question))lines.push('確認事項：'+text(t.question));
   for(const entry of entries)lines.push('・'+entry);
  }
  if(!n)throw Error('議題、確認事項、記録のいずれかを入力してください。');
  lines.push('','MEETING CONTROL ｜ '+(d.id?'会議ID '+d.id+'（参照版 '+d.revision+'）':'未登録')+' ｜ 入力時点の控え');
  const notes=lines.join('\n');
  if(notes.length>100000)throw Error('本文が長すぎます。10万文字以内に分けてください。');
  return {title:Array.from(title).slice(0,160).join(''),notes};
 }
