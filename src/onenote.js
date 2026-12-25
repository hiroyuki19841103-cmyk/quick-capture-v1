const root = "https://graph.microsoft.com/v1.0/me/onenote";
export const ONE_NOTE_SCOPES = ["Notes.Create"];

const escapeHtml = value => String(value).replace(/[&<>"']/g, char =>
  ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"})[char]);

export async function listOneNoteSections(access) {
  const sections = [];
  let next = root + "/sections?$select=id,displayName&$expand=parentNotebook($select=id,displayName),parentSectionGroup($select=displayName)";
  while (next) {
    const url = new URL(next);
    if (url.origin !== "https://graph.microsoft.com" || !url.pathname.startsWith("/v1.0/")) {
      throw new Error("OneNoteの一覧URLを確認できません");
    }
    const response = await fetch(url, {headers:{Authorization:`Bearer ${access}`}, signal:AbortSignal.timeout(15000)});
    if (!response.ok) throw new Error(`OneNoteの一覧取得に失敗しました（HTTP ${response.status}）`);
    const data = await response.json();
    for (const section of data.value) {
      if (!section.id || !section.displayName) continue;
      const book = section.parentNotebook?.displayName || "ノートブック";
      const label = [book, section.parentSectionGroup?.displayName, section.displayName].filter(Boolean).join(" → ");
      if(section.parentNotebook?.id)sections.push({bookId:section.parentNotebook.id,id:section.id, label, book, name:section.displayName});
    }
    next = data["@odata.nextLink"];
  }
  return sections.sort((a,b)=>a.label.localeCompare(b.label,"ja"));
}

export function oneNotePageHtml(record) {
  const title = escapeHtml(record.title);
  const tagLine=record.tags?'<p style="color:#12667a"><b>'+escapeHtml(record.tags)+'</b></p>':'';
  if(record.sheet)return `<!DOCTYPE html><html><head><title>${title}</title></head><body>${tagLine}${sheetHtml(record.sheet)}</body></html>`;
  if(record.meetingHash){
    const parts=record.notes.split(/\r?\n/).map(line=>{
      const safe=escapeHtml(line);
      if(/^■ \d+｜/.test(line))return '<h2 style="color:#175476">'+safe+'</h2>';
      if(line.startsWith("【"))return '<p><b>'+safe+'</b></p>';
      return '<p>'+(safe||'&#160;')+'</p>';
    });
    return `<!DOCTYPE html><html><head><title>${title}</title></head><body>${tagLine}${parts.join("")}</body></html>`;
  }
  const body = escapeHtml(record.notes).replace(/\r\n?|\n/g,"<br />");
  return `<!DOCTYPE html><html><head><title>${title}</title></head><body>${tagLine}<p>${body}</p></body></html>`;
}

export async function createOneNotePage(record, access, checkpoint) {
  const url = `${root}/sections/${encodeURIComponent(record.oneNoteSection.id)}/pages`;
  record.oneNoteAttempt = "uncertain";
  await checkpoint(record);
  const response = await fetch(url,{
    method:"POST",
    headers:{Authorization:`Bearer ${access}`,"Content-Type":"text/html; charset=utf-8"},
    body:oneNotePageHtml(record),
    signal:AbortSignal.timeout(20000)
  });
  if (response.status === 201) {
    record.oneNoteAttempt = "sent";
    await checkpoint(record);
    return;
  }
  if (response.status >= 400 && response.status < 500 && response.status !== 408) {
    delete record.oneNoteAttempt;
    await checkpoint(record);
  }
  throw new Error(`OneNoteへの登録を確認できません（HTTP ${response.status}）`);
}

function sheetHtml({name,color,blocks,values,kind,trigger}) {
  if(kind==="thinking31")return thinkingHtml(blocks,values,trigger);
  if(kind==="project08")return projectHtml(blocks,values);
  let index=0;
  const band=/^#[0-9a-f]{6}$/i.test(color)?color:"#cce4fa";
  return '<p style="color:#223b5b"><b>'+escapeHtml(name)+'</b></p>'+blocks.map(({labels,count})=>{
    const head=labels.map(l=>`<td style="background-color:${band};width:${Math.floor(600/labels.length)}px"><p><b>${escapeHtml(l)}</b></p></td>`).join("");
    const rows=Array.from({length:count},()=>"<tr>"+labels.map(l=>{
      const value=escapeHtml(values[index++]||"").replace(/\r\n?|\n/g,"<br />");
      return '<td><p'+(l==="次にやること"?' data-tag="to-do"':'')+'>'+(value||"&#160;")+'</p></td>';
    }).join("")+"</tr>").join("");
    return "<table><tr>"+head+"</tr>"+rows+"</table><p>&#160;</p>";
  }).join("");
}

function projectHtml(blocks,values) {
  let index=0;
  const lines=text=>escapeHtml(text||'').replace(/\r\n?|\n/g,'<br />');
  const next=()=>lines(values[index++])||'&#160;';
  return blocks.map(({heading,hint,labels},i)=>{
    let html='<p style="font-size:15pt;color:#193955"><b>'+escapeHtml(heading)+'</b></p>';
    if(hint)html+='<p style="font-size:10pt;color:#697582"><i>'+lines(hint)+'</i></p>';
    if(i===0){
      html+='<table><tr><td style="background-color:#d4e8f6"><b>項目</b></td><td style="background-color:#d4e8f6"><b>内容</b></td></tr>'+
        labels.map(label=>'<tr><td style="width:150px"><p>'+escapeHtml(label)+'</p></td><td style="width:330px"><p>'+next()+'</p></td></tr>').join('')+'</table>';
    }else if(i===7){
      html+='<ul>'+labels.map(label=>'<li>'+escapeHtml(label)+'　'+next()+'</li>').join('')+'</ul>';
    }else if(i===8){
      html+='<ul><li>'+next()+'</li></ul>';
    }else html+='<p>'+next()+'</p>';
    return html+'<p>&#160;</p>';
  }).join('');
}

function thinkingHtml(blocks,values,trigger){
 const lines=v=>escapeHtml(v||'').replace(/\r\n?|\n/g,'<br />');
 return '<p style="color:#193955"><b>思考起動装置</b></p><p>'+lines(trigger)+'</p>'+blocks.map(({heading,hint},i)=>'<p style="font-size:14pt;color:#193955"><b>'+escapeHtml(heading)+'</b></p><p style="color:#697582">'+lines(hint)+'</p><p>'+(lines(values[i])||'&#160;')+'</p>').join('');
}
