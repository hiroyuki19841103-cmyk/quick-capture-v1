const BASE="https://graph.microsoft.com/v1.0";
const escapeHtml=value=>String(value||"").replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;");
export function syncHash(value){let hash=2166136261;for(const char of value){hash^=char.charCodeAt(0);hash=Math.imul(hash,16777619);}return(hash>>>0).toString(16);}
const tokyo=value=>({dateTime:`${value.slice(0,16)}:00`,timeZone:"Tokyo Standard Time"});
export function calendarPayload(record){return{subject:`[TC] ${record.title}`,start:tokyo(record.calendarStart),end:tokyo(record.calendarEnd),showAs:"busy",isReminderOn:false,body:{contentType:"HTML",content:`TASK CONTROLから登録された予定です。<br>TaskID: ${escapeHtml(record.id)}<br>タスクの階層・進捗・期日はTASK CONTROLで管理してください。`},transactionId:record.calendarTransactionId};}
async function graph(path,access,method="GET",body){const response=await fetch(path.startsWith("https:")?path:BASE+path,{method,headers:{Authorization:`Bearer ${access}`,Accept:"application/json",Prefer:'outlook.timezone="Tokyo Standard Time", IdType="ImmutableId"',...(body?{"Content-Type":"application/json"}:{})},body:body?JSON.stringify(body):undefined});if(!response.ok){let payload={};try{payload=await response.json();}catch{}throw new Error(`Outlook：${payload.error?.message||`HTTP ${response.status}`}`);}return response.status===204?null:response.json();}
export async function syncMicrosoft(record,getToken,checkpoint,status){
 if(record.category==="外部メモ")return true;
 if(record.calendarEnabled&&!record.calendarDone){status("Outlook予定登録中…");const access=await getToken(["Calendars.ReadWrite"]);if(!access)return false;
  if(!record.calendarEventId){const remote=await graph("/me/calendar/events",access,"POST",calendarPayload(record));record.calendarEventId=remote.id;record.calendarWebLink=remote.webLink||"";await checkpoint();}
  record.calendarDone=true;await checkpoint();
 }
 return true;
}
export function linkedRecords(record){if(record.category==="外部メモ")return[];const system=(prefix,title,fields)=>({id:`ZZZ-TC-${prefix}-${record.id}`,rootId:`ZZZ-TC-${prefix}-${record.id}`,title:`${title}｜${record.id}`,category:"その他",status:"完了",priority:"🧊COLD",owner:"",startDate:"",dueDate:"",progress:100,nextAction:"",blocker:"",notes:"",linkUrl:"",now:record.now,device:record.device,sortOrder:0,...fields}),out=[];
 if(record.calendarEventId)out.push(system("CALENDAR","Outlook予定",{rootId:record.calendarTransactionId,nextAction:record.calendarStart,blocker:record.calendarEnd,startDate:record.calendarStart.slice(0,10),dueDate:record.calendarEnd.slice(0,10),notes:record.calendarEventId,linkUrl:record.calendarWebLink||"",owner:syncHash(`${record.calendarStart}|${record.calendarEnd}`)}));
 return out;
}
