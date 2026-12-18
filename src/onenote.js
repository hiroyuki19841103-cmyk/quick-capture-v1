const root = "https://graph.microsoft.com/v1.0/me/onenote";
export const ONE_NOTE_SCOPES = ["Notes.Create"];

const escapeHtml = value => String(value).replace(/[&<>"']/g, char =>
  ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"})[char]);

export async function listOneNoteSections(access) {
  const sections = [];
  let next = root + "/sections?$select=id,displayName&$expand=parentNotebook($select=displayName),parentSectionGroup($select=displayName)";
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
      sections.push({id:section.id, label, book, name:section.displayName});
    }
    next = data["@odata.nextLink"];
  }
  return sections.sort((a,b)=>a.label.localeCompare(b.label,"ja"));
}

export function oneNotePageHtml(record) {
  const title = escapeHtml(record.title);
  const body = escapeHtml(record.notes).replace(/\r\n?|\n/g,"<br />");
  return `<!DOCTYPE html><html><head><title>${title}</title></head><body><p>${body}</p></body></html>`;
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
