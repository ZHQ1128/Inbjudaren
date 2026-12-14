import type{Person}from'./logic';import{norm}from'./config';
type Recipient={displayName:string;emailAddress:string};
function item():any{const i:any=Office.context.mailbox.item;if(!i?.requiredAttendees?.getAsync||!i?.requiredAttendees?.addAsync||!i?.body?.getAsync)throw Error('Open an editable Outlook appointment as organizer');return i;}
function call<T>(run:(cb:(r:any)=>void)=>void):Promise<T>{return new Promise((resolve,reject)=>run(r=>r.status===Office.AsyncResultStatus.Succeeded?resolve(r.value as T):reject(Error(r.error?.message||'Office.js failed'))));}
export async function existingAttendees(){const i=item();const [required,optional]=await Promise.all([call<Recipient[]>(cb=>i.requiredAttendees.getAsync(cb)),call<Recipient[]>(cb=>i.optionalAttendees.getAsync(cb))]);return{required,optional};}
export function newInvitees(invitees:Person[],existing:Awaited<ReturnType<typeof existingAttendees>>){const old=new Set([...existing.required,...existing.optional].map(x=>norm(x.emailAddress)));return invitees.filter(p=>!old.has(norm(p.email)));}
const escapeHtml=(s:string)=>s.replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]!));
export async function apply(invitees:Person[],url:string,channelName:string){const i=item();const existing=await existingAttendees();const added=newInvitees(invitees,existing);if(added.length)await call<void>(cb=>i.requiredAttendees.addAsync(added.map(p=>({displayName:p.displayName,emailAddress:p.email})),cb));
 const label=`Avregistrera från kanalen: ${channelName}`;const body=await call<string>(cb=>i.body.getAsync(Office.CoercionType.Html,cb));const normalized=body.replace(/&amp;/g,'&');
 if(!normalized.includes(url)&&!normalized.includes(escapeHtml(label))&&!normalized.includes(label)){const link=`<p><a href="${escapeHtml(url)}">${escapeHtml(label)}</a></p>`;const html=/<\/body>/i.test(body)?body.replace(/<\/body>/i,link+'</body>'):body+link;await call<void>(cb=>i.body.setAsync(html,{coercionType:Office.CoercionType.Html},cb));}
 if(i.subject?.getAsync){const subject=await call<string>(cb=>i.subject.getAsync(cb));const prefix=`[${channelName}]`;if(!subject.trimStart().toLowerCase().startsWith(prefix.toLowerCase()))await call<void>(cb=>i.subject.setAsync(`${prefix} ${subject.trimStart()}`.trimEnd(),cb));}
 return added.length;}
