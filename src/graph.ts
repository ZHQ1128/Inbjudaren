import{createNestablePublicClientApplication,type IPublicClientApplication}from'@azure/msal-browser';
import { SHAREPOINT_SITE_ID } from "./config";
import{LIST_ID,norm}from'./config';
import type{Team,Channel,Member}from'./logic';
const scopes=['User.Read','Team.ReadBasic.All','TeamMember.Read.All','Channel.ReadBasic.All','Sites.Read.All'];let auth:IPublicClientApplication|undefined;
export async function accessToken(){if(!auth){const clientId=import.meta.env.VITE_CLIENT_ID,tenant=import.meta.env.VITE_TENANT_ID;if(!clientId||!tenant)throw Error('Set VITE_CLIENT_ID and VITE_TENANT_ID to use Graph mode');auth=await createNestablePublicClientApplication({auth:{clientId,authority:`https://login.microsoftonline.com/${tenant}`,redirectUri:location.origin+'/Inbjudaren/auth.html'}});}const account=auth.getAllAccounts()[0];if(account){try{return(await auth.acquireTokenSilent({scopes,account})).accessToken;}catch{/* consent/login required */}}return(await auth.acquireTokenPopup({scopes})).accessToken;}
export class Graph{constructor(private token:string){}async get<T>(path:string):Promise<T>{const r=await fetch(path.startsWith('https://graph.microsoft.com/')?path:'https://graph.microsoft.com/v1.0/'+path,{headers:{Authorization:'Bearer '+this.token}});if(!r.ok)throw Error(`Graph ${r.status}: ${(await r.text()).slice(0,200)}`);return r.json() as Promise<T>;}async all<T>(path:string){const a:T[]=[];let next:string|undefined=path;while(next){const p:{value:T[];'@odata.nextLink'?:string}=await this.get(next);a.push(...p.value);next=p['@odata.nextLink'];}return a;}
 me(){return this.get<{id:string;mail?:string;userPrincipalName:string}>('me?$select=id,mail,userPrincipalName');}
 members(id:string){return this.all<Member>(`teams/${encodeURIComponent(id)}/members`);}
 channels(id:string){return this.all<Channel>(`teams/${encodeURIComponent(id)}/channels`);}
 async ownedTeams(userId:string){
  const ts=await this.all<Team>('me/joinedTeams');
  const x=await Promise.all(ts.map(async t=>({team:t,owner:(await this.members(t.id)).some(m=>m.userId?.toLowerCase()===userId.toLowerCase()&&m.roles?.some(r=>norm(r)==='owner'))})));return x.filter(z=>z.owner).map(z=>z.team);}
 async unsubscribedEmails(team:string,channel:string){
  //const site=await this.get<{id:string}>('sites/ssgsweden.sharepoint.com:/sites/Inbjudaren');
  const site = {id: SHAREPOINT_SITE_ID};
  const items=await this.all<{id:string;createdBy?:{user?:{id?:string;email?:string}};fields?:{Title?:string;UnsubscribeFrom?:string}}>(`sites/${site.id}/lists/${LIST_ID}/items?$expand=fields`);
  const emails=new Set<string>();for(const r of items.filter(x=>norm(x.fields?.Title||'')===norm(team)&&norm(x.fields?.UnsubscribeFrom||'')===norm(channel))){const u=r.createdBy?.user;if(!u)throw Error(`Cannot identify Author for item ${r.id}`);if(u.email){emails.add(norm(u.email));continue;}if(!u.id||!/^[0-9a-f-]{36}$/i.test(u.id))throw Error(`Cannot resolve Author of item ${r.id}`);try{const person=await this.get<{mail?:string;userPrincipalName?:string}>(`users/${encodeURIComponent(u.id)}?$select=mail,userPrincipalName`);const email=person.mail||person.userPrincipalName;if(!email)throw Error('Missing email');emails.add(norm(email));}catch{throw Error(`Author of item ${r.id} cannot be verified; refusing to invite`);}}return emails;}
}
