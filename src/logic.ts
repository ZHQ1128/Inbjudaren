import {norm} from './config';
export type Team={id:string;displayName:string};
export type Channel={id:string;displayName:string;membershipType?:string};
export type Member={userId?:string;email?:string;displayName:string;roles?:string[]};
export type Person={id:string;email:string;displayName:string};
export function calculate(members:Member[],unsubscribedEmails:Set<string>,organizerEmail:string){
 const owners:Person[]=[],regular:Person[]=[],excluded:Person[]=[],unresolved:string[]=[],seen=new Set<string>();
 for(const m of members){if(!m.userId||!m.email){unresolved.push(m.displayName||m.userId||'(unknown)');continue;}const email=norm(m.email);if(seen.has(email))continue;seen.add(email);const p={id:m.userId,email:m.email,displayName:m.displayName||m.email};if(m.roles?.some(r=>norm(r)==='owner'))owners.push(p);else if(unsubscribedEmails.has(email))excluded.push(p);else regular.push(p);}
 const coorganizers=owners.filter(p=>norm(p.email)!==norm(organizerEmail));if(coorganizers.length>10)throw Error('More than 10 co-organizers proposed');
 return {owners,regular,excluded,coorganizers,unresolved,total:seen.size,invitees:[...owners,...regular].filter(p=>norm(p.email)!==norm(organizerEmail))};
}
