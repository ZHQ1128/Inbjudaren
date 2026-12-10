export const MOCK_MODE = import.meta.env.VITE_MOCK_MODE !== 'false';
// In Mock Mode, Apply is disabled by default. Enabling it WILL modify the open Outlook appointment.
export const ALLOW_MOCK_APPLY = import.meta.env.VITE_ALLOW_MOCK_APPLY === 'true';
export const LIST_ID = '9C0D8A2D-5A67-4213-848F-A282D9382342';
const FORM = 'https://ssgsweden.sharepoint.com/sites/Inbjudaren/_layouts/15/listform.aspx?PageType=8&ListId=%7B9C0D8A2D-5A67-4213-848F-A282D9382342%7D&RootFolder=%2Fsites%2FInbjudaren%2FLists%2FUnsubscription&Source=https%3A%2F%2Fssgsweden.sharepoint.com%2Fsites%2FInbjudaren%2FLists%2FUnsubscription%2FAllItems.aspx&ContentTypeId=0x01008921FC5FD9C0674BAC60C6136B16578200391A2533719625489CF25B0EBD1302BB';
export function buildUrl(team:string,channel:string){const url=new URL(FORM);url.searchParams.set('team',team);url.searchParams.set('channel',channel);url.searchParams.set('Unsubscribe','Yes');return url.toString();}
export const norm=(x:string)=>x.trim().toLowerCase();
