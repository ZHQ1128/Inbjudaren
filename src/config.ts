export const MOCK_MODE = import.meta.env.VITE_MOCK_MODE !== 'false';
// In Mock Mode, Apply is disabled by default. Enabling it WILL modify the open Outlook appointment.
export const ALLOW_MOCK_APPLY = import.meta.env.VITE_ALLOW_MOCK_APPLY === 'true';
// ======== Dev1 Environment ======== //
export const SHAREPOINT_SITE_ID = "ssgsedev1.sharepoint.com,3cfaf05e-739b-484b-9556-2589e22960bd,c0a76c25-124c-427e-88f4-4b7f2ffe30a6";
export const LIST_ID = '3269fb41-ed00-4e5f-8d4a-1c1439ded9f5';
const FORM = 'https://apps.powerapps.com/play/e/default-8cc21f62-9336-49b9-b462-1e693eee1cde/a/2e3fa7d7-4583-4d97-87a7-797e98da0736?tenantId=8cc21f62-9336-49b9-b462-1e693eee1cde';
//const FORM = 'https://ssgsedev1.sharepoint.com/sites/Inbjudaren/_layouts/15/listform.aspx?PageType=8&ListId=%7B3269FB41-ED00-4E5F-8D4A-1C1439DED9F5%7D&RootFolder=&Source=https%3A%2F%2Fssgsedev1.sharepoint.com%2Fsites%2FInbjudaren%2FLists%2FUnsubscription%2FAllItems.aspx&ContentTypeId=0x0100269F007500CFEC45B46DE58CBDB0AD7D0002CB35DE1D2EBD459C0866AD7E6D2EBA';
// ======== Sweden Environment ======== //
//export const SHAREPOINT_SITE_ID = "YOUR_ACTUAL_SITE_ID";
//export const LIST_ID = '9C0D8A2D-5A67-4213-848F-A282D9382342';
//const FORM = 'https://ssgsweden.sharepoint.com/sites/Inbjudaren/_layouts/15/listform.aspx?PageType=8&ListId=%7B9C0D8A2D-5A67-4213-848F-A282D9382342%7D&RootFolder=%2Fsites%2FInbjudaren%2FLists%2FUnsubscription&Source=https%3A%2F%2Fssgsweden.sharepoint.com%2Fsites%2FInbjudaren%2FLists%2FUnsubscription%2FAllItems.aspx&ContentTypeId=0x01008921FC5FD9C0674BAC60C6136B16578200391A2533719625489CF25B0EBD1302BB';
export function buildUrl(team:string,channel:string){const url=new URL(FORM);url.searchParams.set('Team',team);url.searchParams.set('Channel',channel);url.searchParams.set('Unsubscribe','Yes');return url.toString();}
export const norm=(x:string)=>x.trim().toLowerCase();
