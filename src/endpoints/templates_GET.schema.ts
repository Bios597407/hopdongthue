import superjson from 'superjson';
export type PartyTemplate = { id:string; kind:'landlord'|'tenant'; name:string; data:unknown; updatedAt:string };
export type OutputType = { templates:PartyTemplate[] };
export const getTemplates = async(init?:RequestInit):Promise<OutputType>=>{const r=await fetch('/_api/templates',{method:'GET',...init});if(!r.ok){const e=superjson.parse<{error:string}>(await r.text());throw new Error(e.error)}return superjson.parse<OutputType>(await r.text())};