import superjson from 'superjson';
export type RevisionRecord = { revisionId:number; contractId:string; clientName:string; hdData:unknown; ctData:unknown; timestamp:number };
export type OutputType = { revisions: RevisionRecord[] };
export const getRevisions = async (contractId:string, init?:RequestInit):Promise<OutputType> => {
  const result = await fetch(`/_api/revisions?contractId=${encodeURIComponent(contractId)}`, { method:'GET', ...init });
  if (!result.ok) { const e=superjson.parse<{error:string}>(await result.text()); throw new Error(e.error); }
  return superjson.parse<OutputType>(await result.text());
};