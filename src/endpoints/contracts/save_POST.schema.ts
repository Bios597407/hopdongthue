import { z } from "zod";
import superjson from "superjson";

export const schema = z.object({
  id: z.string().min(1),
  clientName: z.string(),
  timestamp: z.number(),
  hdData: z.unknown(),
  ctData: z.unknown(),
  createRevision: z.boolean().optional(),
});
export type InputType = z.infer<typeof schema>;
export type OutputType = { id:string; saved:true };

export const postContractSave = async (body: InputType, init?: RequestInit): Promise<OutputType> => {
  const validatedInput = schema.parse(body);
  const result = await fetch("/_api/contracts/save", { method:"POST", body:superjson.stringify(validatedInput), ...init, headers:{"Content-Type":"application/json", ...(init?.headers??{})} });
  if (!result.ok) { const e=superjson.parse<{error:string}>(await result.text()); throw new Error(e.error); }
  return superjson.parse<OutputType>(await result.text());
};
