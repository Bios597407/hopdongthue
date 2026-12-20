import superjson from "superjson";

export type ContractRecord = { id:string; clientName:string; timestamp:number; hdData:unknown; ctData:unknown };
export type OutputType = { contracts: ContractRecord[] };

export const getContracts = async (init?: RequestInit): Promise<OutputType> => {
  const result = await fetch("/_api/contracts", { method: "GET", ...init });
  if (!result.ok) {
    const errorObject = superjson.parse<{error:string}>(await result.text());
    throw new Error(errorObject.error);
  }
  return superjson.parse<OutputType>(await result.text());
};
