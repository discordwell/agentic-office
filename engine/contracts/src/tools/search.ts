// doc.search's entry in the engine's table: its schemas.
import { z } from "zod";
import type { ToolManifest } from "@agentic-office/tools";
import { RefusedSchema, type Refused } from "../receipt.ts";
import { SearchOutputSchema, type SearchOutput } from "./outputs.ts";
import { SearchInputSchema, type SearchInput } from "./inputs.ts";
import { engineTool } from "./common.ts";

export const docSearch: ToolManifest<SearchInput, SearchOutput | Refused> = engineTool<
  SearchInput,
  SearchOutput | Refused
>({
  name: "doc.search",
  input: SearchInputSchema,
  output: z.union([SearchOutputSchema, RefusedSchema]),
  risk: "read",
  returnsFacts: true,
});
