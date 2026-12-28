// The workbook as the session first laid it out: what stands in the file now and not there was made here.
import type { Paths } from "@agentic-office/host/state";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { seedOf } from "../look.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

/** Its model; null when no session has laid it out, or that version is no longer kept. */
export function bookBegan(p: Paths): WorkbookModel | null {
  const seed = seedOf(p);
  const read = seed === null ? null : modelOf(seed.bytes);
  return read === null || typeof read === "string" ? null : read.model;
}
