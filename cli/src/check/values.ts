// ao check --values: the value each of a workbook's formulas comes to, stored where it holds none or one from before a
// change made outside ao, as Excel's own save stores it. No other part of the file is touched.
import { existsSync, readFileSync } from "node:fs";
import { plural } from "@agentic-office/contracts/view";
import { DiskVersionDoor } from "@agentic-office/host/door";
import type { Paths } from "@agentic-office/host/state";
import { unvalued, valuesChanged } from "@agentic-office/service/ao/xlsx";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { FileId } from "@agentic-office/types";
import type { Limit } from "../limit.ts";
import { modelOf } from "../xlsx/layout.ts";
import { workedOut } from "./book.ts";

/** Places named; past this many they are counted. */
const NAMED = 3;

/** The formulas that hold no value still, which ao does not work out: how many, where, and what stores them. */
function stillNone(model: WorkbookModel): string {
  const { count, areas } = unvalued(model);
  if (count === 0) return "";
  const more = areas.length - NAMED;
  return ` ${plural(count, "formula")} ${count === 1 ? "holds" : "hold"} none still, as ao does not work ${count === 1 ? "it" : "them"} out: ${areas.slice(0, NAMED).join(", ")}${more > 0 ? ` and ${more} more` : ""}. Excel stores ${count === 1 ? "it" : "them"} when it saves the file.`;
}

/** What was stored, or why nothing was. `old`: the workbook as it was, null where none is known. */
export async function valuesStored(p: Paths, old: Uint8Array | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<string> {
  const now = modelOf(new Uint8Array(readFileSync(p.file)));
  if (typeof now === "string") return `No value stored: ${p.name} cannot be opened: ${now}.`;
  const read = old === null ? null : modelOf(old);
  const r = await workedOut(now, typeof read === "string" ? null : read, env, limit);
  if (r.notRun !== null) return `No value stored: the engine did not finish (${r.notRun}).`;
  if (r.written.length === 0) {
    const none = stillNone(now.model);
    return none === "" ? `No value stored: every formula of ${p.name} holds its own.` : `No value stored.${none}`;
  }
  const replaced = replaceParts(now.doc, r.edits);
  if (!replaced.ok) throw new Error(`${p.name}: ${replaced.refusal.detail}`);
  const bytes = savePackage(replaced.doc);
  await new DiskVersionDoor(p, p.name as FileId, null).putBack(bytes);
  const after = modelOf(bytes);
  const said = typeof after === "string" ? null : valuesChanged(now.model, after.model, []);
  const folder = existsSync(p.folder) ? ` Run ao open on it before its folder is saved again.` : "";
  return `Stored the ${r.written.length === 1 ? "value" : "values"} of ${plural(r.written.length, "formula")}${said === null ? "" : `: ${said}`}.${typeof after === "string" ? "" : stillNone(after.model)}${folder}`;
}
