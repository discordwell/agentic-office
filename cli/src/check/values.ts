// ao check --values: what each of a workbook's formulas comes to, stored where it holds no value, or one from before a
// change made outside ao, as Excel's own save stores them. No other part of the file is touched.
import { readFileSync } from "node:fs";
import { plural } from "@agentic-office/contracts/view";
import { DiskVersionDoor } from "@agentic-office/host/door";
import type { Paths } from "@agentic-office/host/state";
import type { BookRead } from "@agentic-office/service/ao/check";
import { unvalued, valuesChanged } from "@agentic-office/service/ao/xlsx";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import { staleWorkedOut } from "@agentic-office/service/core/calc";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import type { FileId } from "@agentic-office/types";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";

/** The share of the call's time left that each evaluation of the workbook may take. */
const SHARE = 3;
/** Places named; past this many they are counted. */
const NAMED = 3;

/** The formulas that hold no value still, which ao does not work out. */
function stillNone(book: BookRead): string {
  const { count, areas } = unvalued(book.model);
  if (count === 0) return "";
  const more = areas.length - NAMED;
  return ` ${plural(count, "formula")} ${count === 1 ? "holds" : "hold"} none still, as ao does not work ${count === 1 ? "it" : "them"} out: ${areas.slice(0, NAMED).join(", ")}${more > 0 ? ` and ${more} more` : ""}.`;
}

/** What was stored, or why nothing was. `was`: the workbook as it was, null where none is known. */
export async function valuesStored(p: Paths, env: NodeJS.ProcessEnv, limit: Limit, was: BookRead | null): Promise<string> {
  const now = modelOf(new Uint8Array(readFileSync(p.file)));
  if (typeof now === "string") return "No value stored.";
  const ports = aoPorts(env, null, limit);
  const r = await staleWorkedOut(now, was ?? now, ports.of("xlsx").calculator, Math.floor(limit.left() / SHARE)).finally(() => ports.close());
  if (r.notRun !== null) return `No value stored: the engine did not finish (${r.notRun}).`;
  if (r.written.length === 0) return `${unvalued(now.model).count === 0 ? "Every formula holds its value already, so nothing was stored." : "No value stored."}${stillNone(now)}`;
  const replaced = replaceParts(now.doc, r.edits);
  if (!replaced.ok) throw new Error(`${p.name}: ${replaced.refusal.detail}`);
  const bytes = savePackage(replaced.doc);
  await new DiskVersionDoor(p, p.name as FileId, null).putBack(bytes);
  const after = modelOf(bytes);
  if (typeof after === "string") throw new Error(`${p.name}: ${after}`);
  const said = valuesChanged(now.model, after.model, []);
  return `Stored the ${r.written.length === 1 ? "value" : "values"} of ${plural(r.written.length, "formula")}${said === null ? "" : `: ${said}`}.${stillNone(after)}`;
}
