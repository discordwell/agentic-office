// What each colour rule a save made does in the saved file (ao/xlsx/rules-made.ts), worked out by the save's engine in
// a share of the time its limit leaves.
import { readFileSync } from "node:fs";
import type { Calculator } from "@agentic-office/contracts";
import { nowNamed, rulesMade, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { Limit } from "../limit.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

/** The share of the call's time left the count may take: the layout and the receipt come after it. */
const SHARE = 3;

export async function rulesSaid(
  file: string,
  before: WorkbookModel,
  written: readonly SheetEdit[],
  calculator: Calculator,
  limit: Limit,
): Promise<string[]> {
  if (!written.some((e) => e.kind === "rule" && e.rule.make !== undefined)) return [];
  const now = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof now === "string") return [];
  return rulesMade(now, written, nowNamed(before, now.model), calculator, Math.floor(limit.left() / SHARE));
}
