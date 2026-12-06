// The claim the drafts support, as a doc.finish call the model can send back, so a claim not accepted says what it
// should have been: each change the turn made by its cell or range with what it holds now and the summary the claim
// gave it; every new error and every cell left with no value in unverified; every open refusal, displaced op and
// unanswered call in notDone.
import type { RefusalFacts } from "@agentic-office/contracts";
import type { KernelState } from "../kernel/state.ts";
import { supportedOf } from "../kernel/supported.ts";
import { sheetDiff } from "./diff.ts";
import type { SheetParts, SheetView } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;
type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);

/** The summary the sent claim gave a change named at `anchor`; else a placeholder the model fills. */
function summaryOf(sent: unknown, anchor: string): string {
  const changes =
    isRecord(sent) && Array.isArray(sent["changes"]) ? (sent["changes"] as unknown[]) : [];
  for (const c of changes)
    if (isRecord(c) && typeof c["anchor"] === "string" && typeof c["summary"] === "string")
      if (
        c["anchor"]
          .replaceAll("$", "")
          .toUpperCase()
          .endsWith(anchor.slice(anchor.lastIndexOf("!") + 1))
      )
        return c["summary"];
  return "…";
}

/** Each new error and each cell left with no value, as unverified names it: the workbook core's `unverified`. */
export function sheetUnverified(view: SheetView): string[] {
  const d = sheetDiff(view);
  return [
    ...d.newErrors.map((e) => `${e.at} shows ${e.error}`),
    ...d.notComputed.map((at) => `${at} is not computed`),
  ];
}

export function claimFix(s: KernelState<SheetParts>, sent: unknown): CorrectedCall {
  const supported = supportedOf(s);
  const changes = supported.changes.map((c) => ({
    anchor: c.anchor,
    now: c.now ?? "",
    summary: summaryOf(sent, c.anchor),
  }));
  const outcome = changes.length > 0 ? "edited" : "no_change";
  const input: Record<string, unknown> =
    outcome === "edited" ? { outcome, changes } : { outcome, why: "already_satisfied" };
  if (supported.unverified.length > 0) input["unverified"] = supported.unverified;
  if (supported.notDone.length > 0) input["notDone"] = supported.notDone;
  return { tool: "doc.finish", input };
}
