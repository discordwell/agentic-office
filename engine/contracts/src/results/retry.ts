// retryFor: the exact corrected call, when a refusal has one. `next` is send_corrected_call exactly when this returns a
// call, so a refusal never invents advice. The call is the original with only the named repair applied.
import type { CorrectedCall, ToolName } from "@agentic-office/tools";
import { foldMap } from "../fold/index.ts";
import { quoteOf } from "../marks/index.ts";
import { pdfCorrected, pdfStale, pdfWholeCall } from "../pdf/retry.ts";
import { sheetRetry } from "./sheet-retry.ts";
import type { RefusalReason } from "../refusal.ts";
import { occurrences } from "./text.ts";

type Input = Readonly<Record<string, unknown>>;

/** The input fields that hold an anchor, at the top level and one level down. */
const TOP_ANCHORS = ["anchor", "section", "from", "within"] as const;
const LIST_ANCHORS: readonly (readonly [string, string])[] = [
  ["edits", "anchor"],
  ["targets", "anchor"],
  ["blocks", "like"],
  ["formats", "anchor"],
  ["formats", "like"],
];

const bare = (text: string): string => text.trim().replace(/^\{(.*)\}$/u, "$1");
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);

/** The original with every anchor field that names `from` set to `to`; null when no field names it. */
function swapAnchor(original: Input, from: string, to: string): Input | null {
  let hits = 0;
  const swap = (v: unknown): unknown => {
    if (typeof v === "string" && bare(v) === bare(from)) {
      hits++;
      return to;
    }
    return v;
  };
  const out: Record<string, unknown> = { ...original };
  for (const key of TOP_ANCHORS) if (key in out) out[key] = swap(out[key]);
  for (const [list, key] of LIST_ANCHORS) {
    const items = out[list];
    if (!Array.isArray(items)) continue;
    out[list] = items.map((x: unknown) =>
      isRecord(x) && key in x ? { ...x, [key]: swap(x[key]) } : x,
    );
  }
  return hits === 0 ? null : out;
}

/** The texts the call expects in the block an anchor names. */
function expectsAt(original: Input, anchor: string): string[] {
  const out: string[] = [];
  for (const list of ["edits", "targets", "formats"]) {
    const items = original[list];
    if (!Array.isArray(items)) continue;
    for (const x of items)
      if (isRecord(x) && typeof x["expect"] === "string" && bare(String(x["anchor"])) === anchor)
        out.push(x["expect"]);
  }
  return out;
}

function staleRetry(
  reason: Extract<RefusalReason, { code: "stale_target" }>,
  original: Input,
): Input | null {
  const expects = expectsAt(original, reason.anchor);
  const now = foldMap(reason.matchNow ?? reason.textNow).folded;
  // With matchNow the arm shows marks: expect is in the notation, and its match text is what the core finds.
  const match = (e: string): string => {
    const q = reason.matchNow === undefined ? null : quoteOf(e, "");
    return q?.ok === true ? q.value : e;
  };
  const once = (e: string): boolean => occurrences(now, foldMap(match(e)).folded).length === 1;
  if (expects.length === 0 || !expects.every(once)) return null;
  return { ...original, base: reason.current };
}

/** A review of the turn's own revisions: the revert of the ops that wrote them, on the same document and base. */
function revertInstead(
  reason: Extract<RefusalReason, { code: "own_revision" }>,
  original: Input,
): Input | null {
  if (reason.ops.length === 0 || typeof original["base"] !== "number") return null;
  const doc = typeof original["doc"] === "string" ? { doc: original["doc"] } : {};
  return { ...doc, base: original["base"], ops: [...reason.ops] };
}

function corrected(reason: RefusalReason, original: Input): Input | null {
  if (reason.code === "anchor_malformed") {
    const [only, ...more] = reason.didYouMean;
    return only === undefined || more.length > 0
      ? null
      : swapAnchor(original, reason.given, only.anchor);
  }
  if (reason.code === "anchor_not_found") {
    const [only, ...more] = reason.candidates;
    return only === undefined || more.length > 0 || only.why !== "typo"
      ? null
      : swapAnchor(original, reason.anchor, only.anchor);
  }
  if (reason.code === "revert_blocked") {
    const ops: unknown[] = Array.isArray(original["ops"]) ? original["ops"] : [];
    const added = reason.dependents.filter((d) => !ops.includes(d));
    return added.length === 0 ? null : { ...original, ops: [...ops, ...added] };
  }
  if (reason.code === "stale_target")
    return staleRetry(reason, original) ?? pdfStale(reason, original);
  if (reason.code === "own_revision") return revertInstead(reason, original);
  return pdfCorrected(reason, original);
}

export function retryFor(
  reason: RefusalReason,
  tool: ToolName,
  original: Input,
): CorrectedCall | null {
  if (tool.startsWith("sheet.")) return sheetRetry(reason, tool, original);
  const whole = pdfWholeCall(reason);
  if (whole !== null) return whole;
  const input = corrected(reason, original);
  if (input === null) return null;
  return { tool: reason.code === "own_revision" ? "doc.revert" : tool, input };
}
