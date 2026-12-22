// format_runs on a paragraph's own mark (FormatRuns.mark): the look of a paragraph with no words, which gives it its
// height, and of the number a list draws before its words. It names no words and takes a face, or clears its own.
import type { FormatRuns } from "@agentic-office/types";
import { textSlot } from "../styles/index.ts";
import { child, type Named, type WPara } from "../wml/index.ts";
import { readRevision } from "../revisions/read/shape.ts";
import { formatPlan, type FormatPlan } from "./format-plan.ts";
import { holdsFace, runFormatOf } from "./format-runs.ts";
import { ownBy, pendingChange, refuse, type Context, type Found, type Target } from "./targets.ts";

export function resolveMark(
  c: Context,
  op: FormatRuns,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const rPr = child(n, child(n, p.at, "w:pPr"), "w:rPr");
  const change = child(n, rPr, "w:rPrChange");
  const theirs = change < 0 ? null : readRevision(n, change, "format");
  if (theirs !== null && !ownBy(c.stamp)(theirs))
    return refuse({
      code: "overlaps_foreign_revision",
      anchor: t.anchor,
      revision: pendingChange(theirs, ""),
    });
  const mark = runFormatOf(op, undefined);
  const cleared = op.clear !== true || Object.keys(p.markProps).length === 0;
  if (cleared && holdsFace(p.markProps, mark, textSlot("")))
    return refuse({ code: "no_change", index, why: "already_formatted" });
  const text = t.block.body.k === "text" ? t.block.body.text : "";
  return { ok: true, value: formatPlan(op, index, t, n, p, { mark, declared: { what: "run", text } }) };
}
