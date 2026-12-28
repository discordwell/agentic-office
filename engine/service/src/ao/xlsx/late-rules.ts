// A rule's line, a conditional format's, a drop-down list's or the filter buttons', in a save that inserts rows: like a
// column's range line it names rows as the folder laid them out, or as its file shows them with the new rows among
// them. Its new range is read the second way where its end, as laid out, runs onto rows that hold nothing in its
// columns and the rows inserted among its own account for them; it then goes once the inserts are made, as written.
// Sent before them it would grow by the new rows twice.
import type { Area } from "@agentic-office/types";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { grown, writes } from "./new-looks.ts";

type Rule = Extract<SheetEdit, { kind: "rule" }>;

/** Whether the area's end names the rows after the inserts: its last row that holds something is as far off as they add. */
function rowsAfter(s: SheetModel, a: Area, edits: readonly SheetEdit[]): boolean {
  const holds = (row: number): boolean =>
    s.cells.row(row).some((c) => c.at.col >= a.left && c.at.col <= a.right && isFilled(c)) ||
    writes(edits, row, { ...a, bottom: row });
  let last = Math.min(a.bottom, Math.max(s.used?.bottom ?? 0, a.top));
  while (last >= a.top && !holds(last)) last--;
  const added = edits.reduce(
    (n, e) =>
      e.kind === "insert" && e.axis === "rows" && e.after >= a.top - 1 && e.after <= last ? n + e.count : n,
    0,
  );
  return last >= a.top && last < a.bottom && a.bottom <= last + added;
}

/** The save's edits, each rule whose new range names the rows after the save's inserts marked to go after them. */
export function lateRules(edits: readonly SheetEdit[], model: WorkbookModel): SheetEdit[] {
  return edits.map((e) => {
    if (e.kind !== "rule" || linesMoved(edits, e.sheet).length === 0) return e;
    const s = model.sheets.find((x) => x.name === e.sheet);
    const own = edits.filter((x) => "sheet" in x && x.sheet === e.sheet);
    return s !== undefined && e.rule.to.some((a) => rowsAfter(s, a, own)) ? { ...e, late: true } : e;
  });
}

const alike = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.length === b.length &&
  a.every((x, k) => {
    const y = b[k];
    return y?.top === x.top && y.bottom === x.bottom && y.left === x.left && y.right === x.right;
  });

/** Which of the rules on its cells a late rule is, once the rules `sent` before it have left them. */
export function nthLeft({ sheet, rule }: Rule, sent: readonly SheetEdit[]): number {
  const nth = rule.nth ?? 0;
  const left = sent.filter(
    (e) =>
      e.kind === "rule" &&
      e.sheet === sheet &&
      e.rule.kind === rule.kind &&
      alike(e.rule.from, rule.from) &&
      !alike(e.rule.to, rule.from) &&
      (e.rule.nth ?? 0) < nth,
  );
  return nth - left.length;
}

/**
 * The areas a late rule holds on its sheet once the inserts are made, `now`, which it moves from: its own as they moved,
 * or as the rows added at their end grew them; null where they are the new range already.
 */
export function ruleFrom(e: Rule, moves: readonly SheetEdit[], now: SheetModel): readonly Area[] | null {
  const moved = e.rule.from.flatMap((a) => grown(a, linesMoved(moves, e.sheet)) ?? []);
  const { kind, to } = e.rule;
  const rules = kind === "conditional" ? now.conditional : now.validations;
  const held =
    kind === "filter"
      ? [now.autoFilter === null ? [] : [now.autoFilter]]
      : rules.filter((r) => r.from === "main").map((r) => r.at);
  if (moved.length === 0 || held.some((at) => alike(at, moved))) return moved;
  if (e.rule.list === undefined && e.rule.takes === undefined && e.rule.says === undefined && held.some((at) => alike(at, to))) return null;
  const start = (a: Area | undefined): string => `${a?.top}:${a?.left}:${a?.right}`;
  return held.find((at) => start(at[0]) === start(moved[0])) ?? moved;
}
