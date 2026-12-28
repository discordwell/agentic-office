// A save's inserted and deleted rows and columns as the core's line ops, so all of one sheet's go in one batch at the
// folder's draft: the core plans a batch's line ops at its base, bottom up, and works the formulas out once. One call
// for each insert would work them out once per insert, which on a large sheet outlasts a command's time limit.
import { lineLabel } from "../../core/refs/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnNumber, parseA1, type SheetOp, type ValueInput } from "@agentic-office/types";
import { insertBefore } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

const range = (first: number, last: number): number[] =>
  Array.from({ length: last - first + 1 }, (_, k) => first + k);

/** Values keyed by column letter, as the core keys them, by column number. */
const byNumber = (
  row: Readonly<Record<string, ValueInput>>,
): Readonly<Record<number, ValueInput>> =>
  Object.fromEntries(Object.entries(row).map(([col, v]) => [columnNumber(col), v]));

/** An insert or a delete of sheet `s` as the core's op, beside `edits`, the sheet's others. */
export function lineOp(
  model: WorkbookModel,
  s: SheetModel,
  e: SheetEdit,
  edits: readonly SheetEdit[],
): SheetOp | null {
  // What later writes put in the new rows is of the list they go into as much as what they are put in with.
  const writes =
    e.kind === "insert" && e.axis === "rows"
      ? edits.flatMap((x) => {
          const at = x.kind === "set" && x.under?.axis === "rows" && x.under.after === e.after ? parseA1(x.at) : null;
          return at?.ok === true ? [at.range.left] : [];
        })
      : [];
  if (e.kind === "insert")
    return {
      op: "insert",
      sheet: s.key,
      axis: e.axis,
      before: insertBefore(e, edits),
      count: e.count,
      ...(e.values === null ? {} : { values: e.values.map(byNumber) }),
      ...(e.header === null ? {} : { header: e.header }),
      ...(e.formula === null ? {} : { formula: e.formula }),
      ...(e.numberFormat === null ? {} : { numberFormat: e.numberFormat }),
      ...(e.ofList === true ? { ofList: true } : {}),
      ...(writes.length === 0 ? {} : { writes }),
    };
  if (e.kind !== "delete") return null;
  const line = e.axis === "rows" ? "row" : "col";
  return {
    op: "delete",
    sheet: s.key,
    axis: e.axis,
    spans: [
      {
        first: e.first,
        last: e.last,
        expect: range(e.first, e.last).map((n) => lineLabel(model, s, line, n)),
      },
    ],
    ...(e.breaks === undefined ? {} : { breaks: e.breaks }),
  };
}

/** The op of the batch a refusal names, by its place; null when it names none. */
export function opNamed(
  r: { readonly code: string } & Record<string, unknown>,
  count: number,
): number | null {
  if (count === 1) return 0;
  const op = r["op"];
  if (typeof op === "number") return op < count ? op : null;
  const issues = r["issues"];
  const path = Array.isArray(issues)
    ? (issues[0] as { path?: unknown } | undefined)?.path
    : undefined;
  const m = typeof path === "string" ? /^ops\[(\d+)\]/u.exec(path) : null;
  return m === null ? null : Number(m[1]) < count ? Number(m[1]) : null;
}
