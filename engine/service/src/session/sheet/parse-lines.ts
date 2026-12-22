// sheet.insert, sheet.delete and sheet.tabs as ops: "after n" is before n + 1, an insert's values are keyed by a
// letter or a header of the region its rows join, a delete names one label per row, and each sheet operation names
// its sheet as the model read it in draft `base`.
import type {
  RefusalReason,
  SheetDeleteInput,
  SheetInsertInput,
  SheetReceiptNote,
  SheetTabsInput,
  TabItem,
} from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import {
  columnLetters,
  columnNumber,
  type DeleteLines,
  type DraftRev,
  type InsertLines,
  type SheetKey,
  type TabOp,
  type ValueInput,
} from "@agentic-office/types";
import { mapForward } from "../../core/refs/map.ts";
import { regionsOf } from "../../core/regions/index.ts";
import type { Region, SheetModel } from "../../core/sml/index.ts";
import { coordinatesOf, sheetNamed } from "./names.ts";
import type { OpsParsed } from "./parse.ts";
import type { SheetView } from "./types.ts";

const bad = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});
const failed = (reason: RefusalReason): OpsParsed => ({ ok: false, reason });
const LETTERS = /^[A-Za-z]{1,3}$/u;
const folded = (s: string): string => foldLookalikes(s.trim()).folded.toLowerCase();

function sheetModel(view: SheetView, key: SheetKey): SheetModel | undefined {
  return view.state.model.sheets.find((s) => s.key === key);
}

/** The region a base line lies in, where the current draft holds it. */
function regionNear(view: SheetView, key: SheetKey, line: number, base: DraftRev): Region | null {
  const sheet = sheetModel(view, key);
  if (sheet === undefined) return null;
  const m = mapForward({ sheet: key, row: line, col: 1 }, base, view.draft, coordinatesOf(view));
  const row = m.ok ? m.at.row : line;
  return (
    regionsOf(sheet, view.state.model).find(
      (r) => row >= r.range.top && row <= r.range.bottom + 1,
    ) ?? null
  );
}

/** A column named by a letter, or by a header of the region; the region's headers when neither. */
function columnOf(key: string, region: Region | null): number | RefusalReason {
  const header = region?.columns.find((p) => p.header !== null && folded(p.header) === folded(key));
  if (header !== undefined) return header.col;
  if (LETTERS.test(key.trim())) return columnNumber(key.trim().toUpperCase());
  return {
    code: "column_not_found",
    key,
    headers: (region?.columns ?? []).flatMap((p) => (p.header === null ? [] : [p.header])),
  };
}

function rowValues(
  values: readonly Readonly<Record<string, ValueInput>>[],
  region: Region | null,
): Record<number, ValueInput>[] | RefusalReason {
  const out: Record<number, ValueInput>[] = [];
  for (const v of values) {
    const row: Record<number, ValueInput> = {};
    for (const [k, value] of Object.entries(v)) {
      const col = columnOf(k, region);
      if (typeof col !== "number") return col;
      row[col] = value;
    }
    out.push(row);
  }
  return out;
}

const oneSide = (field: string): OpsParsed =>
  failed(bad(field, "give exactly one of after and before", "after or before"));

function insertRows(
  view: SheetView,
  sheet: SheetKey,
  base: DraftRev,
  rows: NonNullable<SheetInsertInput["rows"]>,
): OpsParsed {
  const { after, before } = rows;
  const at = after !== undefined && before === undefined ? after + 1 : before;
  if (at === undefined || (after !== undefined && before !== undefined)) return oneSide("rows");
  const region = regionNear(view, sheet, Math.max(1, at - 1), base);
  const values = rows.values === undefined ? undefined : rowValues(rows.values, region);
  if (values !== undefined && !Array.isArray(values)) return failed(values);
  const op: InsertLines = {
    op: "insert",
    sheet,
    axis: "rows",
    before: at,
    count: rows.count ?? values?.length ?? 1,
    ...(values === undefined ? {} : { values }),
  };
  const sent = `rows ${after === undefined ? `before ${at}` : `after ${after}`} in draft ${base}`;
  return { ok: true, ops: [op], sent: [{ sent, guard: "base_only" }], notes: [] };
}

function insertColumns(
  view: SheetView,
  sheet: SheetKey,
  base: DraftRev,
  cols: NonNullable<SheetInsertInput["columns"]>,
): OpsParsed {
  const { after, before } = cols;
  const key = after ?? before;
  if (key === undefined || (after !== undefined && before !== undefined)) return oneSide("columns");
  const named = columnOf(key, regionNear(view, sheet, 1, base));
  if (typeof named !== "number") return failed(named);
  const op: InsertLines = {
    op: "insert",
    sheet,
    axis: "cols",
    before: after !== undefined ? named + 1 : named,
    count: cols.count ?? 1,
    ...(cols.header === undefined ? {} : { header: cols.header }),
    ...(cols.formula === undefined ? {} : { formula: cols.formula }),
    ...(cols.numberFormat === undefined ? {} : { numberFormat: cols.numberFormat }),
  };
  const sent = `columns ${after !== undefined ? "after" : "before"} ${key} in draft ${base}`;
  return { ok: true, ops: [op], sent: [{ sent, guard: "base_only" }], notes: [] };
}

export function insertOp(view: SheetView, input: SheetInsertInput): OpsParsed {
  const base = input.base as DraftRev;
  const sheet = sheetNamed(view, input.sheet, base);
  if (typeof sheet !== "number") return failed(sheet);
  const { rows, columns } = input;
  if (rows !== undefined && columns === undefined) return insertRows(view, sheet, base, rows);
  if (columns !== undefined && rows === undefined) return insertColumns(view, sheet, base, columns);
  return failed(bad("", "an insert takes exactly one of rows and columns", "rows or columns"));
}

function spanOf(at: number | string, axis: "rows" | "cols"): readonly [number, number] | null {
  if (typeof at === "number") return [at, at];
  const parts = at.split(/[-:]/u).map((p) => p.trim());
  const line = (p: string): number =>
    axis === "rows" ? Number(p) : LETTERS.test(p) ? columnNumber(p.toUpperCase()) : Number.NaN;
  const [a, b] = [line(parts[0] ?? ""), line(parts[1] ?? parts[0] ?? "")];
  return Number.isInteger(a) && Number.isInteger(b) && a >= 1 && b >= a ? [a, b] : null;
}

function deleteSpans(
  items: SheetDeleteInput["rows"] | SheetDeleteInput["columns"],
  axis: "rows" | "cols",
): DeleteLines["spans"] | RefusalReason {
  const field = axis === "rows" ? "rows" : "columns";
  const spans: DeleteLines["spans"][number][] = [];
  for (const [i, item] of (items ?? []).entries()) {
    const span = spanOf(item.at, axis);
    if (span === null)
      return bad(
        `${field}[${i}].at`,
        `"${String(item.at)}" names no ${field}`,
        axis === "rows" ? '140 or "140-141"' : "F",
      );
    const n = span[1] - span[0] + 1;
    const expect = typeof item.expect === "string" ? [item.expect] : [...item.expect];
    if (expect.length !== n)
      return bad(
        `${field}[${i}].expect`,
        `${n} ${field} need ${n} labels, one per line; got ${expect.length}`,
        axis === "rows" ? "each row's label, in order" : "each column's header, in order",
      );
    spans.push({ first: span[0], last: span[1], expect });
  }
  return spans;
}

export function deleteOp(view: SheetView, input: SheetDeleteInput): OpsParsed {
  const base = input.base as DraftRev;
  const sheet = sheetNamed(view, input.sheet, base);
  if (typeof sheet !== "number") return failed(sheet);
  if (input.rows === undefined && input.columns === undefined)
    return failed(bad("", "a delete takes rows or columns", "rows or columns"));
  const ops: DeleteLines[] = [];
  const out: { sent: string; guard: "expect" }[] = [];
  for (const axis of ["rows", "cols"] as const) {
    const items = axis === "rows" ? input.rows : input.columns;
    if (items === undefined) continue;
    const spans = deleteSpans(items, axis);
    if (!Array.isArray(spans)) return failed(spans as RefusalReason);
    ops.push({ op: "delete", sheet, axis, spans });
    const names = spans.map((s) =>
      axis === "rows"
        ? `${s.first}${s.last > s.first ? `-${s.last}` : ""}`
        : columnLetters(s.first),
    );
    out.push({
      sent: `${axis === "rows" ? "rows" : "columns"} ${names.join(", ")} in draft ${base}`,
      guard: "expect",
    });
  }
  return { ok: true, ops, sent: out, notes: [] };
}

const VERBS = ["add", "rename", "move", "delete", "hide", "unhide", "open"] as const;

/**
 * The names an earlier op of the same call gave: a sheet renamed, a sheet added under the key Excel's rule gives it,
 * one above the largest (core/sheet-write/book.ts), as the ops apply in the order sent. The last sheet, which an add
 * with no `after` follows, is the call's last so far.
 */
interface CallNames {
  readonly given: Map<string, SheetKey>;
  last: SheetKey | null;
  top: number;
}

function tabOp(
  view: SheetView,
  item: TabItem,
  i: number,
  base: DraftRev,
  names: CallNames,
): TabOp | RefusalReason {
  const verbs = VERBS.filter((v) => item[v] !== undefined);
  const [verb, ...more] = verbs;
  if (verb === undefined || more.length > 0)
    return bad(
      `ops[${i}]`,
      "each op takes exactly one of add, rename, move, delete, hide, unhide and open",
      "one verb",
    );
  const name = item[verb] ?? "";
  const keyOf = (n: string): SheetKey | RefusalReason =>
    names.given.get(n.toLowerCase()) ?? sheetNamed(view, n, base);
  const afterOf = (): SheetKey | null | RefusalReason => {
    if (item.after === undefined) return names.last;
    return item.after === "" ? null : keyOf(item.after);
  };
  if (verb === "add") {
    const after = afterOf();
    if (after !== null && typeof after !== "number") return after;
    const key = ++names.top as SheetKey;
    names.given.set(name.toLowerCase(), key);
    if (after === names.last) names.last = key;
    return { op: "add_sheet", name, after };
  }
  const sheet = keyOf(name);
  if (typeof sheet !== "number") return sheet;
  switch (verb) {
    case "rename":
      if (item.to === undefined) return bad(`ops[${i}].to`, "a rename needs `to`", "the new name");
      names.given.set(item.to.toLowerCase(), sheet);
      return { op: "rename_sheet", sheet, to: item.to };
    case "move": {
      const after = item.after === undefined ? undefined : afterOf();
      if (after === undefined)
        return bad(`ops[${i}].after`, "a move needs `after`", 'a sheet name, or "" for first');
      return after !== null && typeof after !== "number"
        ? after
        : { op: "move_sheet", sheet, after };
    }
    case "delete":
      return item.expect === undefined
        ? bad(
            `ops[${i}].expect`,
            "a delete needs `expect`, the sheet's used range",
            "its used range, such as A1:H40",
          )
        : { op: "delete_sheet", sheet, expectUsed: item.expect };
    case "hide":
      return { op: "hide_sheet", sheet };
    case "unhide":
      return { op: "unhide_sheet", sheet };
    case "open":
      return { op: "open_sheet", sheet };
  }
}

export function tabsOp(view: SheetView, input: SheetTabsInput): OpsParsed {
  const base = input.base as DraftRev;
  const ops: TabOp[] = [];
  const sheets = view.state.model.sheets;
  const names: CallNames = {
    given: new Map(),
    last: sheets.at(-1)?.key ?? null,
    top: Math.max(0, ...sheets.map((x) => x.key)),
  };
  for (const [i, item] of input.ops.entries()) {
    const op = tabOp(view, item, i, base, names);
    if ("code" in op) return failed(op);
    ops.push(op);
  }
  const sent = input.ops.map((o) => ({
    sent: `${VERBS.find((v) => o[v] !== undefined) ?? "?"} ${VERBS.map((v) => o[v]).find((n) => n !== undefined) ?? ""} in draft ${base}`,
    guard: o.delete !== undefined ? ("expect" as const) : ("base_only" as const),
  }));
  return { ok: true, ops, sent, notes: [] as SheetReceiptNote[] };
}
