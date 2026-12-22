// The wire input of a call whose base is older than the draft, as the current draft names it: what a corrected call is
// made from. Each item's address is mapped forward, its formulas and expect moved, the call's sheet named by its
// current name, and base set to the draft. An item named by labels keeps its labels, which name the same row in any
// draft. Null when the call names a line deleted since base: such a call has no corrected form.
import {
  columnLetters,
  formatA1,
  type CellAt,
  type Expect,
  type RangeAt,
  type SheetKey,
  type SheetOp,
} from "@agentic-office/types";
import { mapForward, mapRangeForward } from "../../core/refs/map.ts";
import { forwardExpect, forwardValue, type Forward } from "./forward.ts";
import { a1, sheetNamed } from "./names.ts";
import type { Mapping } from "./resolve.ts";
import type { SheetCall } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);
const listOf = (v: unknown): unknown[] => (Array.isArray(v) ? (v as unknown[]) : []);
const area = (r: RangeAt) => ({ top: r.top, left: r.left, bottom: r.bottom, right: r.right });
const cellRange = (c: CellAt): RangeAt => ({
  sheet: c.sheet,
  top: c.row,
  left: c.col,
  bottom: c.row,
  right: c.col,
});

class Gone extends Error {}

function mapped(m: Mapping, r: RangeAt): RangeAt {
  if (m.added.has(r.sheet)) return r;
  const x = mapRangeForward(r, m.base, m.view.draft, m.history);
  if (!x.ok) throw new Gone();
  return x.range;
}

/** The address text as sent, at its new place: with the sheet's current name when the model named one. */
function placed(m: Mapping, sent: unknown, r: RangeAt): string {
  const now = mapped(m, r);
  return typeof sent === "string" && sent.includes("!")
    ? a1(m.view, now.sheet, area(now))
    : formatA1(area(now), null);
}

/** A wire value, its formulas moved; a formula that reads a deleted line has no corrected form. */
function value(f: Forward, host: SheetKey, v: unknown): unknown {
  const r = forwardValue(f, host, v);
  if (r === null) throw new Gone();
  return r.value;
}

function line(m: Mapping, sheet: SheetKey, axis: "rows" | "cols", n: number): number {
  if (m.added.has(sheet)) return n;
  const at: CellAt = axis === "rows" ? { sheet, row: n, col: 1 } : { sheet, row: 1, col: n };
  const r = mapForward(at, m.base, m.view.draft, m.history);
  if (!r.ok) throw new Gone();
  return axis === "rows" ? r.at.row : r.at.col;
}

/** A column key that is the base column's letter, as the current draft letters it; a header stays. */
function columnKey(m: Mapping, sheet: SheetKey, key: unknown, col: number): unknown {
  return typeof key === "string" && key.toUpperCase() === columnLetters(col)
    ? columnLetters(line(m, sheet, "cols", col))
    : key;
}

type Op<K extends SheetOp["op"]> = Extract<SheetOp, { op: K }>;
type Rewrite = (item: Input, k: number) => Input;

function items(input: Input, list: string, edit: Rewrite): Input {
  return { ...input, [list]: listOf(input[list]).map((x, k) => (isRecord(x) ? edit(x, k) : x)) };
}

function setCells(m: Mapping, f: Forward, op: Op<"set_cells">): Rewrite {
  return (x, k) => {
    const it = op.items[k];
    if (it === undefined) return x;
    const host = it.at.sheet;
    const out: Record<string, unknown> = { ...x };
    if (typeof x["at"] === "string") out["at"] = placed(m, x["at"], it.at);
    if ("value" in x) out["value"] = value(f, host, x["value"]);
    if ("values" in x) out["values"] = listOf(x["values"]).map((row) => value(f, host, row));
    if ("expect" in x) out["expect"] = forwardExpect(f, host, x["expect"] as Expect);
    return out;
  };
}

function fills(m: Mapping, f: Forward, op: Op<"fill">): Rewrite {
  return (x, k) => {
    const it = op.fills[k];
    if (it === undefined) return x;
    const host = it.range.sheet;
    const out: Record<string, unknown> = { ...x, range: placed(m, x["range"], it.range) };
    if ("formula" in x) out["formula"] = value(f, host, x["formula"]);
    if ("expect" in x) out["expect"] = forwardExpect(f, host, x["expect"] as Expect);
    if (it.like !== undefined) out["like"] = placed(m, x["like"], cellRange(it.like));
    const over = it.overwrites;
    if (over !== undefined)
      out["overwrites"] = listOf(x["overwrites"]).map((o, j) => {
        const c = over[j];
        return c === undefined ? o : placed(m, o, cellRange(c));
      });
    return out;
  };
}

function format(m: Mapping, op: Op<"format">): Rewrite {
  return (x, k) => {
    const t = op.targets[k];
    if (t === undefined) return x;
    const out: Record<string, unknown> = { ...x, range: placed(m, x["range"], t.range) };
    if ("like" in t) out["like"] = placed(m, x["like"], cellRange(t.like));
    return out;
  };
}

function insert(m: Mapping, f: Forward, input: Input, op: Op<"insert">): Input {
  if (op.axis === "rows" && isRecord(input["rows"])) {
    const rows = input["rows"];
    const before = line(m, op.sheet, "rows", op.before);
    const at = "after" in rows ? { after: before - 1 } : { before };
    const values = listOf(rows["values"]).map((v) =>
      isRecord(v)
        ? Object.fromEntries(Object.entries(v).map(([c, x]) => [c, value(f, op.sheet, x)]))
        : v,
    );
    return { ...input, rows: { ...rows, ...at, ...("values" in rows ? { values } : {}) } };
  }
  if (!isRecord(input["columns"])) return input;
  const cols = input["columns"];
  const side = "after" in cols ? "after" : "before";
  const col = side === "after" ? op.before - 1 : op.before;
  const out: Record<string, unknown> = {
    ...cols,
    [side]: columnKey(m, op.sheet, cols[side], col),
  };
  if ("formula" in cols) out["formula"] = value(f, op.sheet, cols["formula"]);
  return { ...input, columns: out };
}

/** A delete's item, one span each: a row number, "140-141", a column letter or "F:G", at its lines now. */
function remove(m: Mapping, input: Input, op: Op<"delete">): Input {
  const rows = op.axis === "rows";
  return items(input, rows ? "rows" : "columns", (x, k) => {
    const s = op.spans[k];
    if (s === undefined) return x;
    const [first, last] = [line(m, op.sheet, op.axis, s.first), line(m, op.sheet, op.axis, s.last)];
    if (rows && typeof x["at"] === "number") return { ...x, at: first };
    const name = (n: number): string => (rows ? String(n) : columnLetters(n));
    const at = first === last ? name(first) : `${name(first)}${rows ? "-" : ":"}${name(last)}`;
    return { ...x, at };
  });
}

function opInput(m: Mapping, f: Forward, input: Input, op: SheetOp): Input {
  switch (op.op) {
    case "set_cells":
      return items(input, "cells", setCells(m, f, op));
    case "fill":
      return items(input, "fills", fills(m, f, op));
    case "format":
      return input["targets"] === undefined ? input : items(input, "targets", format(m, op));
    case "insert":
      return insert(m, f, input, op);
    case "delete":
      return remove(m, input, op);
    // A join is an op of a save's, which no call of a tool sends.
    case "join_rows":
    case "add_sheet":
    case "rename_sheet":
    case "move_sheet":
    case "delete_sheet":
    case "hide_sheet":
    case "unhide_sheet":
    case "open_sheet":
    // A chart call's ranges stay as sent: its refusals name charts and ranges, and give no corrected call.
    case "add_chart":
    case "edit_chart":
    case "delete_chart":
    case "set_notes":
    case "sort_rows":
      return input;
  }
}

/** The call's own `sheet` by its name in the current draft. */
function sheetNow(m: Mapping, input: Input): Input {
  const name = input["sheet"];
  if (typeof name !== "string") return input;
  const key = sheetNamed(m.view, name, m.base);
  if (typeof key !== "number") return input;
  const now = m.view.state.model.sheets.find((s) => s.key === key)?.name;
  return now === undefined ? input : { ...input, sheet: now };
}

export function wireAt(m: Mapping, call: SheetCall, input: Input): Input | null {
  const f: Forward = { view: m.view, base: m.base };
  try {
    let out = sheetNow(m, input);
    for (const op of call.batch.ops) out = opInput(m, f, out, op);
    return { ...out, base: m.view.draft };
  } catch (e) {
    if (e instanceof Gone) return null;
    throw e;
  }
}
