// A save's writes: its edits as the workbook tools' calls, in one turn, every call at the folder's own draft. Sheets
// are added and renamed first; then each sheet's cells, fills, looks and notes, and charts; then rows and columns
// inserted and deleted; sheets deleted last. The cells and notes of the lines an insert adds go after it (again.ts).
// The calls go as few core batches (whole.ts); sendAll sends calls one by one: a refusal that names one line drops
// that line, with its reason, and the rest of the call goes again (sendAll says when one that names none splits it).
import type { RefusalReason, Refused, SheetApplied } from "@agentic-office/contracts";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import {
  columnLetters,
  parseA1,
  type Area,
  type DraftRev,
  type FileId,
  type RangeAt,
  type SheetKey,
  type SheetOp,
} from "@agentic-office/types";
import {
  CELLS,
  chunks,
  fillWires,
  formatCalls,
  item,
  lineOp,
  goesLate,
  newLine,
  opNamed,
  readsSheet,
  withLooks,
  type Call,
  type Item,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import type { SheetTurn } from "./engine.ts";

export interface Sent {
  readonly applied: readonly {
    readonly edits: readonly SheetEdit[];
    readonly result: SheetApplied;
  }[];
  readonly refused: readonly { readonly edit: SheetEdit; readonly reason: RefusalReason }[];
  /** What the save did to its writes that the receipt says: a formula written again after the inserts. */
  readonly said: readonly string[];
  /** The lines that asked for what the workbook held already, so no call wrote them. */
  readonly same: readonly SheetEdit[];
}

const CHARTS = 20;

function cellItem(e: Extract<SheetEdit, { kind: "set" }>): Item {
  return item(e, "cells", {
    at: e.at,
    value: e.value,
    ...(e.expect === null ? {} : { expect: e.expect }),
    ...(e.departure ? { departure: true } : {}),
  });
}

const fillItems =
  (model: WorkbookModel) =>
  (e: Extract<SheetEdit, { kind: "fill" }>): Item[] =>
    fillWires(model, e.sheet, e.range, e.formula, CELLS).map((f) =>
      item(e, "fills", { ...f.wire }, f.cells),
    );

/** A chart's deletes last and from its highest number down, so each number still names its chart. */
const chartRank = (i: Item): number => {
  const w = i.wire;
  return typeof w["delete"] === "number" ? 1_000 - w["delete"] : 0;
};

/**
 * A sheet's moved, grown, removed and new rules as format ops in one batch at the folder's draft, each made by the
 * sheet's key once the sheets the save adds are made: a new sheet's list goes on it too.
 */
export function ruleCalls(sheet: string, edits: readonly SheetEdit[]): Call[] {
  const items = edits.flatMap((e): Item[] => {
    if (e.kind !== "rule") return [];
    const keyed = (key: SheetKey): SheetOp => {
      const at = (a: Area): RangeAt => ({ ...a, sheet: key });
      const rule = {
        kind: e.rule.kind,
        sheet: key,
        from: e.rule.from.map(at),
        to: e.rule.to.map(at),
        ...(e.rule.list === undefined ? {} : { list: e.rule.list }),
      };
      return { op: "format", targets: [], rules: [rule] };
    };
    return [{ ...item(e, "ops", {}), keyed }];
  });
  return items.length === 0 ? [] : [{ tool: "batch", sheet, items }];
}

/** A sheet of the layout's inserts and deletes as one batch: the core plans line ops of a batch at its base. */
function batchCall(model: WorkbookModel, s: SheetModel, edits: readonly SheetEdit[]): Call[] {
  const items = edits.flatMap((e): Item[] => {
    const op = lineOp(model, s, e, edits);
    return op === null ? [] : [{ ...item(e, "ops", {}), op }];
  });
  return items.length === 0 ? [] : [{ tool: "batch", sheet: s.name, items }];
}

function structureCalls(model: WorkbookModel, sheet: string, edits: readonly SheetEdit[]): Call[] {
  const s = model.sheets.find((x) => x.name === sheet);
  if (s !== undefined) return batchCall(model, s, edits);
  const label = (): string => "";
  return edits.flatMap((e): Call[] => {
    if (e.kind === "insert") {
      const rows = {
        after: e.after,
        count: e.count,
        ...(e.values === null ? {} : { values: e.values }),
      };
      const cols = {
        ...(e.after === 0 ? { before: "A" } : { after: columnLetters(e.after) }),
        count: e.count,
        ...(e.header === null ? {} : { header: e.header }),
        ...(e.formula === null ? {} : { formula: e.formula }),
        ...(e.numberFormat === null ? {} : { numberFormat: e.numberFormat }),
      };
      const wire = e.axis === "rows" ? { rows } : { columns: cols };
      return [{ tool: "sheet.insert", sheet, items: [item(e, "insert", wire)] }];
    }
    if (e.kind !== "delete") return [];
    const lines = Array.from({ length: e.last - e.first + 1 }, (_, k) => e.first + k);
    const wire =
      e.axis === "rows"
        ? {
            rows: [
              {
                at: e.first === e.last ? e.first : `${e.first}-${e.last}`,
                expect: lines.map(label),
              },
            ],
          }
        : { columns: lines.map((n) => ({ at: columnLetters(n), expect: label() })) };
    return [{ tool: "sheet.delete", sheet, items: [item(e, "delete", wire)] }];
  });
}

/** Every call of the save, in the order they go. */
export function callsOf(model: WorkbookModel, edits: readonly SheetEdit[]): Call[] {
  const tabs = edits.filter((e) => e.kind === "tab");
  const early = tabs.filter((e) => e.kind === "tab" && e.item.delete === undefined);
  const late = tabs.filter((e) => e.kind === "tab" && e.item.delete !== undefined);
  const sheets = [...new Set(edits.flatMap((e) => (e.kind === "tab" ? [] : [e.sheet])))];
  const of = <K extends SheetEdit["kind"]>(
    sheet: string,
    kind: K,
  ): Extract<SheetEdit, { kind: K }>[] =>
    edits.filter(
      (e): e is Extract<SheetEdit, { kind: K }> =>
        e.kind === kind && "sheet" in e && e.sheet === sheet,
    );
  const tabCall = (xs: readonly SheetEdit[]): Call[] =>
    xs.length === 0
      ? []
      : [
          {
            tool: "sheet.tabs",
            sheet: null,
            items: xs.map((e) => item(e, "ops", e.kind === "tab" ? { ...e.item } : {})),
          },
        ];
  // Rules move first: a fill below a rule grows it, and the rule's line then names areas the file no longer holds.
  const perSheet = sheets.flatMap((sheet) => [
    ...ruleCalls(sheet, of(sheet, "rule").filter((e) => !goesLate(e))),
    ...chunks(
      "sheet.set",
      sheet,
      of(sheet, "set")
        .filter((e) => !newLine(e))
        .map(cellItem),
      CELLS,
    ),
    ...chunks("sheet.fill", sheet, of(sheet, "fill").flatMap(fillItems(model)), CELLS),
    ...formatCalls(
      model,
      sheet,
      edits.filter((e) => e.kind !== "tab" && e.sheet === sheet && !goesLate(e)),
    ),
    ...chunks(
      "sheet.chart",
      sheet,
      of(sheet, "chart")
        .map((e) => ({
          ...item(e, "charts", { ...e.item }),
          ...(e.look === undefined ? {} : { look: e.look }),
        }))
        .toSorted((a, b) => chartRank(a) - chartRank(b)),
      CELLS,
      CHARTS,
    ),
  ]);
  const structure = sheets.flatMap((sheet) =>
    structureCalls(
      model,
      sheet,
      edits.filter((e) => e.kind !== "tab" && e.sheet === sheet),
    ),
  );
  return [...tabCall(early), ...perSheet, ...structure, ...tabCall(late)];
}

/** A call's wire input at draft `base`. */
export function inputOf(c: Call, base: number): Record<string, unknown> {
  const input: Record<string, unknown> = { base, ...(c.sheet === null ? {} : { sheet: c.sheet }) };
  for (const i of c.items) {
    if (i.field === "view" || i.field === "insert" || i.field === "delete")
      Object.assign(input, i.wire);
    else input[i.field] = [...((input[i.field] as unknown[] | undefined) ?? []), i.wire];
  }
  return input;
}

const SHEET = /^(?:'((?:[^']|'')+)'|([^!]+))!/u;
const bare = (at: string): string => at.replace(SHEET, "").replaceAll("$", "");

/** The cell or range a refusal is about, as the core names it; null when it names none. */
function about(r: RefusalReason): string | null {
  if (r.code === "fill_would_overwrite") return r.cells[0]?.at ?? null;
  if ("at" in r && typeof r.at === "string") return r.at;
  return "range" in r && typeof r.range === "string" ? r.range : null;
}

/** The sheet of the cell a refusal is about, where it names one: `'Night shift'!C3` is on Night shift. */
export function sheetNamed(r: RefusalReason): string | null {
  const m = SHEET.exec(about(r) ?? "");
  return m === null ? null : (m[1]?.replaceAll("''", "'") ?? m[2] ?? null);
}

/**
 * The item a refusal names, by its place in the call, by the cell it is about, or by the sheet its formula reads that
 * the book lacks; null when it names none.
 */
export function itemNamed(r: RefusalReason, items: readonly Item[]): number | null {
  if (items.length === 1) return 0;
  if (r.code === "sheet_not_found") {
    const k = items.findIndex((x) => readsSheet(x, r.sheet));
    return k < 0 ? null : k;
  }
  if (r.code === "invalid_input") {
    const m = /^(\w+)\[(\d+)\]/u.exec(r.issues[0]?.path ?? "");
    if (m === null) return null;
    const same = items.flatMap((x, k) => (x.field === m[1] ? [k] : []));
    return same[Number(m[2])] ?? null;
  }
  const named = about(r);
  if (named === null) return null;
  const cell = parseA1(bare(named).split(":")[0] ?? "");
  if (!cell.ok) return null;
  const k = items.findIndex((x) => {
    const at = x.wire["at"] ?? x.wire["range"];
    const p = typeof at === "string" ? parseA1(at) : null;
    const a = p?.ok === true ? p.range : null;
    return (
      a !== null &&
      cell.range.top >= a.top &&
      cell.range.top <= a.bottom &&
      cell.range.left >= a.left &&
      cell.range.left <= a.right
    );
  });
  return k < 0 ? null : k;
}

const TAB_VERBS = ["rename", "move", "delete", "hide", "unhide", "after"] as const;

/**
 * The sheet op a refusal of book.md's sheet ops is about, which it names by a sheet and no place: the last op that
 * gives a name no sheet can take, the first that names a sheet the book lacks, the hide or delete of the last sheet
 * shown; null for any other refusal. The call goes again without it, since the ops after it name sheets by what the
 * ops before them in the same call gave.
 */
export function tabNamed(r: RefusalReason, items: readonly Item[]): number | null {
  if (items.length === 1) return 0;
  const is = (x: unknown, name: string): boolean =>
    typeof x === "string" && x.toLowerCase() === name.toLowerCase();
  const k =
    r.code === "sheet_name_invalid"
      ? items.findLastIndex((i) => is(i.wire["add"], r.name) || is(i.wire["to"], r.name))
      : r.code === "sheet_not_found"
        ? items.findIndex((i) => TAB_VERBS.some((v) => is(i.wire[v], r.sheet)))
        : r.code === "last_visible_sheet"
          ? items.findLastIndex((i) => is(i.wire["hide"], r.sheet) || is(i.wire["delete"], r.sheet))
          : -1;
  return k < 0 ? null : k;
}

/**
 * The call's items without the one refused, `k`. The sheet ops after a sheet op refused name the book as it is without
 * it: the sheet a refused rename would have named by its old name, and a sheet placed after one not added after the
 * sheet that one was placed after.
 */
export function without(items: readonly Item[], k: number): Item[] {
  const gone = items[k]?.edit;
  const rest = items.filter((_, j) => j !== k);
  if (gone?.kind !== "tab") return rest;
  const { rename, to, add, after } = gone.item;
  const [name, instead] = rename === undefined ? [add, after] : [to, rename];
  if (name === undefined || instead === undefined) return rest;
  const verbs = rename === undefined ? (["after"] as const) : TAB_VERBS;
  return rest.map((i) => {
    const named = verbs.filter((v) => i.wire[v] === name);
    if (named.length === 0) return i;
    return { ...i, wire: { ...i.wire, ...Object.fromEntries(named.map((v) => [v, instead])) } };
  });
}

/**
 * One call's answer: a write by the tools' wire input, or a batch of core ops at the folder's draft. A chart line's
 * legend and labels, which the wire lacks, go on the ops its call parses to.
 */
async function sendOne(
  t: SheetTurn,
  file: FileId,
  base: number,
  call: Call,
  items: readonly Item[],
): Promise<SheetApplied | Refused> {
  const looks = items.some((i) => i.look !== undefined);
  if (call.tool !== "batch" && !looks)
    return t.s.write(call.tool, inputOf({ ...call, items }, base), t.call());
  let ops = items.flatMap((i) => (i.op === undefined ? [] : [i.op]));
  if (call.tool !== "batch") {
    const parsed = await t.s.parse(call.tool, inputOf({ ...call, items }, base), t.call());
    if ("outcome" in parsed) return parsed;
    ops = withLooks(parsed.ops, items);
  }
  return (await t.s.apply(file, { base: base as DraftRev, ops }, t.call())).result;
}

/** Answers about one line of a call that may name none of its lines: a spilling formula, a call over a limit. */
export const SPLIT: ReadonlySet<string> = new Set([
  "unsupported_in_v1",
  "limit_exceeded",
  "no_change",
]);

/** The item a no_change answer names by its place, when the call holds one list; a lone item always. */
function unchangedNamed(r: RefusalReason, items: readonly Item[]): number | null {
  if (r.code !== "no_change") return null;
  if (items.length === 1) return 0;
  const one = items.every((i) => i.field === items[0]?.field);
  return one && r.index < items.length ? r.index : null;
}

/** The item of a call its refusal is about, by what the core names in one of its kind; null when it names none. */
function lineNamed(tool: Call["tool"], r: RefusalReason, items: readonly Item[]): number | null {
  if (tool !== "batch" && tool !== "sheet.tabs") return itemNamed(r, items);
  const op = opNamed(r as RefusalReason & Record<string, unknown>, items.length);
  return tool === "batch" ? op : (tabNamed(r, items) ?? op);
}

/**
 * Runs each call. A refused one goes again without the line it names; one of SPLIT that names none goes again in
 * halves, down to the line it is about. A line that asks for what the workbook holds already is no change.
 */
export async function sendAll(
  t: SheetTurn,
  file: FileId,
  base: number,
  calls: readonly Call[],
): Promise<Sent> {
  const applied: { edits: SheetEdit[]; result: SheetApplied }[] = [];
  const refused: { edit: SheetEdit; reason: RefusalReason }[] = [];
  const same: SheetEdit[] = [];
  for (const call of calls) {
    const queue: Item[][] = [[...call.items]];
    for (let items = queue.shift(); items !== undefined; items = queue.shift()) {
      const out = await sendOne(t, file, base, call, items);
      if (out.outcome === "applied") {
        applied.push({ edits: items.map((i) => i.edit), result: out });
        continue;
      }
      const unchanged = unchangedNamed(out.reason, items);
      const k = unchanged ?? lineNamed(call.tool, out.reason, items);
      if (k !== null) {
        const gone = items[k];
        if (unchanged === null && gone !== undefined)
          refused.push({ edit: gone.edit, reason: out.reason });
        else if (gone !== undefined) same.push(gone.edit);
        const rest = without(items, k);
        if (rest.length > 0) queue.unshift(rest);
      } else if (call.tool === "batch" || items.length === 1 || !SPLIT.has(out.reason.code))
        refused.push(...items.map((i) => ({ edit: i.edit, reason: out.reason })));
      else {
        const half = Math.ceil(items.length / 2);
        queue.unshift(items.slice(0, half), items.slice(half));
      }
    }
  }
  return { applied, refused, said: [], same };
}
