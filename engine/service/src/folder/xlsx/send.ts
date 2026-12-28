// A save's writes: its edits as the workbook tools' calls, in one turn, every call at the folder's own draft. Sheets
// are added and renamed first; then each sheet's cells, fills, looks and notes, and charts; then rows and columns
// inserted and deleted; sheets deleted last. The cells and notes of the lines an insert adds go after it (again.ts).
// The calls go as few core batches (whole.ts); sendAlone sends one by itself: the line a refusal is about is dropped,
// with its reason, and the rest of the call goes again (named.ts).
import type { RefusalReason, Refused, SheetApplied } from "@agentic-office/contracts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import {
  columnLetters,
  MAX_COLS,
  MAX_ROWS,
  type Area,
  type DraftRev,
  type RangeAt,
  type SheetKey,
  type SheetOp,
} from "@agentic-office/types";
import {
  CELLS,
  chunks,
  copyCall,
  fillWires,
  formatCalls,
  item,
  lineOp,
  goesLate,
  isCopy,
  newLine,
  saysMore,
  withMore,
  type Call,
  type Item,
  type SheetEdit,
  type Span,
} from "../../ao/xlsx/index.ts";
import { writing } from "./being-written.ts";
import type { SheetTurn } from "./turn.ts";
import { appliedEdits } from "./apart.ts";
import { divided, lineNamed, unchangedNamed } from "./named.ts";

export interface Sent {
  readonly applied: readonly {
    readonly edits: readonly SheetEdit[];
    /** Those of them whose rows went in without their cells, which go after (apart.ts). */
    readonly apart?: readonly SheetEdit[];
    readonly result: SheetApplied;
  }[];
  readonly refused: readonly { readonly edit: SheetEdit; readonly reason: RefusalReason }[];
  /** What the save did to its writes that the receipt says: a formula written again after the inserts. */
  readonly said: readonly string[];
  /** The lines that asked for what the workbook held already, so no call wrote them. */
  readonly same: readonly SheetEdit[];
}

/** When a pass over the book may start, and its time. */
export interface Pace {
  go(): boolean;
  time<T>(work: () => Promise<T>): Promise<T>;
}
export const ALWAYS: Pace = { go: () => true, time: (work) => work() };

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
export const ruleCalls = (sheet: string, edits: readonly SheetEdit[]): Call[] => ruleCall(sheet, edits.filter((e) => !isMerge(e)));

/** Its merges by themselves, after the cells the save writes: a merge is held against what those hold then. */
export const mergeCalls = (sheet: string, edits: readonly SheetEdit[]): Call[] => ruleCall(sheet, edits.filter(isMerge));

const isMerge = (e: SheetEdit): boolean => e.kind === "rule" && e.rule.kind === "merge";

function ruleCall(sheet: string, edits: readonly SheetEdit[]): Call[] {
  const items = edits.flatMap((e): Item[] => {
    if (e.kind !== "rule") return [];
    const keyed = (key: SheetKey): SheetOp => {
      const at = (a: Area): RangeAt => ({ ...a, sheet: key });
      const rule = {
        kind: e.rule.kind,
        sheet: key,
        from: e.rule.from.map(at),
        ...(e.rule.nth === undefined ? {} : { nth: e.rule.nth }),
        to: e.rule.to.map(at),
        ...(e.rule.list === undefined ? {} : { list: e.rule.list }),
        ...(e.rule.takes === undefined ? {} : { takes: e.rule.takes }),
        ...(e.rule.says === undefined ? {} : { says: e.rule.says }),
        ...(e.rule.make === undefined ? {} : { make: e.rule.make }),
        ...(e.rule.first === undefined ? {} : { first: e.rule.first }),
      };
      return { op: "format", targets: [], rules: [rule] };
    };
    return [{ ...item(e, "ops", {}), keyed }];
  });
  return items.length === 0 ? [] : [{ tool: "batch", sheet, items }];
}

/** The heights and the hiding asked of a sheet's whole rows and columns, a format op each, at the folder's draft. */
function lineCalls(sheet: string, edits: readonly SheetEdit[]): Call[] {
  const items = edits.flatMap((e): Item[] => {
    if (e.kind !== "lines") return [];
    const keyed = (key: SheetKey): SheetOp => {
      const at = ({ first, last }: Span): RangeAt =>
        e.axis === "rows"
          ? { sheet: key, top: first, bottom: last, left: 1, right: MAX_COLS }
          : { sheet: key, left: first, right: last, top: 1, bottom: MAX_ROWS };
      return { op: "format", targets: [], lines: e.spans.map((s) => ({ range: at(s), ...e.set })) };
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
  const copies = tabs.filter(isCopy);
  const early = tabs.filter((e) => e.kind === "tab" && e.item.delete === undefined && !isCopy(e));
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
    ...lineCalls(sheet, of(sheet, "lines")),
    ...chunks(
      "sheet.set",
      sheet,
      of(sheet, "set")
        .filter((e) => !newLine(e))
        .map(cellItem),
      CELLS,
    ),
    ...chunks("sheet.fill", sheet, of(sheet, "fill").flatMap(fillItems(model)), CELLS),
    ...mergeCalls(sheet, of(sheet, "rule").filter((e) => !goesLate(e))),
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
  const sorts = sheets.flatMap((sheet): Call[] => {
    const items = of(sheet, "sort").map((e) => ({ ...item(e, "ops", {}), op: e.op }));
    return items.length === 0 ? [] : [{ tool: "batch", sheet, items }];
  });
  return [...copyCall(model, copies), ...tabCall(early), ...perSheet, ...structure, ...tabCall(late), ...sorts];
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

/**
 * One call's answer: a write by the tools' wire input, or a batch of core ops at the folder's draft. What the wire
 * lacks (saysMore) goes on the ops its call parses to.
 */
async function sendOne(
  t: SheetTurn,
  base: number,
  call: Call,
  items: readonly Item[],
): Promise<SheetApplied | Refused> {
  if (call.tool !== "batch" && !saysMore(items))
    return t.s.write(call.tool, inputOf({ ...call, items }, base), t.call());
  let ops = items.flatMap((i) => (i.op === undefined ? [] : [i.op]));
  if (call.tool !== "batch") {
    const parsed = await t.s.parse(call.tool, inputOf({ ...call, items }, base), t.call());
    if ("outcome" in parsed) return parsed;
    ops = withMore(parsed.ops, items);
  }
  return (await t.s.apply(t.file, { base: base as DraftRev, ops }, t.call())).result;
}

/**
 * Runs one call while `pace` lets each pass go. A refused one goes again without the line it is about, or in halves
 * where it names none (divided); a line that asks for what the workbook holds already is no change. `late`: the parts
 * of the call no pass was left for.
 */
export async function sendAlone(
  t: SheetTurn,
  base: number,
  call: Call,
  pace: Pace,
): Promise<{ readonly sent: Sent; readonly late: readonly Call[] }> {
  const applied: Sent["applied"][number][] = [];
  const refused: Sent["refused"][number][] = [];
  const same: SheetEdit[] = [];
  const queue: (readonly Item[])[] = [call.items];
  for (let items = queue.shift(); items !== undefined; items = queue.shift()) {
    const now = items;
    if (!pace.go()) return { sent: { applied, refused, said: [], same }, late: [now, ...queue].map((x) => ({ ...call, items: x })) };
    const out = await pace.time(() =>
      writing(now.map((i) => i.edit), () => sendOne(t, base, call, now)),
    );
    if (out.outcome === "applied") {
      applied.push({ ...appliedEdits(now), result: out });
      continue;
    }
    const unchanged = unchangedNamed(out.reason, now);
    const parts = divided(call, now, unchanged ?? lineNamed(call.tool, out.reason, now), out.reason);
    if (unchanged === null) refused.push(...parts.out.map((i) => ({ edit: i.edit, reason: out.reason })));
    else for (const i of parts.out) same.push(i.edit);
    queue.unshift(...parts.again);
  }
  return { sent: { applied, refused, said: [], same }, late: [] };
}
