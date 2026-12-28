// The layout phase of a batch, after its recalculation: the widths and panes its format ops set, and the width every
// value it changed needs and the height its wrapped text needs, written into each sheet's part; the draft read again;
// what changed as the receipt's facts and the effect's layout. Its tables are made before the recalculation. A format op whose cells already were so and whose
// widths and panes change nothing is no_change, as any op that changes nothing is.
import type { RefusalReason, SheetEffect, SheetLayoutFact, SheetReceiptNote } from "@agentic-office/contracts";
import {
  columnLetters,
  MAX_COLS,
  MAX_ROWS,
  quoteSheet,
  type CellAt,
  type FormatCells,
  type PartName,
  type RangeAt,
  type SheetKey,
} from "@agentic-office/types";
import { replaceParts, type PartEdit } from "../../core/opc/index.ts";
import { defaultPrint, laysPages, printPagesOf, repeatedRows } from "../../core/printing/index.ts";
import { lineThrough } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import { panesText } from "../../core/regions/views.ts";
import { narrowColumns } from "../../core/regions/widths.ts";
import { calculatedColumns } from "../../core/sheet-ops/calculated.ts";
import { headingSaid, headingTexts, type HeadingText } from "../../core/sheet-ops/heading-texts.ts";
import type { SheetDraft } from "../../core/sheet-ops/index.ts";
import {
  planLayout,
  samePrint,
  type LayoutAsk,
  type SheetLayoutPlan,
} from "../../core/sheet-ops/layout.ts";
import { applyTables, type TablesDone } from "../../core/sheet-ops/tables.ts";
import { totalsRows, type TotalsAsk, type TotalsRow } from "../../core/sheet-ops/totals-row.ts";
import { layoutEdit } from "../../core/sheet-write/layout.ts";
import { printFact, printWritten } from "./phase-print.ts";
import { freezeThrough, printThrough } from "./views-through.ts";
import {
  readWorkbook,
  type PrintFacts,
  type SheetModel,
  type WorkbookModel,
} from "../../core/sml/index.ts";

export interface LayoutOut {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly facts: readonly SheetLayoutFact[];
  readonly effect: NonNullable<SheetEffect["layout"]>;
  readonly tables: NonNullable<SheetEffect["tables"]>;
}
type Failed = { readonly reason: RefusalReason; readonly index: number | null };
export interface FormatAt {
  readonly op: FormatCells;
  readonly index: number;
}

const fault = (id: string): Failed => ({
  reason: { code: "core_fault", guard: "post_write_check", id },
  index: null,
});

/**
 * A range of the batch's draft where its line ops leave it; null when they deleted a corner. Whole columns stay whole
 * columns, and whole rows whole rows, as an insert moves no line past the sheet's last.
 */
function through(r: RangeAt, changes: readonly HolderChange[]): RangeAt | null {
  const along = (a: number, z: number, axis: "row" | "col"): [number, number] | null => {
    if (a === 1 && z === (axis === "row" ? MAX_ROWS : MAX_COLS)) return [a, z];
    const [first, last] = [lineThrough(a, r.sheet, axis, changes), lineThrough(z, r.sheet, axis, changes)];
    return first === null || last === null ? null : [first, last];
  };
  const [rows, cols] = [along(r.top, r.bottom, "row"), along(r.left, r.right, "col")];
  return rows === null || cols === null
    ? null
    : { sheet: r.sheet, top: rows[0], left: cols[0], bottom: rows[1], right: cols[1] };
}

function askOf(
  ops: readonly FormatAt[],
  changes: readonly HolderChange[],
  shown: readonly CellAt[],
): LayoutAsk {
  return {
    widths: ops.flatMap(({ op }) =>
      op.targets.flatMap((t) => {
        const range = t.width === undefined ? null : through(t.range, changes);
        return range === null || t.width === undefined ? [] : [{ range, width: t.width }];
      }),
    ),
    lines: ops.flatMap(({ op }) =>
      (op.lines ?? []).flatMap((l) => {
        const range = through(l.range, changes);
        return range === null ? [] : [{ ...l, range }];
      }),
    ),
    freezes: ops.flatMap(({ op }) => (op.freeze === undefined ? [] : [freezeThrough(op.freeze, changes)])),
    prints: ops.flatMap(({ op }) => (op.print === undefined ? [] : [printThrough(op.print, changes)])),
    shown,
  };
}

const round = (w: number): number => Math.round(w * 100) / 100;

/** The rows a plan heightens, those with the same change in one fact. */
function heightFacts(p: SheetLayoutPlan, sheet: string): SheetLayoutFact[] {
  const out: Extract<SheetLayoutFact, { fact: "height" }>[] = [];
  for (const r of p.heights ?? []) {
    if (r.by !== undefined) continue;
    const last = out.at(-1);
    if (last !== undefined && last.to === r.to && last.from === r.from)
      out[out.length - 1] = { ...last, rows: [...last.rows, r.row] };
    else out.push({ fact: "height", sheet, rows: [r.row], from: r.from, to: r.to });
  }
  return out;
}

function factsOf(
  plans: readonly SheetLayoutPlan[],
  after: SheetDraft,
  defaults: ReadonlySet<SheetKey>,
): SheetLayoutFact[] {
  return plans.flatMap((p): SheetLayoutFact[] => {
    const sheet = after.model.sheets.find((s) => s.key === p.sheet);
    if (sheet === undefined) return [];
    const hashes = new Map(narrowColumns(after.model, sheet).map((n) => [n.col, n.cells]));
    const out: SheetLayoutFact[] = [];
    for (const c of p.widths) {
      const last = out.at(-1);
      const same =
        last?.fact === "width" &&
        last.from === round(c.from) &&
        last.to === round(c.to) &&
        last.why === c.why &&
        last.cols.split(":").at(-1) === columnLetters(c.col - 1);
      const n = hashes.get(c.col) ?? 0;
      if (same && last.fact === "width") {
        const first = last.cols.split(":")[0] ?? "";
        out[out.length - 1] = {
          ...last,
          cols: `${first}:${columnLetters(c.col)}`,
          hashes: last.hashes + n,
        };
      } else
        out.push({
          fact: "width",
          sheet: sheet.name,
          cols: columnLetters(c.col),
          from: round(c.from),
          to: round(c.to),
          why: c.why,
          hashes: n,
        });
    }
    out.push(...heightFacts(p, sheet.name));
    if (p.frozen !== undefined)
      out.push({
        fact: "frozen",
        sheet: sheet.name,
        from: panesText(p.frozen.from),
        to: panesText(p.frozen.to),
      });
    if (p.print !== undefined)
      out.push({
        fact: "print",
        sheet: sheet.name,
        ...printFact(p.print.from, p.print.to),
        set: defaults.has(p.sheet) ? "default" : "asked",
        ...(p.print.paperChosen === undefined ? {} : { paperChosen: true }),
        ...(p.print.rowsChosen === undefined ? {} : { rowsChosen: true }),
        pages: printPagesOf(after.model, sheet),
      });
    return out;
  });
}

export type TablesFirst = TablesDone & { readonly totals: readonly TotalsRow[]; readonly headings: readonly HeadingText[] };

/** What the receipt says of the tables made, with their headings that were no texts. */
const withHeadings = (facts: TablesDone["facts"], texts: readonly HeadingText[]): TablesDone["facts"] =>
  facts.map((f) => {
    const own = f.fact === "table" ? texts.filter((h) => h.table === f.name).map(headingSaid) : [];
    return own.length === 0 ? f : { ...f, headings: own };
  });

/**
 * The batch's tables, made before its recalculation, their headings as texts and, in a whole save, those of
 * every table that are numbers, the totals row of each table it made or wrote in the last row of,
 * and the formula of each table column it made or wrote whole (`formulas`: its cells, where it leaves them); with none,
 * the book as it is.
 */
export function tablesFirst(
  book: SheetDraft,
  ops: readonly FormatAt[],
  changes: readonly HolderChange[],
  cells: Omit<TotalsAsk, "made"> & { readonly formulas: readonly CellAt[] },
  wholeSave: boolean,
): TablesFirst | Failed {
  const t = applyTables(book, ops, (r) => through(r, changes)) ?? {
    book,
    parts: [],
    facts: [],
    declared: [],
    made: new Set<number>(),
  };
  if ("reason" in t) return t;
  const made = new Set(t.declared.map((d) => d.part));
  const headed = headingTexts(t.book, made, wholeSave);
  if ("code" in headed) return { reason: headed, index: null };
  const totals = totalsRows(headed.book, { ...cells, made });
  if ("code" in totals) return { reason: totals, index: null };
  const c = calculatedColumns(totals.book, made, cells.formulas);
  if (typeof c === "string") return fault(c);
  const parts = [...new Set([...t.parts, ...headed.parts, ...totals.parts, ...c.parts])];
  return { ...t, facts: withHeadings(t.facts, headed.texts), book: c.book, parts, totals: totals.made, headings: headed.texts };
}

/** What the receipt says of a table's new totals row: the formulas that name its columns leave the row out. */
export function totalsNote(book: SheetDraft, { sheet, table, row }: TotalsRow): SheetReceiptNote {
  const name = book.model.sheets.find((s) => s.key === sheet)?.name ?? "";
  return { note: "totals_row", table, at: `${quoteSheet(name)} row ${row}` };
}

/** The first format op that made no table and whose cells, widths and panes already were so. */
function quietOp(
  t: TablesDone,
  ops: readonly FormatAt[],
  quiet: readonly number[],
  changes: readonly HolderChange[],
): Failed | null {
  const o = ops.find(
    (x) =>
      quiet.includes(x.index) &&
      !t.made.has(x.index) &&
      planLayout(t.book.model, askOf([x], changes, [])).length === 0,
  );
  return o === undefined
    ? null
    : { reason: { code: "no_change", index: o.index, why: "already_formatted" }, index: o.index };
}

/** The plans written into each sheet's part, and the draft read again. */
function written(
  start: SheetDraft,
  plans: readonly SheetLayoutPlan[],
): { readonly after: SheetDraft; readonly parts: readonly PartName[] } | Failed {
  const edits: PartEdit[] = [];
  for (const p of plans) {
    const sheet = start.model.sheets.find((s) => s.key === p.sheet);
    if (sheet?.part == null) return fault(`layout: sheet ${String(p.sheet)} has no part`);
    const widths = new Map(p.widths.map((c) => [c.col, c.to]));
    const heights = new Map((p.heights ?? []).map((r) => [r.row, r]));
    const frozen = p.frozen === undefined ? undefined : (p.frozen.to ?? { rows: 0, cols: 0 });
    const hidden = p.hidden ?? [];
    if (widths.size > 0 || heights.size > 0 || hidden.length > 0 || frozen !== undefined)
      edits.push(layoutEdit(start.doc, sheet, widths, frozen, heights, hidden));
  }
  const r = replaceParts(start.doc, edits);
  if (!r.ok) return fault(`layout_write: ${r.refusal.reason}: ${r.refusal.detail}`);
  const read = readWorkbook(r.doc);
  if (!read.ok) return fault(`reread: ${read.refusal.reason}: ${read.refusal.detail}`);
  const laid = { doc: r.doc, model: read.model };
  const printed = printWritten(laid, plans);
  if ("reason" in printed) return printed;
  return { after: printed.after, parts: [...edits.map((e) => e.part), ...printed.parts] };
}

type PrintPlan = NonNullable<SheetLayoutPlan["print"]>;

/** The default print set-up of a sheet the batch filled from nothing; `planned`: what the batch asked of it, if anything. */
function defaultPlan(
  model: WorkbookModel,
  sheet: SheetModel,
  planned: PrintPlan | undefined,
  fresh: (sheet: SheetKey) => boolean,
): PrintPlan {
  const d = defaultPrint(model, sheet, fresh);
  const to: PrintFacts = {
    titleRows: d.titleRows ?? null,
    titleCols: d.titleCols ?? null,
    fitWidth: d.fitWidth ?? true,
    landscape: d.landscape ?? false,
    page: { ...sheet.print.page, ...d.page },
  };
  const chosen = sheet.print.page.paper === null || planned?.paperChosen === true;
  return { from: sheet.print, to, ...(chosen ? { paperChosen: true } : {}) };
}

/** The set-up the batch asked of a sheet it filled from nothing, with a header repeated where its table prints past one page. */
function headerPlan(model: WorkbookModel, sheet: SheetModel, planned: PrintPlan | undefined): PrintPlan {
  const was = planned ?? { from: sheet.print, to: sheet.print };
  const rows = repeatedRows(model, sheet);
  return rows === null ? was : { ...was, to: { ...sheet.print, titleRows: rows }, rowsChosen: true };
}

/**
 * The print set-up the tools choose for each sheet the batch filled from nothing: the default, or, where the batch asked
 * for a set-up that names no repeated rows, its header's; computed on the widths the batch left, written, and planned
 * beside the batch's own plan for the sheet.
 */
function defaulted(
  book: SheetDraft,
  plans: readonly SheetLayoutPlan[],
  ask: { readonly ops: readonly FormatAt[]; readonly shown: readonly CellAt[] },
  { takes, fresh }: Pick<Parameters<typeof layoutPhase>[5], "takes" | "fresh">,
):
  | {
      after: SheetDraft;
      parts: readonly PartName[];
      plans: SheetLayoutPlan[];
      defaults: Set<SheetKey>;
    }
  | Failed {
  const prints = ask.ops.flatMap(({ op }) => (op.print === undefined ? [] : [op.print]));
  const asked = new Set(prints.filter(laysPages).map((p) => p.sheet));
  const rowsNamed = new Set(prints.filter((p) => p.titleRows !== undefined).map((p) => p.sheet));
  const defaults = new Set<SheetKey>();
  const extra: SheetLayoutPlan[] = [];
  for (const key of new Set(ask.shown.map((c) => c.sheet))) {
    const sheet = book.model.sheets.find((s) => s.key === key);
    if (sheet === undefined || rowsNamed.has(key) || !takes(key)) continue;
    const planned = plans.find((p) => p.sheet === key)?.print;
    const print = asked.has(key)
      ? headerPlan(book.model, sheet, planned)
      : defaultPlan(book.model, sheet, planned, fresh);
    if (samePrint(sheet.print, print.to)) continue;
    if (!asked.has(key)) defaults.add(key);
    extra.push({ sheet: key, widths: [], print });
  }
  const merged: SheetLayoutPlan[] = [
    ...plans.map((p): SheetLayoutPlan => {
      const print = extra.find((x) => x.sheet === p.sheet)?.print;
      return print === undefined ? p : { ...p, print };
    }),
    ...extra.filter((x) => !plans.some((p) => p.sheet === x.sheet)),
  ];
  if (extra.length === 0) return { after: book, parts: [], plans: merged, defaults };
  const printed = printWritten(book, extra);
  if ("reason" in printed) return printed;
  return { after: printed.after, parts: printed.parts, plans: merged, defaults };
}

/**
 * Phase 8, on the book recalculated with the tables `t` made: `ops` are the batch's format ops, `shown` every cell
 * whose value or format it changed, where it leaves them; `widenText`: DocPolicy.widenCutText; `keepWidths`:
 * DocPolicy.onlyAskedLayout.
 */
export function layoutPhase(
  t: TablesDone,
  ops: readonly FormatAt[],
  quiet: readonly number[],
  changes: readonly HolderChange[],
  shown: readonly CellAt[],
  host: {
    readonly takes: (sheet: SheetKey) => boolean;
    readonly fresh: (sheet: SheetKey) => boolean;
    readonly widenText: boolean;
    readonly keepWidths: boolean;
  },
): LayoutOut | Failed {
  const idle = quietOp(t, ops, quiet, changes);
  if (idle !== null) return idle;
  const before = { parts: t.parts, facts: t.facts, tables: t.declared };
  const ask = { ...askOf(ops, changes, shown), widenText: host.widenText, keepWidths: host.keepWidths, fresh: host.fresh };
  const asked = planLayout(t.book.model, ask);
  const w = asked.length === 0 ? { after: t.book, parts: [] } : written(t.book, asked);
  if ("reason" in w) return w;
  const d = defaulted(w.after, asked, { ops, shown }, host);
  if ("reason" in d) return d;
  if (d.plans.length === 0) return { book: t.book, ...before, effect: [] };
  return {
    book: d.after,
    parts: [...before.parts, ...w.parts, ...d.parts],
    facts: [...before.facts, ...factsOf(d.plans, d.after, d.defaults)],
    tables: before.tables,
    effect: d.plans.map((p) => ({
      sheet: p.sheet,
      widths: p.widths.map((c) => ({ col: c.col, width: c.to })),
      ...(p.heights === undefined
        ? {}
        : { heights: p.heights.map((r) => ({ row: r.row, height: r.to })) }),
      ...(p.hidden === undefined ? {} : { hidden: p.hidden }),
      ...(p.frozen === undefined ? {} : { frozen: p.frozen.to }),
      ...(p.print === undefined ? {} : { print: p.print.to }),
    })),
  };
}
