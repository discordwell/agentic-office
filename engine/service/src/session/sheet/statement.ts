// The workbook's turn-statement entry and its change card: sheets first, then values, computed from the base and the
// draft, never from the claim. A value in a region's total row is a total; one the receipts declared was set; any
// other formula cell whose value changed was recalculated. A line the turn inserted is one value, at its range with
// "" before, holding what was typed into it, as the card shows "row 187 added". A set cell whose value stayed and
// whose class changed was formatted: the card says what it now looks like.
import type {
  NotDone,
  SheetCard,
  SheetChangedUnit,
  TurnLedger,
} from "@agentic-office/contracts";
import type { SheetOp } from "@agentic-office/types";
import { columnLetters, formatA1, quoteSheet, type CellAt } from "@agentic-office/types";
import { addressOf, keyOf } from "../../core/calc/index.ts";
import { regionsOf } from "../../core/regions/index.ts";
import { columnAt, labelOf, placeOf, sheetOf } from "../../core/sheet-ops/context.ts";
import { classLooks } from "./classes.ts";
import { sheetDiff, type CellChange, type SheetDiff } from "./diff.ts";
import { deletedLines, followedOf, nearPlaceOf } from "./followed.ts";
import { inBase, untrustedAt } from "./turn.ts";
import type { SheetView } from "./types.ts";

const VALUES = 24;
/** A set cell that holds what it held, in another class. */
const formattedOnly = (c: CellChange): boolean =>
  c.why === "set" &&
  c.before.raw === c.after.raw &&
  c.before.formula === c.after.formula &&
  c.before.style !== c.after.style;
/** A value the engine moved whose shown text did not: no change a person sees. */
const shownSame = (c: CellChange): boolean => c.why !== "set" && c.before.shown === c.after.shown;
/** A formula cell the turn left with no value, which the engine did not compute. */
const uncomputed = (d: SheetDiff, c: CellChange): boolean =>
  c.why !== "set" && d.notComputed.includes(c.address);

const CHANGE: Partial<Record<SheetOp["op"], SheetCard["sheets"][number]["change"]>> = {
  add_sheet: "added",
  rename_sheet: "renamed",
  move_sheet: "moved",
  delete_sheet: "deleted",
  hide_sheet: "hidden",
  unhide_sheet: "unhidden",
};

function notDoneOf(ledger: TurnLedger): NotDone[] {
  return [
    ...ledger.openRefusals.map((refusal): NotDone => ({ kind: "refused", refusal })),
    ...ledger.displaced.map((op): NotDone => ({ kind: "displaced", op })),
    ...ledger.unknownCalls.map((call): NotDone => ({ kind: "unknown", call })),
  ];
}

const nameOf = (view: SheetView, op: SheetOp): string => {
  const key = "sheet" in op ? op.sheet : null;
  if (op.op === "add_sheet") return op.name;
  const s = [...view.state.model.sheets, ...view.base.model.sheets].find((x) => x.key === key);
  return s?.name ?? String(key);
};

type Drawn = Extract<SheetOp, { op: "add_chart" | "edit_chart" | "delete_chart" | "set_notes" }>;
const isDrawn = (op: SheetOp): op is Drawn =>
  op.op === "add_chart" ||
  op.op === "edit_chart" ||
  op.op === "delete_chart" ||
  op.op === "set_notes";

/** A chart op's or a notes op's words on its sheet's card row: "a chart added", "2 notes written". */
function drawnWords(op: Drawn): string[] {
  if (op.op === "set_notes") {
    const gone = op.items.filter((n) => n.text === null).length;
    const set = op.items.length - gone;
    return [
      ...(set === 0 ? [] : [`${set === 1 ? "a note" : `${set} notes`} written`]),
      ...(gone === 0 ? [] : [`${gone === 1 ? "a note" : `${gone} notes`} deleted`]),
    ];
  }
  const did = { add_chart: "added", edit_chart: "changed", delete_chart: "deleted" }[op.op];
  return [op.op === "add_chart" ? `a chart ${did}` : `chart ${op.chart} ${did}`];
}

function sheetsOf(view: SheetView, d: SheetDiff): SheetCard["sheets"][number][] {
  const out = new Map<
    string,
    { -readonly [K in keyof SheetCard["sheets"][number]]: SheetCard["sheets"][number][K] }
  >();
  const row = (sheet: string) => {
    const was = out.get(sheet);
    if (was !== undefined) return was;
    const fresh = {
      sheet,
      set: 0,
      formatted: 0,
      recalculated: 0,
      rows: { inserted: 0, deleted: 0 },
      columns: { inserted: 0, deleted: 0 },
      change: null,
      layout: [] as string[],
      deleted: [] as string[],
    };
    out.set(sheet, fresh);
    return fresh;
  };
  for (const l of d.layout) row(l.name).layout = layoutWords(l);
  for (const s of d.structure) {
    const r = row(nameOf(view, s.op));
    const op = s.op;
    if (op.op === "insert") {
      const lines = op.axis === "rows" ? r.rows : r.columns;
      const next = { ...lines, inserted: lines.inserted + op.count };
      if (op.axis === "rows") r.rows = next;
      else r.columns = next;
    } else if (op.op === "delete") {
      const was = view.base.model.sheets.find((x) => x.key === op.sheet);
      r.deleted = was === undefined ? [] : deletedLines(view, was);
      const n = op.spans.reduce((k, x) => k + x.last - x.first + 1, 0);
      const lines = op.axis === "rows" ? r.rows : r.columns;
      const next = { ...lines, deleted: lines.deleted + n };
      if (op.axis === "rows") r.rows = next;
      else r.columns = next;
    } else if (isDrawn(op)) r.layout = [...r.layout, ...drawnWords(op)];
    else if (op.op === "open_sheet") r.layout = [...r.layout, "the workbook opens here"];
    else r.change = CHANGE[op.op] ?? r.change;
  }
  for (const c of d.cells) {
    // A value left for Excel to compute was not recalculated: the card counts it under Not computed.
    if (onInserted(d, c.at) || uncomputed(d, c) || shownSame(c)) continue;
    const r = row(c.address.slice(0, c.address.lastIndexOf("!")).replace(/^'(.*)'$/u, "$1"));
    if (formattedOnly(c)) r.formatted += 1;
    else if (c.why === "set") r.set += 1;
    else r.recalculated += 1;
  }
  return [...out.values()];
}

/** "A, C to F": column numbers as runs of letters. */
function runsOf(cols: readonly number[]): string {
  const runs: [number, number][] = [];
  for (const c of cols) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] === c - 1) last[1] = c;
    else runs.push([c, c]);
  }
  const name = ([a, z]: [number, number]): string =>
    a === z ? columnLetters(a) : `${columnLetters(a)} to ${columnLetters(z)}`;
  return runs.map(name).join(", ");
}

/** A sheet's panes and widths as the card says them. */
function layoutWords(l: SheetDiff["layout"][number]): string[] {
  const wider = l.widths.filter((w) => w.to > w.from).map((w) => w.col);
  const narrower = l.widths.filter((w) => w.to < w.from).map((w) => w.col);
  const cols = (n: readonly number[]): string =>
    `${n.length === 1 ? "column" : "columns"} ${runsOf(n)}`;
  return [
    ...(l.frozen === null
      ? []
      : [l.frozen.to === null ? "panes unfrozen" : `frozen ${l.frozen.to}`]),
    ...l.tables.map((t) => `table "${t.name}" made over ${formatA1(t.range, null)}`),
    ...(l.print === null ? [] : [`prints ${l.print}`]),
    ...(wider.length === 0 ? [] : [`${cols(wider)} widened`]),
    ...(narrower.length === 0 ? [] : [`${cols(narrower)} narrowed`]),
  ];
}

type Insert = Extract<SheetDiff["structure"][number]["op"], { op: "insert" }>;
interface Inserted {
  readonly op: Insert;
  readonly first: number;
}
const INSERTS = new WeakMap<SheetDiff, readonly Inserted[]>();
function insertsOf(d: SheetDiff): readonly Inserted[] {
  const had = INSERTS.get(d);
  if (had !== undefined) return had;
  const all = d.structure.flatMap((s) => (s.op.op === "insert" && s.first !== null ? [{ op: s.op, first: s.first }] : []));
  INSERTS.set(d, all);
  return all;
}

function onInserted(d: SheetDiff, at: CellAt): boolean {
  return insertsOf(d).some(({ op, first }) => {
    const n = op.axis === "rows" ? at.row : at.col;
    return op.sheet === at.sheet && n >= first && n < first + op.count;
  });
}

/** The first `room` inserted lines, each as one card value: what was typed into it, a number after its column's header. */
function insertedValues(view: SheetView, d: SheetDiff, room: number): SheetCard["values"][number][] {
  const m = view.state.model;
  const out: SheetCard["values"][number][] = [];
  for (const { op, first } of insertsOf(d)) {
    const sheet = sheetOf(m, op.sheet);
    if (sheet === undefined) continue;
    for (let n = first; n < first + op.count && out.length < room; n++) {
      const typed = d.cells
        .filter(
          (c: CellChange) =>
            c.why === "set" &&
            c.at.sheet === op.sheet &&
            (op.axis === "rows" ? c.at.row : c.at.col) === n &&
            c.after.formula === null &&
            c.after.shown !== "",
        )
        .sort((a, b) => (op.axis === "rows" ? a.at.col - b.at.col : a.at.row - b.at.row));
      const words = typed.map((c) => {
        const header =
          op.axis === "rows" ? columnAt(m, sheet, c.at).profile?.header : labelOf(m, sheet, c.at);
        const number = c.after.raw.trim() !== "" && Number.isFinite(Number(c.after.raw));
        return number ? `${header ?? ""} ${c.after.shown}`.trim() : c.after.shown;
      });
      const lead = { sheet: op.sheet, row: n, col: 1 };
      const r = columnAt(m, sheet, lead).region?.range;
      const at =
        op.axis === "rows"
          ? `${columnLetters(r?.left ?? 1)}${n}:${columnLetters(r?.right ?? 1)}${n}`
          : `${columnLetters(n)}:${columnLetters(n)}`;
      const label = op.axis === "rows" ? labelOf(m, sheet, lead) : null;
      out.push({
        at: `${quoteSheet(sheet.name)}!${at}`,
        label,
        header: null,
        before: "",
        after: words.join(", "),
        why: "set",
      });
    }
  }
  return out;
}

function valuesOf(view: SheetView, d: SheetDiff): SheetCard["values"][number][] {
  const m = view.state.model;
  const own = d.cells
    .filter((c) => !onInserted(d, c.at) && !formattedOnly(c) && !uncomputed(d, c) && !shownSame(c))
    .map((c) => {
      const sheet = sheetOf(m, c.at.sheet);
      const total = sheet !== undefined && regionsOf(sheet, m).some((r) => r.totalRow === c.at.row);
      return {
        at: c.address,
        ...placeOf(m, c.at),
        before: c.before.shown,
        after: c.after.shown,
        why: c.why === "set" ? "set" : total ? "total" : "recalculated",
      } as const;
    });
  const set = own.filter((v) => v.why === "set");
  return [
    ...set,
    ...insertedValues(view, d, VALUES - set.length),
    ...own.filter((v) => v.why !== "set"),
  ].slice(0, VALUES);
}

/** The formatted cells, a column's adjacent cells with the same change as one run: what each gained and lost. */
function formattedOf(view: SheetView, d: SheetDiff): SheetCard["formatted"][number][] {
  const cells = d.cells
    .filter((c) => !onInserted(d, c.at) && formattedOnly(c))
    .sort((a, b) => a.at.sheet - b.at.sheet || a.at.col - b.at.col || a.at.row - b.at.row);
  const runs: { first: CellChange; bottom: number; gained: string[]; lost: string[] }[] = [];
  for (const c of cells) {
    const was = classLooks(view.base.model, c.before.style);
    const now = classLooks(view.state.model, c.after.style);
    const gained = now.filter((x) => !was.includes(x));
    const lost = was.filter((x) => !now.includes(x));
    const last = runs.at(-1);
    const same =
      last !== undefined &&
      last.first.at.sheet === c.at.sheet &&
      last.first.at.col === c.at.col &&
      last.bottom === c.at.row - 1 &&
      JSON.stringify([last.gained, last.lost]) === JSON.stringify([gained, lost]);
    if (same) last.bottom = c.at.row;
    else runs.push({ first: c, bottom: c.at.row, gained, lost });
  }
  return runs.slice(0, VALUES).map(({ first, bottom, gained, lost }) => {
    const { row, col } = first.at;
    const sheet = first.address.slice(0, first.address.lastIndexOf("!"));
    const area = { top: row, left: col, bottom, right: col };
    return { at: `${sheet}!${formatA1(area, null)}`, gained, lost };
  });
}

/** Each region departure at a cell the turn wrote that its base cell did not have, of the same kind. */
function departuresAdded(view: SheetView): SheetCard["departuresAdded"][number][] {
  const kinds = (m: SheetView["base"]["model"]): Set<string> =>
    new Set(
      m.sheets.flatMap((s) =>
        regionsOf(s, m).flatMap((r) =>
          r.columns.flatMap((p) => p.departures.map((d) => `${keyOf(d.at)} ${d.kind}`)),
        ),
      ),
    );
  const was = kinds(view.base.model);
  const draft = view.state.model;
  return draft.sheets.flatMap((s) =>
    regionsOf(s, draft).flatMap((r) =>
      r.columns.flatMap((p) =>
        p.departures.flatMap((d) => {
          const base = inBase(view, d.at);
          if (
            !view.state.turn.declared.has(keyOf(d.at)) ||
            (base !== null && was.has(`${keyOf(base)} ${d.kind}`))
          )
            return [];
          return [{ at: addressOf(draft, d.at), kind: d.kind }];
        }),
      ),
    ),
  );
}

export function cardOf(
  view: SheetView,
  ledger: TurnLedger,
  d: SheetDiff = sheetDiff(view),
): SheetCard {
  const m = view.state.model;
  const charts = m.kept.some((k) => k.kind === "chart");
  const place = (at: CellAt) => ({ at: addressOf(m, at), ...nearPlaceOf(m, at) });
  const blank = new Set(d.notComputedAt.map((at) => addressOf(m, at)));
  const notChecked = [
    "whether Excel opens the file without repair",
    ...(charts ? ["how the charts look"] : []),
    ...(d.notComputedAt.length > 0
      ? [`${d.notComputedAt.length} values the file computes when Excel opens it`]
      : []),
  ];
  return {
    format: "xlsx",
    doc: view.name,
    sheets: sheetsOf(view, d),
    values: valuesOf(view, d),
    widened: d.widened,
    ...followedOf(view, d),
    formatted: formattedOf(view, d),
    departuresAdded: departuresAdded(view),
    newErrors: d.newErrors.map((e) => ({ at: e.at, error: e.error })),
    notComputed: d.notComputedAt.length,
    notComputedAt: d.notComputedAt.map(place),
    notComputedBefore: untrustedAt(view)
      .map(place)
      .filter((p) => !blank.has(p.at)),
    notDone: notDoneOf(ledger),
    notChecked,
  };
}

/** The entry of a turn that is a whole save, whose host tells of it by the receipts of its writes: it names no change. */
export const savedStatement = (view: SheetView): ReturnType<typeof statementOf> => ({
  changes: [],
  card: {
    format: "xlsx",
    doc: view.name,
    sheets: [],
    values: [],
    widened: [],
    rewritten: [],
    followed: [],
    grownRules: [],
    removed: [],
    formatted: [],
    departuresAdded: [],
    newErrors: [],
    notComputed: 0,
    notComputedAt: [],
    notComputedBefore: [],
    notDone: [],
    notChecked: [],
  },
});

export function statementOf(
  view: SheetView,
  ledger: TurnLedger,
): { readonly changes: readonly SheetChangedUnit[]; readonly card: SheetCard } {
  const d = sheetDiff(view);
  const changes: SheetChangedUnit[] = [
    ...d.structure.map((s): SheetChangedUnit => ({
      change: "structure",
      sheet: nameOf(view, s.op),
      what: s.op.op,
      actor: view.actor,
    })),
    ...d.layout.map((l): SheetChangedUnit => ({
      change: "structure",
      sheet: l.name,
      what: "layout",
      actor: view.actor,
    })),
    ...d.cells
      .filter((c) => c.why === "set")
      .map((c): SheetChangedUnit => ({
        change: "cell",
        at: c.address,
        before: c.before,
        after: c.after,
        actor: view.actor,
      })),
  ];
  return { changes, card: cardOf(view, ledger, d) };
}
