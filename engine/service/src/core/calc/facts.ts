// The receipt's recalculation facts, from the decisions of one batch: what changed downstream, the largest changes,
// every new error with its cause, every cell not computed with why, and each value the reader's region decides.
import { later } from "../later.ts";
import type {
  CellValue,
  ErrorValue,
  EngineValue,
  NotComputedWhy,
  RecalcFacts,
} from "@agentic-office/contracts";
import { formatA1, type Area, type CellAt } from "@agentic-office/types";
import {
  generalText,
  renderNumber,
  type CellModel,
  type FormulaInfo,
  type WorkbookModel,
} from "../sml/index.ts";
import { keyOf } from "./cells.ts";
import { pastMidnight } from "./clock-text.ts";
import type { TextRead } from "./reading-pass.ts";
import type { ReadAs } from "./text-reading.ts";

export type ValueDecision =
  /** `over`: the cells its answer lies over now, where they are others than the file says; null for a plain formula. */
  | { readonly kind: "write"; readonly value: CellValue; readonly volatile: boolean; readonly over?: Area | null }
  /** A cell that a formula's answer lay over and does no more. */
  | { readonly kind: "gone" }
  | { readonly kind: "blank"; readonly why: NotComputedWhy | "circular"; readonly detail: string };
export interface Decided {
  readonly cell: CellModel;
  readonly decision: ValueDecision;
}
export interface FactsInput {
  readonly model: WorkbookModel;
  readonly decided: readonly Decided[];
  /** The batch's own cells, which are not counted as changed downstream. */
  readonly own: ReadonlySet<string>;
  readonly engine: string;
  readonly ms: number;
  readonly today: string;
  readonly values: ReadonlyMap<string, EngineValue>;
  /** Each text a formula converts, as Excel reads it. */
  readonly texts: readonly TextRead[];
  readonly placeOf: (at: CellAt) => { label: string | null; header: string | null };
}

const NOUN: Readonly<Record<ReadAs, string>> = {
  time: "time",
  date: "date",
  value: "number",
  number: "number",
};

const TOP = 12;

export function addressOf(model: WorkbookModel, at: CellAt): string {
  const name = model.sheets.find((s) => s.key === at.sheet)?.name ?? String(at.sheet);
  return formatA1({ top: at.row, left: at.col, bottom: at.row, right: at.col }, name);
}

/** A value as the cell shows it: through its number format, a text in quotes, "(none)" for no value. */
export function shownValue(model: WorkbookModel, c: CellModel, v: CellValue | null): string {
  if (v === null) return "(none)";
  if (v.kind === "text") return JSON.stringify(v.s);
  const r = renderNumber(v, model.styles.xf(c.xf)?.code ?? "General", model.date1904);
  if ("shown" in r) return r.shown;
  return v.kind === "number" ? generalText(v.n) : "";
}

function relativeChange(before: CellValue | null, after: CellValue): number {
  if (before?.kind !== "number" || after.kind !== "number") return 0;
  const d = Math.abs(after.n - before.n);
  return before.n === 0 ? d : d / Math.abs(before.n);
}

function errorOf(v: CellValue | null): ErrorValue | null {
  return v?.kind === "error" ? v.e : null;
}

/** A #VALUE! of a text Excel reads no number in: the text, the cell it is in, and the form of it Excel reads. */
function unreadCause(i: FactsInput, c: CellModel): string | null {
  const t = i.texts.find((x) => x.at === keyOf(c.at) && x.unread);
  if (t === undefined) return null;
  const from = t.from === null ? "" : ` (${t.from})`;
  const form = t.form === null ? "" : `; it reads "${t.form}" as one`;
  return `Excel reads no ${NOUN[t.as]} in "${t.text}"${from}${form}`;
}

/** A #VALUE! of TEXT by a time's code, whose cells all hold numbers: the time is below zero. */
function belowZero(i: FactsInput, f: FormulaInfo, at: CellAt): string | null {
  const numbers = f.refs.every((ref) => {
    if (ref.kind !== "cell") return false;
    const { top: row, left: col } = ref.range;
    const sheet = ref.sheet ?? at.sheet;
    const typed = i.model.sheets.find((s) => s.key === sheet)?.cells.get(row, col)?.cached;
    const v = i.values.get(keyOf({ sheet, row, col })) ?? typed;
    return v == null || v.kind === "blank" || v.kind === "number";
  });
  const form = numbers && f.refs.length > 0 ? pastMidnight(f.stored) : null;
  return form === null
    ? null
    : `its time is below zero, which Excel shows as no time; for hours that end past midnight write ${form}`;
}

/**
 * The text a #VALUE! could not read or the time below zero it is, the cell a #DIV/0! divides by, or the #REF! reference, when the formula's text
 * names one.
 */
function causeOf(i: FactsInput, c: CellModel, error: ErrorValue): string | null {
  const f = c.formula;
  if (f === null) return null;
  if (error === "#VALUE!") {
    const unread = unreadCause(i, c);
    if (unread !== null) return unread;
    const below = belowZero(i, f, c.at);
    if (below !== null) return below;
  }
  if (error === "#REF!") {
    const broken = /(?:'[^']*'|[^\s(),+\-*/&=<>^!]+)?!?#REF!/u.exec(f.stored);
    if (broken !== null) return broken[0];
  }
  for (const ref of f.refs) {
    if (ref.kind !== "cell") continue;
    const at: CellAt = { sheet: ref.sheet ?? c.at.sheet, row: ref.range.top, col: ref.range.left };
    const stored = i.model.sheets.find((x) => x.key === at.sheet)?.cells.get(at.row, at.col)?.cached;
    const v = i.values.get(keyOf(at)) ?? stored ?? undefined;
    const divisor = error === "#DIV/0!" && f.stored.slice(0, ref.span[0]).trimEnd().endsWith("/");
    const zero = v === undefined || v.kind === "blank" || (v.kind === "number" && v.n === 0);
    if ((divisor && zero) || (v?.kind === "error" && v.e === error)) return addressOf(i.model, at);
  }
  return null;
}

export function recalcFacts(i: FactsInput): Extract<RecalcFacts, { ran: true }> {
  const changed: {
    at: string;
    place: () => { label: string | null; header: string | null };
    before: string;
    after: string;
    sheet: string;
    rank: number;
    volatile: boolean;
  }[] = [];
  const newErrors: Extract<RecalcFacts, { ran: true }>["newErrors"][number][] = [];
  const notComputed: Extract<RecalcFacts, { ran: true }>["notComputed"][number][] = [];
  const ownSheets = new Set([...i.own].map((k) => k.split("!")[0]));
  let fixedErrors = 0;
  for (const { cell: c, decision: d } of i.decided) {
    const at = addressOf(i.model, c.at);
    const formula = c.input.kind === "formula" ? c.input.text : "";
    if (d.kind === "gone") continue;
    if (d.kind === "blank") {
      if (d.why === "circular") newErrors.push({ at, error: "circular", formula, cause: null });
      else notComputed.push({ at, why: d.why, detail: d.detail });
      continue;
    }
    const before = errorOf(c.cached);
    const after = errorOf(d.value);
    if (after !== null && after !== before)
      newErrors.push({ at, error: after, formula, cause: causeOf(i, c, after) });
    if (before !== null && after === null) fixedErrors++;
    if (i.own.has(keyOf(c.at))) continue;
    const date = d.volatile ? ` · computed with today's date, ${i.today}` : "";
    const place = later(() => i.placeOf(c.at));
    changed.push({
      at,
      place,
      before: shownValue(i.model, c, c.cached),
      after: `${shownValue(i.model, c, d.value)}${date}`,
      sheet: String(c.at.sheet),
      rank: relativeChange(c.cached, d.value),
      volatile: d.volatile,
    });
  }
  const bySheet = new Map<string, number>();
  for (const x of changed) {
    const name = i.model.sheets.find((s) => String(s.key) === x.sheet)?.name ?? x.sheet;
    bySheet.set(name, (bySheet.get(name) ?? 0) + 1);
  }
  const top = changed
    .toSorted(
      (a, b) =>
        Number(ownSheets.has(a.sheet)) - Number(ownSheets.has(b.sheet)) ||
        Number(b.volatile) - Number(a.volatile) ||
        b.rank - a.rank,
    )
    .slice(0, TOP)
    .map(({ at, place, before, after }) => ({
      at,
      // Only a receipt that is shown names them: a label is looked for in the whole of its list.
      get label() {
        return place().label;
      },
      get header() {
        return place().header;
      },
      before,
      after,
    }));
  const regional = regionalOf(i);
  return {
    ran: true,
    engine: i.engine,
    ms: i.ms,
    changed: changed.length,
    bySheet: [...bySheet].map(([sheet, cells]) => ({ sheet, cells })),
    top,
    newErrors,
    fixedErrors,
    notComputed,
    ...(regional.length === 0 ? {} : { regional }),
  };
}

/** Each cell the batch gave a value, once, whose value a text the reader's region reads its own way decides. */
function regionalOf(i: FactsInput): NonNullable<Extract<RecalcFacts, { ran: true }>["regional"]> {
  const written = new Map(
    i.decided
      .filter((d) => d.decision.kind === "write")
      .map((d) => [keyOf(d.cell.at), d.cell] as const),
  );
  const out = new Map<
    string,
    { at: string; text: string; region: NonNullable<TextRead["region"]> }
  >();
  for (const t of i.texts) {
    const c = written.get(t.at);
    if (c === undefined || t.region === null || out.has(t.at)) continue;
    out.set(t.at, { at: addressOf(i.model, c.at), text: t.text, region: t.region });
  }
  return [...out.values()];
}
