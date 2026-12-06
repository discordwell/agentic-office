// The receipt's recalculation facts, from the decisions of one batch: what changed downstream, the largest changes,
// every new error with its cause, and every cell not computed with why.
import type {
  CellValue,
  ErrorValue,
  EngineValue,
  NotComputedWhy,
  RecalcFacts,
} from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { generalText, renderNumber, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { keyOf } from "./cells.ts";

export type ValueDecision =
  | { readonly kind: "write"; readonly value: CellValue; readonly volatile: boolean }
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
  readonly placeOf: (at: CellAt) => { label: string | null; header: string | null };
}

const TOP = 12;
const ERRORS_LISTED = 20;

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

/** The cell a #DIV/0! divides by, or the #REF! reference, when the formula's text names one. */
function causeOf(i: FactsInput, c: CellModel, error: ErrorValue): string | null {
  const f = c.formula;
  if (f === null) return null;
  if (error === "#REF!") {
    const broken = /(?:'[^']*'|[^\s(),+\-*/&=<>^!]+)?!?#REF!/u.exec(f.stored);
    if (broken !== null) return broken[0];
  }
  for (const ref of f.refs) {
    if (ref.kind !== "cell") continue;
    const at: CellAt = { sheet: ref.sheet ?? c.at.sheet, row: ref.range.top, col: ref.range.left };
    const v = i.values.get(keyOf(at));
    const divisor = error === "#DIV/0!" && f.stored.slice(0, ref.span[0]).trimEnd().endsWith("/");
    const zero = v === undefined || v.kind === "blank" || (v.kind === "number" && v.n === 0);
    if ((divisor && zero) || (v?.kind === "error" && v.e === error)) return addressOf(i.model, at);
  }
  return null;
}

export function recalcFacts(i: FactsInput): Extract<RecalcFacts, { ran: true }> {
  const changed: {
    at: string;
    label: string | null;
    header: string | null;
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
    changed.push({
      at,
      ...i.placeOf(c.at),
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
    .map(({ at, label, header, before, after }) => ({ at, label, header, before, after }));
  return {
    ran: true,
    engine: i.engine,
    ms: i.ms,
    changed: changed.length,
    bySheet: [...bySheet].map(([sheet, cells]) => ({ sheet, cells })),
    top,
    newErrors: newErrors.slice(0, ERRORS_LISTED),
    fixedErrors,
    notComputed,
  };
}
