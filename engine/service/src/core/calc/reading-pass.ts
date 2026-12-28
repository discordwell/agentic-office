// One evaluation's account of the texts a workbook's formulas convert: for each place a formula converts a text
// (reading-sites.ts), the text it converts there, from what the evaluation gave, and Excel's reading of it. A text with
// a digit that is not a plain number is one IronCalc may read otherwise than Excel, so the engine is handed Excel's
// reading in its place; a text Excel's reading of which is not settled, or one another function takes, leaves the
// cell not computed. Only formulas that can meet such a text are read: one that joins or makes text, holds one, or
// reads a cell that holds one, and whose form converts a text somewhere (one parse a form).
import type { CalcOutcome, EngineValue, TextRegion } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import { functionName, type FormulaNode, type FormulaRef, type Tokens } from "../formula/index.ts";
import type { CellModel, TableModel, WorkbookModel } from "../sml/index.ts";
import { isCut, writtenOver } from "./branches.ts";
import { allCells, formulaCells, keyOf } from "./cells.ts";
import { formulaFacts, type BookFacts } from "./features.ts";
import { severalAt, type Takes } from "./lift-engine.ts";
import { toldOf } from "./made-told.ts";
import { nameOf } from "./named.ts";
import { literalOf } from "./number-literal.ts";
import { engineFormula } from "./package.ts";
import { READABLE, TOTALS } from "./reading-functions.ts";
import { buildsText, planOf, type Plan, type SaidPlace, type Site, type SiteAs } from "./reading-sites.ts";
import { saidIn } from "./said-sites.ts";
import { literalValue, Places } from "./sources.ts";
import { shortened, textsIn, textsOf, whySeveral, type Rewrite } from "./several-texts.ts";
import { formExcelReads, regionOf } from "./text-forms.ts";
import { readText, type ReadAs, type ReadContext } from "./text-reading.ts";

/** A text a formula converts, as Excel reads it. */
export interface TextRead {
  /** The formula cell, "1!D2". */
  readonly at: string;
  readonly text: string;
  readonly as: ReadAs;
  /** The cell that holds the text, "C2" or "Rates!B4"; null for a text the formula holds or builds. */
  readonly from: string | null;
  /** Excel reads no time, date or number in it, and the form of it Excel reads, where there is one. */
  readonly unread: boolean;
  readonly form: string | null;
  readonly region: TextRegion | null;
}
/** Excel's reading written over the characters of the cell's formula that convert the text. */
export interface Swap {
  readonly cell: CellModel;
  readonly span: readonly [number, number];
  readonly literal: string;
}
/** A probe: the expression a site converts, worked out at its cell's address on a sheet of its own. */
export interface ProbeNeed {
  readonly id: string;
  readonly cell: CellModel;
  readonly formula: string;
}
export interface PassDecision {
  /** Excel's reading of each text, in place of the engine's, by site. */
  readonly swaps: ReadonlyMap<string, Swap>;
  readonly probes: readonly ProbeNeed[];
  /** A probe was asked for that this evaluation did not have. */
  readonly pending: boolean;
  /** Each cell left for Excel to work out, with why. */
  readonly notComputed: ReadonlyMap<string, string>;
  readonly texts: readonly TextRead[];
}
export interface BookReading {
  readonly model: WorkbookModel;
  readonly book: BookFacts;
  readonly cx: ReadContext;
  /** Each formula cell's plan, read once and kept across evaluations. */
  readonly plans: Map<string, { readonly plan: Plan; readonly cell: CellModel } | null>;
  /** Whether formulas of each R1C1 form convert a text anywhere, read once a form. */
  readonly forms: Map<string, boolean>;
  readonly places: Places;
  /** Whether a sheet more in the package changes no formula's value: none counts sheets. */
  readonly probing: boolean;
  /** Whether a range holds a text that is a number to the engine and none, or another, in the country given. */
  readonly twoWays: Map<string, boolean>;
  /** The cells whose last operation leaves a crumb (last-sum.ts), as an evaluation before told. */
  readonly crumbs: ReadonlySet<string>;
}

type Ok = Extract<CalcOutcome, { ok: true }>;
/** By sheet and column, the rows in order. */
type Holders = ReadonlyMap<SheetKey, ReadonlyMap<number, readonly number[]>>;
type Found =
  | { readonly kind: "text"; readonly s: string; readonly from: string | null }
  | { readonly kind: "none" | "pending" }
  | { readonly kind: "not"; readonly why: string };

const PLAIN = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/u;
const NOUN: Readonly<Record<ReadAs, string>> = {
  time: "time",
  date: "date",
  value: "number",
  number: "number",
};
const UNPROBED: ReadonlySet<string> = new Set(["INDIRECT", "SHEET", "SHEETS", "CELL", "INFO"]);
/** A function's argument reads a text as arithmetic does. */
const readAs = (as: SiteAs): ReadAs =>
  as === "argument" || as === "total" || as === "readable" ? "number" : as;

/**
 * A text IronCalc may read otherwise than Excel: it holds a digit and is no plain number. A space about one is read in
 * a text by itself and not in several at once, and a no-break space is one to IronCalc and none to Excel.
 */
export const suspect = (s: string): boolean => /\d/u.test(s) && !(PLAIN.test(s) && Number.isFinite(Number(s)));
/** The same for another country's Excel, which reads "3.5" as a day where a comma parts its numbers. */
const suspectIn = (b: BookReading, s: string): boolean => suspect(s) || (b.cx.region != null && b.cx.region.decimal !== "." && s.includes("."));

const NONE: Found = { kind: "none" };

export function valueAt(model: WorkbookModel, outcome: Ok, at: CellAt): EngineValue | null {
  const c = model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
  if (c === undefined) return null;
  return c.formula === null ? c.cached : (outcome.values.get(keyOf(at)) ?? null);
}

/** Each cell whose value is a text IronCalc may read otherwise than Excel. */
function holdersOf(b: BookReading, outcome: Ok): Holders {
  const out = new Map<SheetKey, Map<number, number[]>>();
  for (const c of allCells(b.model)) {
    const v = c.formula === null ? c.cached : outcome.values.get(keyOf(c.at));
    if (v?.kind !== "text" || !suspectIn(b, v.s)) continue;
    const cols = out.get(c.at.sheet) ?? new Map<number, number[]>();
    out.set(c.at.sheet, cols);
    const rows = cols.get(c.at.col);
    if (rows === undefined) cols.set(c.at.col, [c.at.row]);
    else rows.push(c.at.row);
  }
  for (const cols of out.values()) for (const rows of cols.values()) rows.sort((x, y) => x - y);
  return out;
}

/** Whether rows in order hold one from `top` to `bottom`. */
function anyIn(rows: readonly number[], top: number, bottom: number): boolean {
  let [lo, hi] = [0, rows.length];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((rows[mid] ?? 0) < top) lo = mid + 1;
    else hi = mid;
  }
  return lo < rows.length && (rows[lo] ?? 0) <= bottom;
}

/** Whether a holder of the sheet lies in the columns `left` to `right` and the rows `top` to `bottom`. */
function within(holders: Holders, sheet: SheetKey, a: Omit<RangeAt, "sheet">): boolean {
  for (const [col, rows] of holders.get(sheet) ?? [])
    if (col >= a.left && col <= a.right && anyIn(rows, a.top, a.bottom)) return true;
  return false;
}

/** Whether the reference reaches a cell that holds such a text; one it cannot place reaches every cell. */
function touches(r: FormulaRef, own: CellAt, b: BookReading, holders: Holders): boolean {
  if (holders.size === 0) return false;
  const all = Number.MAX_SAFE_INTEGER;
  if (r.kind === "cell" || r.kind === "range")
    return within(holders, r.sheet ?? own.sheet, r.range);
  if (r.kind === "whole_rows")
    return within(holders, r.sheet ?? own.sheet, {
      top: r.first,
      bottom: r.last,
      left: 0,
      right: all,
    });
  if (r.kind === "whole_cols")
    return within(holders, r.sheet ?? own.sheet, {
      top: 0,
      bottom: all,
      left: r.first,
      right: r.last,
    });
  if (r.kind === "name") {
    const n = nameOf(b.model, r.name, r.sheet ?? own.sheet);
    const at = { ...own, sheet: n?.scope ?? own.sheet };
    return n === undefined || n.refs.some((x) => touches(x, at, b, holders));
  }
  if (r.kind === "structured") {
    const t = tableOf(b, r.table, own);
    return t === undefined || within(holders, t.range.sheet, t.range);
  }
  return true;
}

/** The table a structured reference names; a table's own formula names its own. */
function tableOf(b: BookReading, name: string | null, at: CellAt): TableModel | undefined {
  const tables = b.model.sheets.flatMap((s) => s.tables);
  if (name !== null) return tables.find((t) => t.name.toLowerCase() === name.toLowerCase());
  return tables.find(
    (t) =>
      t.range.sheet === at.sheet &&
      at.row >= t.range.top &&
      at.row <= t.range.bottom &&
      at.col >= t.range.left &&
      at.col <= t.range.right,
  );
}

/** The one cell a reference reads: a cell, a name of one cell, or a table column's cell in the formula's row. */
export function oneCell(b: BookReading, r: FormulaRef, c: CellModel): CellAt | null {
  if (r.kind === "cell")
    return { sheet: r.sheet ?? c.at.sheet, row: r.range.top, col: r.range.left };
  if (r.kind === "name") {
    const n = nameOf(b.model, r.name, r.sheet ?? c.at.sheet);
    const only = n?.refs.length === 1 ? n.refs[0] : undefined;
    return only?.kind === "cell"
      ? { sheet: only.sheet ?? n?.scope ?? c.at.sheet, row: only.range.top, col: only.range.left }
      : null;
  }
  if (r.kind !== "structured" || r.item !== "this_row" || r.column === null || r.toColumn !== null)
    return null;
  const t = tableOf(b, r.table, c.at);
  const i = t?.columns.findIndex((x) => x.name.toLowerCase() === r.column?.toLowerCase()) ?? -1;
  return t === undefined || i < 0
    ? null
    : { sheet: t.range.sheet, row: c.at.row, col: t.range.left + i };
}

const LITERAL = /"((?:[^"]|"")*)"/gu;
const holdsSuspect = (b: BookReading, text: string): boolean =>
  [...text.matchAll(LITERAL)].some((m) => suspectIn(b, (m[1] ?? "").replaceAll('""', '"')));

/** Whether a formula that makes the address of what it reads reaches a cell that holds such a text. */
function byAddress(c: CellModel, b: BookReading, holders: Holders): boolean {
  if (c.formula?.volatile !== "indirect" || holders.size === 0) return false;
  const told = toldOf(b.model)?.reads.get(keyOf(c.at));
  return told === undefined || told.ranges.some((r) => within(holders, r.sheet, r));
}

/** The parts of an expression that are no address INDIRECT is handed. */
function* besideAddresses(n: FormulaNode, t: Tokens): Iterable<readonly [number, number]> {
  if (n.kind === "call" && functionName(n.name) === "INDIRECT") return;
  if (n.kind === "leaf" || n.kind === "array") yield spanOf(t, n);
  else if (n.kind === "group") yield* besideAddresses(n.inner, t);
  else if (n.kind === "call") for (const a of n.args) yield* a === null ? [] : besideAddresses(a, t);
  else if (n.kind === "binary") for (const a of [n.left, n.right]) yield* besideAddresses(a, t);
  else yield* besideAddresses(n.arg, t);
}

/** Whether the formula can meet a text IronCalc may read otherwise than Excel. */
function meets(c: CellModel, b: BookReading, holders: Holders): boolean {
  const f = c.formula;
  if (f === null || !engineFormula(c) || c.role === "spill_member" || c.role === "array_member")
    return false;
  // A formula ao leaves for Excel on its own count is not worked out here either.
  const facts = formulaFacts(c, b.book);
  if (facts === null || facts.external || facts.lacks !== null || facts.risky !== null) return false;
  const stored = writtenOver(f.stored, facts.cuts);
  return (
    (planFor(b, c)?.plan.said.length ?? 0) > 0 ||
    buildsText(facts.functions, stored) ||
    holdsSuspect(b, stored) ||
    (stored.includes('"') && facts.functions.some((fn) => TOTALS.has(fn) || fn === "COUNT")) ||
    byAddress(c, b, holders) ||
    f.refs.some((r) => !isCut(facts.cuts, r.span) && touches(r, c.at, b, holders))
  );
}

function planFor(
  b: BookReading,
  c: CellModel,
): { readonly plan: Plan; readonly cell: CellModel } | null {
  const key = keyOf(c.at);
  let p = b.plans.get(key);
  if (p === undefined) {
    const plan = c.formula === null ? null : planOf(c.formula.stored, b.cx.region ?? null);
    const cuts = formulaFacts(c, b.book)?.cuts ?? [];
    // What a branch left for Excel converts is not worked out here.
    const left = <S extends { readonly span: Site["span"] }>(of: readonly S[]): S[] => of.filter((s) => !isCut(cuts, s.span));
    p = plan === null ? null : { plan: { ...plan, sites: left(plan.sites), said: left(plan.said) }, cell: c };
    b.plans.set(key, p);
  }
  return p;
}

/** Whether formulas of the cell's R1C1 form convert a text anywhere: the first cell of a form is read for all. */
function converts(b: BookReading, c: CellModel): boolean {
  const form = c.formula?.relative;
  if (form === undefined) return false;
  let known = b.forms.get(form);
  if (known === undefined) {
    const plan = planFor(b, c)?.plan;
    known = (plan?.sites.length ?? 0) + (plan?.said.length ?? 0) > 0;
    b.forms.set(form, known);
  }
  return known;
}

/** The cells whose value is a text IronCalc may read otherwise, and the formulas that can meet and convert one. */
export interface Reach {
  readonly holders: Holders;
  readonly cells: readonly CellModel[];
}

export function reachOf(b: BookReading, outcome: Ok): Reach {
  const holders = holdersOf(b, outcome);
  return {
    holders,
    cells: formulaCells(b.model).filter((c) => converts(b, c) && meets(c, b, holders)),
  };
}

const spanOf = (t: Tokens, n: FormulaNode): readonly [number, number] => [
  t.list[n.from]?.start ?? 0,
  t.list[n.to - 1]?.end ?? 0,
];

/** Whether an array formula's answer is laid over more cells than its own. */
const severalCells = (spill: RangeAt | null): boolean =>
  spill !== null && (spill.top !== spill.bottom || spill.left !== spill.right);

/** Whether the expression works out the same at its cell's address on another sheet, its references named. */
export function probeable(b: BookReading, c: CellModel, t: Tokens, n: FormulaNode): boolean {
  const f = c.formula;
  if (!b.probing || f === null || severalCells(f.spill)) return false;
  if (f.functions.includes("LET") || f.functions.includes("LAMBDA")) return false;
  const cuts = formulaFacts(c, b.book)?.cuts ?? [];
  for (let i = n.from; i < n.to; i++) {
    const k = t.list[i];
    if (k !== undefined && isCut(cuts, [k.start, k.end])) continue;
    if (k?.kind === "func" && UNPROBED.has(functionName(k.name))) return false;
    if (k?.kind !== "ref" || k.prefix !== null) continue;
    const g = k.target;
    if (g.kind === "structured" && (g.table === "" || /@|#this row/iu.test(g.body))) return false;
    if (g.kind === "name" && nameOf(b.model, g.name, c.at.sheet)?.scope !== null) return false;
  }
  return true;
}

function refFound(
  b: BookReading,
  c: CellModel,
  outcome: Ok,
  holders: Holders,
  start: number,
): Found {
  const r = c.formula?.refs.find((x) => x.span[0] === start);
  if (r === undefined) return NONE;
  const one = oneCell(b, r, c);
  if (one === null)
    return touches(r, c.at, b, holders)
      ? {
          kind: "not",
          why: "it reads the texts of a range as numbers, which ao does not work out as Excel does",
        }
      : NONE;
  const v = valueAt(b.model, outcome, one);
  if (v?.kind !== "text") return NONE;
  const name = b.model.sheets.find((s) => s.key === one.sheet)?.name ?? null;
  const at = { top: one.row, left: one.col, bottom: one.row, right: one.col };
  return { kind: "text", s: v.s, from: formatA1(at, one.sheet === c.at.sheet ? null : name) };
}

interface Pass {
  readonly b: BookReading;
  readonly outcome: Ok;
  readonly holders: Holders;
  readonly probe: (id: string) => EngineValue | undefined;
  /** `several` for an expression of several values, each text of which is asked for. */
  readonly needs: { id: string; cell: CellModel; t: Tokens; node: FormulaNode; several: boolean }[];
}

export const isArray = (c: CellModel): boolean => c.formula !== null && c.formula.spill !== null;
/** Whether an expression gives several values there: every place of an array formula takes all of them. */
const gives = (x: Pass, c: CellModel, t: Tokens, n: FormulaNode, here: Takes): boolean =>
  severalAt(n, isArray(c) ? "whole" : here, { t, array: isArray(c), source: (e) => x.b.places.source(e, t, c.at) });

function found(x: Pass, c: CellModel, t: Tokens, s: Site, id: string): Found {
  const o = s.operand;
  if (o.kind === "text") return { kind: "text", s: o.s, from: null };
  if (o.kind === "ref") return refFound(x.b, c, x.outcome, x.holders, o.start);
  const [a, z] = spanOf(t, o.node);
  const parts = [...besideAddresses(o.node, t)];
  const inside = (c.formula?.refs ?? []).filter((r) => r.span[0] >= a && r.span[1] <= z && parts.some((p) => p[0] <= r.span[0] && r.span[1] <= p[1]));
  const may =
    o.builds ||
    parts.some((p) => holdsSuspect(x.b, t.text.slice(...p))) ||
    inside.some((r) => touches(r, c.at, x.b, x.holders)) ||
    byAddress(c, x.b, x.holders);
  // The engine passes over a text of a list in SUM and COUNT, as Excel does: no array formula converts one there.
  if (!may || (isArray(c) && (s.as === "total" || s.fn === "COUNT") && gives(x, c, t, o.node, "whole"))) return NONE;
  if (!probeable(x.b, c, t, o.node))
    return {
      kind: "not",
      why: `it reads a text it makes as a ${NOUN[readAs(s.as)]}, which ao cannot learn first`,
    };
  const several = gives(x, c, t, o.node, s.takes);
  x.needs.push({ id, cell: c, t, node: o.node, several });
  const v = x.probe(id);
  if (v === undefined) return { kind: "pending" };
  if (!several) return v.kind === "text" ? { kind: "text", s: v.s, from: null } : NONE;
  const whole = v.kind === "text" ? textsIn(v.s) : null;
  if (whole !== null && !whole.some((w) => suspectIn(x.b, w))) return NONE;
  return { kind: "not", why: whySeveral(NOUN[readAs(s.as)]) };
}

/**
 * Whether the formula reaches the site: "no" where an IF around it takes the other branch, by its condition worked
 * out at the cell; "pending" where a condition is not worked out yet. A condition ao cannot work out on its own, or
 * one that gives no truth value or number, leaves the site reached, as a formula with no IF is.
 */
function reached(x: Pass, c: CellModel, t: Tokens, s: Pick<Site, "guards" | "takes">, id: string): "yes" | "no" | "pending" {
  let pending = false;
  for (const [k, g] of s.guards.entries()) {
    if (!probeable(x.b, c, t, g.node) || gives(x, c, t, g.node, s.takes)) continue;
    const gid = `${id}?${k}`;
    x.needs.push({ id: gid, cell: c, t, node: g.node, several: false });
    const v = x.probe(gid);
    if (v === undefined) pending = true;
    else if (v.kind === "bool" ? v.b !== g.want : v.kind === "number" && (v.n !== 0) !== g.want)
      return "no";
  }
  return pending ? "pending" : "yes";
}

/** What an expression of a formula comes to: its value, "pending" where an evaluation more tells it, or why ao cannot learn it. */
type Learned = { readonly value: EngineValue } | "pending" | { readonly why: string };

function learned(x: Pass, c: CellModel, t: Tokens, node: FormulaNode, here: Takes, id: string): Learned {
  const typed = literalValue(node, t);
  if (typed !== null) return { value: typed };
  const r = refAt(c, t, node);
  const one = r === null ? null : oneCell(x.b, r, c);
  if (one !== null) return { value: valueAt(x.b.model, x.outcome, one) ?? { kind: "blank" } };
  const why = "it writes values into a text that ao cannot learn first";
  if (gives(x, c, t, node, here)) return { why: "it writes several values into a text, which ao does not work out by the habits of another country" };
  if (!probeable(x.b, c, t, node)) return { why };
  x.needs.push({ id, cell: c, t, node, several: false });
  const v = x.probe(id);
  return v === undefined ? "pending" : { value: v };
}

/** The reference an expression is, or null. */
function refAt(c: CellModel, t: Tokens, node: FormulaNode): FormulaRef | null {
  const [a, z] = spanOf(t, node);
  return c.formula?.refs.find((r) => r.span[0] === a && r.span[1] === z) ?? null;
}

/** A range whose cells all go into a text as they stand: none is a number with a fraction, or a truth value. */
function plainRange(x: Pass, c: CellModel, t: Tokens, s: SaidPlace): boolean {
  const r = refAt(c, t, s.value);
  if (s.as !== "joined" || (r?.kind !== "cell" && r?.kind !== "range")) return false;
  const cells = x.b.model.sheets.find((q) => q.key === (r.sheet ?? c.at.sheet))?.cells;
  if (cells === undefined || x.b.cx.region == null) return false;
  for (const row of cells.rowNumbers())
    if (row >= r.range.top && row <= r.range.bottom)
      for (const k of cells.row(row)) {
        const v = k.at.col < r.range.left || k.at.col > r.range.right ? null : valueAt(x.b.model, x.outcome, k.at);
        if (v !== null && saidIn(s, v, null, { ...x.b.cx, region: x.b.cx.region }) !== "as it is") return false;
      }
  return true;
}

/** Whether a criterion's value is a number in the country given, by itself or after its sign. */
const isNumber = (v: EngineValue, cx: ReadContext): boolean =>
  v.kind === "number" || (v.kind === "text" && readText(v.s.replace(/^(?:<=|>=|<>|=|<|>)/u, ""), "value", cx).kind === "number");

function twoWays(x: Pass, c: CellModel, t: Tokens, over: FormulaNode): boolean {
  const r = refAt(c, t, over);
  const areas = r?.kind === "cell" || r?.kind === "range" ? [{ sheet: r.sheet ?? c.at.sheet, ...r.range }] : r?.kind === "whole_cols" ? [{ sheet: r.sheet ?? c.at.sheet, top: 1, bottom: Number.MAX_SAFE_INTEGER, left: r.first, right: r.last }] : [];
  return areas.some((a) => {
    const key = `${a.sheet}!${a.top}:${a.left}:${a.bottom}:${a.right}`;
    const known = x.b.twoWays.get(key);
    if (known !== undefined) return known;
    const cells = x.b.model.sheets.find((s) => s.key === a.sheet)?.cells;
    const differs = (k: CellModel): boolean => {
      const v = k.at.col < a.left || k.at.col > a.right ? null : valueAt(x.b.model, x.outcome, k.at);
      if (v?.kind !== "text" || !/\d/u.test(v.s)) return false;
      const [here, there] = [readText(v.s, "value", x.b.cx), readText(v.s, "value", { ...x.b.cx, region: null })];
      return here.kind !== there.kind || (here.kind === "number" && there.kind === "number" && here.n !== there.n);
    };
    const found = cells?.rowNumbers().some((row) => row >= a.top && row <= a.bottom && cells.row(row).some(differs)) ?? false;
    x.b.twoWays.set(key, found);
    return found;
  });
}

/** What each place of a formula that the country decides says there: written in, or the cell left for Excel. */
function decideSaid(x: Pass, c: CellModel, plan: Plan, swaps: Map<string, Swap>, notComputed: Map<string, string>): void {
  const { region } = x.b.cx;
  if (region == null) return;
  const key = keyOf(c.at);
  for (const s of plan.said) {
    const id = `${key}@${s.span[0]}-${s.span[1]}`;
    const way = reached(x, c, plan.tokens, s, id);
    if (plainRange(x, c, plan.tokens, s)) continue;
    const value = learned(x, c, plan.tokens, s.value, s.takes, `${id}=`);
    const code = s.code === null ? null : learned(x, c, plan.tokens, s.code, s.takes, `${id}#`);
    if (way !== "yes" || value === "pending" || code === "pending") continue;
    const said = "why" in value ? value : code !== null && "why" in code ? code : saidIn(s, value.value, code?.value ?? null, { ...x.b.cx, region });
    if (s.over !== null && "value" in value && isNumber(value.value, x.b.cx) && twoWays(x, c, plan.tokens, s.over)) {
      notComputed.set(key, "it looks for a number among texts that are numbers to some countries' Excel and none to others'");
      continue;
    }
    if (said === "as it is") continue;
    if ("why" in said) notComputed.set(key, said.why);
    else swaps.set(id, { cell: c, span: s.span, literal: said.literal });
  }
}

/** Each site's text and Excel's reading of it, and what the next evaluation needs. */
export function decidePass(
  b: BookReading,
  outcome: Ok,
  reach: Reach,
  probe: (id: string) => EngineValue | undefined,
): PassDecision {
  const x: Pass = { b, outcome, holders: reach.holders, probe, needs: [] };
  const swaps = new Map<string, Swap>();
  const notComputed = new Map<string, string>();
  const texts: TextRead[] = [];
  for (const c of reach.cells) {
    const p = planFor(b, c);
    const key = keyOf(c.at);
    if (p === null) continue;
    decideSaid(x, c, p.plan, swaps, notComputed);
    for (const s of p.plan.sites) {
      const id = `${key}@${s.span[0]}-${s.span[1]}`;
      const way = reached(x, c, p.plan.tokens, s, id);
      // The text is asked for with its IF, so one evaluation more gives both; a site not reached says nothing.
      const f = found(x, c, p.plan.tokens, s, id);
      if (way !== "yes") continue;
      if (f.kind === "not") notComputed.set(key, f.why);
      if (f.kind !== "text") continue;
      // A why names no text, so the receipt counts the cells of one cause together.
      if (s.as === "argument") {
        if (suspectIn(b, f.s))
          notComputed.set(
            key,
            `it hands a text to ${s.fn ?? "a function"}, which ao does not work out as Excel does`,
          );
        continue;
      }
      const as = readAs(s.as);
      const r = readText(f.s, as, b.cx);
      if (r.kind === "unknown") {
        notComputed.set(key, `how Excel reads its text as a ${NOUN[as]} is not settled here`);
        continue;
      }
      const unread = r.kind === "error";
      if (s.as === "readable") {
        const literal = unread ? (READABLE.get(s.fn ?? "")?.unread ?? null) : literalOf(r.n);
        if (literal !== null) swaps.set(id, { cell: c, span: s.span, literal });
        continue;
      }
      const form = unread ? formExcelReads(f.s, as, b.cx) : null;
      const region = regionOf(f.s, b.cx);
      texts.push({ at: key, text: f.s, as, from: f.from, unread, form, region });
      // SUM and the like may read even a plain text otherwise than Excel: each is written in.
      if (s.as === "total" || suspectIn(b, f.s))
        swaps.set(id, { cell: c, span: s.span, literal: unread ? "#VALUE!" : literalOf(r.n) });
    }
  }
  for (const id of swaps.keys()) if (notComputed.has(id.split("@")[0] ?? "")) swaps.delete(id);
  const live = x.needs.filter((n) => !notComputed.has(keyOf(n.cell.at)));
  const pending = live.some((n) => probe(n.id) === undefined);
  const probes = live.map((n) => {
    const short = n.several ? shortened(b.places, n.cell.at, n.t, n.node) : [];
    const formula = probeFormula(b, n.cell, n.t, n.node, swaps, short);
    return { id: n.id, cell: n.cell, formula: n.several ? textsOf(formula) : formula };
  });
  const kept = texts.filter((t) => !notComputed.has(t.at));
  return { swaps, probes, pending, notComputed, texts: kept };
}

/**
 * The expression as a formula of its own: Excel's readings inside it written in, and each reference given its sheet
 * or written as `other` has it.
 */
export function probeFormula(
  b: BookReading,
  c: CellModel,
  t: Tokens,
  n: FormulaNode,
  swaps: ReadonlyMap<string, Swap>,
  other: readonly Rewrite[] = [],
): string {
  const [a, z] = spanOf(t, n);
  const own = keyOf(c.at);
  const sheet = b.model.sheets.find((s) => s.key === c.at.sheet)?.name ?? "";
  const edits = (formulaFacts(c, b.book)?.cuts ?? [])
    .filter((k) => k.span[0] >= a && k.span[1] <= z)
    .map((k) => ({ from: k.span[0], to: k.span[1], text: k.literal }));
  edits.push(...other);
  for (const [id, s] of swaps)
    if (
      id.startsWith(`${own}@`) &&
      s.span[0] >= a &&
      s.span[1] <= z &&
      !(s.span[0] === a && s.span[1] === z)
    )
      edits.push({ from: s.span[0], to: s.span[1], text: s.literal });
  for (let i = n.from; i < n.to; i++) {
    const k = t.list[i];
    if (
      k?.kind === "ref" &&
      k.prefix === null &&
      k.target.kind !== "structured" &&
      k.target.kind !== "name"
    )
      edits.push({ from: k.start, to: k.start, text: `'${sheet.replaceAll("'", "''")}'!` });
  }
  let out = "";
  let at = a;
  for (const e of edits.sort((p, q) => p.from - q.from || q.to - p.to)) {
    if (e.from < at) continue;
    out += t.text.slice(at, e.from) + e.text;
    at = e.to;
  }
  return out + t.text.slice(at, z);
}
