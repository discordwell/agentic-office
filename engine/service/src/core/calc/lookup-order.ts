// Where the nearest value of a list is not settled by its cells. Excel searches such a list by halves, as one in
// order. Where every value before a place is not past the value looked for and every one after it is, any search by
// halves ends there: a list in order, or LOOKUP(9.99E+307,B:B) for the last number of a column in any order. In any
// other list the answer hangs on where the search lands, and of equal values parted by an empty cell Excel may take
// either. Such a lookup is left for Excel: its cell is not computed, and is named.
import type { CalcOutcome, CellValue, EngineValue } from "@agentic-office/contracts";
import { formatA1, type SheetKey } from "@agentic-office/types";
import { functionName, type FormulaNode, type Tokens } from "../formula/index.ts";
import { refOf } from "../formula/read.ts";
import type { CellModel } from "../sml/index.ts";
import { sheetNamesOf } from "./affected.ts";
import { isCut } from "./branches.ts";
import { allCells, cellOfKey, keyOf } from "./cells.ts";
import { formulaFacts } from "./features.ts";
import { LookupReader, type Lookup, type LookupPlan } from "./lookups.ts";
import { NUMERIC } from "./reading-functions.ts";
import { oneCell, probeable, valueAt, type BookReading } from "./reading-pass.ts";
import { inner, lengthOf, literalValue, type Source } from "./sources.ts";

type Ok = Extract<CalcOutcome, { ok: true }>;
/** An expression of a formula the engine works out on its own, for the next decision. */
export interface LookupNeed {
  readonly id: string;
  readonly cell: CellModel;
  readonly t: Tokens;
  readonly node: FormulaNode;
}
export interface LookupDecision {
  /** Each cell whose lookup's answer is not settled, and why. */
  readonly notComputed: ReadonlyMap<string, string>;
  readonly needs: readonly LookupNeed[];
}

/** The values of one kind in a list, in order, with their places, and those whose place hangs on Excel's own way. */
interface Row<T> {
  readonly cells: readonly { readonly at: number; readonly v: T }[];
  readonly rising: boolean;
  readonly falling: boolean;
  /** Values that stand twice in a row of their kind, and those of them with another cell between. */
  readonly twice: readonly T[];
  readonly parted: readonly T[];
}
interface Facts {
  readonly numbers: Row<number>;
  readonly texts: Row<string>;
  readonly truths: boolean;
}
type Compare<T> = (a: T, b: T) => number;

const byNumber: Compare<number> = (a, b) => a - b;
const COLLATOR = new Intl.Collator("en", { sensitivity: "accent" });
/** Excel passes over a hyphen and an apostrophe when it orders texts. */
const bare = (s: string): string => s.replace(/[-'\u00ad\u2010\u2011\u2019]/gu, "");
const upper = (s: string): string => s.toUpperCase();
const byCode: Compare<string> = (a, b) => (upper(a) < upper(b) ? -1 : upper(a) > upper(b) ? 1 : 0);
/** How two texts stand, or NaN where the engine's order, a dictionary's and Excel's rule may not agree. */
const byText: Compare<string> = (a, b) => {
  const signs = [byCode(a, b), COLLATOR.compare(a, b), COLLATOR.compare(bare(a), bare(b))].map(Math.sign);
  return signs[0] === signs[1] && signs[1] === signs[2] ? (signs[0] ?? 0) : Number.NaN;
};

function rowOf<T>(cells: Row<T>["cells"], compare: Compare<T>): Row<T> {
  let [rising, falling] = [true, true];
  const twice: T[] = [];
  const parted: T[] = [];
  cells.forEach((c, i) => {
    const before = cells[i - 1];
    if (before === undefined) return;
    const d = compare(before.v, c.v);
    if (!(d <= 0)) rising = false;
    if (!(d >= 0)) falling = false;
    if (d !== 0) return;
    twice.push(c.v);
    if (c.at > before.at + 1) parted.push(c.v);
  });
  return { cells, rising, falling, twice, parted };
}

/** Whether the row's own cells settle the nearest value: "key" where the value looked for says it. */
function settled<T>(
  row: Row<T>,
  way: "below" | "above",
  key: T | null,
  compare: Compare<T>,
): "yes" | "no" | "key" {
  // Of equal values in a falling list no source says which one Excel takes.
  const double = way === "below" ? row.parted : row.twice;
  if (key === null)
    return (way === "below" ? row.rising : row.falling) && double.length === 0 ? "yes" : "key";
  const signs = row.cells.map((c) => compare(c.v, key));
  if (signs.includes(Number.NaN)) return "no";
  const before = signs.map((d) => (way === "below" ? d <= 0 : d >= 0));
  const parts = (from: number): boolean =>
    before.every((x, i) => i <= from || !x || before[i - 1] === true);
  // A search by halves looks at a list's first cell, its heading, only where the two below are past the value.
  const [first, second, third] = row.cells;
  const heading =
    before[1] === true &&
    before[2] === true &&
    second?.at === (first?.at ?? 0) + 1 &&
    third?.at === (first?.at ?? 0) + 2;
  if (!parts(0) && !(heading && parts(1))) return "no";
  return double.some((v) => compare(v, key) === 0) ? "no" : "yes";
}

/** Whether a list's cells settle the nearest value whatever is looked for. */
const inOrder = (f: Facts, way: "below" | "above"): boolean =>
  !f.truths && settled(f.numbers, way, null, byNumber) === "yes" && settled(f.texts, way, null, byText) === "yes";

const NUMERIC_OP: ReadonlySet<string> = new Set(["+", "-", "*", "/", "^"]);
/** Arithmetic, or a function of numbers, which gives a number or an error. */
function givesNumber(n: FormulaNode): boolean {
  const x = inner(n);
  if (x.kind === "binary") return NUMERIC_OP.has(x.op);
  if (x.kind === "call") return NUMERIC.has(functionName(x.name));
  return (x.kind === "prefix" && x.op === "-") || (x.kind === "postfix" && x.op === "%");
}

/** What the value looked for is: known, a number not known, or not known at all. */
type Key = CellValue | "number" | "unknown";

class Decider {
  readonly notComputed = new Map<string, string>();
  readonly needs: LookupNeed[] = [];
  readonly #b: BookReading;
  readonly #outcome: Ok;
  readonly #probe: (id: string) => EngineValue | undefined;
  readonly #facts = new Map<string, Facts>();
  readonly #grown: ReadonlySet<SheetKey>;

  constructor(b: BookReading, outcome: Ok, probe: (id: string) => EngineValue | undefined) {
    this.#b = b;
    this.#outcome = outcome;
    this.#probe = probe;
    this.#grown = grownSheets(b, outcome);
  }

  cell(c: CellModel, plan: LookupPlan): void {
    const cuts = formulaFacts(c, this.#b.book)?.cuts ?? [];
    const start = (n: FormulaNode): number => plan.tokens.list[n.from]?.start ?? 0;
    for (const [i, l] of plan.lookups.entries()) {
      if (isCut(cuts, [start(l.node), start(l.node)])) continue;
      const id = `${keyOf(c.at)}@lookup${i}`;
      const why = this.#unsettled(c, plan.tokens, l, id);
      if (why === null || !this.#reached(c, plan.tokens, l, id)) continue;
      this.notComputed.set(keyOf(c.at), why);
    }
  }

  /** Why the lookup's answer is not settled, or null; an expression it hangs on is asked for. */
  #unsettled(c: CellModel, t: Tokens, l: Lookup, id: string): string | null {
    if (l.way === "exact") return null;
    const spills = c.formula?.storage === "dynamic_array" || c.formula?.storage === "array";
    if (spills || (l.many && !l.each)) return severalAtOnce(l);
    if (l.way === null && l.fn === "MATCH") return WORKED_OUT_TYPE;
    if (l.line === null || (l.line.kind === "cells" && this.#grown.has(l.line.range.sheet)))
      return unseen(l);
    if (l.fn === "LOOKUP" && l.gives === null) return NO_ANSWERS;
    if (lengthOf(l.line) === 1) return unseen(l);
    const way = l.way ?? "below";
    const facts = this.#factsOf(l.line);
    if (l.many) return inOrder(facts, way) ? null : severalAtOnce(l);
    const key = this.#key(c, t, l, id);
    const asks = (row: "yes" | "no" | "key"): boolean => {
      if (row === "key") this.#ask({ id: `${id}k`, cell: c, t, node: l.key });
      return row !== "yes";
    };
    const known = typeof key === "string" ? null : key;
    const [number, text] = [
      known?.kind === "number" ? known.n : null,
      known?.kind === "text" ? known.s : null,
    ];
    if (number !== null || known === null)
      if (asks(settled(facts.numbers, way, number, byNumber))) return this.#disorder(c, l, "numbers");
    if (text !== null && asks(settled(facts.texts, way, text, byText))) return this.#disorder(c, l, "texts");
    if (known?.kind === "bool" && facts.truths) return this.#disorder(c, l, "texts");
    if (key !== "unknown" || (facts.texts.cells.length === 0 && !facts.truths)) return null;
    // Only its value tells whether it is a text, and how that stands among the list's.
    this.#ask({ id: `${id}k`, cell: c, t, node: l.key });
    return facts.texts.rising && way === "below" && !this.#open(c, t, l.key) ? null : this.#disorder(c, l, "texts");
  }

  #open(c: CellModel, t: Tokens, n: FormulaNode): boolean {
    return probeable(this.#b, c, t, n);
  }

  #ask(n: LookupNeed): void {
    if (this.#open(n.cell, n.t, n.node)) this.needs.push(n);
  }

  #key(c: CellModel, t: Tokens, l: Lookup, id: string): Key {
    const literal = literalValue(l.key, t);
    if (literal !== null) return literal;
    const probed = this.#probe(`${id}k`);
    if (probed !== undefined) return probed.kind === "blank" ? { kind: "number", n: 0 } : probed;
    const x = inner(l.key);
    const k = x.kind === "leaf" ? t.list[x.from] : undefined;
    const ref = k?.kind === "ref" ? refOf(k, sheetNamesOf(this.#b.model)) : null;
    const at = ref === null || ref === "unread" ? null : oneCell(this.#b, ref, c);
    if (at === null) return givesNumber(l.key) ? "number" : "unknown";
    const v = valueAt(this.#b.model, this.#outcome, at);
    return v === null || v.kind === "blank" ? { kind: "number", n: 0 } : v;
  }

  /** Whether every IF around the lookup takes its branch, by its condition worked out; true where ao cannot tell. */
  #reached(c: CellModel, t: Tokens, l: Lookup, id: string): boolean {
    return l.guards.every((g, i) => {
      const gid = `${id}?${i}`;
      this.#ask({ id: gid, cell: c, t, node: g.node });
      const v = this.#probe(gid);
      if (v?.kind === "bool") return v.b === g.want;
      return v?.kind === "number" ? (v.n !== 0) === g.want : true;
    });
  }

  #factsOf(line: Source): Facts {
    if (line.kind === "braces") return factsOf(line.rows.flat());
    const r = line.range;
    const key = `${String(r.sheet)} ${r.top} ${r.left} ${r.bottom} ${r.right}`;
    let known = this.#facts.get(key);
    if (known === undefined) {
      const values: (EngineValue | null)[] = [];
      for (let row = r.top; row <= r.bottom; row++)
        for (let col = r.left; col <= r.right; col++)
          values.push(valueAt(this.#b.model, this.#outcome, { sheet: r.sheet, row, col }));
      known = factsOf(values);
      this.#facts.set(key, known);
    }
    return known;
  }

  #disorder(c: CellModel, l: Lookup, of: "numbers" | "texts"): string {
    const r = l.line?.kind === "cells" ? l.line.range : null;
    const sheet = this.#b.model.sheets.find((s) => s.key === r?.sheet);
    const where = r === null ? "its list" : formatA1(r, r.sheet === c.at.sheet ? null : (sheet?.name ?? null));
    const order = l.way === "above" ? "falling" : "rising";
    const what =
      of === "numbers"
        ? `which is not in ${order} order, so what Excel gives depends on where its search lands`
        : `whose texts are not in ${order} order, or hold a sign or an accent that Excel may order otherwise than ao`;
    return `${l.fn} of the nearest value over ${where}, ${what}: sort the list, or ${itself(l)}`;
  }
}

/** What to write for a lookup of the value itself, in place of the nearest. */
const itself = (l: Lookup): string =>
  l.fn === "LOOKUP"
    ? "write =INDEX(B2:B9,MATCH(E1,A2:A9,0)) for the value itself"
    : `write ${l.fn === "MATCH" ? "0" : "FALSE"} as its last argument for the value itself`;

const unseen = (l: Lookup): string =>
  `${l.fn} of the nearest value over a list the formula works out, or one cell, whose order ao does not see: name the list's cells, as A2:A9, or ${itself(l)}`;
const severalAtOnce = (l: Lookup): string =>
  `${l.fn} of the nearest value for several values at once, which ao works out only inside SUMPRODUCT and over a list in order: write one ${l.fn} a row, for one cell's value`;
const WORKED_OUT_TYPE =
  "MATCH whose last argument the formula works out: write 1 for the nearest value below, -1 for the nearest above or 0 for the value itself";
const NO_ANSWERS =
  "LOOKUP whose list to answer from is worked out, or shorter than the list it searches: name the cells of both, as =LOOKUP(E1,A2:A9,B2:B9)";

function factsOf(values: readonly (EngineValue | null)[]): Facts {
  const numbers: { at: number; v: number }[] = [];
  const texts: { at: number; v: string }[] = [];
  let truths = false;
  values.forEach((v, at) => {
    if (v?.kind === "number") numbers.push({ at, v: v.n });
    else if (v?.kind === "text") texts.push({ at, v: v.s });
    else if (v?.kind === "bool") truths = true;
  });
  return { numbers: rowOf(numbers, byNumber), texts: rowOf(texts, byText), truths };
}

/** Sheets on which a formula's list now reaches past the cells the file held, where a search was cut. */
function grownSheets(b: BookReading, outcome: Ok): ReadonlySet<SheetKey> {
  const out = new Set<SheetKey>();
  let spills = false;
  for (const c of allCells(b.model)) if (c.formula?.storage === "dynamic_array") spills = true;
  if (!spills) return out;
  const used = new Map(b.model.sheets.map((s) => [s.key, s.used] as const));
  for (const key of outcome.values.keys()) {
    const at = cellOfKey(key);
    const r = at === null ? null : used.get(at.sheet);
    if (at !== null && r != null && (at.row > r.bottom || at.col > r.right)) out.add(at.sheet);
  }
  return out;
}

/** The lookups of the nearest value whose answer the evaluated cells do not settle, with what would tell more. */
export function decideLookups(
  b: BookReading,
  outcome: Ok,
  probe: (id: string) => EngineValue | undefined,
): LookupDecision {
  const reader = new LookupReader(b.model);
  const d = new Decider(b, outcome, probe);
  for (const c of allCells(b.model)) {
    if (c.formula === null || outcome.unsupported.has(keyOf(c.at))) continue;
    const plan = reader.read(c.formula.stored, c.at);
    if (plan !== null) d.cell(c, plan);
  }
  return d;
}
