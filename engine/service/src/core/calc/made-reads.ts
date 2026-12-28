// What INDIRECT and OFFSET read. No text of a formula says it: INDIRECT("A"&ROW()-1) names a cell by a text it makes, so
// a graph takes such a formula to read anything, and every change would reach it. The texts and the numbers they are
// handed are worked out here first, at the formula's own cell, and the graph is told the cells they come to. A formula
// for which that cannot be learned stays one that may read anything.
import type { Calculator, EngineValue, OpenDocument } from "@agentic-office/contracts";
import { MAX_COLS, MAX_ROWS, type CellAt, type RangeAt } from "@agentic-office/types";
import { expressionOf, functionName, readFormula, relativeTokens, tokenizeFormula, type FormulaNode, type FormulaRef, type SheetNames, type Tokens } from "../formula/index.ts";
import { cellWith } from "../sml/index.ts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { graphOf, learnReads } from "./affected.ts";
import { formulaCells, keyOf, sheetOf, withCells } from "./cells.ts";
import { tell, toldOf, type MadeReads, type Told } from "./made-told.ts";
import { nameOf } from "./named.ts";
import { sheetNamesOf, tableCells } from "./ref-cells.ts";
import { partOfBook } from "./part-of-book.ts";
import { evaluateBook } from "./readings.ts";
import type { Whose } from "./region.ts";
import { spelled } from "./spelled-names.ts";

/** Between the values one cell works out for several places: a character that no address holds. */
const APART = "\u00a6";
const MADE: ReadonlySet<string> = new Set(["INDIRECT", "OFFSET"]);

/** A place of a formula that reads cells it makes the address of, with the expressions that say which. */
interface Site {
  readonly fn: "INDIRECT" | "OFFSET";
  /** What OFFSET starts from. */
  readonly from: RangeAt | null;
  readonly asks: readonly string[];
}

const textOf = (n: FormulaNode, t: Tokens): string => t.text.slice(t.list[n.from]?.start ?? 0, t.list[n.to - 1]?.end ?? 0);

function childrenOf(n: FormulaNode): readonly FormulaNode[] {
  switch (n.kind) {
    case "leaf":
    case "array":
      return [];
    case "group":
      return [n.inner];
    case "call":
      return n.args.filter((a) => a !== null);
    case "prefix":
    case "postfix":
      return [n.arg];
    case "binary":
      return [n.left, n.right];
  }
}
const isMade = (n: FormulaNode): boolean => n.kind === "call" && MADE.has(functionName(n.name));
const holdsMade = (n: FormulaNode): boolean => isMade(n) || childrenOf(n).some(holdsMade);

/** Functions that say the place of the cell they stand in, or of a sheet. */
const PLACED: ReadonlySet<string> = new Set(["ROW", "COLUMN", "CELL", "INFO", "SHEET", "SHEETS"]);
const placedIn = (n: FormulaNode): boolean => !isMade(n) && ((n.kind === "call" && PLACED.has(functionName(n.name))) || childrenOf(n).some(placedIn));

/** The cells a reference names, whose name, table or sheet the workbook has; null for one of another kind. */
function rangeOf(model: WorkbookModel, r: FormulaRef, at: CellAt): RangeAt | null {
  switch (r.kind) {
    case "cell":
    case "range":
      return { sheet: r.sheet ?? at.sheet, ...r.range };
    case "whole_rows":
      return { sheet: r.sheet ?? at.sheet, top: r.first, bottom: r.last, left: 1, right: MAX_COLS };
    case "whole_cols":
      return { sheet: r.sheet ?? at.sheet, top: 1, bottom: MAX_ROWS, left: r.first, right: r.last };
    case "structured":
      return tableCells(model, r, at)?.[0] ?? null;
    case "name": {
      const n = nameOf(model, r.name, r.sheet ?? at.sheet);
      const [only, more] = n?.refs ?? [];
      return n === undefined || only === undefined || more !== undefined || only.kind === "name" || only.span[1] - only.span[0] !== n.formula.length ? null : rangeOf(model, only, at);
    }
    case "three_d":
    case "external":
      return null;
  }
}

/** Whether all that the formula names stands in the workbook, so nothing but its made addresses is unknown. */
const isPlaced = (model: WorkbookModel, c: CellModel): boolean =>
  c.formula?.parsed === true &&
  c.formula.refs.every((r) => {
    if (r.kind === "structured") return tableCells(model, r, c.at) !== null;
    const n = r.kind === "name" ? nameOf(model, r.name, r.sheet ?? c.at.sheet) : null;
    return n === null || (n !== undefined && n.refs.every((x) => x.kind !== "name"));
  });

function sitesOf(model: WorkbookModel, c: CellModel): { readonly sites: readonly Site[]; readonly saysPlace: boolean } | null {
  const f = c.formula;
  // An array formula's address may be several.
  if (f === null || f.spill !== null || !isPlaced(model, c)) return null;
  // Of a range that ends in one, A1:OFFSET(A1,2,0), the cells between are read too.
  if ((f.beyond?.between.length ?? 0) > 0) return null;
  const read = tokenizeFormula(f.stored);
  const root = read.ok ? expressionOf(read.tokens) : null;
  if (!read.ok || root === null || f.functions.includes("LET") || f.functions.includes("LAMBDA")) return null;
  const t = read.tokens;
  const out: Site[] = [];
  const walk = (n: FormulaNode): boolean => {
    if (!isMade(n) || n.kind !== "call") return childrenOf(n).every(walk);
    const [first, ...more] = n.args;
    if (first == null || n.args.some((a) => a !== null && holdsMade(a))) return false;
    if (functionName(n.name) === "INDIRECT") {
      // Its second argument has it read R1C1.
      if (more.length > 0) return false;
      out.push({ fn: "INDIRECT", from: null, asks: [textOf(first, t)] });
      return true;
    }
    const [a, z] = [t.list[first.from]?.start ?? 0, t.list[first.to - 1]?.end ?? 0];
    const r = f.refs.find((x) => x.span[0] === a && x.span[1] === z);
    const from = r === undefined ? null : rangeOf(model, r, c.at);
    if (from === null) return false;
    out.push({ fn: "OFFSET", from, asks: [0, 1, 2, 3].map((k) => (more[k] == null ? '""' : textOf(more[k], t))) });
    return true;
  };
  return walk(root) && out.length > 0 ? { sites: out, saysPlace: placedIn(root) } : null;
}

/** The cells OFFSET comes to by the numbers it is handed; none where they lie off the sheet, null for no numbers. */
function offset(from: RangeAt, said: readonly string[]): RangeAt[] | null {
  const n = said.map((s) => (s === "" ? null : Number(s)));
  if (n.some((x) => x !== null && !Number.isFinite(x))) return null;
  const [down, along, height, width] = n.map((x) => (x === null ? null : Math.trunc(x)));
  const span = (start: number, had: number, size: number | null | undefined): [number, number] => {
    const by = size == null || size === 0 ? had : size;
    return by > 0 ? [start, start + by - 1] : [start + by + 1, start];
  };
  const [top, bottom] = span(from.top + (down ?? 0), from.bottom - from.top + 1, height);
  const [left, right] = span(from.left + (along ?? 0), from.right - from.left + 1, width);
  return top < 1 || left < 1 || bottom > MAX_ROWS || right > MAX_COLS ? [] : [{ sheet: from.sheet, top, bottom, left, right }];
}

/** The cells a text names, as INDIRECT reads it: none where it is no address, null for one that is not told here. */
function named(model: WorkbookModel, names: SheetNames, said: string, at: CellAt): RangeAt[] | null {
  const text = said.trim();
  const read = readFormula(text, names);
  if (!read.parsed) return [];
  const [only] = read.refs;
  if (only === undefined || only.span[0] !== 0 || only.span[1] !== text.length) return read.refs.length === 0 ? [] : null;
  if (only.kind === "external") return [];
  const range = rangeOf(model, only, at);
  return range === null ? null : [range];
}

const saidBy = (v: EngineValue | undefined): string | null => (v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : v?.kind === "blank" ? "" : null);

/** Whether a range holds any of the cells. */
function readsAny(cells: readonly CellAt[]): (r: RangeAt) => boolean {
  const rows = new Map<string, Set<number>>();
  for (const at of cells) {
    const key = `${String(at.sheet)}:${at.col}`;
    const on = rows.get(key) ?? new Set<number>();
    rows.set(key, on.add(at.row));
  }
  const columns = [...rows].map(([key, on]) => ({ sheet: key.split(":")[0], col: Number(key.split(":")[1]), on }));
  const known = new Map<string, boolean>();
  return (r) => {
    if (r.top === r.bottom && r.left === r.right) return rows.get(`${String(r.sheet)}:${r.left}`)?.has(r.top) === true;
    const key = `${String(r.sheet)}:${r.top}:${r.left}:${r.bottom}:${r.right}`;
    const had = known.get(key);
    if (had !== undefined) return had;
    const found = columns.some((c) => c.sheet === String(r.sheet) && c.col >= r.left && c.col <= r.right && c.on.values().some((row) => row >= r.top && row <= r.bottom));
    known.set(key, found);
    return found;
  };
}

/**
 * Has the workbook's graph know what its INDIRECT and OFFSET formulas read. `fresh`: the cells whose value the file's no
 * longer tells, which are worked out anew where an address hangs on them.
 */
export async function learnMadeReads(calculator: Calculator, doc: OpenDocument, model: WorkbookModel, fresh: readonly CellAt[], deadlineMs: number, whose?: Whose): Promise<Told> {
  const had = toldOf(model);
  if (had !== undefined) return had;
  const graph = graphOf(model);
  const nothing: Told = { making: graph.opaque, reads: new Map() };
  if (graph.opaque.length === 0 || deadlineMs <= 0) return nothing;
  const names = sheetNamesOf(model);
  const sites = new Map<CellModel, NonNullable<ReturnType<typeof sitesOf>>>();
  const asking = new Map<CellModel, CellModel>();
  for (const at of graph.opaque) {
    const c = sheetOf(model, at.sheet)?.cells.get(at.row, at.col);
    const own = c === undefined ? null : spelled(c, model);
    const found = own === null ? null : sitesOf(model, own);
    if (c === undefined || own?.formula == null || found === null) continue;
    const stored = found.sites.flatMap((s) => s.asks).map((a) => (a === '""' ? a : `(${a})`)).join(`&"${APART}"&`);
    const t = tokenizeFormula(`""&${stored}`);
    if (!t.ok) continue;
    const { beyond: _, ...f } = own.formula;
    const formula = { ...f, ...readFormula(t.tokens.text, names), storage: "plain" as const, shared: null, spill: null, stored: t.tokens.text, relative: relativeTokens(t.tokens, at) };
    sites.set(c, found);
    asking.set(c, cellWith(c, { cm: null, formula, cached: null }));
  }
  if (sites.size === 0) return nothing;
  const book = withCells(model, asking);
  const asked = graphOf(book);
  // One that reads what another of them comes to is not learned: that is not worked out here.
  const reads = readsAny(graph.opaque);
  const behind = new Set(asked.closure(formulaCells(book).flatMap((c) => (asked.precedents(c.at).some(reads) ? [c.at] : []))).map(keyOf));
  const wanted = [...sites.keys()].filter((c) => !behind.has(keyOf(c.at)));
  if (wanted.length === 0) return nothing;
  const anew = new Set(asked.closure(fresh).map(keyOf));
  const upstream = wanted.some((c) => anew.has(keyOf(c.at))) ? formulaCells(book).filter((c) => anew.has(keyOf(c.at)) && !asking.has(c)).map((c) => c.at) : [];
  const part = partOfBook(book, [...wanted.map((c) => c.at), ...upstream]).model;
  const { outcome } = await evaluateBook(calculator, doc, part, deadlineMs, whose);
  if (!outcome.ok) return nothing;
  const told = new Map<string, MadeReads>();
  for (const c of wanted) {
    const said = saidBy(outcome.values.get(keyOf(c.at)))?.split(APART);
    const { sites: all = [], saysPlace = false } = sites.get(c) ?? {};
    if (said?.length !== all.reduce((n, s) => n + s.asks.length, 0) || outcome.unsupported.has(keyOf(c.at))) continue;
    let k = 0;
    const each = all.map((s) => {
      const own = said.slice(k, (k += s.asks.length));
      return s.from === null ? named(model, names, own[0] ?? "", c.at) : offset(s.from, own);
    });
    if (each.every((r) => r !== null)) told.set(keyOf(c.at), { ranges: each.flat(), saysPlace });
  }
  learnReads(model, new Map([...told].map(([key, r]) => [key, r.ranges])));
  const all: Told = { making: graph.opaque, reads: told };
  tell(model, all);
  return all;
}

/** The draft a batch began from that moved lines or sheets. */
export interface Moved {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  /** The formulas whose value may follow their place or a sheet's, where the batch leaves them. */
  readonly placed: readonly CellAt[];
  /** A cell's address there; null for one the batch put in. */
  readonly was: (at: CellAt) => CellAt | null;
}

/** Up to so many lines, each of a range is held against the one it was; of a larger one its first and its last. */
const EACH = 10_000;

function sameRange(now: RangeAt, then: RangeAt, was: Moved["was"]): boolean {
  if (now.sheet !== then.sheet || now.bottom - now.top !== then.bottom - then.top || now.right - now.left !== then.right - then.left) return false;
  if (now.top === 1 && now.bottom === MAX_ROWS) return now.left === then.left;
  const lines = (first: number, last: number): number[] => (last - first < EACH ? Array.from({ length: last - first + 1 }, (_, k) => first + k) : [first, last]);
  const row = lines(now.top, now.bottom).every((n) => was({ sheet: now.sheet, row: n, col: now.left })?.row === then.top + n - now.top);
  return row && lines(now.left, now.right).every((n) => was({ sheet: now.sheet, row: now.top, col: n })?.col === then.left + n - now.left);
}

/**
 * The formulas that read other cells by the addresses they make than before the batch, and those whose value may follow
 * their place: what a batch reaches with no cell of theirs written. The workbook's graph knows what they read then.
 */
export async function readOtherwise(input: {
  readonly calculator: Calculator;
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  readonly set: readonly CellAt[];
  readonly rewritten: readonly CellAt[];
  readonly moved?: Moved;
  readonly deadlineMs: number;
  readonly whose?: Whose;
}): Promise<CellAt[]> {
  const { calculator, doc, model, moved, whose } = input;
  const started = performance.now();
  const now = await learnMadeReads(calculator, doc, model, [...input.set, ...input.rewritten, ...(moved?.placed ?? [])], input.deadlineMs, whose);
  if (moved === undefined) return [];
  const { placed, was } = moved;
  const left = input.deadlineMs - (performance.now() - started);
  const before = now.reads.size === 0 ? null : await learnMadeReads(calculator, moved.doc, moved.model, [], left, whose);
  const follows = new Set(placed.map(keyOf));
  // One that could not be told may read anything, before as now: the graph has it so.
  const others = now.making.filter((at) => !follows.has(keyOf(at)) && now.reads.has(keyOf(at)));
  return [...placed, ...others].filter((at) => {
    const own = now.reads.get(keyOf(at));
    const old = was(at);
    const had = old === null ? undefined : before?.reads.get(keyOf(old));
    if (own === undefined || had === undefined || (own.saysPlace && follows.has(keyOf(at)))) return true;
    return own.ranges.length !== had.ranges.length || own.ranges.some((r, k) => !sameRange(r, had.ranges[k] ?? r, was));
  });
}
