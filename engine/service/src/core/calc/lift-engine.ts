// A function of one value handed several inside SUMPRODUCT or another function that works its arguments out as arrays,
// as MOD(ROW(B2:B9),2) or COUNTIF(A2:A9,A2:A9). Excel works it out for each; IronCalc 0.9.1 takes one of them, or 0. So
// it is handed MAP over the several values, the call of one of them inside, cells of a range by themselves too, as
// LEN(B2:B9).
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import { functionName, type FormulaNode, type Tokens } from "../formula/index.ts";
import type { Rewriting } from "./rewriting.ts";
import { childrenOf, inner, literalValue, type CallNode, type Source } from "./sources.ts";

/** Functions that work every argument out as arrays. */
export const WHOLE: ReadonlySet<string> = new Set(["SUMPRODUCT", "MMULT", "MDETERM", "MINVERSE"]);
/** Functions that give one of their arguments, which is taken as they are. */
const GIVES: ReadonlySet<string> = new Set(["IF", "CHOOSE"]);
/**
 * What a place of a formula takes of several values: all, of cells and of lists in braces ("whole"), all of a list in
 * braces but one cell of a range ("lists"), as in SUM, one alone ("one"), as a cell does, or what a formula that
 * spills gives, which is the engine's to work out ("spill").
 */
export type Takes = "whole" | "lists" | "one" | "spill";

/** What a call's argument takes, in a call at a place that takes `outside`. */
export function takes(call: CallNode, arg: FormulaNode, outside: Takes): Takes {
  const fn = functionName(call.name);
  const list = fn === "INDEX" ? call.args[0] === arg : fn === "AGGREGATE" && call.args.indexOf(arg) === 2;
  if (outside === "whole" || WHOLE.has(fn) || list) return "whole";
  const entry = FUNCTION_CATALOG.functions.get(fn);
  if (entry === undefined || GIVES.has(fn)) return outside;
  const i = call.args.indexOf(arg);
  return argKind(entry, i) === "array" && NTH[fn] !== i ? "lists" : outside;
}
/** Functions the engine works out over several values itself, and IF, which takes one cell of a range in Excel too. */
const OWN: ReadonlySet<string> = new Set(
  "MONTH YEAR DAY WEEKDAY IF INDEX OFFSET INDIRECT ROW COLUMN".split(" "),
);
/** Functions of several values that no source shows Excel's answer of there, and the engine gives #VALUE! for. */
const UNSHOWN: ReadonlySet<string> = new Set(["N", "T", "TYPE", "ISFORMULA"]);
/** Functions that take each of the places OFFSET gives for several rows. */
const PLACES: ReadonlySet<string> = new Set(["SUBTOTAL", "COUNTIF", "SUMIF", "COUNTBLANK", "AVERAGEIF"]);

/**
 * Functions of the old Analysis ToolPak, which take no cells of a range where they take one value: Excel gives #VALUE!
 * for them there, and works out a list made of them, +B2:B9 (exceljet.net/articles/why-some-excel-functions-wont-spill).
 */
const NO_RANGE: ReadonlySet<string> = new Set(
  `ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMPRINC DISC DOLLARDE
  DOLLARFR DURATION EFFECT FVSCHEDULE INTRATE MDURATION NOMINAL ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC
  PRICEMAT RECEIVED TBILLEQ TBILLPRICE TBILLYIELD XNPV YIELD YIELDDISC YIELDMAT BESSELI BESSELJ BESSELK BESSELY BIN2DEC
  BIN2HEX BIN2OCT COMPLEX CONVERT DEC2BIN DEC2HEX DEC2OCT DELTA ERF ERFC GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY
  IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMREAL IMSIN IMSQRT IMSUB OCT2BIN OCT2DEC OCT2HEX
  FACTDOUBLE MROUND QUOTIENT RANDBETWEEN SERIESSUM SQRTPI EDATE EOMONTH NETWORKDAYS WEEKNUM WORKDAY YEARFRAC ISEVEN ISODD
  ASC WORKDAY.INTL NETWORKDAYS.INTL ERF.PRECISE ERFC.PRECISE`.split(/\s+/u),
);

/** Excel has IF take a range's cells one by one in an array formula alone (exceljet.net/formulas/sumproduct-with-if). */
const IF_BY_CELL =
  'IF over the cells of a range inside SUMPRODUCT, which Excel works out one by one only in an array formula: multiply by the condition in its place, as =SUMPRODUCT((A2:A9="x")*B2:B9)';
/** IFERROR and IFNA alike, whose first argument is of the value class (core/sheet-ops/taken-as-one.ts). */
const errorByCell = (fn: string): string =>
  `${fn} over the cells of a range inside SUMPRODUCT, which Excel works out one by one only in an array formula: write SUM in its place, as =SUM(${fn}(B2:B9,0)), which a save enters as one`;
const ROWS = "work the rows out in a column of their own";

type Shape = readonly [number, number];
/** How many values an expression is: its shape, "unknown" for several ao cannot count, null for one. */
export type Several = Shape | "unknown" | null;

const same = (a: Several, b: Several): boolean =>
  a !== null && b !== null && a !== "unknown" && b !== "unknown" && a[0] === b[0] && a[1] === b[1];

/** The shape two are worked out together in: a single row or column of one goes along every one of the other. */
function together(a: Several, b: Several): Several {
  if (a === null || b === null) return a ?? b;
  if (a === "unknown" || b === "unknown") return "unknown";
  const along = (x: number, y: number): number => (x === 1 ? y : y === 1 || x === y ? x : 0);
  const [height, width] = [along(a[0], b[0]), along(a[1], b[1])];
  return height * width === 0 ? "unknown" : [height, width];
}

const joint = (all: readonly Several[]): Several => all.reduce(together, null);

/** The column or row number a lookup gives, one value though the catalog has it a list. */
const NTH: Readonly<Record<string, number>> = { VLOOKUP: 2, HLOOKUP: 2 };

const valueArgs = (call: CallNode): readonly FormulaNode[] => {
  const fn = functionName(call.name);
  const entry = FUNCTION_CATALOG.functions.get(fn);
  if (entry === undefined) return [];
  return call.args.filter((a, i) => a !== null && (argKind(entry, i) === "value" || NTH[fn] === i)) as FormulaNode[];
};

/** A formula's tokens, and the cells or the braces an expression of it names. */
interface Placed {
  readonly t: Tokens;
  /** Whether it is an array formula, in which IF takes the cells of a range one by one. */
  readonly array?: boolean;
  source(n: FormulaNode): Source | null;
}

/** Whether an INDIRECT is given a text put together that names lines or a range: it holds a colon. */
export function namesLines(n: FormulaNode | null | undefined, t: Tokens): boolean {
  const call = n == null ? null : inner(n);
  const of = call?.kind === "call" && functionName(call.name) === "INDIRECT" ? call.args[0] : null;
  return of != null && t.list.slice(of.from, of.to).some((k) => k.kind === "string" && t.text.slice(k.start, k.end).includes(":"));
}

const isZero = (n: FormulaNode | null | undefined, r: Placed): boolean => {
  const v = n == null ? null : literalValue(n, r.t);
  return n === null || (v?.kind === "number" && v.n === 0);
};

/** One value where one is looked for in a line of cells or values and given from one as long; else ao does not tell. */
function lookedUp(fn: string, call: CallNode, r: Placed): Several {
  const [key, list, from] = call.args.map((a) => (a === null ? null : severalOf(a, r, true)));
  if (key !== null) return "unknown";
  const line = list != null && list !== "unknown" && (list[0] === 1 || list[1] === 1);
  return fn === "XMATCH" || (line && same(list, from ?? null)) ? null : "unknown";
}

function severalOfCall(call: CallNode, r: Placed, cells: boolean): Several {
  const fn = functionName(call.name);
  if (fn === "ROW" || fn === "COLUMN") {
    const of = call.args[0] == null ? null : severalOf(call.args[0], r, cells);
    if (of === null && namesLines(call.args[0], r.t)) return "unknown";
    if (of === null || of === "unknown") return of;
    return fn === "ROW" ? [of[0], 1] : [1, of[1]];
  }
  if (fn === "INDEX") return isZero(call.args[1], r) || isZero(call.args[2], r) ? "unknown" : null;
  if (cells && (fn === "XLOOKUP" || fn === "XMATCH")) return lookedUp(fn, call, r);
  if (FUNCTION_CATALOG.functions.get(fn)?.result === "array") return cells ? "unknown" : null;
  if (fn === "IF" && r.array === true) return joint(call.args.map((a) => (a === null ? null : severalOf(a, r, cells))));
  return joint(valueArgs(call).map((a) => severalOf(a, r, cells)));
}

/** How many values an expression is; cells of a range are one where `cells` is false. */
export function severalOf(n: FormulaNode, r: Placed, cells: boolean): Several {
  const x = inner(n);
  if (x.kind === "call") return severalOfCall(x, r, cells);
  const s = r.source(x);
  if (s?.kind === "cells") {
    if (!cells) return null;
    const shape: Shape = [s.range.bottom - s.range.top + 1, s.range.right - s.range.left + 1];
    return shape[0] * shape[1] === 1 ? null : shape;
  }
  if (s?.kind === "braces") return [s.rows.length, s.rows[0]?.length ?? 0];
  if (x.kind === "array" || (cells && x.kind === "binary" && x.op === ":")) return "unknown";
  return joint(childrenOf(x).map((c) => severalOf(c, r, cells)));
}

/** Whether an expression gives several values at a place that takes `here` of them. */
export const severalAt = (n: FormulaNode, here: Takes, r: Placed): boolean =>
  here !== "one" && severalOf(n, r, here !== "lists") !== null;

/** CHOOSE of several places of ranges, CHOOSE({1,2},C2:C9,A2:A9), or IF({1,0},C2:C9,A2:A9): Excel gives both side by side. */
const columnsChosen = (call: CallNode, r: Placed): boolean => {
  const fn = functionName(call.name);
  const [index, ...options] = call.args;
  if (index == null || (fn !== "CHOOSE" && !(fn === "IF" && inner(index).kind === "array"))) return false;
  return severalOf(index, r, false) !== null && options.some((o) => o !== null && severalOf(o, r, true) !== null);
};
const CHOSEN =
  "a list in braces giving several ranges side by side: name the cells themselves, as =INDEX(A2:A9,MATCH(\"Elm\",C2:C9,0)) to look up a value to the left";

/** The expressions of several values a call takes one of: its own arguments, or those of an OFFSET it looks at. */
function takenOneByOne(call: CallNode, r: Rewriting, cells: boolean): readonly FormulaNode[] {
  const fn = functionName(call.name);
  const several = (a: FormulaNode | null | undefined): a is FormulaNode => a != null && severalOf(a, r, cells) !== null;
  if (/^IF(?:ERROR|NA)?$/u.test(fn) && !r.array && several(call.args[0]) && severalOf(call.args[0], r, false) === null)
    r.refuse(fn === "IF" ? IF_BY_CELL : errorByCell(fn));
  if (OWN.has(fn)) return [];
  if (UNSHOWN.has(fn)) {
    if (cells && several(call.args[0])) r.refuse(`${fn} of several values at once: ${ROWS}`);
    return [];
  }
  const own = valueArgs(call).filter(several);
  const range = cells && NO_RANGE.has(fn) ? own.find((a) => r.source(a)?.kind === "cells") : undefined;
  if (range !== undefined) {
    const text = r.written(range, new Map());
    r.refuse(`${fn} of cells of a range, for which Excel gives #VALUE!: write +${text} there, which makes a list of them`);
    return [];
  }
  if (!PLACES.has(fn)) return own;
  const offsets = call.args.flatMap((a) => {
    const x = a === null ? null : inner(a);
    return x?.kind === "call" && functionName(x.name) === "OFFSET" ? x.args.slice(1) : [];
  });
  return [...own, ...offsets.filter(several)];
}

/** Whether a function of one value is handed several anywhere in a formula, of which the engine by itself takes one. */
export function takesOneOfSeveral(n: FormulaNode, r: Placed): boolean {
  if (n.kind === "call" && !OWN.has(functionName(n.name)) && valueArgs(n).some((a) => severalOf(a, r, true) !== null)) return true;
  return childrenOf(n).some((c) => takesOneOfSeveral(c, r));
}

/** A call that takes several values one by one. */
export interface Lift {
  /** Those values' expressions, and how many values each is. */
  readonly each: readonly FormulaNode[];
  readonly shapes: readonly Several[];
  /** What the place the call stands at takes. */
  readonly takes: Takes;
}

const alone = (of: CallNode | null): string =>
  `${of === null ? "a list in braces" : `${functionName(of.name)} with a list in braces`}, of which Excel shows the first item's answer alone in one cell: put SUM, MAX, OR or another function that takes a list around it, or write the formula for one item`;

/** The calls of a formula that take several values one by one, and the arguments of any that are several, no cells. */
export interface Lifts {
  readonly calls: ReadonlyMap<CallNode, Lift>;
  readonly lists: ReadonlySet<FormulaNode>;
}

/** Those of a formula whose root stands at a place that takes `at`. */
export function liftsOf(root: FormulaNode, r: Rewriting, at: Takes): Lifts {
  const calls = new Map<CallNode, Lift>();
  const lists = new Set<FormulaNode>();
  const walk = (n: FormulaNode, here: Takes, of: CallNode | null): void => {
    if (n.kind === "array" && here === "one") r.refuse(alone(of));
    if (n.kind !== "call") {
      for (const c of childrenOf(n)) walk(c, here, of);
      return;
    }
    const cells = here === "whole";
    const each = cells || here === "lists" ? takenOneByOne(n, r, cells) : [];
    if (here !== "one" && columnsChosen(n, r)) r.refuse(CHOSEN);
    if (each.length > 0) calls.set(n, { each, shapes: each.map((a) => severalOf(a, r, cells)), takes: here });
    for (const a of n.args) {
      if (a === null) continue;
      const taken = takes(n, a, here);
      const several = (taken === "whole" || taken === "lists") && severalOf(a, r, taken === "whole") !== null;
      if (several && r.source(a)?.kind !== "cells") lists.add(a);
      walk(a, taken, n);
    }
  };
  walk(root, at, null);
  return { calls, lists };
}

const UNEVEN = `a function of one value for several at once whose counts ao does not tell to be alike: ${ROWS}`;

/**
 * A call worked out for each of the values, by a name for the one at hand; `write` hands on the call by its text, told
 * the name of the first of its lists and that list.
 */
export function lifted(
  call: CallNode,
  { each, shapes }: Lift,
  r: Rewriting,
  write: (text: string, value: string, list: string) => string,
): string | null {
  const shape = joint(shapes);
  if (each.length > 1 && shape === "unknown") return r.refuse(UNEVEN);
  const names = each.map(() => r.name());
  const lists = each.map((n) => r.text(n));
  const text = r.written(call, new Map(each.map((n, i) => [n, names[i] ?? ""])));
  const one = write(text, names[0] ?? "", lists[0] ?? "");
  if (shape === null || shape === "unknown" || shapes.every((s) => same(s, shape)))
    return `_xlfn.MAP(${lists.join(",")},_xlfn.LAMBDA(${names.join(",")},${one}))`;
  // MAP takes lists of one shape alone: a row beside a column is taken place by place.
  const [row, col] = [r.name(), r.name()];
  const whole = lists.map((text) => [r.name(), text] as const);
  const items = names.map((name, i) => {
    const [height, width] = shapes[i] as Shape;
    return `${name},INDEX(${whole[i]?.[0]},${height === 1 ? 1 : row},${width === 1 ? 1 : col})`;
  });
  const item = `_xlfn.LAMBDA(${row},${col},_xlfn.LET(${items.join(",")},${one}))`;
  return `_xlfn.LET(${whole.flat().join(",")},_xlfn.MAKEARRAY(${shape.join(",")},${item}))`;
}
