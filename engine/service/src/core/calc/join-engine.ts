// Numbers and texts joined as Excel joins them. A number made a text keeps 15 digits, where IronCalc 0.9.1 writes
// every digit of the double (12.299999999999999 for 12.3), in & and in each function of texts. TEXTJOIN told to pass
// over empty values passes over a text of nothing too, which the engine keeps with its separator. So a number that may
// hold more digits is handed rounded, and TEXTJOIN as its values joined one by one.
import { functionName, type FormulaNode } from "../formula/index.ts";
import { inText } from "./number-text.ts";
import { COMPARES, type Rewriting, type Rule } from "./rewriting.ts";
import { inner, literalValue, type CallNode } from "./sources.ts";

/** Where each function takes a text: every argument, or those listed. */
const TEXTS: Readonly<Record<string, readonly number[] | "all">> = {
  CONCATENATE: "all",
  EXACT: "all",
  LEFT: [0],
  RIGHT: [0],
  MID: [0],
  LEN: [0],
  UPPER: [0],
  LOWER: [0],
  PROPER: [0],
  TRIM: [0],
  CLEAN: [0],
  CODE: [0],
  REPT: [0],
  SUBSTITUTE: [0, 1, 2],
  REPLACE: [0, 3],
  FIND: [0, 1],
  SEARCH: [0, 1],
  TEXTBEFORE: [0, 1],
  TEXTAFTER: [0, 1],
};

/** Functions whose value is a text, or a number of few digits. */
const SHORT: ReadonlySet<string> = new Set(
  (
    "TEXT LEFT RIGHT MID UPPER LOWER PROPER TRIM CLEAN CONCATENATE CONCAT TEXTJOIN SUBSTITUTE REPLACE REPT CHAR UNICHAR " +
    "FIXED DOLLAR ADDRESS TEXTBEFORE TEXTAFTER LEN COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS ROW ROWS COLUMN COLUMNS " +
    "MATCH XMATCH FIND SEARCH YEAR MONTH DAY WEEKDAY WEEKNUM ISOWEEKNUM HOUR MINUTE SECOND TODAY DATE EDATE EOMONTH " +
    "DATEDIF NETWORKDAYS WORKDAY ROUND ROUNDUP ROUNDDOWN INT TRUNC CODE RANK"
  ).split(" "),
);

/** Those that round, which the engine may give as -0. */
const ROUNDS: ReadonlySet<string> = new Set(["ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC"]);

const short = (n: number): boolean =>
  Number.isInteger(n) ? Math.abs(n) < 1e15 : Math.abs(n) >= 1e-4 && Number(n.toPrecision(15)) === n;

/** Whether the value joined is known to stand as the engine writes it: a text, or a number of 15 digits or fewer. */
function plain(n: FormulaNode, r: Rewriting): boolean {
  const x = inner(n);
  const written = literalValue(x, r.t);
  if (written !== null) return written.kind !== "number" || short(written.n);
  if (x.kind === "call") return SHORT.has(functionName(x.name));
  if (x.kind === "binary") return x.op === "&" || COMPARES.has(x.op);
  const s = r.source(x);
  const typed = s === null ? null : r.typed(x);
  return typed !== null && (typed.kind !== "number" || short(typed.n));
}

/** A value to join, a number of it as Excel writes one. */
export function joined(n: FormulaNode, r: Rewriting): string {
  const x = inner(n);
  // The engine keeps no brackets round a comparison beside a &.
  const text = x.kind === "binary" && COMPARES.has(x.op) ? `IF(${r.text(x)},TRUE,FALSE)` : r.text(n);
  if (x.kind === "call" && ROUNDS.has(functionName(x.name)) && !r.many(n)) return `${text}+0`;
  if (r.many(n) || plain(n, r)) return text;
  if (x.kind === "leaf") return inText(text);
  const v = r.name();
  return `_xlfn.LET(${v},${text},${inText(v)})`;
}

/** A function of texts, each number it takes for a text as Excel writes it. */
const texts: Rule = (call, r) => {
  const at = TEXTS[functionName(call.name)];
  if (at === undefined) return null;
  const args = call.args.map((a, i) => {
    if (a === null) return "";
    return at === "all" || at.includes(i) ? joined(a, r) : r.text(a);
  });
  return `${call.name}(${args.join(",")})`;
};

/** Every value of an argument, a cell or a range, joined on to a text before it. */
function each(before: string, arg: string, r: Rewriting, onto: (all: string, v: string) => string): string {
  const [all, v] = [r.name(), r.name()];
  return `_xlfn.REDUCE(${before},${arg},_xlfn.LAMBDA(${all},${v},${onto(all, v)}))`;
}

const several = (n: FormulaNode, r: Rewriting): boolean => r.many(n) || r.listed(n);

/** CONCAT, each range or list in it joined value by value. */
const concat: Rule = (call, r) => {
  const args = call.args.filter((a) => a !== null);
  if (args.length === 0) return null;
  const parts = args.map((a) =>
    several(a, r) ? each('""', r.text(a), r, (all, v) => `${all}&${inText(v)}`) : joined(a, r),
  );
  const all = r.name();
  return `_xlfn.LET(${all},${parts.join("&")}&"",${all})`;
};

/** TEXTJOIN told by TRUE or FALSE whether to pass over empty values. */
const textjoin: Rule = (call: CallNode, r) => {
  const [between, over, ...values] = call.args;
  const passes = over == null ? null : literalValue(over, r.t);
  const skip = passes?.kind === "bool" ? passes.b : passes?.kind === "number" ? passes.n !== 0 : null;
  if (between == null || skip === null || values.length === 0 || r.many(between)) return null;
  if (values.includes(null)) return null;
  const mark = r.name();
  const onto = (all: string, v: string): string => {
    const on = `${all}&${mark}&${inText(v)}`;
    return skip ? `IF(${v}="",${all},${on})` : on;
  };
  const names = [mark, `${joined(between, r)}&""`];
  let last = '""';
  for (const v of values) {
    if (v === null) continue;
    const next = r.name();
    if (several(v, r)) names.push(next, each(last, r.text(v), r, onto));
    else {
      const one = r.name();
      names.push(one, r.text(v), next, onto(last, one));
    }
    last = next;
  }
  return `_xlfn.LET(${names.join(",")},MID(${last},LEN(${mark})+1,32767))`;
};

export const textRules: ReadonlyMap<string, Rule> = new Map<string, Rule>([
  ...Object.keys(TEXTS).map((name) => [name, texts] as const),
  ["CONCAT", concat],
  ["TEXTJOIN", textjoin],
]);
