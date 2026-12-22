// What each function makes of the shapes of its arguments. A function that is not here gives no form: a text, or a
// number this does not know the form of.
import type { FormulaNode } from "../../formula/index.ts";
import { formOf } from "./form.ts";
import { either, mean, MIXED, NONE, over, PLAIN, shapeOf, summed, times, TYPED, type Shape } from "./shape.ts";

export type Arg = FormulaNode | null | undefined;
/** What a function reads of its arguments. */
export interface Reads {
  shape(n: Arg): Shape;
  /** One column or row of the range an argument names, counted from 1; the whole range where `k` is no typed number. */
  line(n: Arg, k: Arg, by: "col" | "row"): Shape;
  /** The whole number an argument is typed as. */
  typed(n: Arg): number | null;
}
export type Call = (args: readonly Arg[], r: Reads) => Shape;

const any = (args: readonly Arg[], r: Reads): Shape => args.map((a) => r.shape(a)).reduce(either, NONE);
const product = (args: readonly Arg[], r: Reads): Shape => args.map((a) => r.shape(a)).reduce(times, TYPED);
const arg =
  (k: number): Call =>
  (args, r) =>
    r.shape(args[k]);
const first = arg(0);
const count: Call = () => PLAIN;
const sum: Call = (args, r) => summed(any(args, r));
const average: Call = (args, r) => mean(any(args, r));

function typedForm(code: string): Shape {
  const f = formOf(code);
  if (f === null) throw new RangeError(`${code} shows no number`);
  return shapeOf(f);
}
const DAY = typedForm("yyyy-mm-dd");
const MOMENT = typedForm("yyyy-mm-dd hh:mm");
const HOUR = typedForm("hh:mm");
/** A date reckoned from another shows as that one does. */
const dateFrom: Call = (args, r) => {
  const s = first(args, r);
  return s.is === "form" && s.form.kind === "date" ? s : DAY;
};

/** By SUBTOTAL's and AGGREGATE's first argument, the function they do. */
const TOTALS: ReadonlyMap<number, Call> = new Map([
  [1, average],
  [2, count],
  [3, count],
  [4, any],
  [5, any],
  [9, sum],
  [12, average],
  [14, first],
  [15, first],
]);
const total =
  (from: number): Call =>
  (args, r) =>
    (TOTALS.get((r.typed(args[0]) ?? 0) % 100) ?? (() => MIXED))(args.slice(from), r);

const COUNTS =
  "COUNT COUNTA COUNTIF COUNTIFS COUNTBLANK ROW ROWS COLUMN COLUMNS MATCH XMATCH YEAR MONTH DAY HOUR MINUTE SECOND " +
  "WEEKDAY WEEKNUM ISOWEEKNUM DAYS DATEDIF NETWORKDAYS NETWORKDAYS.INTL YEARFRAC LEN FIND SEARCH PI SQRT EXP LN LOG10";
const FIRSTS =
  "ABS ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR TRUNC INT LARGE SMALL MINIFS MAXIFS SLN";

export const FUNCTIONS: ReadonlyMap<string, Call> = new Map<string, Call>([
  ...COUNTS.split(" ").map((n) => [n, count] as const),
  ...FIRSTS.split(" ").map((n) => [n, first] as const),
  ["SUM", sum],
  ["SUMIF", (args, r) => summed(r.shape(args[2] ?? args[0]))],
  ["SUMIFS", (args, r) => summed(first(args, r))],
  ["SUBTOTAL", total(1)],
  ["AGGREGATE", total(2)],
  ["SUMPRODUCT", (args, r) => summed(product(args, r))],
  ["PRODUCT", product],
  ["QUOTIENT", ([a, b], r) => over(r.shape(a), r.shape(b))],
  ["AVERAGE", average],
  ["AVERAGEIF", (args, r) => mean(r.shape(args[2] ?? args[0]))],
  ["AVERAGEIFS", (args, r) => mean(first(args, r))],
  ["MEDIAN", average],
  ["MIN", any],
  ["MAX", any],
  ["IF", (args, r) => any(args.slice(1), r)],
  ["IFS", (args, r) => any(args.filter((_, k) => k % 2 === 1), r)],
  ["IFERROR", any],
  ["IFNA", any],
  ["CHOOSE", (args, r) => any(args.slice(1), r)],
  ["INDEX", (args, r) => r.line(args[0], args[2], "col")],
  ["VLOOKUP", (args, r) => r.line(args[1], args[2], "col")],
  ["HLOOKUP", (args, r) => r.line(args[1], args[2], "row")],
  ["XLOOKUP", (args, r) => any(args.slice(2, 4), r)],
  ["LOOKUP", (args, r) => r.shape(args[2] ?? args[1])],
  // The money among a loan's arguments: what is paid, lent or received.
  ["PMT", arg(2)],
  ["PV", arg(2)],
  ["FV", arg(2)],
  ["IPMT", arg(3)],
  ["PPMT", arg(3)],
  ["NPV", (args, r) => any(args.slice(1), r)],
  ["XNPV", arg(1)],
  ["TODAY", () => DAY],
  ["DATE", () => DAY],
  ["DATEVALUE", () => DAY],
  ["EDATE", dateFrom],
  ["EOMONTH", dateFrom],
  ["WORKDAY", dateFrom],
  ["WORKDAY.INTL", dateFrom],
  ["NOW", () => MOMENT],
  ["TIME", () => HOUR],
  ["TIMEVALUE", () => HOUR],
]);
