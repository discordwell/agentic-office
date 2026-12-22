// The parts of a day before 1900-03-01, an empty cell's day 0 among them, DATE of such a day, and WORKDAY past a list
// of holidays. Excel counts a day 0 of January 1900 and a 29 February 1900: MONTH of an empty cell is 1, YEAR 1900 and
// DAY 0. IronCalc 0.9.1 has neither day, so each part is read from a later day of the same part. And it reads WORKDAY's
// holidays as one cell, the formula's own row's, unless they stand under a name. What EDATE, DATEDIF and the others give
// for such a day is in no source, and #NUM! of the engine's is not it: no value is given. YEARFRAC takes its two days in
// either order in Excel, where the engine counts from a later day to an earlier one otherwise.
import { functionName, type FormulaNode } from "../formula/index.ts";
import { FIRST_TRUE_SERIAL } from "./early-dates.ts";
import type { Rewriting, Rule } from "./rewriting.ts";
import { inner } from "./sources.ts";

/** 1 for a day of 0 to 60, 0 for any other and for a text. */
const early = (d: string): string => `(${d}>=0)*(${d}<${FIRST_TRUE_SERIAL})`;
/** The day a year of 366 on, where day 0 is taken for 1 January and day 60 for 28 February 1901. */
const yearOn = (d: string): string => `${d}+${early(d)}*(366+(${d}<1)-(${d}>=60))`;
const PARTS: Readonly<Record<string, (d: string, type: string) => string>> = {
  YEAR: (d) => `YEAR(${d}+${early(d)}*${FIRST_TRUE_SERIAL})`,
  MONTH: (d) => `MONTH(${yearOn(d)})`,
  DAY: (d) => `(DAY(${yearOn(d)})-(${d}>=0)*(${d}<1)+(${d}>=60)*(${d}<${FIRST_TRUE_SERIAL}))`,
  // The days of the week run on through them: 98 days on is the same one.
  WEEKDAY: (d, type) => `WEEKDAY(${d}+${early(d)}*98${type})`,
};
/** Functions that give no day before 1900-03-01 but one written into them. */
const LATE: ReadonlySet<string> = new Set(["TODAY", "NOW"]);

/** Whether the day is known to be 1900-03-01 or later: today, or a day typed into the cell it names. */
function late(n: FormulaNode, r: Rewriting): boolean {
  const x = inner(n);
  if (x.kind === "call") return LATE.has(functionName(x.name));
  const typed = r.typed(x);
  return typed?.kind === "number" && typed.n >= FIRST_TRUE_SERIAL;
}

/** YEAR, MONTH, DAY and WEEKDAY of any day Excel has. */
const part: Rule = (call, r) => {
  const [day, type] = call.args;
  const of = PARTS[functionName(call.name)];
  if (day == null || of === undefined || late(day, r)) return null;
  const kind = type == null ? "" : `,${r.text(type)}`;
  if (r.many(day)) return of(`(${r.text(day)})`, kind);
  const d = r.name();
  return `_xlfn.LET(${d},${r.text(day)},${of(d, kind)})`;
};

/** A year from which no month or day written back leads to a day before 1900-03-01. */
const LATER = 1910;

/** DATE, whose months of 1900 before March IronCalc starts a day late: 1 January 1900 is day 1. */
const date: Rule = (call, r) => {
  const [year, month] = call.args;
  if (year == null || month == null || call.args.length !== 3) return null;
  const typed = r.typed(year);
  if (typed?.kind === "number" && typed.n >= LATER) return null;
  const [y, m] = [r.name(), r.name()];
  const day = call.args[2] == null ? "" : r.text(call.args[2]);
  const start = `DATE(${y},${m},1)`;
  const early1900 = `IF(${start}<${FIRST_TRUE_SERIAL},1,0)`;
  return `_xlfn.LET(${y},${r.text(year)},${m},${r.text(month)},DATE(${y},${m},${day})-${early1900})`;
};

/** Functions that count from a day, or from one to another, and how many of their first arguments are days. */
const COUNTED: ReadonlyMap<string, number> = new Map([
  ["EDATE", 1],
  ["EOMONTH", 1],
  ["WEEKNUM", 1],
  ["ISOWEEKNUM", 1],
  ["WORKDAY", 1],
  ["WORKDAY.INTL", 1],
  ["DATEDIF", 2],
  ["DAYS360", 2],
  ["YEARFRAC", 2],
  ["NETWORKDAYS", 2],
  ["NETWORKDAYS.INTL", 2],
]);

/** One of them, left for Excel where a day it takes is an empty cell or one before 1900-03-01. */
const counted: Rule = (call, r) => {
  const fn = functionName(call.name);
  const days = call.args.slice(0, COUNTED.get(fn)).filter((a) => a !== null && !r.many(a) && !late(a, r));
  const own = workday(call, r) ?? yearfrac(call, r) ?? `${call.name}(${call.args.map((a) => (a === null ? "" : r.text(a))).join(",")})`;
  if (days.length === 0) return own;
  const left = r.leave(
    `${fn} of an empty cell or of a day before March 1900, which Excel counts from 1900: give the cell a date, or write =IF(A2="","",${fn}(…)) for a row not filled in yet`,
  );
  const soon = days.map((a) => early(`(${a === null ? "" : r.text(a)})`));
  return `IF(${soon.join("+")}>0,${left},${own})`;
};

/** WORKDAY and WORKDAY.INTL with the days off named; null for the call as it stands. */
const workday: Rule = (call, r) => {
  const fn = functionName(call.name);
  const off = fn === "WORKDAY" ? call.args[2] : fn === "WORKDAY.INTL" ? call.args[3] : null;
  if (off == null) return null;
  const days = r.name();
  const args = call.args.map((a) => (a === off ? days : a === null ? "" : r.text(a)));
  return `_xlfn.LET(${days},${r.text(off)},${call.name}(${args.join(",")}))`;
};

/** YEARFRAC from the earlier of its two days to the later; null for the call as it stands. */
const yearfrac: Rule = (call, r) => {
  const [from, to, ...basis] = call.args;
  if (functionName(call.name) !== "YEARFRAC" || from == null || to == null || r.many(from) || r.many(to)) return null;
  const [a, b] = [r.name(), r.name()];
  const rest = basis.map((x) => `,${x === null ? "" : r.text(x)}`).join("");
  const count = (x: string, y: string): string => `${call.name}(${x},${y}${rest})`;
  return `_xlfn.LET(${a},${r.text(from)},${b},${r.text(to)},IF(${a}>${b},${count(b, a)},${count(a, b)}))`;
};

export const dateRules: ReadonlyMap<string, Rule> = new Map<string, Rule>([
  ...Object.keys(PARTS).map((name) => [name, part] as const),
  ["DATE", date],
  ...[...COUNTED.keys()].map((name) => [name, counted] as const),
]);
