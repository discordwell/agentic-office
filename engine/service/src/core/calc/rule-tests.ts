// A colour rule's test as a formula for the first cell of its ranges, one form a kind of test, and the cell it holds
// against another. The forms give what Excel colours: a rank, an average and a count take the range's numbers or its
// filled cells, as Excel's rules of those kinds do.
import { columnLetters, type RangeAt, type RuleOperator, type RuleTest } from "@agentic-office/types";
import { tokenizeFormula } from "../formula/index.ts";

const SIGNS: Readonly<Record<Exclude<RuleOperator, "between" | "notBetween">, string>> = {
  lessThan: "<",
  lessThanOrEqual: "<=",
  equal: "=",
  notEqual: "<>",
  greaterThanOrEqual: ">=",
  greaterThan: ">",
};

type TextTest = Extract<RuleTest, { test: "text" }>;
const TEXTS: Readonly<Record<TextTest["how"], (s: string, at: string) => string>> = {
  contains: (s, at) => `ISNUMBER(SEARCH(${s},${at}))`,
  not_contains: (s, at) => `ISERROR(SEARCH(${s},${at}))`,
  begins: (s, at) => `LEFT(${at},LEN(${s}))=${s}`,
  ends: (s, at) => `RIGHT(${at},LEN(${s}))=${s}`,
};

const firstOf = (to: readonly RangeAt[]): string =>
  `${columnLetters(to[0]?.left ?? 1)}${to[0]?.top ?? 1}`;

/** The rule's range, fixed, for a test that reads it whole; null where it has several parts. */
function wholeOf(to: readonly RangeAt[]): string | null {
  const [a, more] = to;
  return a === undefined || more !== undefined
    ? null
    : `$${columnLetters(a.left)}$${a.top}:$${columnLetters(a.right)}$${a.bottom}`;
}

function valueFormula(t: Extract<RuleTest, { test: "value" }>, at: string): string {
  const [a = "0", b = "0"] = t.formulas;
  if (t.operator === "between") return `AND(${at}>=(${a}),${at}<=(${b}))`;
  if (t.operator === "notBetween") return `OR(${at}<(${a}),${at}>(${b}))`;
  return `${at}${SIGNS[t.operator]}${/^[-\w."]+$/u.test(a) || a.startsWith('"') ? a : `(${a})`}`;
}

function rankFormula(t: Extract<RuleTest, { test: "rank" }>, at: string, all: string): string {
  const n = t.percent ? `MAX(1,INT(COUNT(${all})*${t.n}/100))` : `MIN(${t.n},COUNT(${all}))`;
  const [kth, sign] = t.side === "top" ? ["LARGE", ">="] : ["SMALL", "<="];
  return `AND(ISNUMBER(${at}),${at}${sign}${kth}(${all},${n}))`;
}

/** Whether the test reads its whole range for each cell. */
export const readsWhole = (t: RuleTest): boolean =>
  ["rank", "duplicate", "unique", "above_average", "below_average"].includes(t.test);

/** The test as a formula for the first cell of its ranges; null for one that reads ranges of several parts whole. */
export function testFormula(t: RuleTest, to: readonly RangeAt[]): string | null {
  const at = firstOf(to);
  const all = wholeOf(to);
  if (readsWhole(t) && all === null) return null;
  switch (t.test) {
    case "value":
      return valueFormula(t, at);
    case "formula":
      return t.formula;
    case "text":
      return TEXTS[t.how](`"${t.text.replaceAll('"', '""')}"`, at);
    case "rank":
      return rankFormula(t, at, all ?? "");
    case "duplicate":
      return `AND(${at}<>"",COUNTIF(${all},${at})>1)`;
    case "unique":
      return `AND(${at}<>"",COUNTIF(${all},${at})=1)`;
    case "above_average":
      return `AND(ISNUMBER(${at}),${at}>AVERAGE(${all}))`;
    case "below_average":
      return `AND(ISNUMBER(${at}),${at}<AVERAGE(${all}))`;
    case "blank":
      return `LEN(TRIM(${at}))=0`;
    case "not_blank":
      return `LEN(TRIM(${at}))>0`;
    case "error":
      return `ISERROR(${at})`;
    case "not_error":
      return `NOT(ISERROR(${at}))`;
  }
}

/** The one cell a test holds against another, which passes as 0 where it is empty: its own, or one of its formula. */
export function heldCell(t: RuleTest, to: readonly RangeAt[]): string | null {
  if (t.test === "value") return firstOf(to);
  const read = t.test === "formula" ? tokenizeFormula(t.formula) : null;
  if (read?.ok !== true) return null;
  const { text } = read.tokens;
  const list = read.tokens.list.filter((k) => k.kind !== "space");
  for (const [k, token] of list.entries()) {
    const sign = token.kind === "op" ? text.slice(token.start, token.end) : "";
    const lower = sign === "<" || sign === "<=" ? list[k - 1] : sign === ">" || sign === ">=" ? list[k + 1] : undefined;
    if (lower?.kind === "ref" && lower.target.kind === "cell") return text.slice(lower.start, lower.end);
  }
  return null;
}
