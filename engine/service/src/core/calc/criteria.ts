// What a criterion of COUNTIF, SUMIFS and their family asks of a cell, "<>closed" or ">="&B1, and the criteria the
// engine is handed for it. IronCalc 0.9.1 passes over every cell that holds no text for "<>closed", takes "<=m" for
// ">=m" and the other way round, reads no "50%", "$20" or "9:00" as a number, and matches a text of nothing with "=".
// A criterion it works out otherwise than Excel is handed as others that it works out alike, each cell meeting one.
import type { FormulaNode, Tokens } from "../formula/index.ts";
import { fifteen } from "./number-text.ts";
import type { Rewriting } from "./rewriting.ts";
import { inner, literalValue } from "./sources.ts";
import type { Region } from "./region.ts";
import { readText, type ReadContext } from "./text-reading.ts";

type Compare = "" | "=" | "<>" | "<" | ">" | "<=" | ">=";
/** Criteria a cell meets all of, each as a formula writes it. */
export type Together = readonly string[];
/** Sets of criteria of which a cell that meets the one written meets just one. */
export type Ways = readonly Together[];

const PARTS = /^(<=|>=|<>|=|<|>)?([\s\S]*)$/u;
const PLAIN = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?$/iu;
const DAY = /^\d+([-/])\d+(?:\1\d+)?$/u;
const NO_WORD = /^(?:true|false|#.*)$/iu;
/** Every text, one of nothing included. */
const ANY_TEXT = '"<>*"';

const quote = (s: string): string => `"${s.replaceAll('"', '""')}"`;
const wild = (s: string): boolean => /[*?~]/u.test(s);

/** A criterion written whole, as its comparison and what it compares with. */
function partsOf(s: string): { readonly op: Compare; readonly of: string } {
  const m = PARTS.exec(s);
  return { op: (m?.[1] ?? "") as Compare, of: m?.[2] ?? "" };
}

/** "<>closed" as the cells that do not match "close?", and those that do but are not "closed". */
const other = (short: string, word: string): Ways => [
  [`"<>"&${short}&"?"`],
  [`${short}&"?"`, `"<>"&${word}`],
];
/** What the engine takes for "<=" or ">=" before a word. */
const TURNED: Readonly<Record<string, string>> = { "<=": ">=", ">=": "<=" };

/** A criterion written out, or typed into the cell a formula names; null where the engine takes it as Excel does. */
function written(s: string, cx: ReadContext): Ways | "unsettled" | null {
  const { op, of } = partsOf(s);
  if (of === "") return op === "=" ? [['"="', ANY_TEXT]] : null;
  if (cx.region != null) return writtenThere(s, { ...cx, region: cx.region });
  if (PLAIN.test(of) || NO_WORD.test(of)) return null;
  const read = readText(of, "value", cx);
  if (read.kind === "number") {
    const number = quote(`${op}${read.n}`);
    if (op !== "" && op !== "=") return [[number]];
    // "50%" matches a cell that holds the text too; a day's text the engine reads itself.
    return DAY.test(of) ? null : [[number], [quote(s)]];
  }
  if (read.kind !== "error" || wild(of)) return null;
  if (POINTED.test(of)) return "unsettled";
  if (op === "<>") return other(quote([...of].slice(0, -1).join("")), quote(of));
  const turned = TURNED[op];
  return turned === undefined ? null : [[quote(turned + of)]];
}

/** A day written with points, which the engine reads and an Excel of the United States does not. */
const POINTED = /^\d{1,4}\.\d{1,2}\.\d{1,4}$/u;

/** The same by the habits of another country; null where the engine takes it as Excel does there. */
function writtenThere(s: string, cx: ReadContext & { readonly region: Region }): Ways | "unsettled" | null {
  const { op, of } = partsOf(s);
  const truth = cx.region.habits.truths.findIndex((t) => t.toUpperCase() === of.trim().toUpperCase());
  if (truth >= 0) return [[quote(`${op}${truth === 0 ? "TRUE" : "FALSE"}`)]];
  if (!/\d/u.test(of) || wild(of)) return written(s, { ...cx, region: null });
  const read = readText(of, "value", cx);
  if (read.kind === "unknown") return "unsettled";
  // What the engine reads as a number that the country's Excel does not is not to be handed to it as it stands.
  const taken = PLAIN.test(of) || DAY.test(of) || POINTED.test(of);
  if (read.kind === "error") return taken ? "unsettled" : written(s, { ...cx, region: null });
  const own = quote(`${op}${read.n}`);
  // One that is equal is a cell that holds the text as well.
  return (op === "" || op === "=") && !PLAIN.test(of) && !DAY.test(of) ? [[own], [quote(s)]] : [[own]];
}

/** What a criterion worked out compares, "<>"&B1: its comparison, and the expression after it; null for another. */
export function comparedWith(
  n: FormulaNode,
  t: Tokens,
): { readonly op: Compare; readonly value: FormulaNode } | null {
  const x = inner(n);
  if (x.kind !== "binary" || x.op !== "&") return null;
  const left = literalValue(x.left, t);
  if (left?.kind !== "text") return null;
  const { op, of } = partsOf(left.s);
  return op !== "" && of === "" ? { op, value: x.right } : null;
}

/** The ways a criterion is handed, and others for a value a condition tells of as the formula is worked out. */
export interface Criterion {
  readonly ways: Ways;
  readonly when: { readonly test: string; readonly ways: Ways } | null;
  /** The names its value stands under, each with its text. */
  readonly names: readonly string[];
}

/** Whether a value is a word to the engine: a text that is no number, truth value, error or pattern. */
const isWord = (v: string): string =>
  `IFERROR(ISTEXT(${v})*(LEN(${v})>0)*ISERROR(VALUE(${v}))*ISERROR(FIND("*",${v}))*ISERROR(FIND("?",${v}))` +
  `*(${v}<>"TRUE")*(${v}<>"FALSE")*(LEFT(${v},1)<>"#"),0)`;

/** ">="&B1, whose value may be a number, a text of one, a word or nothing. */
function comparison(op: Compare, value: string, name: () => string): Criterion {
  const v = name();
  const names = [v, value];
  // A number compares by its 15 digits, and a text of a number as the number, where the engine reads one.
  const number = `IF(ISNUMBER(${v}),${fifteen(v)},IF(ISTEXT(${v}),IFERROR(VALUE(${v}),${v}),${v}))`;
  const turned = TURNED[op];
  const sign = turned === undefined ? `"${op}"` : `IF(${isWord(v)}=1,"${turned}","${op}")`;
  const ways = [[`${sign}&${number}`]];
  if (op === "=") return { ways, when: { test: `LEN(${v})=0`, ways: [['"="', ANY_TEXT]] }, names };
  if (op !== "<>") return { ways, when: null, names };
  return { ways, when: { test: `${isWord(v)}=1`, ways: other(`LEFT(${v},LEN(${v})-1)`, v) }, names };
}

/** A criterion another formula works out whole: its comparison is read as this one is worked out. */
function workedOut(value: string, name: () => string): Criterion {
  const [v, of] = [name(), name()];
  const names = [v, value, of, `IF(ISTEXT(${v}),MID(${v},3,32767),"")`];
  const starts = (op: string): string => `IFERROR(LEFT(${v},2)="${op}",FALSE)`;
  const turned = `IF(${starts("<=")},">=",IF(${starts(">=")},"<=",LEFT(${v},2)))&${of}`;
  return {
    ways: [[`IF(${isWord(of)}*(${starts("<=")}+${starts(">=")})=1,${turned},${v})`]],
    when: {
      test: `${isWord(of)}*${starts("<>")}=1`,
      ways: other(`LEFT(${of},LEN(${of})-1)`, of),
    },
    names,
  };
}

const UNSETTLED = "how Excel reads its criterion is not settled here";

/** A criterion as the engine is handed it; null for one it takes as Excel does. */
export function criterionOf(n: FormulaNode, r: Rewriting, cx: ReadContext): Criterion | null {
  const typed = r.typed(n);
  if (typed !== null) {
    const ways = typed.kind === "text" ? written(typed.s, cx) : null;
    if (ways === "unsettled") return r.refuse(UNSETTLED);
    return ways === null ? null : { ways, when: null, names: [] };
  }
  const by = comparedWith(n, r.t);
  if (by === null) return workedOut(r.text(n), () => r.name());
  const word = r.typed(by.value);
  if (word?.kind === "text") {
    const ways = written(by.op + word.s, cx);
    if (ways === "unsettled") return r.refuse(UNSETTLED);
    return ways === null ? null : { ways, when: null, names: [] };
  }
  if (word !== null) return null;
  return comparison(by.op, r.text(by.value), () => r.name());
}
