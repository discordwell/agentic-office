// Where a formula's result hangs on the country whose Excel works it out, beyond the texts it converts: a number, a
// day or a truth value it writes into a text, as A1&" kg" and TEXT(A1,"TT.MM.JJJJ") do, a criterion it puts together,
// and a function that writes by the country's signs itself. What each place gives is worked out first and written in
// its place by the habits of that country (region.ts).
import type { EngineValue } from "@agentic-office/contracts";
import { functionName, type FormulaNode, type Tokens } from "../formula/index.ts";
import { comparedWith, partsOf } from "./criteria.ts";
import { textIn, writesApart, writtenIn, type Region } from "./region.ts";
import { inner, literalValue } from "./sources.ts";
import { readText, type ReadContext } from "./text-reading.ts";

/** format: a TEXT call. joined: a value a text is made of. criterion: one that is worked out. own: a function's own writing. */
export type SaidAs = "format" | "joined" | "criterion" | "own";
export interface SaidSite {
  readonly as: SaidAs;
  readonly fn: string | null;
  /** The part of the formula that is written over. */
  readonly at: FormulaNode;
  readonly value: FormulaNode;
  /** A TEXT call's code. */
  readonly code: FormulaNode | null;
}

const words = (s: string): readonly string[] => s.trim().split(/\s+/u);
/** The arguments that a function takes as text, by index. */
const TEXTS = new Map<string, readonly number[] | "all">([
  ...words("CONCATENATE CONCAT EXACT TEXTJOIN").map((f) => [f, "all"] as const),
  ...words("LEN LENB LEFT LEFTB RIGHT RIGHTB MID MIDB TRIM CLEAN UPPER LOWER PROPER REPT CODE UNICODE ASC DBCS PHONETIC TEXTSPLIT VALUETOTEXT ARRAYTOTEXT").map((f) => [f, [0]] as const),
  ...words("FIND FINDB SEARCH SEARCHB TEXTBEFORE TEXTAFTER REGEXTEST REGEXEXTRACT").map((f) => [f, [0, 1]] as const),
  ...words("SUBSTITUTE REGEXREPLACE").map((f) => [f, [0, 1, 2]] as const),
  ["REPLACE", [0, 3]],
]);
/** Functions whose answer is a text already. */
const MAKES_TEXT: ReadonlySet<string> = new Set(
  words("TEXT LEFT RIGHT MID LEFTB RIGHTB MIDB TRIM CLEAN UPPER LOWER PROPER CONCATENATE CONCAT TEXTJOIN SUBSTITUTE REPLACE REPT CHAR UNICHAR TEXTBEFORE TEXTAFTER ADDRESS FORMULATEXT CELL"),
);
/** The first argument that is a criterion, and how far apart they stand. */
const CRITERIA: Readonly<Record<string, readonly [first: number, step: number]>> = {
  COUNTIF: [1, 99], SUMIF: [1, 99], AVERAGEIF: [1, 99],
  COUNTIFS: [1, 2], SUMIFS: [2, 2], AVERAGEIFS: [2, 2], MAXIFS: [2, 2], MINIFS: [2, 2],
};
/** Functions that write a number by the country's signs, or read one by them where they are told of none. */
const OWN: Readonly<Record<string, number>> = { FIXED: 99, DOLLAR: 99, NUMBERVALUE: 3 };

const isCriterion = (fn: string, i: number): boolean => {
  const c = CRITERIA[fn];
  return c !== undefined && i >= c[0] && (i - c[0]) % c[1] === 0;
};
const takesText = (fn: string, i: number): boolean => {
  const at = TEXTS.get(fn);
  return at === "all" || at?.includes(i) === true;
};

function givesText(n: FormulaNode, t: Tokens): boolean {
  const x = inner(n);
  if (x.kind === "binary") return x.op === "&";
  if (x.kind === "call") return MAKES_TEXT.has(functionName(x.name));
  return x.kind === "leaf" && t.list[x.from]?.kind === "string";
}

/** What a call's argument or a side of an operator says; `region` is the country's. */
export function saidSites(n: FormulaNode, t: Tokens, region: Region): SaidSite[] {
  const apart = writesApart(region);
  const joined = (value: FormulaNode): SaidSite[] => (apart && !givesText(value, t) ? [{ as: "joined", fn: null, at: value, value, code: null }] : []);
  if (n.kind === "binary") return n.op === "&" ? [...joined(n.left), ...joined(n.right)] : [];
  if (n.kind !== "call") return [];
  const fn = functionName(n.name);
  const [value, code] = n.args;
  if (fn === "TEXT" && apart) return value == null || code == null ? [] : [{ as: "format", fn, at: n, value, code }];
  const own = OWN[fn];
  if (own !== undefined && apart && value != null && n.args.length < own) return [{ as: "own", fn, at: n, value, code: null }];
  return n.args.flatMap((arg, i): SaidSite[] => {
    if (arg === null) return [];
    if (!isCriterion(fn, i)) return takesText(fn, i) ? joined(arg) : [];
    // One written out, or beside its sign, is read as it is handed over (criteria.ts).
    const of = comparedWith(arg, t)?.value ?? arg;
    return literalValue(of, t) !== null ? [] : [{ as: "criterion", fn, at: of, value: of, code: null }];
  });
}

/** Whether a call's argument is a criterion. */
export const criteriaOf = (n: Extract<FormulaNode, { kind: "call" }>, i: number): boolean => isCriterion(functionName(n.name), i);

const quoted = (s: string): string => `"${s.replaceAll('"', '""')}"`;

/** What stands in a place's stead: a literal; "as it is"; or why the cell is left for Excel. */
export type Said = { readonly literal: string } | "as it is" | { readonly why: string };

const signs = (what: string): Said => ({ why: `how Excel writes ${what} into a text in the country given is not settled here` });

/** A place's words by the habits of `cx.region`, from the values it was worked out to. */
export function saidIn(s: SaidSite, value: EngineValue, code: EngineValue | null, cx: ReadContext & { readonly region: Region }): Said {
  const { region } = cx;
  if (value.kind === "error") return "as it is";
  switch (s.as) {
    case "own":
      return { why: `${s.fn ?? "a function"} goes by the signs of the country, which ao does not work out for the one given: name them, or use TEXT` };
    case "joined": {
      if (value.kind === "bool") return region.english ? "as it is" : region.habits.truths[0] === "TRUE" ? signs("TRUE or FALSE") : { literal: quoted(region.habits.truths[value.b ? 0 : 1]) };
      if (value.kind !== "number" || Number.isInteger(value.n) || region.decimal === ".") return "as it is";
      const text = writtenIn(value.n, region);
      return text === null ? signs("a number of so many digits") : { literal: quoted(text) };
    }
    case "format": {
      if (code?.kind !== "text") return signs("a number by a code that is no text");
      if (value.kind === "bool") return signs("TRUE or FALSE");
      const read = value.kind === "text" ? readText(value.s, "number", cx) : null;
      if (read?.kind === "unknown") return { why: "how Excel reads its text as a number is not settled here" };
      if (value.kind === "text" && read?.kind === "error") return { literal: quoted(value.s) };
      const n = read?.kind === "number" ? read.n : value.kind === "number" ? value.n : 0;
      const text = textIn(n, code.s, region, cx.date1904);
      return text === null ? signs(`a number by the code "${code.s}"`) : { literal: quoted(text) };
    }
    case "criterion": {
      if (value.kind !== "text") return "as it is";
      const { op, of } = partsOf(value.s);
      if (!/\d/u.test(of)) return "as it is";
      const [here, there] = [readText(of, "value", cx), readText(of, "value", { ...cx, region: null })];
      if (here.kind === "number") return { literal: quoted(`${op}${here.n}`) };
      return here.kind === "unknown" || there.kind === "number" ? { why: "how Excel reads its criterion in the country given is not settled here" } : "as it is";
    }
  }
}
