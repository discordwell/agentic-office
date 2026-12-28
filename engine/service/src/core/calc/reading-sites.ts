// Where a formula converts a text into a number, and what it converts there: the argument of TIMEVALUE, DATEVALUE and
// VALUE; each operand of arithmetic, negation and percent; and a value argument of another function (IronCalc 0.9.1
// converts a text there with its arithmetic's reader: HOUR("7:00pm") is 19 to it, an error to Excel). A comparison
// converts nothing, in Excel or in the engine, and nor does a leading +.
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import {
  expressionOf,
  functionName,
  tokenizeFormula,
  type FormulaNode,
  type Tokens,
} from "../formula/index.ts";
import { takes, type Takes } from "./lift-engine.ts";
import { KEPT, NUMBER_ARGS, NUMERIC, PICKS, READABLE, TOTALS } from "./reading-functions.ts";
import { comparedWith } from "./criteria.ts";
import { writesApart, type Region } from "./region.ts";
import { criteriaOf, saidSites, type SaidSite } from "./said-sites.ts";
import type { ReadAs } from "./text-reading.ts";

/**
 * argument: a value a function takes that reading-functions.ts does not know to be a number or a text. total: a text
 * SUM and the like take straight, read as arithmetic reads it, every one. readable: a text COUNT or TEXT takes as a
 * number only where Excel reads one.
 */
export type SiteAs = ReadAs | "argument" | "total" | "readable";
/** A text the formula holds, a reference (by where it starts in the formula), or an expression worked out first. */
export type Operand =
  | { readonly kind: "text"; readonly s: string }
  | { readonly kind: "ref"; readonly start: number }
  | { readonly kind: "expression"; readonly node: FormulaNode; readonly builds: boolean };
/** An IF the site sits under: its condition, and the truth of it that reaches the site's branch. */
export interface Guard {
  readonly node: FormulaNode;
  readonly want: boolean;
}
export interface Site {
  readonly as: SiteAs;
  /** The function whose argument it is: null but for an argument. */
  readonly fn: string | null;
  /** The characters Excel's reading takes the place of: the call of TIMEVALUE, DATEVALUE or VALUE, else the operand. */
  readonly span: readonly [number, number];
  readonly operand: Operand;
  /** What its place takes of several values. */
  readonly takes: Takes;
  /** Each IF around the site, outermost first: the formula converts the text only where every one holds. */
  readonly guards: readonly Guard[];
}
/** What hangs on the country the formula is worked out for, under the same IFs. */
export interface SaidPlace extends SaidSite {
  readonly span: readonly [number, number];
  readonly takes: Takes;
  readonly guards: readonly Guard[];
}
export interface Plan {
  readonly tokens: Tokens;
  readonly sites: readonly Site[];
  readonly said: readonly SaidPlace[];
}

const EXPLICIT: Readonly<Record<string, ReadAs>> = {
  TIMEVALUE: "time",
  DATEVALUE: "date",
  VALUE: "value",
};
const ARITHMETIC: ReadonlySet<string> = new Set(["+", "-", "*", "/", "^"]);
const COMPARE: ReadonlySet<string> = new Set(["=", "<>", "<", ">", "<=", ">="]);

const nameOf = (n: Extract<FormulaNode, { kind: "call" }>): string => functionName(n.name);
const maker = (fn: string): boolean => !NUMERIC.has(fn) && !PICKS.has(fn);

/** Whether a formula may make a text of its own: it joins with &, or calls a function neither numeric nor a pick. */
export const buildsText = (functions: readonly string[], stored: string): boolean =>
  stored.includes("&") || functions.some(maker);

/** Whether the expression may make a text of its own: a join, or a function that is neither numeric nor a pick. */
function builds(n: FormulaNode | null): boolean {
  if (n === null) return false;
  switch (n.kind) {
    case "leaf":
    case "array":
      return false;
    case "group":
      return builds(n.inner);
    case "prefix":
    case "postfix":
      return builds(n.arg);
    case "binary":
      return n.op === "&" || builds(n.left) || builds(n.right);
    case "call":
      // The text INDIRECT is handed names cells, whose values are no text it makes.
      return nameOf(n) !== "INDIRECT" && (maker(nameOf(n)) || n.args.some(builds));
  }
}

/** What a site converts there, or null where only a number, a truth value or an error can be. */
function operandOf(n: FormulaNode, t: Tokens): Operand | null {
  switch (n.kind) {
    case "leaf": {
      const k = t.list[n.from];
      if (k?.kind === "string")
        return { kind: "text", s: t.text.slice(k.start + 1, k.end - 1).replaceAll('""', '"') };
      return k?.kind === "ref" ? { kind: "ref", start: k.start } : null;
    }
    case "group":
      return operandOf(n.inner, t);
    case "prefix":
      // A leading + or @ passes its value on; a minus makes a number.
      return n.op === "-" ? null : operandOf(n.arg, t);
    case "postfix":
      return n.op === "%" ? null : { kind: "expression", node: n, builds: false };
    case "binary":
      if (ARITHMETIC.has(n.op) || COMPARE.has(n.op)) return null;
      return { kind: "expression", node: n, builds: builds(n) };
    case "array":
      return { kind: "expression", node: n, builds: false };
    case "call":
      return NUMERIC.has(nameOf(n)) ? null : { kind: "expression", node: n, builds: builds(n) };
  }
}

/** How a function's argument reads a text: as a number, not at all (null), or as a value ao does not know. */
function argumentAs(fn: string, i: number): SiteAs | null {
  if (TOTALS.has(fn)) return "total";
  const readable = READABLE.get(fn)?.arg;
  if (readable === "all" || readable === i) return "readable";
  const entry = FUNCTION_CATALOG.functions.get(fn);
  if (entry === undefined || argKind(entry, i) !== "value") return null;
  const k = KEPT.get(fn);
  if (k === "all" || (k?.includes(i) ?? false)) return null;
  return NUMBER_ARGS.has(fn) ? "number" : "argument";
}

/** A text written into the formula, or one it makes. */
function made(n: FormulaNode, t: Tokens): boolean {
  const o = operandOf(n, t);
  return o?.kind === "text" || (o?.kind === "expression" && o.builds);
}

function sitesIn(root: FormulaNode, t: Tokens, region: Region | null): Omit<Plan, "tokens"> {
  const out: Site[] = [];
  const told: SaidPlace[] = [];
  const span = (n: FormulaNode): readonly [number, number] => [
    t.list[n.from]?.start ?? 0,
    t.list[n.to - 1]?.end ?? 0,
  ];
  const site = (
    as: SiteAs,
    n: FormulaNode,
    fn: string | null,
    guards: readonly Guard[],
    here: Takes,
    at = span(n),
  ): void => {
    const operand = operandOf(n, t);
    if (operand !== null) out.push({ as, fn, span: at, operand, takes: here, guards });
  };
  const say = (n: FormulaNode, guards: readonly Guard[], here: Takes): void => {
    if (region === null) return;
    for (const s of saidSites(n, t, region)) {
      const taken = n.kind === "call" ? takes(n, n.args.find((a) => a === s.at || a === s.value) ?? s.value, here) : here;
      told.push({ ...s, span: span(s.at), takes: taken, guards });
    }
  };
  const walk = (n: FormulaNode | null, guards: readonly Guard[], here: Takes): void => {
    if (n === null) return;
    say(n, guards, here);
    if (n.kind === "group") walk(n.inner, guards, here);
    else if (n.kind === "prefix" || n.kind === "postfix") {
      if (n.op === "-" || n.op === "%") site("number", n.arg, null, guards, here);
      walk(n.arg, guards, here);
    } else if (n.kind === "binary") {
      if (ARITHMETIC.has(n.op))
        for (const side of [n.left, n.right]) site("number", side, null, guards, here);
      walk(n.left, guards, here);
      walk(n.right, guards, here);
    } else if (n.kind === "call") {
      const name = nameOf(n);
      const explicit = EXPLICIT[name];
      // SUM and COUNT pass over a text a reference reaches, or a pick: only a text written or made in counts.
      const straight = TOTALS.has(name) || name === "COUNT";
      const test = name === "IF" ? (n.args[0] ?? null) : null;
      n.args.forEach((arg, i) => {
        if (arg === null) return;
        // IF works out only the branch its condition takes: the second where it holds, the third where it does not.
        const under =
          test !== null && (i === 1 || i === 2)
            ? [...guards, { node: test, want: i === 1 }]
            : guards;
        const as = explicit === undefined ? argumentAs(name, i) : null;
        const taken = takes(n, arg, here);
        if (explicit !== undefined && n.args.length === 1)
          site(explicit, arg, null, under, taken, span(n));
        else if (as !== null && (!straight || made(arg, t)) && !(name === "TEXT" && writesApart(region))) site(as, arg, name, under, taken);
        const sign = region !== null && criteriaOf(n, i) ? comparedWith(arg, t) : null;
        walk(sign === null ? arg : sign.value, under, taken);
      });
    }
  };
  walk(root, [], "one");
  return { sites: out, said: told };
}

/** Each place the stored formula converts a text, and those that `region` decides, or null where its text gives no tree. */
export function planOf(stored: string, region: Region | null = null): Plan | null {
  const tokenized = tokenizeFormula(stored);
  if (!tokenized.ok) return null;
  const root = expressionOf(tokenized.tokens);
  return root === null
    ? null
    : { tokens: tokenized.tokens, ...sitesIn(root, tokenized.tokens, region) };
}
