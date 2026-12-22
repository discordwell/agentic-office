// What to write in place of a formula whose answer fills several cells, one formula a cell filled down or along, with the
// cells the typed one names: a list without its repeats, the rows a condition keeps, a list in order, a column laid along
// a row, a count, a row's own formula of C2:C9*2.
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import { columnLetters, parseA1, type Area } from "@agentic-office/types";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { childrenOf, numberOf } from "../../core/calc/sources.ts";

type CallNode = Extract<FormulaNode, { readonly kind: "call" }>;

/** The formula typed and the cell it goes in. */
interface Asked {
  readonly t: Tokens;
  readonly at: Area;
}
type AskedCall = Asked & { readonly call: CallNode };

const source = ({ t }: Asked, n: FormulaNode): string => t.text.slice(t.list[n.from]?.start ?? 0, t.list[n.to - 1]?.end ?? 0);
const fixedRef = (ref: string): string => ref.replace(/\$?([A-Z]{1,3})\$?(\d+)/giu, "$$$1$$$2");

/** An expression's text with a $ on every cell it names. */
function fixed(a: Asked, n: FormulaNode): string {
  return a.t.list
    .slice(n.from, n.to)
    .map((k) => {
      const text = a.t.text.slice(k.start, k.end);
      return k.kind === "ref" && k.prefix === null ? fixedRef(text) : text;
    })
    .join("");
}

/** The one row or column an argument names, with its length; null for any other. */
function lineOf(a: Asked, n: FormulaNode | null | undefined, way: "down" | "either"): { readonly text: string; readonly long: number; readonly down: boolean } | null {
  if (n == null || n.kind !== "leaf") return null;
  const at = parseA1(source(a, n).replaceAll("$", ""));
  if (!at.ok) return null;
  const [high, wide] = [at.range.bottom - at.range.top + 1, at.range.right - at.range.left + 1];
  const down = wide === 1;
  if ((high > 1 && wide > 1) || (way === "down" && !down)) return null;
  return { text: fixed(a, n), long: high * wide, down };
}

const cell = (col: number, row: number): string => `${columnLetters(col)}${row}`;
/** `G2:G9: =…`, a formula down as many rows. */
const downwards = ({ at }: Asked, long: number, formula: string): string =>
  `\`${cell(at.left, at.top)}:${cell(at.left, at.top + long - 1)}: =${formula}\``;
/** How many rows down the cell of the line stands, as each works it out: ROWS(G$2:G2). */
const nth = ({ at }: Asked): string => `ROWS(${columnLetters(at.left)}$${at.top}:${cell(at.left, at.top)})`;

const FORMS: Readonly<Record<string, (a: AskedCall) => string | null>> = {
  UNIQUE: (a) => {
    const list = lineOf(a, a.call.args[0], "down");
    const { left, top } = a.at;
    if (list === null || top < 2 || a.call.args.length > 1) return null;
    const above = `${columnLetters(left)}$${top - 1}:${cell(left, top - 1)}`;
    return `each value once is ${downwards(a, list.long, `IFERROR(INDEX(${list.text},MATCH(0,COUNTIF(${above},${list.text}),0)),"")`)}`;
  },
  FILTER: (a) => {
    const [of, test] = a.call.args;
    const list = lineOf(a, of, "down");
    if (list === null || test == null) return null;
    const first = list.text.split(":")[0] ?? "";
    const place = `(ROW(${list.text})-ROW(${first})+1)/(${fixed(a, test)})`;
    return `the rows a condition keeps are ${downwards(a, list.long, `IFERROR(INDEX(${list.text},AGGREGATE(15,6,${place},${nth(a)})),"")`)}`;
  },
  SORT: (a) => {
    const list = lineOf(a, a.call.args[0], "down");
    if (list === null) return null;
    const order = a.call.args[2] == null ? 1 : numberOf(a.call.args[2], a.t);
    const numbers = downwards(a, list.long, `${order === -1 ? "LARGE" : "SMALL"}(${list.text},${nth(a)})`);
    return `numbers in order are ${numbers}, and a list itself is put in order by a line \`sort rows … by …\` in its sheet's file`;
  },
  SEQUENCE: (a) => {
    const long = a.call.args.length === 1 && a.call.args[0] != null ? numberOf(a.call.args[0], a.t) : null;
    return long === null || long < 2 || !Number.isInteger(long) ? null : `the numbers from 1 are ${downwards(a, long, nth(a))}`;
  },
  TRANSPOSE: (a) => {
    const list = lineOf(a, a.call.args[0], "either");
    const { left, top } = a.at;
    if (list === null) return null;
    if (!list.down) return `a row laid down a column is ${downwards(a, list.long, `INDEX(${list.text},${nth(a)})`)}`;
    const along = `COLUMNS($${columnLetters(left)}${top}:${cell(left, top)})`;
    return `a column laid along a row is \`${cell(left, top)}:${cell(left + list.long - 1, top)}: =INDEX(${list.text},${along})\``;
  },
};

/** The first cell of a range as long as `long` rows, as a row's own formula names it; null for any other range. */
function firstOf(a: Asked, n: FormulaNode, long: number): string | null {
  const text = source(a, n);
  const at = parseA1(text.replaceAll("$", ""));
  if (!at.ok || (at.range.top === at.range.bottom && at.range.left === at.range.right)) return fixed(a, n);
  const { top, bottom, left, right } = at.range;
  return left === right && bottom - top + 1 === long ? cell(left, top) : null;
}

/** A row's own formula of one that works each row out by itself, C2:C9*2: C2*2; null where part of it does not. */
function rowOf(a: Asked, n: FormulaNode, long: number): string | null {
  if (n.kind === "leaf") return firstOf(a, n, long);
  const parts: { readonly from: number; readonly to: number; readonly text: string | null }[] = [];
  const entry = n.kind === "call" ? FUNCTION_CATALOG.functions.get(functionName(n.name)) : undefined;
  if (n.kind === "array" || (n.kind === "binary" && n.op === ":") || (n.kind === "call" && entry?.result !== "value")) return null;
  const own = (c: FormulaNode): boolean => n.kind !== "call" || (entry !== undefined && argKind(entry, n.args.indexOf(c)) === "value");
  for (const c of childrenOf(n)) parts.push({ from: c.from, to: c.to, text: own(c) ? rowOf(a, c, long) : fixed(a, c) });
  let [out, at] = ["", a.t.list[n.from]?.start ?? 0];
  for (const p of parts) {
    if (p.text === null) return null;
    out += a.t.text.slice(at, a.t.list[p.from]?.start) + p.text;
    at = a.t.list[p.to - 1]?.end ?? at;
  }
  return out + a.t.text.slice(at, a.t.list[n.to - 1]?.end);
}

/** The first range down a column that a formula names, by how many rows it has. */
function rowsOf(a: Asked): number | null {
  for (const k of a.t.list) {
    const at = k.kind === "ref" ? parseA1(a.t.text.slice(k.start, k.end).replaceAll("$", "")) : null;
    if (at?.ok === true && at.range.left === at.range.right && at.range.bottom > at.range.top) return at.range.bottom - at.range.top + 1;
  }
  return null;
}

/** The line to write in place of a formula typed at `cells`, `G2`; null where ao knows none. */
export function insteadOfSpill(formula: string, cells: string): string | null {
  const t = tokenizeFormula(formula.replace(/^=/u, ""));
  const root = t.ok ? expressionOf(t.tokens) : null;
  const at = parseA1(cells);
  if (!t.ok || root === null || !at.ok) return null;
  const asked = { t: t.tokens, at: at.range };
  const known = root.kind === "call" ? FORMS[functionName(root.name)]?.({ ...asked, call: root }) : null;
  if (known != null) return known;
  const long = rowsOf(asked);
  const own = long === null ? null : rowOf(asked, root, long);
  return own === null || long === null ? null : `one a row is ${downwards(asked, long, own)}, and one value of them all =SUM(${t.tokens.text})`;
}
