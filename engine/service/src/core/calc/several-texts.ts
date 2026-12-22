// The texts an expression makes of several cells at once, as MID(A2:A9,5,9) inside SUMPRODUCT, asked of the engine as
// one text. It reads a plain number among them as Excel does; where one is another text, the formula is left for Excel,
// as one text's reading does not stand for the others.
import { columnLetters, quoteSheet, type CellAt, type RangeAt } from "@agentic-office/types";
import { functionName, type FormulaNode, type Tokens } from "../formula/index.ts";
import type { Places } from "./sources.ts";

/** Marks each text: a character of no text, and one a workbook can hold. */
const MARK = "\ue000";
/** How long all of them may grow before the rest are not looked at. */
const MOST = 2000;

/** The texts the expression `of` makes that hold a digit and are more than digits, a point and a minus before them. */
export function textsOf(of: string): string {
  const [all, one, left] = ["ao_all", "ao_one", "ao_left"];
  const bare = [..."0123456789"].reduce((s, d) => `SUBSTITUTE(${s},"${d}","")`, one);
  const minus = `AND(LEFT(${one})="-",OR(${left}="-",${left}="-."))`;
  const passed = `OR(${left}="",${left}=".",LEN(${left})=LEN(${one}),${minus})`;
  const kept = `IF(${passed},${all},${all}&"${MARK}"&${one})`;
  const text = `IF(${one}="",${all},_xlfn.LET(${left},${bare},${kept}))`;
  const body = `IF(ISTEXT(${one}),IF(LEN(${all})>${MOST},${all},${text}),${all})`;
  return `_xlfn.REDUCE("",INDEX(${of},0),_xlfn.LAMBDA(${all},${one},${body}))`;
}

/** Those texts, from what the engine gives; null where some were not looked at. */
export const textsIn = (all: string): readonly string[] | null => (all.length > MOST ? null : all.split(MARK));

/** The functions that work each row out by itself, so that rows with nothing in them all give the same. */
const BY_ROW: ReadonlySet<string> = new Set([
  ...["MID", "LEFT", "RIGHT", "SUBSTITUTE", "REPLACE", "TRIM", "CLEAN", "UPPER", "LOWER", "PROPER", "TEXT", "LEN"],
  ...["FIND", "SEARCH", "VALUE", "IF", "IFERROR", "IFNA", "ISNUMBER", "ISTEXT", "ISBLANK", "ISERROR"],
]);

/** An edit of a formula's text. */
export interface Rewrite {
  readonly from: number;
  readonly to: number;
  readonly text: string;
}

/**
 * The expression's ranges that run on past the last filled row, A:A among them, ended one empty row below it. All keep
 * as many rows as the one that needs most, so the rows of two still meet.
 */
export function shortened(places: Places, at: CellAt, t: Tokens, n: FormulaNode): readonly Rewrite[] {
  const ranges: { from: number; to: number; range: RangeAt }[] = [];
  for (let i = n.from; i < n.to; i++) {
    const k = t.list[i];
    if (k?.kind === "func" && !BY_ROW.has(functionName(k.name))) return [];
    if (k?.kind !== "ref") continue;
    const range = places.range({ kind: "leaf", from: i, to: i + 1 }, t, at);
    if (range !== null) ranges.push({ from: k.start, to: k.end, range });
  }
  const filled = (r: RangeAt): number =>
    (places.model.sheets.find((s) => s.key === r.sheet)?.used?.bottom ?? 0) - r.top + 1;
  const rows = Math.max(1, ...ranges.map((x) => filled(x.range))) + 1;
  return ranges.flatMap(({ from, to, range: r }) => {
    const name = places.model.sheets.find((s) => s.key === r.sheet)?.name;
    if (name === undefined || r.bottom - r.top < rows) return [];
    const cells = `$${columnLetters(r.left)}$${r.top}:$${columnLetters(r.right)}$${r.top + rows - 1}`;
    return [{ from, to, text: `${quoteSheet(name)}!${cells}` }];
  });
}

export const whySeveral = (noun: string): string =>
  `it reads texts it makes of several cells as ${noun}s at once, one of which is no plain number (1,234 or 09:15), and ao reads such a text one at a time: work the rows out in a column of their own`;
