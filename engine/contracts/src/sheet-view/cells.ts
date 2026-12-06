// One cell as each view prints it. X-A prints a cell's shown value, a text cell in quotes and a formula before its
// value; X-B prints the stored value with its number format in brackets.
import type { StyleClassId } from "@agentic-office/types";
import type { ShownCell } from "../sheet/projection.ts";

/** The flag that marks a text constant whose text reads as a number or a logical; never printed. */
export const TEXT_FLAG = "text";
const LITERAL =
  /^(?:-?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?|TRUE|FALSE|#NULL!|#DIV\/0!|#VALUE!|#REF!|#NAME\?|#NUM!|#N\/A|#SPILL!|#CALC!|#GETTING_DATA)$/u;

/** Whether a text would read as a number, a logical or an error if printed unquoted. */
export function readsAsLiteral(raw: string): boolean {
  return LITERAL.test(raw);
}

/** A constant that is text: its raw is no number, logical or error, or the builder flagged it. */
export function isText(c: ShownCell): boolean {
  return c.formula === null && (c.flags.includes(TEXT_FLAG) || !LITERAL.test(c.raw));
}

/** The flags a view prints after a cell. */
export function shownFlags(c: ShownCell): string[] {
  return c.flags.filter((f) => f !== TEXT_FLAG);
}

/** 1255 → "1,255". */
/** "1 to 212": the rows a sheet's content spans, after a window's "rows 5 to 64 of". */
export const spanText = (s: { readonly first: number; readonly last: number }): string =>
  `${count(s.first)} to ${count(s.last)}`;

export function count(n: number): string {
  return n.toLocaleString("en-US");
}

const NUMBER_WORDS = ["no", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine"];
/** "one region", "2 regions" is "two regions", "12 regions". */
export function counted(n: number, one: string, many: string = `${one}s`): string {
  return `${NUMBER_WORDS[n] ?? count(n)} ${n === 1 ? one : many}`;
}

export function plural(n: number, one: string, many: string = `${one}s`): string {
  return `${count(n)} ${n === 1 ? one : many}`;
}

/** X-A: "A1 "text"", "C4 $6.50", "H2 =COUNTA(B5:B211) 207". */
export function shownValue(c: ShownCell): string {
  if (c.formula !== null) return `${c.formula} ${c.shown}`;
  return isText(c) ? `"${c.shown}"` : c.shown;
}

export interface ClassWords {
  /** false: arm wb-noclass, no class names. */
  readonly classes: boolean;
  /** The class a cell outside a region carries unnamed. */
  readonly defaultClass: StyleClassId;
}

/** X-A: a cell outside a region with its merge, its class unless the default, its names and its flags. */
export function cellText(c: ShownCell, w: ClassWords): string {
  const merge = c.merge === null ? "" : ` (merged ${c.merge})`;
  const facts: string[] = [];
  if (w.classes && c.style !== w.defaultClass) facts.push(c.style);
  for (const n of c.names) facts.push(`name ${n}`);
  facts.push(...shownFlags(c));
  return [`${c.at} ${shownValue(c)}${merge}`, ...facts].join(" · ");
}

/** X-B: "A5 "General"", "C5 412300 [$#,##0]", "E5 =D5-C5 → 18700 [$#,##0;($#,##0)]", General left out. A find
 * hit's value is `marked` in «», inside a text's quotes, so the marks never make a number read as text. */
export function plainCell(c: ShownCell, marked = false): string {
  const raw = marked ? `«${c.raw}»` : c.raw;
  const value = c.formula !== null ? `${c.formula} → ${raw}` : isText(c) ? `"${raw}"` : raw;
  const format = c.numberFormat === "General" ? "" : ` [${c.numberFormat}]`;
  const merge = c.merge === null ? "" : ` [merged ${c.merge}]`;
  const flags = shownFlags(c);
  const tail = flags.length === 0 ? "" : ` (${flags.join(", ")})`;
  return `${c.at} ${value}${format}${merge}${tail}`;
}

/** The row number of an A1 address. */
export function rowOf(at: string): number {
  return Number(/\d+$/u.exec(at)?.[0] ?? "0");
}
