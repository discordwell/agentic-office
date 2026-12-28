// What a reader sees of a cell's look, as a word that is the same in two workbooks where the look is.
import type { XfIndex } from "@agentic-office/types";
import type { BorderFacts, StyleTable } from "../sml/index.ts";

const known = new WeakMap<StyleTable, Map<XfIndex, string>>();

const LITERAL = /[\s$()+\-/:!^&'~{}<>=.,\u0080-\uffff]/u;
const codes = new Map<string, string>();
/** A number format as it reads whichever way its plain letters are marked: "$", \\$ and $ are one; "" for the general one. */
function codeOf(code: string): string {
  const had = codes.get(code);
  if (had !== undefined) return had;
  let out = "";
  for (let k = 0; k < code.length; k++) {
    const c = code[k] ?? "";
    if (c === '"') {
      const end = code.indexOf('"', k + 1);
      for (const x of code.slice(k + 1, end < 0 ? undefined : end)) out += `\\${x}`;
      k = end < 0 ? code.length : end;
    } else if (c === "\\") out += `\\${code[++k] ?? ""}`;
    else if (c === "_" || c === "*") out += c + (code[++k] ?? "");
    else if (c === "[") {
      const end = code.indexOf("]", k);
      out += code.slice(k, end < 0 ? undefined : end + 1).toLowerCase();
      k = end < 0 ? code.length : end;
    } else if (LITERAL.test(c) && !/[.,]/u.test(c) && c !== "/") out += `\\${c}`;
    else out += c.toLowerCase();
  }
  const made = out === "general" ? "" : out.replace(/;\\@$|;@$/u, "");
  if (codes.size > 4096) codes.clear();
  codes.set(code, made);
  return made;
}

/** Black is what no colour comes to. */
const inkOf = (color: string | null): string | null => (color === "000000" ? null : color);
const sidesOf = (sides: BorderFacts): unknown =>
  [sides.left, sides.right, sides.top, sides.bottom].map((side) => (side === null ? null : [side.style, inkOf(side.color)]));

/** The look of an entry of the styles. */
export function lookOf(styles: StyleTable, xf: XfIndex): string {
  const by = known.get(styles) ?? new Map<XfIndex, string>();
  known.set(styles, by);
  const had = by.get(xf);
  if (had !== undefined) return had;
  const [x, c] = [styles.xf(xf), styles.classOf(xf)];
  const made =
    x === undefined || c === undefined
      ? ""
      : JSON.stringify([codeOf(x.code), { ...c.font, color: inkOf(c.font.color), underline: c.font.underline === "none" ? null : c.font.underline }, c.fill, sidesOf(x.sides), { ...c.align, vertical: c.align.vertical === "bottom" ? null : c.align.vertical, horizontal: c.align.horizontal === "general" ? null : c.align.horizontal }, x.protection.locked]);
  by.set(xf, made);
  return made;
}
