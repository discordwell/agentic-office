// What a reader sees of a cell's look, as a word that is the same in two workbooks where the look is.
import type { XfIndex } from "@agentic-office/types";
import type { StyleTable } from "../sml/index.ts";

const known = new WeakMap<StyleTable, Map<XfIndex, string>>();

const codeOf = (code: string): string => (code === "General" ? "" : code.replace(/\\(?=[ ()-])/gu, "").replace(/\[RED\]/giu, "[Red]"));

export function lookOf(styles: StyleTable, xf: XfIndex): string {
  const by = known.get(styles) ?? new Map<XfIndex, string>();
  known.set(styles, by);
  const had = by.get(xf);
  if (had !== undefined) return had;
  const [x, c] = [styles.xf(xf), styles.classOf(xf)];
  const made =
    x === undefined || c === undefined
      ? ""
      : JSON.stringify([codeOf(x.code), { ...c.font, color: c.font.color === "000000" ? null : c.font.color }, c.fill, x.sides, { ...c.align, vertical: c.align.vertical === "bottom" ? null : c.align.vertical, horizontal: c.align.horizontal === "general" ? null : c.align.horizontal }, x.protection.locked]);
  by.set(xf, made);
  return made;
}
