// A table's borders (ECMA-376 17.4.39 tblBorders): each side's line, size and color, as a table style or a
// table's own properties state them, and the words a receipt says them in.
import { attr, child, intAttr, type Named } from "../wml/names.ts";
import { hexOf } from "./hex.ts";

export const SIDES = ["top", "left", "bottom", "right", "insideH", "insideV"] as const;
export type Side = (typeof SIDES)[number];

export interface Edge {
  /** w:val: "single", "double", "nil", "none" and the others of ST_Border. */
  readonly val: string;
  /** Eighths of a point. */
  readonly sz: number | null;
  /** RRGGBB, or "auto". */
  readonly color: string | null;
}
export type Borders = Readonly<Partial<Record<Side, Edge>>>;

/** The sides a w:tblBorders (-1: none) states, a leading/trailing pair read as left and right. */
export function readBorders(n: Named, tblBorders: number): Borders {
  if (tblBorders < 0) return {};
  const out: Partial<Record<Side, Edge>> = {};
  const alias: Partial<Record<Side, string>> = { left: "w:start", right: "w:end" };
  for (const side of SIDES) {
    let el = child(n, tblBorders, `w:${side}`);
    const other = alias[side];
    if (el < 0 && other !== undefined) el = child(n, tblBorders, other);
    if (el < 0) continue;
    out[side] = {
      val: attr(n, el, "w", "val") ?? "nil",
      sz: intAttr(n, el, "w", "sz"),
      color: hexOf(attr(n, el, "w", "color")) ?? null,
    };
  }
  return out;
}

const NONE = new Set(["nil", "none"]);

/** One side in words: "single 0.5 pt black", "single 0.5 pt #BFBFBF"; null when it draws no line. */
function edgeWords(e: Edge | undefined): string | null {
  if (e === undefined || NONE.has(e.val)) return null;
  const pt = e.sz === null ? "" : ` ${e.sz / 8} pt`;
  const color =
    e.color === null || e.color.toLowerCase() === "auto" ? " black" : ` #${e.color.toUpperCase()}`;
  return `${e.val}${pt}${color}`;
}

/** The borders in words: "single 0.5 pt black lines on every side", "no borders", or each kind with its sides. */
export function bordersText(b: Borders): string {
  const bySides = new Map<string, Side[]>();
  for (const side of SIDES) {
    const words = edgeWords(b[side]);
    if (words !== null) bySides.set(words, [...(bySides.get(words) ?? []), side]);
  }
  if (bySides.size === 0) return "no borders";
  const [only] = [...bySides];
  if (bySides.size === 1 && only !== undefined && only[1].length === SIDES.length)
    return `${only[0]} lines on every side`;
  const named = (s: Side): string =>
    s === "insideH" ? "inside rows" : s === "insideV" ? "inside columns" : s;
  return [...bySides]
    .map(([words, sides]) => `${words} lines: ${sides.map(named).join(", ")}`)
    .join("; ");
}
