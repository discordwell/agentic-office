// Moving a reference's lines. Translation and the shifter each give a rule for one axis of a reference; this applies
// the rule to every kind of target, so a cell, an area and whole lines move by the same code.
import type { Corner, Target } from "./syntax.ts";

export type Axis = "row" | "col";
/** The new pair of an axis's two corners, in the same order; null: the reference breaks; "same": nothing moved. */
export type AxisRule = (
  axis: Axis,
  a: Corner,
  b: Corner,
) => readonly [Corner, Corner] | null | "same";
export type Moved = Target | null | "same";

function cell(rule: AxisRule, t: Extract<Target, { kind: "cell" }>): Moved {
  const row = rule("row", t.a.row, t.a.row);
  const col = rule("col", t.a.col, t.a.col);
  if (row === null || col === null) return null;
  if (row === "same" && col === "same") return "same";
  return {
    kind: "cell",
    a: { row: row === "same" ? t.a.row : row[0], col: col === "same" ? t.a.col : col[0] },
  };
}

function area(rule: AxisRule, t: Extract<Target, { kind: "area" }>): Moved {
  const row = rule("row", t.a.row, t.b.row);
  const col = rule("col", t.a.col, t.b.col);
  if (row === null || col === null) return null;
  if (row === "same" && col === "same") return "same";
  const [ar, br] = row === "same" ? [t.a.row, t.b.row] : row;
  const [ac, bc] = col === "same" ? [t.a.col, t.b.col] : col;
  return { kind: "area", a: { row: ar, col: ac }, b: { row: br, col: bc } };
}

/** The target after `rule`. Names, structured references and #REF! hold no lines, so they never move. */
export function moveTarget(t: Target, rule: AxisRule): Moved {
  switch (t.kind) {
    case "cell":
      return cell(rule, t);
    case "area":
      return area(rule, t);
    case "rows":
    case "cols": {
      const moved = rule(t.kind === "rows" ? "row" : "col", t.a, t.b);
      return moved === null || moved === "same"
        ? moved
        : { kind: t.kind, a: moved[0], b: moved[1] };
    }
    case "name":
    case "error":
    case "structured":
      return "same";
  }
}

/** The pair in order, low first, each keeping its "$": Excel writes an area top-left to bottom-right. */
export function ordered(a: Corner, b: Corner): readonly [Corner, Corner] {
  return a.n <= b.n ? [a, b] : [b, a];
}
