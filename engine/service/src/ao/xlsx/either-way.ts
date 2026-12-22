// What a line that names a row or column an insert adds, away from its insert line, is told to write instead, in the
// next save, whose folder shows the inserted lines: the line for the new one, its formula moved with it as a copy moves
// it, and the line for the one laid out at that number, its formula's references moved as the save's inserts and
// deletes move their cells. Either, written as given, stores what the line meant.
import { shiftFormula, translateFormula, type LineChange } from "../../core/formula/index.ts";
import { columnLetters, formatA1, type SheetKey } from "@agentic-office/types";
import { insertBefore, mapped, type Moving } from "./changed.ts";
import type { Under } from "./edits.ts";
import type { Added, Keyed } from "./new-lines.ts";
import { besideAt, cellKey } from "./sheet.ts";
import { formulaPart } from "./text.ts";

/** A formula, without its `=`, as another place reads it; null when it cannot be read there. */
type Moved = (formula: string) => string | null;

const [HERE, ELSEWHERE] = [0 as SheetKey, 1 as SheetKey];

/**
 * A formula of `sheet` as laid out, its references moved as `ops`, all at the layout, move their cells; a reference to a
 * cell a delete took reads null, or `#REF!` with `refs` "broken", as the file's own formulas read it then.
 */
export function shifted(ops: readonly Moving[], sheet: string, refs: "null" | "broken" = "null"): Moved {
  const changes = ops
    .flatMap((o): LineChange[] => {
      if (o.kind !== "insert" && o.kind !== "delete") return [];
      const axis = o.axis === "rows" ? "row" : "col";
      return o.kind === "insert"
        ? [{ sheet: HERE, axis, at: insertBefore(o, ops), delta: o.count }]
        : [{ sheet: HERE, axis, at: o.first, delta: -(o.last - o.first + 1) }];
    })
    .toSorted((a, b) => b.at - a.at);
  // Only the line's own sheet moves: a reference with no sheet name, or one that names it, reads it.
  const key = (name: string): SheetKey =>
    name.toLowerCase() === sheet.toLowerCase() ? HERE : ELSEWHERE;
  const site = { host: HERE, sheets: { key, position: (k: SheetKey): number => k } };
  return (formula) => {
    let text = formula;
    for (const change of changes) {
      const s = shiftFormula(text, site, change);
      if (!s.ok || (refs === "null" && s.broken.length > 0)) return null;
      text = s.text;
    }
    return text;
  };
}

/** A formula written for one cell as the formula a copy of it `down` rows and `right` columns away holds. */
const copied =
  (down: number, right: number): Moved =>
  (formula) => {
    const from = { row: 1, col: 1 };
    const t = translateFormula(formula, from, { row: 1 + down, col: 1 + right });
    return t === null || t.offGrid > 0 ? null : t.text;
  };

/** A cell's text with its formula moved and the value it showed dropped; a constant as written. */
function cellAs(text: string, move: Moved): string | null {
  if (!text.startsWith("=")) return text;
  const f = move(formulaPart(text).slice(1));
  return f === null ? null : `=${f}`;
}

/** A line with each line it names along `axis` put at `to`'s, and each formula moved; null when one cannot be. */
export function lineAt(
  p: Keyed,
  axis: Under["axis"],
  to: (n: number) => number | null,
  move: Moved,
): string | null {
  const row = (n: number): number | null => (axis === "rows" ? to(n) : n);
  const col = (n: number): number | null => (axis === "cols" ? to(n) : n);
  if (p.kind === "range") {
    const a = p.area;
    const [top, bottom, left, right] = [row(a.top), row(a.bottom), col(a.left), col(a.right)];
    const text = cellAs(p.text, move);
    if (top === null || bottom === null || left === null || right === null || text === null)
      return null;
    return `${formatA1({ top, bottom, left, right }, null)}: ${text}`;
  }
  if (p.kind === "row") {
    const [r, cells] = [row(p.row), p.cells.map((t) => cellAs(t, move))];
    return r === null || cells.some((t) => t === null) ? null : `${r} | ${cells.join(" | ")}`;
  }
  const [r, c] = [row(p.row), col(p.col)];
  if (r === null || c === null) return null;
  if (p.kind === "note") return `${besideAt(p, cellKey(r, c))}: ${p.text}`;
  const text = cellAs(p.text, move);
  return text === null ? null : `${cellKey(r, c)}: ${text}`;
}

/**
 * Why a line that names line `n`, which insert `a` adds and which the folder shows, is not written: the new line is
 * `fresh` once the save's inserts and deletes, `ops`, are made, and the line laid out as `n` is `old`.
 */
export function eitherWay(
  p: Keyed,
  a: Added,
  [n, fresh, old]: readonly [number, number, number],
  ops: readonly Moving[],
  sheet: string,
): string {
  const [what, name] =
    a.axis === "rows" ? ["row", String] : ["column", (x: number) => columnLetters(x)];
  const one = a.count === 1 ? "the" : "a";
  const by = fresh - n;
  const copy = a.axis === "rows" ? copied(by, 0) : copied(0, by);
  const mine = lineAt(p, a.axis, (x) => x + by, copy);
  const theirs = lineAt(p, a.axis, (x) => mapped(x, a.axis, ops), shifted(ops, sheet));
  const ways = [
    ...(mine === null ? [] : [`\`${mine}\` for the new ${what}`]),
    ...(theirs === null ? [] : [`\`${theirs}\` for the ${what} that was ${name(n)}`]),
  ];
  const write =
    ways.length === 0 ? `it again as the folder then shows the ${what}s` : ways.join(", or ");
  const moves = old === n ? `which this save leaves at ${name(n)}` : `which it moves to ${name(old)}`;
  return `${what} ${name(n)} is both ${one} ${what} \`${a.text}\` adds and the ${what} laid out as ${name(n)}, ${moves}, so it is not written and the folder shows them anew: write ${write}`;
}
