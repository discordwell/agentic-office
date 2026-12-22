// A range that comes to be `like A2` looks as A2 does once the save is made: a line that gives A2 a look in the same save
// gives it to the range too, where the range took the look the file had on A2 before.
import { parseA1 } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;

/** The cell a line's whole `like` names, by its sheet; null for an edit that takes no cell's whole look. */
function likeCell(e: Look): { readonly sheet: string; readonly at: string } | null {
  const { like, only } = e.target;
  if (like === undefined || only !== undefined || e.from.gone === true) return null;
  const mark = like.lastIndexOf("!");
  if (mark < 0) return { sheet: e.sheet, at: like };
  return { sheet: like.slice(0, mark).replace(/^'|'$/gu, "").replaceAll("''", "'"), at: like.slice(mark + 1) };
}

function covers(range: string, at: string): boolean {
  const [whole, cell] = [parseA1(range), parseA1(at)];
  if (!whole.ok || !cell.ok) return false;
  const [a, b] = [whole.range, cell.range];
  return a.top <= b.top && b.bottom <= a.bottom && a.left <= b.left && b.right <= a.right;
}

/** The target's look alone, with no table it makes and no width; null where it gives cells none. */
function lookOnly(target: Look["target"]): Look["target"] | null {
  const { table: _table, width: _width, ...look } = target;
  return Object.keys(look).length > 1 ? look : null;
}

/** The looks the save gives the cell `e` is like, as looks of `e`'s range, and those of the cells that cell is like. */
function given(e: Look, looks: readonly Look[], through: readonly Look[]): Look[] {
  const cell = likeCell(e);
  if (cell === null) return [];
  return looks.flatMap((x) => {
    const look = x.sheet === cell.sheet && x.late === e.late && covers(x.target.range, cell.at) ? lookOnly(x.target) : null;
    if (look === null || x === e || through.includes(x)) return [];
    const { late, from, sheet } = e;
    const taken: Look = { kind: "look", sheet, from, target: { ...look, range: e.target.range }, ...(late === undefined ? {} : { late }) };
    return [taken, ...given({ ...x, target: { ...x.target, range: e.target.range } }, looks, [...through, x]).map((g) => ({ ...g, sheet, from }))];
  });
}

/** The save's edits, each `like` followed by what its lines give the cell it names. */
export function likesNow(edits: readonly SheetEdit[]): SheetEdit[] {
  const looks = edits.filter((e): e is Look => e.kind === "look");
  if (!looks.some((e) => likeCell(e) !== null)) return [...edits];
  return edits.flatMap((e): SheetEdit[] => (e.kind === "look" ? [e, ...given(e, looks, [e])] : [e]));
}
