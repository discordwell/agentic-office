// The other ways to lay an op's own cards out where they do not fit as asked, the nearest first: the markers and chips
// beside the cards' first lines and less space round them (tight), then a row as a grid or a column, a column as a grid
// or a row, a timeline as a list of its steps down the slide, each as it is and tight. A table, a chart and cards joined
// by a sign keep their arrangement, which is what they say.
import { isFramePart } from "./frames.ts";
import type { Part } from "./grid.ts";
import type { Piece } from "./pieces.ts";

export interface Way {
  readonly parts: readonly Part[];
  readonly tight: boolean;
}

type Shape = Pick<Part, "arrange" | "columns">;

/** The most cards that stand side by side where they were not asked to. */
const ACROSS = 4;

/** The arrangements of a part's cards besides its own: full grids and lines first, a grid whose last row is short last. */
function shapesOf(p: Part): Shape[] {
  const n = p.pieces.length;
  if (p.join !== null || isFramePart(p) || n < 2) return [];
  const grids = [4, 3, 2].filter((c) => c < n && n % c === 0).map((columns): Shape => ({ arrange: "grid", columns }));
  const half = Math.ceil(n / 2);
  const short: Shape[] = n > 4 && n % 2 === 1 && half <= ACROSS ? [{ arrange: "grid", columns: half }] : [];
  const row: Shape[] = n <= ACROSS ? [{ arrange: "row", columns: 1 }] : [];
  const column: Shape = { arrange: "column", columns: 1 };
  if (p.arrange === "timeline") return [column];
  const all = p.arrange === "column" ? [...grids.reverse(), ...row, ...short] : [...grids, column, ...row, ...short];
  return all.filter((s) => s.arrange !== p.arrange || (s.arrange === "grid" && s.columns !== p.columns));
}

/** Every way to lay the op's parts out, as asked first; parts beside or under each other are laid anew one at a time, then together. */
export function waysOf(parts: readonly Part[]): Way[] {
  const own = parts.map(shapesOf);
  const alone = own.flatMap((shapes, i) => shapes.map((s) => parts.map((p, j) => (j === i ? { ...p, ...s } : p))));
  const several = own.filter((s) => s.length > 0).length > 1;
  const together = several
    ? Array.from({ length: Math.max(...own.map((s) => s.length)) }, (_, n) => parts.map((p, j) => ({ ...p, ...own[j]?.[n] })))
    : [];
  return [parts, ...alone, ...together].flatMap((laid) => [
    { parts: laid, tight: false },
    { parts: laid, tight: true },
  ]);
}

/** The pieces as a way draws them: a timeline's steps down the slide keep the numbers their markers had on its line. */
export function piecesIn(asked: readonly Part[], way: Way, pieces: readonly Piece[]): readonly Piece[] {
  const out = [...pieces];
  for (const [i, p] of way.parts.entries()) {
    if (asked[i]?.arrange !== "timeline" || p.arrange === "timeline") continue;
    for (const [n, j] of p.pieces.entries()) {
      const q = out[j];
      if (q !== undefined && q.slots.icon === null && q.slots.number === null)
        out[j] = { ...q, slots: { ...q.slots, number: String(n + 1) } };
    }
  }
  return out;
}

/** What a receipt says of a way that is not the one asked; null for the one asked. */
export function waySaid(asked: readonly Part[], way: Way): string | null {
  const moved = way.parts.flatMap((p, i) => {
    const was = asked[i];
    if (was === undefined || (was.arrange === p.arrange && was.columns === p.columns)) return [];
    const how = p.arrange === "grid" ? `${Math.ceil(p.pieces.length / p.columns)} rows of ${p.columns}` : `a ${p.arrange}`;
    return [`its ${p.pieces.length} pieces stand in ${how}, not in a ${was.arrange}`];
  });
  return moved.length === 0 ? null : moved.join("; ");
}
