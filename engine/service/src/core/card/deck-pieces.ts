// The card's lines for a slide's tables and new shapes: a table the turn made or gave rows or columns, said once, by
// its rows and columns; groups, shapes and pictures added. Every other piece's line is deck-lines.ts's.
import type { Unit } from "../deck-write/units.ts";

const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;

const tableOf = (u: Unit | null) =>
  u !== null && (u.kind === "piece" || u.kind === "member") ? u.piece.table : null;
const counted = (n: number, one: string, verb: string): string[] =>
  n === 0 ? [] : [`${plural(Math.abs(n), one)} ${n > 0 ? "added" : verb}`];

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

/** "resized" for a table of another width, "column widths changed" for its columns alone. */
function sized(a: readonly number[], b: readonly number[]): string[] {
  if (sum(a) !== sum(b)) return ["resized"];
  return a.length === b.length && a.some((x, c) => x !== b[c]) ? ["column widths changed"] : [];
}

/** "table added, 5 × 6", "table: 1 row deleted", from a table the turn made, gave rows or columns, or sized. */
export function tableLines(pairs: readonly { was: Unit | null; now: Unit | null }[]): string[] {
  return pairs.flatMap(({ was, now }) => {
    const a = tableOf(was);
    const b = tableOf(now);
    if (b === null) return [];
    if (was === null) return [`table added, ${b.rows.length} × ${b.cols.length}`];
    if (a === null) return [];
    const said = [
      ...counted(b.rows.length - a.rows.length, "row", "deleted"),
      ...counted(b.cols.length - a.cols.length, "column", "deleted"),
      ...sized(a.cols, b.cols),
    ];
    return said.length === 0 ? [] : [`table: ${said.join(", ")}`];
  });
}

/** "group "Timeline" added", "3 shapes added", "picture added": new pieces at the slide's top level, tables aside. */
export function addedLines(pairs: readonly { was: Unit | null; now: Unit | null }[]): string[] {
  const added = pairs.flatMap(({ was, now }) =>
    was === null && now?.kind === "piece" && now.piece.table === null ? [now.piece] : [],
  );
  const groups = added.filter((p) => p.kind === "group").map((p) => `group "${p.name}" added`);
  const pictures = added.filter((p) => p.kind === "picture").length;
  const shapes = added.filter((p) => p.kind === "shape" || p.kind === "connector").length;
  return [
    ...groups,
    ...(shapes === 0 ? [] : [`${plural(shapes, "shape")} added`]),
    ...(pictures === 0 ? [] : [`${plural(pictures, "picture")} added`]),
  ];
}
