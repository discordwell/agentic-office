// The written lines that move three pieces of a slide or more by one step, told as one: `12 pieces moved down 1.30 in`.
import type { Change } from "./change.ts";

interface Step {
  readonly x: number;
  readonly y: number;
}

const HUNDREDTHS = (v: number): number => Math.round(v * 100);

/** How far a change that only moves its piece moves it, in hundredths of an inch; null for any other. */
function stepOf(c: Change): Step | null {
  const { move, size } = c.op as { readonly move?: { readonly x?: number; readonly y?: number }; readonly size?: unknown };
  const was = /^x (-?[\d.]+) y (-?[\d.]+)$/u.exec(c.was ?? "");
  if (c.tool !== "deck.place" || move === undefined || size !== undefined || was === null || c.then !== undefined) return null;
  const [x, y] = [Number(was[1]), Number(was[2])];
  return { x: HUNDREDTHS((move.x ?? x) - x), y: HUNDREDTHS((move.y ?? y) - y) };
}

const way = (v: number, on: string, back: string): string => (v === 0 ? "" : `${v > 0 ? on : back} ${(Math.abs(v) / 100).toFixed(2)} in`);
const wayOf = (s: Step): string => [way(s.y, "down", "up"), way(s.x, "right", "left")].filter((w) => w !== "").join(" and ");

/** Pieces moved alike are one entry where that is shorter. */
const FEW = 3;

export type Told = Change | { readonly file: string; readonly what: string };

/** `changes`, each with those that move a piece of its file by its own step, one entry a step, at the place of its first. */
export function movedAlike(changes: readonly Change[]): Told[] {
  const keyOf = (c: Change): string | null => {
    const s = stepOf(c);
    return s === null || (s.x === 0 && s.y === 0) ? null : `${c.at.file} ${wayOf(s)}`;
  };
  const by = Map.groupBy(changes, keyOf);
  const told = new Set<string>();
  return changes.flatMap((c): Told[] => {
    const key = keyOf(c);
    const alike = key === null ? [] : (by.get(key) ?? []);
    if (key === null || alike.length < FEW) return [c];
    if (told.has(key)) return [];
    told.add(key);
    const names = alike.flatMap((x) => x.anchors.map((a) => `{${a}}`)).join(", ");
    return [{ file: c.at.file, what: `${alike.length} pieces moved ${key.slice(c.at.file.length + 1)}: ${names}` }];
  });
}
