// Whether a look in the newer of two workbooks is the one it was. A program that writes a file anew may drop one property
// of every cell that had it, as a colour of a palette it does not know, or an underline of the kind "none": what changed
// the same way in every cell that had it, across cells of several looks, is that program's habit and nobody's change.
import type { XfIndex } from "@agentic-office/types";
import type { StyleTable } from "../sml/index.ts";
import type { BookDiff } from "./diff.ts";
import { lookOf } from "./looks.ts";

/** The properties of a look one by one, each by its name. */
export type LookParts = ReadonlyMap<string, unknown>;

const parted = new Map<string, LookParts>();
export function partsOf(styles: StyleTable, xf: XfIndex): LookParts {
  const look = lookOf(styles, xf);
  const had = parted.get(look);
  if (had !== undefined) return had;
  const [number, font, fill, sides, align, locked] = (look === "" ? ["", {}, null, [], {}, true] : JSON.parse(look)) as [string, object, unknown, readonly unknown[], object, boolean];
  const made = new Map<string, unknown>([
    ["number", number],
    ...Object.entries(font),
    ["fill", fill],
    ...["left", "right", "top", "bottom"].map((side, k) => [side, sides[k] ?? null] as const),
    ...Object.entries(align),
    ["locked", locked],
  ]);
  if (parted.size > 4096) parted.clear();
  parted.set(look, made);
  return made;
}

const isOne = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);
/** The names of the properties that two looks differ in. */
export const apartIn = (a: LookParts, b: LookParts): string[] => [...new Set([...a.keys(), ...b.keys()])].filter((k) => !isOne(a.get(k) ?? null, b.get(k) ?? null));

/** In cells of so many looks a property must have changed for it to be a program's habit. */
const LOOKS = 3;

export class LookPairs {
  readonly #old: StyleTable;
  readonly #now: StyleTable;
  /** "color FFFFFF > null": what the program made of each property it has a habit with. */
  readonly #habits: ReadonlySet<string>;
  readonly #known = new Map<string, readonly string[]>();

  constructor(d: BookDiff) {
    [this.#old, this.#now] = [d.old.styles, d.now.styles];
    this.#habits = JSON.stringify(d.old.savedBy) === JSON.stringify(d.now.savedBy) ? new Set() : habitsIn(d);
  }

  /** The properties of a look that somebody changed. */
  changed(was: XfIndex, is: XfIndex): readonly string[] {
    const key = `${was} ${is}`;
    const had = this.#known.get(key);
    if (had !== undefined) return had;
    const made = this.#changed(was, is);
    this.#known.set(key, made);
    return made;
  }

  #changed(was: XfIndex, is: XfIndex): readonly string[] {
    const isPlain = (styles: StyleTable, xf: XfIndex): boolean => lookOf(styles, xf) === lookOf(styles, 0 as XfIndex);
    // The look every cell has that nobody gave one is the program's, whatever each says it is.
    if (lookOf(this.#old, was) === lookOf(this.#now, is) || (isPlain(this.#old, was) && isPlain(this.#now, is))) return [];
    const [a, b] = [partsOf(this.#old, was), partsOf(this.#now, is)];
    return apartIn(a, b).filter((k) => !this.#habits.has(habit(k, a.get(k), b.get(k))));
  }
}

const habit = (part: string, was: unknown, is: unknown): string => `${part} ${JSON.stringify(was ?? null)} > ${JSON.stringify(is ?? null)}`;

function habitsIn(d: BookDiff): ReadonlySet<string> {
  /** By a property and its value: what became of it, and in cells of which looks. */
  const seen = new Map<string, { readonly to: Set<string>; readonly looks: Set<string> }>();
  const pairs = new Map<string, readonly [XfIndex, XfIndex]>();
  for (const s of d.sheetsKept)
    for (const r of s.now.cells.rowNumbers()) {
      const was = s.map.rows.from(r);
      if (was === null) continue;
      for (const c of s.now.cells.row(r)) {
        const col = s.map.cols.from(c.at.col);
        const old = col === null ? undefined : s.old.cells.get(was, col);
        if (old !== undefined) pairs.set(`${old.xf} ${c.xf}`, [old.xf, c.xf]);
      }
    }
  for (const [was, is] of pairs.values()) {
    const [a, b, look] = [partsOf(d.old.styles, was), partsOf(d.now.styles, is), lookOf(d.old.styles, was)];
    for (const [part, value] of a) {
      const key = `${part} ${JSON.stringify(value ?? null)}`;
      let had = seen.get(key);
      if (had === undefined) seen.set(key, (had = { to: new Set(), looks: new Set() }));
      had.to.add(habit(part, value, b.get(part)));
      had.looks.add(look);
    }
  }
  return new Set([...seen.values()].flatMap(({ to, looks }) => (to.size === 1 && looks.size >= LOOKS ? [...to] : [])));
}

const known = new WeakMap<BookDiff, LookPairs>();
export function lookPairs(d: BookDiff): LookPairs {
  const made = known.get(d) ?? new LookPairs(d);
  known.set(d, made);
  return made;
}
