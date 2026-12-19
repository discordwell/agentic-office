// A deck's sections from its slide files' head lines. Each slide's head names its section; a slide whose head names
// none and a new one join the section of the slide before them, as the deck itself places them. A moved slide keeps
// the section its head names when that section is beside it in the new order (its move lands it there), else it joins
// the one before it. When the sections that asks for are not the ones the save's slide moves leave, the save sets
// them whole once the slides are in place: each old section removed, then each run of slides with one name started at
// its first slide; the receipt names only the sections whose slides change.
import { change, type Change } from "./change.ts";

export interface Placed {
  readonly file: string;
  /** The slide's anchor, or the token a new slide's add resolves. */
  readonly ref: string;
  readonly title: string;
  /** The section its head line names. */
  readonly head: string | null;
  /** The section it had in the base; null for a new slide. */
  readonly base: string | null;
  readonly isNew: boolean;
  readonly moved: boolean;
}

/** The section a slide stands in before the save's section ops: a new or moved one's head, another's base. */
const standing = (p: Placed | undefined): string | null =>
  p === undefined ? null : p.isNew || p.moved ? p.head : p.base;

/**
 * Each slide's section in the order given: the one asked for, or, where `asked` is false, what the moves leave: the
 * base's, a moved slide's head when its move lands it in that section beside it, else the one before. The moves go in
 * the new order, so a slide moved lands beside the one after it only where that one is not moved too: the slides of a
 * section moved whole land in the section before them, and the section ops then set the sections the heads ask.
 */
function labels(placed: readonly Placed[], asked: boolean): (string | null)[] {
  const out: (string | null)[] = [];
  let prev: string | null = null;
  placed.forEach((p, i) => {
    const next = placed[i + 1];
    const after = asked || next?.moved !== true ? standing(next) : null;
    const lands = p.moved && p.head !== null && (p.head === prev || p.head === after);
    const named = p.head !== null && (!p.moved || p.head !== p.base || lands);
    const left = !p.isNew && !p.moved ? p.base : lands ? p.head : prev;
    const own: string | null = asked ? (named ? p.head : prev) : left;
    out.push(own);
    prev = own;
  });
  return out;
}

/** Each moved slide whose move lands it in the section its head names, by its anchor, with that section. */
export function landings(placed: readonly Placed[]): Map<string, string> {
  const left = labels(placed, false);
  return new Map(
    placed.flatMap((p, i) => {
      const s = left[i];
      return p.moved && s != null && s === p.head ? [[p.ref, s] as const] : [];
    }),
  );
}

/** Each section's new name, when the heads ask for the sections the moves leave under other names, one for one. */
function renamesOf(
  want: readonly (string | null)[],
  left: readonly (string | null)[],
): Map<string, string> | null {
  const map = new Map<string, string>();
  for (const [i, l] of left.entries()) {
    const w = want[i] ?? null;
    if ((l === null) !== (w === null)) return null;
    if (l === null || w === null) continue;
    if ((map.get(l) ?? w) !== w) return null;
    map.set(l, w);
  }
  const to = [...map.values()];
  return new Set(to).size === to.length ? map : null;
}

/** The section ops that set the deck's sections to what the head lines ask, or none when the moves leave them so. */
export function sectionOps(baseNames: readonly string[], placed: readonly Placed[]): Change[] {
  const want = labels(placed, true);
  const left = labels(placed, false);
  const same = want.every((w, i) => w === left[i]);
  const emptied = baseNames.some((n) => !want.includes(n));
  if (same && !emptied) return [];
  // A section renamed on its slides' heads is renamed, and no other section is touched.
  const renames = renamesOf(want, left);
  if (renames !== null && baseNames.every((n) => renames.has(n)))
    return [...renames].flatMap(([from, to]) => {
      const first = placed[left.indexOf(from)];
      return from === to || first === undefined
        ? []
        : [
            change(
              { file: first.file, line: 1 },
              `section "${from}" renamed "${to}"`,
              "deck.slides",
              { section: from, rename: to },
              [],
              null,
              "",
            ),
          ];
    });
  // A section that holds the same slides after as before is written again but not named in the receipt.
  const slidesIn = (name: string, of: readonly (string | null)[]): string =>
    placed
      .flatMap((p, i) => (of[i] === name ? [p.ref] : []))
      .sort()
      .join(",");
  const kept = (name: string): boolean =>
    slidesIn(
      name,
      placed.map((p) => p.base),
    ) === slidesIn(name, want);
  const removes = [...new Set(baseNames)].map((name) => ({
    ...change(
      { file: "deck.md", line: null },
      want.includes(name)
        ? `section "${name}" set again from the slides' head lines`
        : `section "${name}" removed`,
      "deck.slides",
      { section: name, remove: true },
      [],
      null,
      "",
    ),
    quiet: kept(name),
  }));
  const starts = placed.flatMap((p, i) => {
    const name = want[i];
    if (name === null || name === undefined || (i > 0 && want[i - 1] === name)) return [];
    return [
      {
        ...change(
          { file: p.file, line: 1 },
          `section "${name}" starts at ${p.isNew ? "the new slide" : `slide {${p.ref}}`}`,
          "deck.slides",
          { section: name, from: p.ref, expect: p.title },
          [p.ref],
          null,
          p.isNew ? p.file : "",
        ),
        quiet: kept(name),
      },
    ];
  });
  return [...removes, ...starts];
}
