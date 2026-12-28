// A deck's sections from its slide files' head lines. Each slide's head names its section; a slide whose head names
// none and a new one join the section of the slide before them, as the deck itself places them. A moved slide keeps
// the section its head names when that section is beside it in the new order (its move lands it there), else it joins
// the one before it. When the sections that asks for are not the ones the save's slide moves leave, the save sets
// them whole once the slides are in place: each old section removed, then each run of slides with one name started at
// its first slide; the receipt names only the sections whose slides change. Heads that ask for one section in two
// places, which no deck holds, are refused before anything of the order is written (splitOf).
import { change, type Change, type Problem } from "./change.ts";
import { carriedBy } from "./waits.ts";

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
    // A slide that stays goes into the section its head asks for, and that is the one beside a slide before it.
    const stays = next !== undefined && !next.isNew && !next.moved;
    const after = asked && stays ? (next.head ?? next.base) : asked || next?.moved !== true ? standing(next) : null;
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

const named = (p: Placed): string => (p.isNew ? `the new slide ${p.file}` : `{${p.ref}}`);
const changed = (p: Placed): boolean => p.isNew || p.moved || p.head !== p.base;

/** Whether `name` stands in two places among the sections `xs`, another between two of its own. */
const apart = (xs: readonly (string | null)[], name: string): boolean =>
  xs.slice(xs.indexOf(name), xs.lastIndexOf(name) + 1).some((x) => x !== name);

/**
 * The refusal of heads that ask for a section in two places, slides of another between its own, where the deck's
 * sections in slide order (`was`) do not already hold it so; null where none does. It stands on the first slide
 * between, or after, whose place or head the save changes: the line that asks for it.
 */
export function splitOf(placed: readonly Placed[], was: readonly (string | null)[]): Problem | null {
  const want = labels(placed, true);
  for (const [i, name] of want.entries()) {
    const j = name === null || want[i + 1] === name || apart(was, name) ? -1 : want.indexOf(name, i + 1);
    const [first, last] = [placed[i], placed[j]];
    if (j === -1 || first === undefined || last === undefined) continue;
    const between = placed.slice(i + 1, j);
    const others = [...new Set(want.slice(i + 1, j))].map((x) => `"${x ?? ""}"`);
    const at = [...between, last].find(changed) ?? between[0] ?? last;
    return {
      at: { file: at.file, line: 1 },
      why:
        `section "${name}" would stand in two places, ${between.length > 1 ? "slides" : "slide"} ` +
        `${between.map(named).join(", ")} of ${others.length > 1 ? "sections" : "section"} ${others.join(", ")} ` +
        `between its slides ${named(first)} and ${named(last)}, and a deck holds a section's slides together, so this ` +
        `save moves no slide and sets no section: write \`section "${name}"\` on the head line of each slide between, ` +
        `or rename files so that the slides of "${name}" sort together`,
    };
  }
  return null;
}

/** What a save writes and refuses of slides whose heads ask for a section in two places. */
interface Unsplit {
  readonly changes: readonly Change[];
  readonly problems: readonly Problem[];
  /** The new slides' files that are not made. */
  readonly out: ReadonlySet<string>;
}

/**
 * The changes `split` leaves: no slide moves, and no new one is made that would stand in another section than its head
 * asks for, each with one refusal, `split` where that stands on its file. What such a slide's lines hold of the deck's
 * waits for it.
 */
export function unsplit(split: Problem, placed: readonly Placed[], changes: readonly Change[]): Unsplit {
  const [want, left] = [labels(placed, true), labels(placed, false)];
  const astray = placed.flatMap((p, i) => (p.isNew && want[i] !== left[i] ? [{ file: p.file, name: want[i] ?? "" }] : []));
  const out = new Set(astray.map((x) => x.file));
  const others = astray.flatMap(({ file, name }): Problem[] =>
    file === split.at.file
      ? []
      : [{ at: { file, line: 1 }, why: `section "${name}" would stand in two places, and what ${split.at.file} line 1 is told goes for this slide too` }],
  );
  const each = [split, ...others];
  return {
    changes: changes.filter((c) => !out.has(c.at.file) && (c.tool !== "deck.slides" || typeof c.op.move !== "string")),
    problems: each.map((p) => ({ ...p, holds: out.has(p.at.file) ? changes.filter((c) => c.at.file === p.at.file).flatMap(carriedBy) : [] })),
    out,
  };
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
