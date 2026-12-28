// The habits and small unevenness a deck came with, a look, a place or a size unlike its others', a line of one word,
// a box half empty: on a piece no save has changed since ao open they are its author's, and a ⚑ on each would ask for
// changes nobody asked for. So the slide's file has no ⚑ of them, and deck.md says each kind once, with how often and
// on which slides. A ⚑ stays on any piece for what a viewer sees as broken: words cut, or over other words or an edge,
// words too small or too faint to read, a stretched image, an axis that misleads; and for a colour, a typeface, a size,
// a weight or a side that one or two pieces have and the deck's others like them do not, which stands apart and is no
// habit. A piece a save added or changed has every ⚑, and so has a paragraph or a cell, but one it has as the untouched
// ones beside it do, and none that holds it to what the save itself added (deck-way.ts).
import type { DeckFlag, ParagraphView } from "@agentic-office/contracts";
import {
  bulletShown,
  eitherOf,
  flagLine,
  lookWords,
  sizesOf,
  slideText,
  type FolderDeck,
  type FolderPiece,
} from "@agentic-office/service/ao/deck";
import { isLook, LOOK_CAP } from "@agentic-office/service/core/pieces";
import type { OnFlag } from "./backs.ts";
import { flagsOf } from "./receipt.ts";
import type { OwnAtOpen, Signs } from "./untouched.ts";

type Of<K extends DeckFlag["flag"]> = Extract<DeckFlag, { flag: K }>;
type Departure = Of<"departs">["departure"];
type DepartureOf<K extends Departure["kind"]> = Extract<Departure, { kind: K }>;

const inches = (emu: number): string => (emu / 914_400).toFixed(2);
const PLACE = "place";

/** One quieted ⚑, with the number of its slide and its piece's anchor. */
interface Found {
  readonly slide: number;
  readonly piece: string;
  readonly flag: DeckFlag;
}

const LOOKS = {
  title_break: () => "a title whose lines part a figure from its word",
  title_wraps: () => "a title with a typed line break and a part that still wraps",
  half_empty: () => "content that ends in the upper half of the slide",
  small_type: (fs: readonly Of<"small_type">[]) => `words of ${sizesOf(fs.map((f) => f.pt))} with room to grow`,
  picture_aside: () => "a picture at one side of its content area, the rest empty",
  wide_column: () => "a table column far wider than its words",
  sparse_box: () => "a box its words fill less than half of",
  bare_axis: () => "a chart whose axis numbers have no separators",
  dense_pieces: (fs: readonly Of<"dense_pieces">[]) => `pieces packed so tight that their words are ${sizesOf(fs.map((f) => f.pt))}`,
} satisfies { readonly [K in DeckFlag["flag"]]?: (fs: readonly Of<K>[]) => string };

type Quiet = keyof typeof LOOKS | "off_layout" | "departs";
const QUIET: ReadonlySet<string> = new Set<Quiet>(["departs", "off_layout", ...(Object.keys(LOOKS) as (keyof typeof LOOKS)[])]);
/** Whether a ⚑ names a habit or a small unevenness, nothing a viewer sees as broken. */
const isHabit = (f: DeckFlag): f is Extract<DeckFlag, { flag: Quiet }> => QUIET.has(f.flag);

/** A look that stands apart on at most this many pieces is none of the deck's habits. */
const APART = 2;
/** Whether a ⚑ is of a look that stands apart where few pieces have it; a list's bullets are its author's on any. */
const standsApart = (f: DeckFlag): boolean =>
  f.flag === "departs" &&
  (f.departure.kind === "off_theme_color" ||
    f.departure.kind === "font_not_in_theme" ||
    (f.departure.kind === "look_differs" && f.departure.diffs.some((d) => d.prop !== "bullet")));

/** The ⚑ that deck.md says together, by one key. */
function keyOf(f: DeckFlag): string {
  if (f.flag !== "departs") return f.flag === "off_layout" ? PLACE : f.flag;
  const d = f.departure;
  if (d.kind === "place_differs") return PLACE;
  return d.kind === "look_differs" ? `look ${d.klass} ${d.diffs.map((x) => x.prop).join(" ")}` : d.kind;
}

/** How far a piece is off its place, by its move or its size. */
function offBy(f: DeckFlag): number {
  if (f.flag === "off_layout") return Math.max(Math.abs(f.dx), Math.abs(f.dy));
  if (f.flag !== "departs" || f.departure.kind !== "place_differs") return 0;
  const { box, place } = f.departure;
  return Math.max(...(["x", "y", "w", "h"] as const).map((k) => Math.abs(box[k] - place[k])));
}

const ofKind = <K extends Departure["kind"]>(fs: readonly DeckFlag[], kind: K): DepartureOf<K>[] =>
  fs.flatMap((f) => (f.flag === "departs" && f.departure.kind === kind ? [f.departure as DepartureOf<K>] : []));

/** What the ⚑ of one key say, in one phrase. */
function said(fs: readonly DeckFlag[]): string {
  const [first] = fs;
  if (first === undefined) return "";
  if (keyOf(first) === PLACE)
    return `up to ${inches(Math.max(...fs.map(offBy)))} in off the place or size its layout, or the deck's other slides, give it`;
  if (first.flag !== "departs")
    return (LOOKS[first.flag as keyof typeof LOOKS] as (x: readonly DeckFlag[]) => string)(fs);
  const d = first.departure;
  if (d.kind === "look_differs") {
    const all = ofKind(fs, d.kind);
    return lookWords(
      d.klass,
      d.diffs.map((x, i) => ({
        prop: x.prop,
        values: all.flatMap((o) => o.diffs[i]?.value ?? []),
        others: x.classValue,
      })),
    );
  }
  if (d.kind === "off_theme_color")
    return `in colour ${eitherOf(ofKind(fs, d.kind).map((x) => x.rgb))}, none of the theme's`;
  if (d.kind === "font_not_in_theme")
    return `in the font ${eitherOf(ofKind(fs, d.kind).map((x) => x.face))}, none of the theme's`;
  if (d.kind === "shrunk") return "shrunk to fit where the deck's others like it are not";
  return "a title typed in a text box, its layout's own title left empty";
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** `slide 4`, `slides 2 and 5`, `slides 3 to 7, 9 and 12`. */
function slidesSaid(numbers: readonly number[]): string {
  const all = [...new Set(numbers)].sort((a, b) => a - b);
  const runs: [number, number][] = [];
  for (const n of all) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else runs.push([n, n]);
  }
  const words = runs.flatMap(([a, b]) => (b - a < 2 ? (a === b ? [`${a}`] : [`${a}`, `${b}`]) : [`${a} to ${b}`]));
  return `slide${all.length === 1 ? "" : "s"} ${listed(words)}`;
}

const timesSaid = (n: number): string => (n === 1 ? "once" : n === 2 ? "twice" : `${n} times`);

/** deck.md says at most this many kinds, the most often first, and counts the rest. */
const KINDS = 12;
const HEAD =
  "Habits and small unevenness the deck came with, on pieces no save has changed. None is a fault to mend: leave each as it is unless the request asks for it.";

/** deck.md's lines of the quieted ⚑. */
function linesOf(found: readonly Found[]): string[] {
  const kinds = new Map<string, Found[]>();
  for (const f of found) {
    const all = kinds.get(keyOf(f.flag)) ?? [];
    // A piece off its place is one, whether by its layout, by the other slides or by both.
    if (keyOf(f.flag) !== PLACE || !all.some((x) => x.piece === f.piece)) kinds.set(keyOf(f.flag), [...all, f]);
  }
  if (kinds.size === 0) return [];
  const rows = [...kinds.values()].sort((a, b) => b.length - a.length);
  const line = (what: string, fs: readonly Found[]): string =>
    `- ${what}: ${timesSaid(fs.length)}, on ${slidesSaid(fs.map((f) => f.slide))}`;
  const rest = rows.slice(KINDS);
  return [
    "",
    HEAD,
    ...rows.slice(0, KINDS).map((fs) => line(said(fs.map((f) => f.flag)), fs)),
    ...(rest.length === 0 ? [] : [line(`of ${rest.length} more kinds`, rest.flat())]),
  ];
}

export interface Settled {
  /** The deck as the folder shows it, with no ⚑ of a habit on what no save has changed. */
  readonly x: FolderDeck;
  readonly lines: readonly string[];
  /** The ⚑ the slides' files do not show, by the slide's anchor, each keyed as flagsOf keys a line. */
  readonly quiet: Readonly<Record<string, readonly string[]>>;
  /** The looks that are the deck's habits, by their keys. */
  readonly habits: ReadonlySet<string>;
}

interface Ctx {
  /** Whether the file still holds what an anchor names as ao open found it; null for an anchor with no sign. */
  readonly own: (anchor: string) => boolean | null;
  /** The looks that are the deck's habits, by their keys. */
  readonly habits: ReadonlySet<string>;
  readonly found: Found[];
  /** Whether a ⚑ holds its piece to what a save added (deck-way.ts). */
  readonly added: OnFlag;
  /** How many more look flags the files show (LOOK_CAP). */
  left: number;
}

const wordsOf = (f: DeckFlag): string => flagLine(f, new Map());
const parasOf = (v: FolderPiece): ParagraphView[] => v.units.flatMap((u) => u.paragraphs);

/** What a ⚑ of piece `v` is on: the piece, or a paragraph or a cell of it. */
const atOf = (v: FolderPiece, f: DeckFlag): string => (f.flag === "departs" ? f.departure.at : v.anchor);
/** Whether a ⚑ of piece `v` is of a habit or small unevenness on what no save has changed. */
const isOwn = (own: Ctx["own"], v: FolderPiece, f: DeckFlag): boolean =>
  isHabit(f) && (own(atOf(v, f)) ?? own(v.anchor) === true);
const flagsIn = (v: FolderPiece): DeckFlag[] => [...v.flags, ...parasOf(v).flatMap((x) => x.flags)];

/** The keys of the looks more than APART untouched pieces have, and those that were habits before. */
function habitsOf(x: FolderDeck, own: Ctx["own"], before: ReadonlySet<string>): ReadonlySet<string> {
  const on = new Map<string, Set<string>>();
  const count = (v: FolderPiece): void => {
    for (const f of flagsIn(v))
      if (standsApart(f) && isOwn(own, v, f)) on.set(keyOf(f), (on.get(keyOf(f)) ?? new Set()).add(v.anchor));
    v.children.forEach(count);
  };
  for (const s of x.slides) s.pieces.forEach(count);
  return new Set([...before, ...[...on].flatMap(([key, pieces]) => (pieces.size > APART ? [key] : []))]);
}

function settlePiece(c: Ctx, slide: number, v: FolderPiece): FolderPiece {
  const at = (f: DeckFlag): string => atOf(v, f);
  const own = (f: DeckFlag): boolean => isOwn(c.own, v, f);
  const quiet = (f: DeckFlag): boolean => own(f) && (!standsApart(f) || c.habits.has(keyOf(f)));
  // A new line in a list, or a new cell, that departs just as the untouched ones beside it do follows them.
  const beside = new Set(
    flagsIn(v)
      .filter((f) => at(f) !== v.anchor && own(f))
      .map(wordsOf),
  );
  const shown = (f: DeckFlag): boolean => {
    if (bulletShown(f)) return true;
    if (quiet(f)) c.found.push({ slide, piece: v.anchor, flag: f });
    if (quiet(f) || c.added(v, f) || (!own(f) && isHabit(f) && at(f) !== v.anchor && beside.has(wordsOf(f)))) return false;
    if (!isLook(f)) return true;
    c.left -= 1;
    return c.left >= 0;
  };
  return {
    ...v,
    flags: v.flags.filter(shown),
    units: v.units.map((u) => ({
      ...u,
      paragraphs: u.paragraphs.map((x) => (x.flags.length === 0 ? x : { ...x, flags: x.flags.filter(shown) })),
    })),
    children: v.children.map((x) => settlePiece(c, slide, x)),
  };
}

/** `now`: the signs of the file laid out; `atOpen`: what ao open kept, null at the first open, whose deck is its own. */
export function settled(x: FolderDeck, now: Signs, atOpen: OwnAtOpen | null, added: OnFlag): Settled {
  const own = (a: string): boolean | null => {
    const sign = now.get(a);
    return sign === undefined ? null : atOpen === null || atOpen.signs.get(a) === sign;
  };
  const habits = habitsOf(x, own, atOpen?.habits ?? new Set());
  const c: Ctx = { own, habits, added, found: [], left: LOOK_CAP };
  const slides = x.slides.map((s) => ({ ...s, pieces: s.pieces.map((p) => settlePiece(c, s.number, p)) }));
  const quiet = Object.fromEntries(
    slides.flatMap((s, i) => {
      const was = x.slides[i];
      if (was === undefined) return [];
      const shows = flagsOf(slideText(s));
      const keys = [...flagsOf(slideText(was)).keys()].filter((k) => !shows.has(k));
      return keys.length === 0 ? [] : [[s.anchor, keys] as const];
    }),
  );
  return { x: { ...x, slides }, lines: linesOf(c.found), quiet, habits };
}
