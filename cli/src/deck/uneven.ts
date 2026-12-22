// The habits and small unevenness a deck came with, a look, a place or a size unlike its others', a line of one word,
// a box half empty: on a piece no save has changed since ao open they are its author's, and a ⚑ on each would ask for
// changes nobody asked for. So the slide's file has no ⚑ of them, and deck.md says each kind once, with how often and
// on which slides. A ⚑ stays on any piece for what a viewer sees as broken: words cut, or over other words or an edge,
// words too small or too faint to read, a stretched image, an axis that misleads. A piece a save added or changed has
// every ⚑, and so has a paragraph or a cell, but one it has as the untouched ones beside it do.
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
import { flagsOf } from "./receipt.ts";
import type { Signs } from "./untouched.ts";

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
  title_break: () => "a title whose last line is one word or whose lines part a figure from its word",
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
}

interface Ctx {
  /** Whether the file still holds what an anchor names as ao open found it; null for an anchor with no sign. */
  readonly own: (anchor: string) => boolean | null;
  readonly found: Found[];
  /** How many more look flags the files show (LOOK_CAP). */
  left: number;
}

const wordsOf = (f: DeckFlag): string => flagLine(f, new Map());
const parasOf = (v: FolderPiece): ParagraphView[] => v.units.flatMap((u) => u.paragraphs);

function settlePiece(c: Ctx, slide: number, v: FolderPiece): FolderPiece {
  const piece = c.own(v.anchor) === true;
  const at = (f: DeckFlag): string => (f.flag === "departs" ? f.departure.at : v.anchor);
  const own = (f: DeckFlag): boolean => isHabit(f) && (c.own(at(f)) ?? piece);
  // A new line in a list, or a new cell, that departs just as the untouched ones beside it do follows them.
  const beside = new Set(
    [...v.flags, ...parasOf(v).flatMap((x) => x.flags)].filter((f) => at(f) !== v.anchor && own(f)).map(wordsOf),
  );
  const shown = (f: DeckFlag): boolean => {
    if (bulletShown(f)) return true;
    if (own(f)) c.found.push({ slide, piece: v.anchor, flag: f });
    if (own(f) || (isHabit(f) && at(f) !== v.anchor && beside.has(wordsOf(f)))) return false;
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

/** `now`: the signs of the file laid out; `atOpen`: those ao open kept, null at the first open, whose deck is its own. */
export function settled(x: FolderDeck, now: Signs, atOpen: Signs | null): Settled {
  const own = (a: string): boolean | null => {
    const sign = now.get(a);
    return sign === undefined ? null : atOpen === null || atOpen.get(a) === sign;
  };
  const c: Ctx = { own, found: [], left: LOOK_CAP };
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
  return { x: { ...x, slides }, lines: linesOf(c.found), quiet };
}
