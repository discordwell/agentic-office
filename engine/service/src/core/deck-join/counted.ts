// The proof of a join, which needs no knowledge of how it was made: each word stands on the slides, in their notes and
// comments as often as in `now`, more or less by as much as `theirs` has it more or less than `base`; or both sides changed
// it alike, or a clash has it. And each word that `theirs` put in still has a neighbour that it has there.
import type { SlideModel } from "../pml/index.ts";
import type { Act, Place } from "../deck-compare/acts.ts";
import { readChart } from "../charts/index.ts";
import { chartPart } from "../deck-compare/chart.ts";
import { piecesIn } from "../deck-compare/pair-pieces.ts";
import { tokensOf, type DeckSide } from "../deck-compare/side.ts";
import { deckThreads } from "../deck-comments/index.ts";
import { diagramPoints, drawnLines } from "../deck-diagrams/index.ts";
import type { ParagraphModel } from "../pml/index.ts";
import { wordsOf } from "../threeway/index.ts";
import { packagePart } from "../opc/index.ts";
import type { Clashed } from "./merge.ts";

/** A line of a deck: its words, and where it stands. */
interface Line extends SlideLine {
  readonly slide: number;
}
interface SlideLine {
  readonly words: readonly string[];
  readonly key: string;
  readonly unit: "paragraph" | "alt" | "diagram" | "chart" | "comment";
  readonly path: readonly number[];
  readonly cell: readonly [row: number, col: number] | null;
  readonly at: number;
}
type Lines = ReadonlyMap<string, readonly Line[]>;
type Count = Map<string, number>;

const wordsIn = (text: string): string[] => wordsOf(text.replaceAll("↵", " ")).flatMap((w) => (w.kind === "space" ? [] : [w.key]));
/** What a field shows is made anew, and an equation has no words. */
const textOf = (p: ParagraphModel): string => p.runs.map((r) => (r.kind === "text" ? r.text : " ")).join("");

const lineOf = (text: string, unit: Line["unit"], path: readonly number[], at = 0, cell: Line["cell"] = null): SlideLine[] => {
  const words = wordsIn(text);
  return words.length === 0 ? [] : [{ words, key: words.join(" "), unit, path, cell, at }];
};
const OWN = new WeakMap<SlideModel, readonly SlideLine[]>();
/** The lines that stand in a slide's own part and in its notes. */
function ownLines(s: SlideModel): readonly SlideLine[] {
  const had = OWN.get(s);
  if (had !== undefined) return had;
  const made = [
    ...piecesIn(s.pieces).flatMap(({ piece, path }) => [
      ...(piece.text?.paragraphs ?? []).flatMap((p, at) => lineOf(textOf(p), "paragraph", path, at)),
      ...(piece.table?.rows ?? []).flatMap((row, r) => row.cells.flatMap((cell, c) => cell.text.paragraphs.flatMap((p, at) => lineOf(textOf(p), "paragraph", path, at, [r, c])))),
      ...lineOf(piece.alt ?? "", "alt", path),
    ]),
    ...(s.notes?.body?.paragraphs ?? []).flatMap((p, at) => lineOf(textOf(p), "paragraph", [-1], at)),
  ];
  OWN.set(s, made);
  return made;
}

/** The lines of a deck, but for the slides `same`. */
function linesOf({ doc, asRead: deck }: DeckSide, same: ReadonlySet<SlideModel>): Lines {
  const all: Line[] = [];
  const add = (text: string, slide: number, unit: Line["unit"], path: readonly number[], at = 0): void => void all.push(...lineOf(text, unit, path, at).map((l) => ({ ...l, slide })));
  const slideOf = new Map(deck.slides.map((s: SlideModel, k) => [s.key, k] as const));
  for (const [k, s] of deck.slides.entries()) {
    if (same.has(s)) continue;
    for (const l of ownLines(s)) all.push({ ...l, slide: k });
    for (const { piece, path } of piecesIn(s.pieces)) {
      const chart = chartPart(piece);
      const drawn = chart === null || packagePart(doc, chart)?.xml == null ? null : readChart(tokensOf({ doc }, chart));
      if (drawn !== null)
        for (const text of [drawn.title?.text, ...drawn.axes.map((a) => a.title?.text), ...drawn.series.map((s) => s.name?.text), ...(drawn.series[0]?.categories.points ?? [])]) add(String(text ?? ""), k, "chart", path);
      // What viewers show of a diagram is a drawing beside its data.
      if (piece.kind === "smartart") for (const [at, text] of [...diagramPoints(doc, piece).map((p) => p.text), ...drawnLines(doc, piece)].entries()) add(text.replaceAll("\n", " "), k, "diagram", path, at);
    }
  }
  for (const c of deckThreads(doc, deck)) for (const r of [c, ...c.answers]) add(r.text.replaceAll("\n", " "), slideOf.get(c.slide) ?? -1, "comment", []);
  return Map.groupBy(all, (l) => l.key);
}

/** The slides that are one and the same in all these decks, read once for all: they count alike. The words of a diagram or a chart are in parts of their own. */
function sameIn([first, ...others]: readonly DeckSide[]): ReadonlySet<SlideModel> {
  const there = others.map((d) => new Set(d.asRead.slides));
  return new Set((first?.asRead.slides ?? []).filter((s) => there.every((some) => some.has(s)) && !piecesIn(s.pieces).some((p) => p.piece.kind === "smartart" || p.piece.kind === "chart")));
}

/** Whether a line is in what stands at a place. */
function isAt(l: Line, p: Place): boolean {
  if (p.slide !== l.slide) return false;
  if (p.unit === "slide") return true;
  if (p.unit === "notes") return l.path[0] === -1;
  if (l.unit === "comment" || !p.path.every((x, k) => l.path[k] === x)) return false;
  if (p.unit === "paragraph") return l.unit !== "alt" && l.path.length === p.path.length && (l.unit === "diagram" || l.at === (p.at ?? 0));
  if (p.unit === "row") return l.cell?.[0] === p.at;
  if (p.unit === "column") return l.cell?.[1] === p.at;
  if (p.unit === "cell") return l.cell !== null && l.cell[0] === p.cell?.[0] && l.cell[1] === p.cell[1];
  if (p.unit === "alt") return l.unit === "alt";
  return p.unit === "box" || (p.unit.startsWith("chart ") && l.unit === "chart");
}

/** The lines of one deck that the other has not, or has less often, of those that count. */
const beyond = (of: Lines, other: Lines, counts: (l: Line) => boolean = () => true): Line[] =>
  [...of].flatMap(([key, lines]) => {
    const extra = lines.length - (other.get(key)?.length ?? 0);
    return extra <= 0 ? [] : lines.filter(counts).slice(-extra);
  });
function more(gone: readonly Line[], came: readonly Line[]): Count {
  const out: Count = new Map();
  for (const [some, by] of [[gone, -1], [came, 1]] as const) for (const l of some) for (const w of l.words) out.set(w, (out.get(w) ?? 0) + by);
  return out;
}

export interface Joined {
  readonly base: DeckSide;
  readonly theirs: DeckSide;
  readonly now: DeckSide;
  readonly file: DeckSide;
  /** What theirs did, by its places in `base` and in `theirs`. */
  readonly acts: readonly { readonly act: Act; readonly base: Place | null; readonly theirs: Place | null }[];
  /** What now did, from `base` to `now`. */
  readonly own: readonly Act[];
  /** Another program wrote `theirs` anew: what it did besides its acts is told in notes, and does not come over. */
  readonly isAnew: boolean;
  /** All of it was asked for, and not single changes. */
  readonly whole: boolean;
  readonly clashes: readonly Clashed[];
}
/** The words that the file made has too often or not often enough, and those that stand where neither side has them. */
export interface Unaccounted {
  readonly lost: readonly string[];
  readonly misplaced: readonly string[];
}

export function unaccounted({ base, theirs, now, file, acts, own, isAnew, whole, clashes }: Joined): Unaccounted {
  const same = sameIn([base, theirs, now, file]);
  const [B, T, N, F] = [base, theirs, now, file].map((d) => linesOf(d, same)) as [Lines, Lines, Lines, Lines];
  const keys = (d: DeckSide): Set<number> => new Set(d.asRead.slides.map((x) => x.key));
  const [ofB, ofT, ofN] = [keys(base), keys(theirs), keys(now)];
  const says = acts.filter(({ act }) => act.kind === "text" || act.kind === "added" || act.kind === "removed" || act.kind === "comment");
  const isTold = (l: Line, of: "base" | "theirs"): boolean => says.some((x) => x[of] !== null && (isAt(l, x[of]) || (l.unit === "comment" && x.act.kind === "comment")));
  /** What went from a deck: with the slides that the other has not all that is on them, though it stands elsewhere there. */
  const without = (lines: Lines, own: DeckSide, those: ReadonlySet<number>, other: Lines, otherSide: DeckSide, had: ReadonlySet<number>): Line[] => {
    const isIn = (side: DeckSide, some: ReadonlySet<number>) => (l: Line): boolean => some.has(side.asRead.slides[l.slide]?.key ?? -1);
    const [still, there] = [isIn(own, those), isIn(otherSide, had)];
    const kept = (all: Lines, stays: (l: Line) => boolean): Lines => new Map([...all].map(([key, some]) => [key, some.filter(stays)] as const));
    return [...beyond(kept(lines, still), kept(other, there)), ...[...lines.values()].flat().filter((l) => !still(l))];
  };
  const toldOf = (lines: Lines, of: "base" | "theirs"): Line[] => [...lines.values()].flat().filter((l) => isTold(l, of));
  const turned = (): readonly [Line[], Line[]] => {
    // Of single changes each is looked at for itself, though another of them gives back what it took.
    if (!whole) return [toldOf(B, "base"), toldOf(T, "theirs")];
    // A program that writes a deck anew numbers its slides anew.
    if (isAnew) return [beyond(B, T, (l) => isTold(l, "base")), beyond(T, B, (l) => isTold(l, "theirs"))];
    return [without(B, base, ofT, T, theirs, ofB), without(T, theirs, ofB, B, base, ofT)];
  };
  const [gone, came] = turned();
  const [did, made] = [more(gone, came), more(beyond(N, F), beyond(F, N))];
  const inFile = new Set([...F.values()].flatMap(([l]) => l?.words ?? []));
  const met = clashes.flatMap((c) => {
    const act = acts.find((x) => x.act === c.act);
    return ([[B, act?.base], [T, act?.theirs], [N, c.now], ...(c.more ?? []).map((x) => [N, x] as const)] as const).flatMap(([lines, at]) => (at == null ? [] : [...lines.values()].flat().filter((l) => isAt(l, at) || (l.unit === "comment" && c.act.kind === "comment" && l.slide === at.slide))));
  });
  const told = new Set([...met.flatMap((l) => l.words), ...clashes.flatMap((c) => (c.texts ?? []).flatMap(wordsIn))]);
  // A word cut in two, or made of two, is in the clash with its other half.
  const clash = { has: (w: string): boolean => told.has(w) || (w.length > 1 && [...told].some((x) => x.startsWith(w) || x.endsWith(w))) };
  // What a clash says that stands is there: the words that this side alone has at that place.
  const unkept = clashes.flatMap((c) => {
    const act = acts.find((x) => x.act === c.act);
    const at = (lines: Lines, place: Place | null | undefined): Set<string> => new Set(place == null ? [] : [...lines.values()].flat().filter((l) => isAt(l, place)).flatMap((l) => l.words));
    const [was, is] = [at(B, act?.base), c.stands === "theirs" ? at(T, act?.theirs) : at(N, c.now)];
    return [...is].filter((w) => !was.has(w) && !inFile.has(w));
  });
  // What `now` took out comes back whole for words that theirs wrote in it: a row, a box, the slide.
  const back = new Set(
    clashes.flatMap((c) => {
      const act = (c.now === null || c.act.kind === "moved") && c.stands === "theirs" ? acts.find((x) => x.act === c.act) : undefined;
      const [lines, slide] = act?.theirs == null ? [B, act?.base?.slide] : [T, act.theirs.slide];
      return slide == null ? [] : [...lines.values()].flat().flatMap((l) => (l.slide === slide ? l.words : []));
    }),
  );

  // Whatever both sides took out or put in is in the file as `now` has it, once: so much less can have come over.
  // A line or a box that went from one place to another counts at both.
  const carried = (lines: Lines, some: readonly Line[], places: readonly (Place | null)[]): Count => more([], [...new Set([...some, ...[...lines.values()].flat().filter((l) => places.some((p) => p !== null && isAt(l, p)))])]);
  const isElsewhere = (act: Act): boolean => act.kind === "added" || act.kind === "removed" || (act.kind === "moved" && act.a?.slide !== act.b?.slide);
  const [byTheirs, byNow] = [acts.filter((x) => isElsewhere(x.act)), own.filter(isElsewhere)];
  const [gT, cT] = [carried(B, gone, byTheirs.map((x) => x.base)), carried(T, came, byTheirs.map((x) => x.theirs))];
  const [gN, cN] = [carried(B, without(B, base, ofN, N, now, ofB), byNow.map((x) => x.a)), carried(N, without(N, now, ofB, B, base, ofN), byNow.map((x) => x.b))];
  const alike = (x: Count, y: Count, w: string): number => Math.min(x.get(w) ?? 0, y.get(w) ?? 0);
  const lost = [...new Set([...did.keys(), ...made.keys(), ...unkept])].filter((w) => {
    if (unkept.includes(w)) return true;
    const [d, f] = [did.get(w) ?? 0, made.get(w) ?? 0];
    if (d === f || clash.has(w) || (f > d && back.has(w))) return false;
    return whole ? f < d - alike(cT, cN, w) || f > d + alike(gT, gN, w) : f < -(gT.get(w) ?? 0) || f > (cT.get(w) ?? 0);
  });

  /** Each word with the one before it and the one after it; "" at a line's end. */
  const beside = (words: readonly string[]): (readonly [word: string, before: string, after: string])[] => words.map((w, k) => [w, words[k - 1] ?? "", words[k + 1] ?? ""] as const);
  const stands = new Set([...F.values()].flatMap(([l]) => beside(l?.words ?? []).flatMap(([w, x, y]) => [`${x}\u0000${w}\u0001`, `\u0001${w}\u0000${y}`])));
  const kept = new Map<string, number>();
  for (const l of whole ? came : []) for (const [w, x, y] of beside(l.words)) if (stands.has(`${x}\u0000${w}\u0001`) || stands.has(`\u0001${w}\u0000${y}`)) kept.set(w, (kept.get(w) ?? 0) + 1);
  const misplaced = !whole ? [] : [...did].filter(([w, n]) => n > 0 && !clash.has(w) && (kept.get(w) ?? 0) < n).map(([w]) => w);

  const order = new Map([...T.values(), ...N.values()].flat().flatMap((l) => l.words).map((w, k) => [w, k] as const).reverse());
  const inOrder = (words: string[]): string[] => words.sort((x, y) => (order.get(x) ?? 0) - (order.get(y) ?? 0));
  return { lost: inOrder(lost), misplaced: inOrder(misplaced) };
}
