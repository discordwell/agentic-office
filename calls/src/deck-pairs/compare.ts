// What is different between two decks, each thing a hand did once: the one list that `change`, `compare` and `join` give.
// The comparison runs one way round, whichever file is called the older, so that a change has one id both ways.
import { packagePart } from "@agentic-office/service/core";
import { actsOf, compareDecks, notesOf, piecesIn, type Act, type Acts, type DeckDiff, type PieceAt, type Place } from "@agentic-office/service/core/deck-compare";
import type { DeckJoinOutcome } from "@agentic-office/service/core/deck-join";
import { withIds } from "../change-id.ts";
import type { Laid } from "../deck/lines.ts";
import { openedDeck, type DeckFile } from "../deck/open.ts";
import type { DeckChange, DeckCompared, DeckMoved } from "../deck/types.ts";
import type { Note, Refused } from "../types.ts";
import { lineAt, lineBefore, NOWHERE, sideIn, type Line, type Side } from "./places.ts";

/** Two decks compared, `turned` where the later one is the comparison's first. */
export interface Difference {
  readonly old: Side;
  readonly now: Side;
  readonly diff: DeckDiff;
  readonly acts: Acts;
  readonly turned: boolean;
  /** Each act as it is told, but for its place in the list. */
  readonly told: ReadonlyMap<Act, Told>;
}
export interface Told {
  readonly id: string;
  readonly was: Line;
  readonly now: Line;
}

const isWhole = (act: Act): boolean => act.kind === "added" || act.kind === "removed";
/** What an act's lines say in the comparison's first deck and in its second. */
function linesOf(act: Act, a: Side, b: Side): readonly [Line, Line] {
  const said = [act.a === null ? NOWHERE : lineAt(a.lines, act.a, isWhole(act)), act.b === null ? NOWHERE : lineAt(b.lines, act.b, isWhole(act))] as const;
  // Of several lines of a chart, those that are other ones.
  const other = (l: Line, those: Line): Line => {
    if (l.text !== null || l.laid.length === 0) return l;
    const laid = l.laid.filter((x) => !those.laid.some((y) => y.text === x.text));
    const [one] = laid;
    return { ...l, line: laid.length === 1 ? (one?.line ?? l.line) : l.line, text: one === undefined ? null : laid.map((x) => x.text).join("\n"), laid };
  };
  const [p, q] = [other(said[0], said[1]), other(said[1], said[0])];
  // What no line holds has its words beside it.
  return act.words === undefined ? [p, q] : [{ ...p, text: act.words[0] }, { ...q, text: act.words[1] }];
}

const partOf = (p: Place | null): DeckChange["part"] => (p === null || p.slide === null ? null : p.path[0] === -1 ? "notes" : "slide");

/** How much a deck's slides are written with: a program that writes a deck anew spells out what the other leaves to its layouts. */
const spelled = ({ open, side }: DeckFile): number =>
  open.held("deck length", () => side.deck.slides.reduce((n, s) => n + (packagePart(side.doc, s.part)?.xml?.text.length ?? 0), 0));
/** Which of two decks the comparison takes second, whichever is called the older: the one written at more length. */
const isAfter = (x: DeckFile, y: DeckFile): boolean => spelled(x) > spelled(y) || (spelled(x) === spelled(y) && x.open.hash > y.open.hash);

/** By slides of the older deck, by their ids, what each is called in the newer one. */
export type Went = Extract<DeckJoinOutcome, { ok: true }>["went"];
/** `went`: where a join put slides of the older deck. */
export function differenceOf(old: Side, now: Side, went: Went = new Map()): Difference {
  const turned = isAfter(old.file, now.file);
  const [a, b] = turned ? [now, old] : [old, now];
  const diff = compareDecks(a.file.side, b.file.side, null, turned ? new Map([...went].map(([k, v]) => [v, k] as const)) : went);
  const acts = actsOf(diff);
  // A box of one text can stand elsewhere and look otherwise, each a change of its own: what is said beside it tells them apart.
  const saying = (text: string | null, what: string | undefined): string | null => (what === undefined ? text : `${text ?? ""}\n${what}`);
  const said = acts.all.map((act) => {
    const [p, q] = linesOf(act, a, b);
    return { act, part: partOf(act.b ?? act.a), was: saying(p.text, act.what?.[0]), now: saying(q.text, act.what?.[1]), lines: turned ? { was: q, now: p } : { was: p, now: q } };
  });
  return { old, now, diff, acts, turned, told: new Map(withIds(said).map(({ act, id, lines }) => [act, { id, ...lines }])) };
}

/** Where a change stands among the others: by its slide in the newer file, then from the top of it. */
function orderOf(place: Place, other: Place | null, slideNow: (gone: number) => number): number[] {
  const slide = place.slide === null ? Number.POSITIVE_INFINITY : other === null ? slideNow(place.slide) : place.slide;
  const unit = place.unit === "slide" ? -1 : 0;
  return [slide, unit, ...(place.path[0] === -1 ? [Number.POSITIVE_INFINITY] : place.path), place.at ?? place.cell?.[0] ?? -1, place.cell?.[1] ?? 0];
}
function byOrder(x: readonly number[], y: readonly number[]): number {
  for (let k = 0; k < Math.max(x.length, y.length); k++) {
    const d = (x[k] ?? -1) - (y[k] ?? -1);
    if (d !== 0 && !Number.isNaN(d)) return d;
  }
  return 0;
}

/** The slides of both decks that stand in another section now: `slide 3 in the section "Counts"`; null for none. */
function sectionsSaid(pairs: ReadonlyMap<number, number>, old: Side, now: Side): string | null {
  const nameIn = ({ file: { side: { deck } } }: Side, k: number): string | null => deck.sections.find((s) => s.slides.includes(deck.slides[k]?.key ?? (-1 as never)))?.name ?? null;
  const said = [...pairs].flatMap(([i, j]) => {
    const name = nameIn(now, j);
    return name === nameIn(old, i) ? [] : [`slide ${j + 1} in ${name === null ? "no section" : `the section ${JSON.stringify(name)}`}`];
  });
  return said.length === 0 ? null : said.join(", ");
}

/** The changes in the order of the newer file. */
export function changesOf({ old, now, diff, acts, told, turned }: Difference): DeckChange[] {
  const pairs = new Map([...diff.slidePairs].map(([i, j]): [number, number] => (turned ? [j, i] : [i, j])));
  const slideNow = (gone: number): number => {
    for (let k = gone; k >= 0; k--) if (pairs.has(k)) return (pairs.get(k) ?? 0) + 0.5;
    return -0.5;
  };
  const sections = sectionsSaid(pairs, old, now);
  const made = acts.all.flatMap((act) => {
    const said = told.get(act);
    const [from, to] = turned ? [act.b, act.a] : [act.a, act.b];
    const at = to ?? from;
    if (at === null || said === undefined) return [];
    const kind = !isWhole(act) ? act.kind : to === null ? "removed" : "added";
    const own = act.what?.[turned ? 1 : 0];
    // The slides that came, went or moved tell by themselves which are in a section now.
    if (own === "sections" && sections === null) return [];
    const what = own === "sections" ? (sections ?? own) : own;
    const here = to === null ? said.was : said.now;
    const change: DeckChange = {
      id: said.id,
      kind,
      part: partOf(at),
      line: here.line,
      ...(here.cell === undefined ? {} : { cell: here.cell }),
      slide: at.slide === null ? null : at.slide + 1,
      slideId: here.slideId,
      shape: here.shape,
      oldLine: from === null ? null : said.was.line,
      oldSlide: from === null || from.slide === null ? null : from.slide + 1,
      oldSlideId: said.was.slideId,
      oldShape: said.was.shape,
      ...(to !== null && (kind === "added" || kind === "moved") ? { after: lineBefore(now.lines, to) } : {}),
      was: said.was.text,
      now: said.now.text,
      ...(what === undefined ? {} : { what }),
    };
    return [{ change, order: orderOf(at, to === null ? null : at, slideNow) }];
  });
  return made.sort((x, y) => byOrder(x.order, y.order)).map((m) => m.change);
}

/** Where the slides and boxes of the older deck are that have another number in the newer one, or are gone. */
export function movedOf({ old, now, diff, acts, turned }: Difference): DeckMoved[] {
  const [was, is] = [old, now].map((s) => s.file.side.deck.slides) as [DeckSlides, DeckSlides];
  const gone = (turned ? diff.added : diff.gone).flatMap((k): DeckMoved[] => (was[k] === undefined ? [] : [{ slideId: was[k].key, shape: null, to: null }]));
  const kept = [...diff.slidePairs].flatMap(([a, b]): DeckMoved[] => {
    const [from, to] = turned ? [was[b], is[a]] : [was[a], is[b]];
    if (from === undefined || to === undefined) return [];
    const slide: DeckMoved[] = from.key === to.key ? [] : [{ slideId: from.key, shape: null, to: { slideId: to.key, shape: null } }];
    const sheet = diff.slides.find((s) => s.a === a)?.sheet;
    // A slide whose boxes nothing was done to has no pairs of them.
    if (sheet === undefined || sheet.pairs.size + sheet.gone.length + sheet.added.length === 0) return slide;
    const there = new Map([...sheet.pairs].map(([x, y]) => (turned ? [y.path.join("."), y, x] as const : [x.path.join("."), x, y] as const)).map(([path, x, y]) => [path, { was: x, is: y }] as const));
    const stay = new Set([...there.values()].map((p) => p.was.piece.fileId));
    /** Where a box went that was carried to another slide, with what is in it. */
    const carried = (p: PieceAt): DeckMoved["to"] => {
      for (const top of turned ? sheet.added : sheet.gone) {
        const act = acts.of(top, turned ? "added" : "gone");
        const place = turned ? act?.a : act?.b;
        if (act?.kind !== "moved" || place?.slide == null || !top.path.every((n, k) => p.path[k] === n)) continue;
        const path = [...place.path, ...p.path.slice(top.path.length)].join(".");
        const box = piecesIn(is[place.slide]?.pieces ?? []).find((q) => q.path.join(".") === path);
        return box === undefined ? null : { slideId: is[place.slide]?.key ?? 0, shape: box.piece.fileId };
      }
      return null;
    };
    const boxes = piecesIn(from.pieces).flatMap((p): DeckMoved[] => {
      const id = p.piece.fileId;
      const pair = there.get(p.path.join("."));
      // Of two boxes with one number, one that is still there answers for both.
      if (pair === undefined) return stay.has(id) ? [] : [{ slideId: from.key, shape: id, to: carried(p) }];
      return pair.is.piece.fileId === id ? [] : [{ slideId: from.key, shape: id, to: { slideId: to.key, shape: pair.is.piece.fileId } }];
    });
    return [...slide, ...boxes];
  });
  return [...gone, ...kept];
}
type DeckSlides = DeckFile["side"]["deck"]["slides"];

/**
 * As `movedOf`, of a file that a join made: it knows where each slide went, and two files alone do not tell a slide that
 * got another number from a copy of it beside the slide with its number.
 */
export function movedThrough(d: Difference, went: Went): DeckMoved[] {
  const [was, is] = [d.old, d.now].map((s) => s.file.side.deck.slides) as [DeckSlides, DeckSlides];
  const pairs = new Map([...d.diff.slidePairs].map(([a, b]) => (d.turned ? [was[b]?.key, is[a]?.key] : [was[a]?.key, is[b]?.key])));
  return movedOf([...went].every(([k, v]) => pairs.get(k) === v) ? d : differenceOf(d.old, d.now, went));
}

/** At most this many new numbers are named, and the rest counted. */
const NAMED = 5;
/** The numbers of a list's items that are others because an item before them came or went, which is no change of theirs. */
function renumbered({ old, now, diff, acts, turned }: Difference): Note[] {
  const followed = diff.slides.flatMap((s) =>
    s.sheet.pieces.flatMap((p) =>
      (p.body?.pairs ?? []).flatMap((k) => {
        const at = (slide: number, path: readonly number[], n: number): Place => ({ slide, unit: "paragraph", path, at: n });
        const [x, y] = [at(s.a, p.a.path, k.a), at(s.b, p.b.path, k.b)];
        const [[was], [is]] = [lineAt(old.lines, turned ? y : x).laid, lineAt(now.lines, turned ? x : y).laid];
        const isNumber = (l: Laid | undefined): boolean => /[\p{L}\p{N}]/u.test(l?.bullet ?? "");
        return !isNumber(was) || !isNumber(is) || was?.bullet === is?.bullet || acts.of(k, "format") !== undefined || k.moved ? [] : [{ line: is?.line ?? null, was: was?.bullet, now: is?.bullet }];
      }),
    ),
  );
  const [first] = followed;
  if (first === undefined) return [];
  const said = followed.slice(0, NAMED).map((x) => `${x.was} is now ${x.now}`).join(", ");
  const more = followed.length > NAMED ? `, and ${followed.length - NAMED} more` : "";
  return [{ code: "renumbered", line: first.line, said: `Its number and those after it in its list changed: ${said}${more}`.replace(/\.?$/u, ".") }];
}

/** What the program that wrote the newer file did all over it, which is nobody's change. */
export const programNotes = ({ diff, turned }: Difference): Note[] => notesOf(diff, turned).map((n) => ({ ...n, line: null }));
export const notesFor = (d: Difference): Note[] => [...programNotes(d), ...renumbered(d)];

export async function compareDeck(old: Uint8Array, now: Uint8Array): Promise<DeckCompared | Refused> {
  const a = openedDeck(old, { name: "old" });
  const b = openedDeck(now, { name: "now", like: a.ok ? a.file : undefined });
  if (!a.ok || !b.ok) return { ok: false, refused: [a, b].flatMap((x) => (x.ok ? [] : [x.refused])) };
  const d = differenceOf(sideIn(a.file), sideIn(b.file));
  return { ok: true, format: "deck", changes: changesOf(d), moved: movedOf(d), notes: notesFor(d) };
}
