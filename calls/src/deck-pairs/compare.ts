// compareDeck: what two decks differ in, each change with the line it is on in both files. The comparison runs one way
// round, whichever file is called the older, so a change has one id both ways.
import { packagePart } from "@agentic-office/service/core";
import { actsOf, compareDecks, notesOf, type Act, type Acts, type DeckDiff, type Place } from "@agentic-office/service/core/deck-compare";
import { withIds } from "../change-id.ts";
import type { DeckChange, DeckCompared } from "../deck/types.ts";
import type { Note, Refused } from "../types.ts";
import { openedDeck, type DeckFile } from "./open.ts";
import { lineAt, lineBefore, type Line } from "./places.ts";

/** Two decks compared, `turned` where the later one is the comparison's first. */
export interface Difference {
  readonly diff: DeckDiff;
  readonly acts: Acts;
  readonly turned: boolean;
  /** Each act's change by the id it has both ways round. */
  readonly ids: ReadonlyMap<Act, string>;
}

const NOWHERE: Line = { line: null, text: null, slideId: null, shape: null };
const isWhole = (act: Act): boolean => act.kind === "added" || act.kind === "removed";
function linesOf(act: Act, a: DeckFile, b: DeckFile): readonly [Line, Line] {
  const [p, q] = [act.a === null ? NOWHERE : lineAt(a, act.a, isWhole(act)), act.b === null ? NOWHERE : lineAt(b, act.b, isWhole(act))];
  if (act.a?.unit !== "chart") return [p, q];
  // Of a chart's lines, those that are other ones.
  const [xs, ys] = [p, q].map((l) => (l.text ?? "").split("\n"));
  const other = (l: Line, own: readonly string[] = [], those: readonly string[] = []): Line => ({ ...l, text: own.filter((x) => !those.includes(x)).join("\n") });
  const [was, now] = [other(p, xs, ys), other(q, ys, xs)];
  if (was.text !== "" || now.text !== "") return [was, now];
  // The same lines in another order are its series'.
  const series = (l: Line, own: readonly string[] = []): Line => ({ ...l, text: own.filter((x) => x.startsWith("series ")).join("\n") });
  return [series(p, xs), series(q, ys)];
}

/** An act's id says what changed, the same from either side, and which one it is among equal ones. */
function idsOf(acts: Acts, a: DeckFile, b: DeckFile): Map<Act, string> {
  const says = acts.all.map((act) => {
    const [p, q] = linesOf(act, a, b).map((l) => l.text);
    const [was, now] = act.words ?? [p ?? null, q ?? null];
    // A box of one text can stand elsewhere and look otherwise, each a change of its own.
    const saying = (text: string | null, what: string | undefined): string | null => (what === undefined ? text : `${text ?? ""}\n${what}`);
    const at = act.a ?? act.b;
    return { act, part: at === null ? null : partOf(at), was: saying(was, act.what?.[0]), now: saying(now, act.what?.[1]) };
  });
  return new Map(withIds(says).map(({ act, id }) => [act, id]));
}

/** How much a deck's slides are written with: a program that writes a deck anew spells out what the other leaves to its layouts. */
const spelled = ({ open, side }: DeckFile): number =>
  open.held("deck length", () => side.deck.slides.reduce((n, s) => n + (packagePart(side.doc, s.part)?.xml?.text.length ?? 0), 0));
/** Which of two decks the comparison takes second, whichever is called the older: the one written at more length. */
const isAfter = (x: DeckFile, y: DeckFile): boolean => spelled(x) > spelled(y) || (spelled(x) === spelled(y) && x.open.hash > y.open.hash);

export function differenceOf(old: DeckFile, now: DeckFile): Difference {
  const turned = isAfter(old, now);
  const [a, b] = turned ? [now, old] : [old, now];
  const diff = compareDecks(a.side, b.side);
  const acts = actsOf(diff);
  return { diff, acts, ids: idsOf(acts, a, b), turned };
}

/** Where a change stands among the others: by its slide in the newer file, then from the top of it. */
function orderOf(place: Place, other: Place | null, slidesNow: (gone: number) => number, gone: boolean): number[] {
  const slide = place.slide === null ? Number.POSITIVE_INFINITY : gone && other === null ? slidesNow(place.slide) : place.slide;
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
function sectionsSaid(pairs: ReadonlyMap<number, number>, old: DeckFile, now: DeckFile): string | null {
  const nameIn = ({ side: { deck } }: DeckFile, k: number): string | null => deck.sections.find((s) => s.slides.includes(deck.slides[k]?.key ?? (-1 as never)))?.name ?? null;
  const said = [...pairs].flatMap(([i, j]) => {
    const name = nameIn(now, j);
    return name === nameIn(old, i) ? [] : [`slide ${j + 1} in ${name === null ? "no section" : `the section ${JSON.stringify(name)}`}`];
  });
  return said.length === 0 ? null : said.join(", ");
}

const partOf = (p: Place): DeckChange["part"] => (p.slide === null ? null : p.path[0] === -1 ? "notes" : "slide");

export function changesOf({ diff, acts, ids, turned }: Difference, old: DeckFile, now: DeckFile): DeckChange[] {
  const pairs = new Map([...diff.slidePairs].map(([i, j]): [number, number] => (turned ? [j, i] : [i, j])));
  const slidesNow = (gone: number): number => {
    for (let k = gone; k >= 0; k--) if (pairs.has(k)) return (pairs.get(k) ?? 0) + 0.5;
    return -0.5;
  };
  const [a, b] = turned ? [now, old] : [old, now];
  const moved = sectionsSaid(pairs, old, now);
  // The slides that came, went or moved tell by themselves which are in a section now.
  const isTold = (act: Act): boolean => act.what !== null && act.what[0] === "sections" && act.what[1] === "sections" && moved === null;
  const made = acts.all.filter((act) => !isTold(act)).map((act) => {
    const lines = linesOf(act, a, b);
    const [was, is] = turned ? [lines[1], lines[0]] : lines;
    const [from, to] = turned ? [act.b, act.a] : [act.a, act.b];
    const words = act.words === undefined ? null : turned ? [act.words[1], act.words[0]] : act.words;
    const at = to ?? from;
    if (at === null) throw new Error("a change stands in neither file");
    const kind = act.kind !== "added" && act.kind !== "removed" ? act.kind : to === null ? "removed" : "added";
    const told = act.what?.[turned ? 1 : 0];
    const what = told === "sections" && moved !== null ? moved : told;
    const here = to === null ? was : is;
    const change: DeckChange = {
      id: ids.get(act) ?? "",
      kind,
      part: partOf(at),
      line: here.line,
      ...(here.cell === undefined ? {} : { cell: here.cell }),
      slide: at.slide === null ? null : at.slide + 1,
      slideId: here.slideId,
      shape: here.shape,
      oldLine: from === null ? null : was.line,
      oldSlide: from === null || from.slide === null ? null : from.slide + 1,
      oldSlideId: was.slideId,
      oldShape: was.shape,
      ...(to !== null && (kind === "added" || kind === "moved") ? { after: lineBefore(now, to) } : {}),
      was: words === null ? was.text : (words[0] ?? null),
      now: words === null ? is.text : (words[1] ?? null),
      ...(what === undefined ? {} : { what }),
    };
    return { change, order: orderOf(at, to === null ? null : from, slidesNow, to === null) };
  });
  return made.sort((x, y) => byOrder(x.order, y.order)).map((m) => m.change);
}

export const notesFor = ({ diff, turned }: Difference): Note[] => notesOf(diff, turned).map((n) => ({ ...n, line: null }));

export async function compareDeck(old: Uint8Array, now: Uint8Array): Promise<DeckCompared | Refused> {
  const [a, b] = [openedDeck(old, "old"), openedDeck(now, "now")];
  if (!a.ok || !b.ok) return { ok: false, refused: [a, b].flatMap((x) => (x.ok ? [] : [x.refused])) };
  const d = differenceOf(a.file, b.file);
  return { ok: true, format: "deck", changes: changesOf(d, a.file, b.file), notes: notesFor(d) };
}
