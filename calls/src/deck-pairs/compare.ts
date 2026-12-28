// What is different between two decks, each thing a hand did once: the one list that `change`, `compare` and `join` give.
// The comparison runs one way round, whichever file is called the older, so that a change has one id both ways.
import { packagePart } from "@agentic-office/service/core";
import { actsOf, compareDecks, notesOf, type Act, type Acts, type DeckDiff, type Place } from "@agentic-office/service/core/deck-compare";
import { withIds } from "../change-id.ts";
import type { Note, Refused } from "../types.ts";
import { paired } from "../deck/align.ts";
import type { Written } from "../deck/edits.ts";
import type { Laid } from "../deck/lines.ts";
import { openedDeck, type DeckFile } from "./open.ts";
import { lineAt, lineBefore, NOWHERE, sideIn, type Line, type Side } from "./places.ts";
import type { DeckChange, DeckCompared } from "../deck/types.ts";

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
interface Told {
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

export function differenceOf(old: Side, now: Side): Difference {
  const turned = isAfter(old.file, now.file);
  const [a, b] = turned ? [now, old] : [old, now];
  const diff = compareDecks(a.file.side, b.file.side);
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

/** The changes in the order of the newer file. `asked`: the edits that made it, by line. */
export function changesOf({ old, now, diff, acts, told, turned }: Difference, asked: Written | null = null): DeckChange[] {
  const pairs = new Map([...diff.slidePairs].map(([i, j]): [number, number] => (turned ? [j, i] : [i, j])));
  const slideNow = (gone: number): number => {
    for (let k = gone; k >= 0; k--) if (pairs.has(k)) return (pairs.get(k) ?? 0) + 0.5;
    return -0.5;
  };
  const editOf = asked === null ? null : editsIn(now, asked);
  const made = acts.all.flatMap((act) => {
    const said = told.get(act);
    const [from, to] = turned ? [act.b, act.a] : [act.a, act.b];
    const at = to ?? from;
    if (at === null || said === undefined) return [];
    const kind = !isWhole(act) ? act.kind : to === null ? "removed" : "added";
    const what = act.what?.[turned ? 1 : 0];
    const here = to === null ? said.was : said.now;
    const edit = editOf?.(said, to === null);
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
      ...(editOf === null ? {} : edit === undefined ? { followed: true as const } : { edit }),
    };
    return [{ change, order: orderOf(at, to === null ? null : at, slideNow) }];
  });
  return made.sort((x, y) => byOrder(x.order, y.order)).map((m) => m.change);
}

/** The edit that a change of `now` comes from; undefined for one that followed from another. */
function editsIn(now: Side, asked: Written): (told: Told, isGone: boolean) => number | undefined {
  const of = attributed(now, asked);
  const first = (laid: readonly Laid[], edit: (l: Laid) => number | undefined): number | undefined => {
    for (const l of laid) {
      const k = edit(l);
      if (k !== undefined) return k;
    }
    return undefined;
  };
  return ({ was, now: is }, isGone) => (isGone ? first(was.laid, (l) => takenBy(l, asked)) : first(is.laid, of));
}

/** The edit that took a line out: the one that names it, one like it beside it, or what it stands under. */
function takenBy(l: Laid, { gone, named }: Written): number | undefined {
  const like = [...gone].find(([w]) => w.under === l.under && w.text === l.text && w.slideId === l.slideId);
  const holder = [...named].find(([, n]) => n.slideId === l.slideId && (n.line === l.under || (l.kind === "row" && n.under === l.under)));
  return gone.get(l) ?? like?.[1] ?? holder?.[0];
}

/** What of a line stays when a save lays it out anew: its words, without its names and places. */
const words = (text: string): string => text.replace(/\{[a-z0-9]+\} ?/gu, "").replace(/ · x \S+ y \S+ w \S+ h \S+/u, "").replace(/^# slide \d+/u, "# slide").trim();

/** The edit each line of the file given back comes from: the files written, in their order, are its slides. */
function attributed(now: Side, asked: Written): (l: Laid) => number | undefined {
  const out = new Map<Laid, number>();
  const files = [...asked.from.keys()].filter((f) => f.startsWith("slides/")).sort();
  files.forEach((f, i) => {
    const from = asked.from.get(f) ?? [];
    if (!from.some((e) => e !== undefined)) return;
    const own = now.lines(i);
    const texts = (asked.files.get(f) ?? "").replace(/\n$/u, "").split("\n").map(words);
    paired(texts, own.map((l) => words(l.text))).forEach((k, j) => {
      const [edit, l] = [k === null ? undefined : from[k], own[j]];
      if (edit !== undefined && l !== undefined) out.set(l, edit);
    });
  });
  return (l) => out.get(l);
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
  const [a, b] = [openedDeck(old, "old"), openedDeck(now, "now")];
  if (!a.ok || !b.ok) return { ok: false, refused: [a, b].flatMap((x) => (x.ok ? [] : [x.refused])) };
  const d = differenceOf(sideIn(a.file), sideIn(b.file));
  return { ok: true, format: "deck", changes: changesOf(d), notes: notesFor(d) };
}
