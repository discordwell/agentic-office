// A deck as it is now against the deck as it was: what is gone from the slides that stand. A slide taken out whole is
// what people ask for and see.
import type { PartName } from "@agentic-office/types";
import { partXml, relationshipsOf } from "../../core/index.ts";
import type { PieceModel, SlideModel } from "../../core/pml/index.ts";
import { statedSlideIds } from "../../core/pml/presentation.ts";
import { statedWidths } from "../../core/pml/table.ts";
import { A, descendants } from "../../core/pml/xml.ts";
import { chartWordsBehind } from "./chart-left-behind.ts";
import { chartFindings } from "./charts-drawn.ts";
import { besideFindings } from "./deck-beside.ts";
import { boxesAstray } from "./deck-new-boxes.ts";
import { deckFonts } from "./deck-fonts.ts";
import { droppedInMerging, editedOn, goneOf, ledOn } from "./deck-lines.ts";
import { inBoth, lostLooks, wasLabel } from "./deck-lost-looks.ts";
import { lostLevels } from "./deck-lost-levels.ts";
import { lostStress } from "./deck-lost-stress.ts";
import { newLooks } from "./deck-new-lines.ts";
import { rebuiltFindings } from "./deck-rebuilt.ts";
import { bodyWords, deckHolding, every, seatOf, slideLines, slideName, slideWords, type DeckRead } from "./deck-things.ts";
import { leadsNowhere, type Homes } from "./leads-nowhere.ts";
import { leftEnds } from "./deck-left-ends.ts";
import { offMark } from "./deck-off-mark.ts";
import { ungluedFindings } from "./deck-unglued.ts";
import { datedBehind } from "./properties-dated.ts";
import { propertiesRenamed } from "./properties-renamed.ts";
import { versionBehind } from "./properties-version.ts";
import { slidesNow } from "./slide-pairs.ts";
import { answersGone, goneFrom, goneSaid, some, type Finding, type Thing, type ThingKind } from "./things.ts";

const homes = ({ doc, deck }: DeckRead): Homes => ({
  doc,
  homes: new Map([
    ...deck.slides.flatMap((s) => [[s.part, slideName(deck, s)] as const, ...(s.notes === null ? [] : [[s.notes.part, `the notes of ${slideName(deck, s)}`] as const])]),
    ...deck.masters.flatMap((m) => [[m.part, "the slide master"] as const, ...m.layouts.map((l) => [l.part, "the slide layouts"] as const)]),
  ]),
});

/** A master whose theme the file does not hold. */
const themeless = (deck: DeckRead["deck"]): Finding[] => {
  const seen = "its theme is not in the file, and LibreOffice draws the slides without the words of their titles and their text, and black what takes a colour of the theme";
  return deck.masters.some((m) => m.theme.part === null) ? [{ key: "no theme", at: "the slide master", seen, fix: "Put the theme back from an older copy of the deck", rank: 1 }] : [];
};

/** Tables that state fewer column widths than a row has cells. */
const narrowed = ({ doc, deck }: DeckRead): Finding[] =>
  deck.slides.flatMap((s) => {
    const x = partXml(doc, s.part);
    if (x?.ok !== true) return [];
    const t = x.xml.tokens;
    return every(s.pieces).flatMap((p) => {
      const tbl = p.table === null ? undefined : descendants(t, p.src.token, "tbl", A)[0];
      const [states, has] = [tbl === undefined ? 0 : statedWidths(t, tbl).length, p.table?.cols.length ?? 0];
      if (tbl === undefined || states >= has) return [];
      const seen = `the table "${p.name}" states ${states === 0 ? "no column widths" : `${states} column width${states === 1 ? "" : "s"} for ${has} columns`}, and LibreOffice draws it in the slide's top left corner without the other columns`;
      return [{ key: `table widths ${p.name} ${slideWords(s)}`, at: slideName(deck, s), seen, fix: `State a width for each of its ${has} columns in its <a:tblGrid>, as <a:gridCol w="914400"/> for 1 in`, rank: 1 as const }];
    });
  });

/** What a deck lists and does not hold, by the ids of its slides, and slides drawn without their words for want of a layout. */
function standing({ doc, deck }: DeckRead): Finding[] {
  const stated = statedSlideIds(doc, deck.part);
  const twice = stated.find((id, i) => stated.indexOf(id) !== i);
  const led = (part: PartName, to: string): PartName | null => relationshipsOf(doc, part).find((r) => r.type.endsWith(to))?.part ?? null;
  const bare = deck.slides.flatMap((s) => {
    const layout = led(s.part, "/slideLayout");
    if ((layout !== null && led(layout, "/slideMaster") !== null) || !every(s.pieces).some((p) => p.placeholder !== null && bodyWords(p.text) !== "")) return [];
    return [{ s, seen: layout === null ? "it leads to no layout" : "its layout leads to no slide master", fix: layout === null ? "Lead it to one of the deck's layouts" : "Lead the layout to the deck's slide master" }];
  });
  return [
    ...(twice === undefined ? [] : [{ key: "slide id twice", at: "the file", seen: `two of its slides have one id, ${twice}`, fix: "Give each slide in ppt/presentation.xml an id of its own, as `ao save` does once a slide is added, moved or deleted", rank: 0 as const }]),
    ...themeless(deck),
    ...narrowed({ doc, deck }),
    ...bare.map(({ s, seen, fix }) => ({ key: `no layout ${slideWords(s)}`, at: slideName(deck, s), seen: `${seen}, and LibreOffice draws it without the words of its title and its text`, fix, rank: 1 as const })),
  ];
}

/** The sections that list slides the deck does not hold, in one line, as slides taken out by a script leave them. */
function sectionsBehind(was: DeckRead | null, now: DeckRead): Finding[] {
  const gone = ({ deck }: DeckRead) => {
    const ids = new Set(deck.slides.map((s) => s.key));
    return deck.sections.flatMap(({ name, slides }) => slides.filter((id) => !ids.has(id)).map((id) => ({ name, id })));
  };
  const had = new Set(was === null ? [] : gone(was).map(({ id }) => id));
  const left = gone(now).filter(({ id }) => !had.has(id));
  if (left.length === 0) return [];
  const names = [...new Set(left.map(({ name }) => `"${name}"`))];
  const slides = `${left.length === 1 ? "a slide that is" : `${left.length} slides that are`} not in the deck, id ${some(left.map(({ id }) => String(id)))}`;
  const [at, seen] = names.length === 1 ? [`the section ${names[0]}`, `it lists ${slides}`] : ["the file", `its sections ${some(names)} list ${slides}`];
  return [{ key: `sections behind ${left.map(({ id }) => id).join(" ")}`, at, seen, fix: `Take ${left.length === 1 ? "that" : "them"} out of the list of sections, <p14:sectionLst> in ppt/presentation.xml`, rank: 2 }];
}

function opensIn(was: DeckRead | null, now: DeckRead): Finding[] {
  const had = new Set(was === null ? [] : standing(was).map((f) => f.key));
  return [...standing(now).filter((f) => !had.has(f.key)), ...sectionsBehind(was, now), ...leadsNowhere(was === null ? null : homes(was), homes(now))];
}

/** The arrows of a slide that end at a piece it has not. */
function looseOn(s: SlideModel): number {
  const pieces = every(s.pieces);
  const ids = new Set(pieces.map((p) => p.fileId));
  return pieces.filter(({ connector: c }) => c !== null && [c.start, c.end].some((id) => id !== null && !ids.has(id))).length;
}

/** The slides on which more arrows end in nothing than did. */
const looseEnds = (now: DeckRead, was: (s: SlideModel) => SlideModel | undefined): Finding[] =>
  now.deck.slides.flatMap((s) => {
    const before = was(s);
    const n = looseOn(s) - (before === undefined ? 0 : looseOn(before));
    if (n <= 0) return [];
    const at = slideName(now.deck, s);
    const seen = n === 1 ? "an arrow ends in nothing, as the piece it joined is gone" : `${n} arrows end in nothing, as the pieces they joined are gone`;
    return [{ key: `loose ${at}`, at, seen, fix: n === 1 ? "Lead it to another piece, or take it away with the one that is gone" : "Lead each to another piece, or take it away with the one that is gone", rank: 1 }];
  });

/** The share of a box's words that stand on its slide still, in another piece, for them to have been moved there. */
const MOVED = 0.6;
const wordsOf = (t: string): string[] => t.toLowerCase().match(/[\p{L}\p{N}]{3,}/gu) ?? [];
/** What a box says that stands for something kept from the reader: "[Prices by yard withheld]". */
const WITHHELD = /\b(?:withheld|redacted|geschwärzt|caviardée?s?|censurad[oa]s?)\b/iu;
/** The share of a thing's place on its slide that such a box covers. */
const OVER = 0.5;
/** Whether such a piece of the slide stands in this place, or in most of it. */
function isTaken({ seat }: Thing, now: SlideModel, by: (p: PieceModel) => boolean): boolean {
  if (seat === undefined) return false;
  const [x = 0, y = 0, w = 0, h = 0] = seat.edges;
  const shared = (from: number, size: number, other: number, its: number): number => Math.max(0, Math.min(from + size, other + its) - Math.max(from, other));
  return every(now.pieces).some((p) => {
    const [left = 0, top = 0, wide = 0, high = 0] = seatOf(p).edges;
    return by(p) && shared(x, w, left, wide) * shared(y, h, top, high) > w * h * OVER;
  });
}
const DRAWN: ReadonlySet<ThingKind> = new Set(["chart", "picture", "table", "diagram", "object"]);
const countOf = (s: SlideModel, kind: PieceModel["kind"]): number => every(s.pieces).filter((p) => p.kind === kind).length;

/** Whether a piece stands on a card, whole. */
const isOn = (card: PieceModel, { box: p }: PieceModel): boolean => {
  const { x, y, w, h } = card.box;
  return p.x >= x - EDGE && p.y >= y - EDGE && p.x + p.w <= x + w + EDGE && p.y + p.h <= y + h + EDGE;
};
/** A twentieth of an inch in EMU. */
const EDGE = 45_720;
/** What stood on a card that was taken out with all it held, while another card of its row stands: "£910" and "Bronze" of the third offer of three. */
function onCardsCut(was: SlideModel | undefined, now: SlideModel | undefined): readonly string[] {
  if (was === undefined || now === undefined) return [];
  const [old, stands] = [every(was.pieces), new Set(every(now.pieces).map((p) => p.fileId))];
  const cards = old.filter((p) => p.kind === "shape" && p.placeholder === null && bodyWords(p.text) === "" && old.some((q) => q !== p && bodyWords(q.text) !== "" && isOn(p, q)));
  const like = (a: PieceModel, b: PieceModel): boolean => a !== b && Math.abs(a.box.w - b.box.w) <= EDGE && Math.abs(a.box.h - b.box.h) <= EDGE;
  return cards.flatMap((c) => {
    const held = old.filter((p) => p !== c && isOn(c, p));
    const isCut = !stands.has(c.fileId) && held.every((p) => !stands.has(p.fileId)) && cards.some((o) => like(o, c) && stands.has(o.fileId));
    return isCut ? held.map((p) => seatOf(p).edges.join(" ")) : [];
  });
}

/** What went on purpose: a thing that stood on a card which went, a thing with a box in its place that says it is withheld, words that stand in another piece of the slide, dots with no arrow among them, a table drawn as a chart or a chart written as a table, a picture with a new chart in its place, the hiding of a slide written anew. */
function put(gone: readonly Thing[], was: SlideModel | undefined, now: SlideModel | undefined): (t: Thing) => boolean {
  const on = new Set(now === undefined ? [] : wordsOf(slideWords(now)));
  const arrows = gone.some((t) => t.kind === "shape" && /arrow|connector/iu.test(t.same));
  const isMore = (kind: PieceModel["kind"]): boolean => was !== undefined && now !== undefined && countOf(now, kind) > countOf(was, kind);
  const [drawn, written] = [isMore("chart"), isMore("table")];
  const anew = was !== undefined && now !== undefined && slideWords(was) !== slideWords(now);
  const cut = new Set(onCardsCut(was, now));
  return (t) => {
    if (t.kind === "hiding") return anew;
    if (t.seat !== undefined && cut.has(t.seat.edges.join(" "))) return true;
    if (DRAWN.has(t.kind) && now !== undefined && isTaken(t, now, (p) => WITHHELD.test(bodyWords(p.text)))) return true;
    if (t.kind === "picture") return drawn && now !== undefined && isTaken(t, now, (p) => p.kind === "chart");
    const words = wordsOf(t.words);
    if (t.kind === "text box") return words.length > 0 && words.filter((w) => on.has(w)).length >= words.length * MOVED;
    return t.kind === "shape" ? !arrows : (t.kind === "table" && drawn) || (t.kind === "chart" && written);
  };
}

/** `joined`: `was` is one of several that `now` was joined from. */
export function deckChange(was: DeckRead, now: DeckRead, joined = false): Finding[] {
  const pairs = slidesNow(was, now);
  const before = new Map([...pairs.to].map(([a, b]) => [b, a] as const));
  const names = new Map([...pairs.to].map(([a, b]) => [b, slideName(was.deck, a)] as const));
  const here = deckHolding(was, (s) => slideName(was.deck, s));
  const cutHomes = new Set([...pairs.cut].map((s) => slideName(was.deck, s)));
  // One section fewer is a deck cut or put in another order; none left is a program that keeps none.
  const kept = (t: Thing): boolean => (t.kind === "section" ? now.deck.sections.length === 0 : !cutHomes.has(t.home));
  const stands = deckHolding(now, (s) => names.get(s) ?? "");
  const all = [...goneFrom({ things: here.things.filter(kept), stands: here.stands }, stands), ...(joined ? [] : answersGone(here, stands))];
  const slides = new Map(was.deck.slides.map((s) => [slideName(was.deck, s), s] as const));
  const [left, led] = [goneOf(was.deck, now.deck), ledOn(was.deck, now.deck, pairs.to)];
  // A slide that stands is named as the reader of the new deck finds it, with its old number where that is another.
  const standsNow = (home: string, s: SlideModel | undefined, at: SlideModel | undefined): string => {
    if (s === undefined || at === undefined) return home;
    const [old, is] = [was.deck.slides.indexOf(s), now.deck.slides.indexOf(at)];
    return `${slideName(now.deck, at)}${old === is ? "" : `, slide ${old + 1} before`}`;
  };
  const gone = [...Map.groupBy(all, (t) => t.home)].flatMap(([home, ts]) => {
    const s = slides.get(home);
    const at = s === undefined ? undefined : pairs.to.get(s);
    const [meant, edited] = [put(ts, s, at), editedOn(s, at)];
    return ts.filter((t) => !meant(t) && !led(t, s)).flatMap((t) => left(t, edited, at)).map((t) => ({ ...t, home: standsNow(t.home, s, at) }));
  });
  const dropped = droppedInMerging(was.deck, now.deck, pairs);
  const texts = inBoth(now.deck, (s) => before.get(s)).filter((t) => !wasLabel(was.doc, now.doc, t));
  return [...opensIn(was, now), ...goneSaid([...gone, ...dropped], joined), ...(joined ? [] : rebuiltFindings(was, now, pairs)), ...(joined ? [] : [propertiesRenamed, versionBehind, datedBehind].flatMap((find) => find(now.doc, was.deck.slides.flatMap(slideLines), now.deck.slides.flatMap(slideLines), "deck"))), ...chartFindings(was.doc, now.doc), ...(joined ? [] : chartWordsBehind(was, now)), ...looseEnds(now, (s) => before.get(s)), ...ungluedFindings(was.deck, now.deck, (s) => before.get(s)), ...leftEnds(now.deck, (s) => before.get(s)), ...offMark(was.deck, now.deck, (s) => before.get(s)), ...besideFindings(now.deck, (s) => before.get(s)), ...boxesAstray(now.deck, (s) => before.get(s)), ...lostLooks(was.deck, now.deck, texts), ...newLooks(was.deck, now.deck, texts, (s) => before.get(s)), ...lostStress(was.deck, now.deck, texts), ...lostLevels(was.deck, now.deck, texts), ...deckFonts(was, now)];
}

export const deckAlone = (now: DeckRead): Finding[] => [...opensIn(null, now), ...looseEnds(now, () => undefined), ...ungluedFindings(null, now.deck, () => undefined), ...leftEnds(now.deck, () => undefined), ...deckFonts(null, now)];
