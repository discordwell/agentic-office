// A deck as it is now against the deck as it was: what is gone from the slides that stand. A slide taken out whole is
// what people ask for and see.
import { deckStatementText, type DeckStatement } from "@agentic-office/contracts";
import { openFindings, packageFaults } from "./opens.ts";
import { deckPackageStatements } from "../../core/checks/deck-package.ts";
import type { SlideModel } from "../../core/pml/index.ts";
import { chartFindings } from "./charts-drawn.ts";
import { besideFindings } from "./deck-beside.ts";
import { deckFonts } from "./deck-fonts.ts";
import { droppedInMerging, editedOn, goneOf } from "./deck-lines.ts";
import { lostLooks } from "./deck-lost-looks.ts";
import { rebuiltFindings } from "./deck-rebuilt.ts";
import { deckHolding, every, slideName, slideWords, type DeckRead } from "./deck-things.ts";
import { slidesNow } from "./slide-pairs.ts";
import { goneFrom, goneSaid, type Finding, type Thing } from "./things.ts";

/** Not said: what PowerPoint opens without a word and many a deck comes with, as shapes that share an id and notes that do not lead back to their slide; a part of no type, which packageFaults names; and what nobody saw PowerPoint stop at, a slide's id below 256. */
const UNSAID: ReadonlySet<string> = new Set(["deck.shape_id_duplicate", "deck.notes_link_broken", "deck.content_type_missing"]);
const isSaid = (x: DeckStatement): boolean => !UNSAID.has(x.kind) && !(x.kind === "deck.slide_id_invalid" && x.why === "below_256");
const faults = (base: DeckRead, r: DeckRead): string[] => [
  ...packageFaults(r.doc),
  ...deckPackageStatements(base, r).filter(isSaid).map(deckStatementText),
];
const opensIn = (was: DeckRead | null, now: DeckRead): Finding[] =>
  openFindings("PowerPoint", was === null ? null : faults(was, was), faults(was ?? now, now));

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
const charts = (s: SlideModel): number => every(s.pieces).filter((p) => p.kind === "chart").length;

/** What went on purpose: words that stand in another piece of the slide, dots with no arrow among them, a table drawn as a chart. */
function put(gone: readonly Thing[], was: SlideModel | undefined, now: SlideModel | undefined): (t: Thing) => boolean {
  const on = new Set(now === undefined ? [] : wordsOf(slideWords(now)));
  const arrows = gone.some((t) => t.kind === "shape" && /arrow|connector/iu.test(t.same));
  const drawn = was !== undefined && now !== undefined && charts(now) > charts(was);
  return (t) => {
    const words = wordsOf(t.words);
    if (t.kind === "text box") return words.length > 0 && words.filter((w) => on.has(w)).length >= words.length * MOVED;
    return t.kind === "shape" ? !arrows : t.kind === "table" && drawn;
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
  const all = goneFrom({ things: here.things.filter(kept), stands: here.stands }, deckHolding(now, (s) => names.get(s) ?? ""));
  const slides = new Map(was.deck.slides.map((s) => [slideName(was.deck, s), s] as const));
  const left = goneOf(was.deck, now.deck);
  const gone = [...Map.groupBy(all, (t) => t.home)].flatMap(([home, ts]) => {
    const s = slides.get(home);
    const at = s === undefined ? undefined : pairs.to.get(s);
    const [meant, edited] = [put(ts, s, at), editedOn(s, at)];
    return ts.filter((t) => !meant(t)).flatMap((t) => left(t, edited));
  });
  const dropped = droppedInMerging(was.deck, now.deck, pairs);
  return [...opensIn(was, now), ...goneSaid([...gone, ...dropped], joined), ...(joined ? [] : rebuiltFindings(was, now, pairs)), ...chartFindings(was.doc, now.doc), ...looseEnds(now, (s) => before.get(s)), ...besideFindings(now.deck, (s) => before.get(s)), ...lostLooks(was.deck, now.deck, (s) => before.get(s)), ...deckFonts(was, now)];
}

export const deckAlone = (now: DeckRead): Finding[] => [...opensIn(null, now), ...looseEnds(now, () => undefined), ...deckFonts(null, now)];
