// A deck as it is now against the deck as it was: what the engine's check finds in the two files, what its slides show
// that they did not (deck-laid.ts), and what the change left untrue in words.
import { pairedPlaces, shareAWord, toFillIn, untrueIn, wrongInNew, type FileNames, type Place } from "@agentic-office/service/ao";
import { untrueFindings, cut, deckAlone, deckChange, slidesNow, slideWords, unreadXml, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { isAnother } from "../deck/another-deck.ts";
import { deckSaid } from "../deck/deck-said.ts";
import { DeckUnreadable } from "@agentic-office/deck/turn";
import { deckPlacesOf } from "../deck/left-untrue.ts";
import { plainLine } from "../deck/plain-line.ts";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import type { StillFault } from "../still-faults.ts";
import { givenLike } from "./copy-of.ts";
import { chartAlts } from "./deck-chart-alts.ts";
import { drawnAlts } from "./deck-drawn-alts.ts";
import { chartColours } from "./deck-chart-colours.ts";
import { chartFormats } from "./deck-chart-formats.ts";
import { chartKeys, chartNames } from "./deck-chart-names.ts";
import { chartMarks } from "./deck-chart-marks.ts";
import { chartTold } from "./deck-chart-told.ts";
import { deckCharts } from "./deck-charts.ts";
import { isEmptyPlace, leftToFill } from "./deck-empty-places.ts";
import { hanging } from "./deck-hanging.ts";
import { letterHeads } from "./deck-letter-heads.ts";
import { headsUnmarked } from "./deck-heads-unmarked.ts";
import { deckLaid, type DeckLaid } from "./deck-laid.ts";
import { wordsLost } from "./deck-lost-words.ts";
import { tableFoot } from "./deck-low-rows.ts";
import { deckMarkup } from "./deck-markup.ts";
import { besideDrawing } from "./deck-narrow-clone.ts";
import { narrowLayouts } from "./deck-narrow-layouts.ts";
import { newFoot } from "./deck-new-foot.ts";
import { nextTold } from "./deck-next-told.ts";
import { noTitles } from "./deck-no-titles.ts";
import { offAnchor } from "./deck-off-anchor.ts";
import { oneChart } from "./deck-one-chart.ts";
import { oldPreview } from "./deck-old-preview.ts";
import { notSummed, offTotalsInDeck } from "./off-totals.ts";
import { footKeepsTitle } from "./deck-foot-title.ts";
import { footsApart } from "./deck-running-apart.ts";
import { apartInShow } from "./deck-show.ts";
import { slidesLeft } from "./deck-slides-left.ts";
import { stretchedPictures } from "./deck-stretched.ts";
import { deckSaid as faultSaid, type Named } from "./deck-said.ts";
import { flatPlaces } from "./deck-flat-places.ts";
import { slidesTwice } from "./deck-put-twice.ts";
import { scaledTwice } from "./deck-scaled-twice.ts";
import { readOf, SHOWN } from "./deck-shown.ts";
import { twoMarks } from "./deck-two-marks.ts";
import { typedNumbers } from "./deck-typed-numbers.ts";
import { tableCells } from "./deck-table-cells.ts";
import { slidesOf } from "./drawn-slide.ts";
import { bytesOf } from "./kinds.ts";
import { labelGone } from "./label-gone.ts";
import { insideWordsInDeck } from "./inside-words.ts";
import { stuttersInDeck } from "./stutter.ts";
import { linksApartInDeck } from "./links-apart.ts";
import { foundBy, once, type DeckLook, type Finder, type Part } from "./parts.ts";
import { unread } from "./say.ts";
import { smallStartsInDeck } from "./small-starts.ts";
import { wrongDaysInDeck } from "./wrong-days.ts";

/** Slides as a person counts them, for the folder's files that a text names by their lines; rows of one slide, which only their lines told apart, by their place. */
const bySlide = (text: string): string =>
  text
    .replace(/slides\/0*(\d+)-\w+\.md(?: lines? \d+)?/gu, "slide $1")
    .replace(/deck\.md(?: lines? \d+)?/gu, "the deck")
    .replace(/the rows from (slide \d+) to \1(?!\d)/gu, "the rows above it");

/** The number each slide had, with the one it has now, of those that say something still of what they said. */
const numbersNow = (was: DeckRead, now: DeckRead): ReadonlyMap<number, number> =>
  new Map(
    [...slidesNow(was, now).to].flatMap(([a, b]) => {
      const [old, is] = [slideWords(a), slideWords(b)];
      return old === is || shareAWord(old, is) ? [[was.deck.slides.indexOf(a) + 1, now.deck.slides.indexOf(b) + 1] as const] : [];
    }),
  );

/** What deck.md gives of the whole deck, as a person finds it. */
const ofDeck = (p: Place): Place => (p.at.startsWith("deck.md") ? { ...p, at: p.kind === "running" ? "the slides' footer" : "the title in the file's properties" } : p);

const leftUntrue = ({ was, now }: DeckLaid, slides: ReadonlyMap<number, number> | undefined, names: FileNames | undefined): Finding[] => {
  const before = was === null ? [] : deckPlacesOf(was);
  // A deck with no old one: its sums and measures. The words that stand in it for others are the look of standIns.
  const untrue = was === null ? wrongInNew(deckPlacesOf(now)) : untrueIn({ before, after: pairedPlaces(before, deckPlacesOf(now), slides).map(ofDeck), names }, () => [], today());
  return untrueFindings(untrue).map((f) => ({ ...f, at: bySlide(f.at), seen: bySlide(f.seen), fix: bySlide(f.fix) }));
};

/** Whether a finding is on no chart's alt text of which one of `told` names every value it no longer draws. */
const notOf = (told: readonly Finding[]) => ({ at }: Finding): boolean => {
  const slide = /^a chart's alt text \((slide \d+)\)/u.exec(at)?.[1];
  return slide === undefined || !told.some((t) => t.at.startsWith(`${slide},`));
};

/** Whether no line on what a slide's chart draws names the figure already. */
const notDrawn = (told: readonly Finding[]) => ({ key, at, seen }: Finding): boolean => {
  const [slide, shows] = [/\bslide \d+\b/u.exec(at)?.[0], /^"([^"]*)"/u.exec(seen)?.[1]];
  return !key.startsWith("untrue cited ") || !told.some((t) => t.at.startsWith(`${slide} (`) && t.seen.includes(`"${shows}"`));
};

/** Each piece by its anchor as a person would point to it: its kind, and its words where it has any. */
function namedIn({ files }: DeckLaid["now"]): Named {
  const lines = Object.values(files).flatMap((text) => text.split("\n"));
  return (anchor) => {
    const line = lines.find((l) => l.trimStart().startsWith(`{${anchor}} `)) ?? "";
    const [, kind = "piece", name = "", words = ""] = /^\s*\{\w+\} ([^·:"]+?)(?: "([^"]*)")?(?: ·[^:]*)?(?:: (.*))?$/u.exec(line) ?? [];
    const plain = plainLine(words) || name;
    return `the ${/^arrow\b/u.test(kind) ? "arrow" : kind}${plain === "" ? "" : ` "${cut(plain)}"`}`;
  };
}

/** What a change left unlike the old deck's own; of a deck written over a copy of one about something else, nothing is. */
const OF_THE_OLD = /^(?:gone|look lost|whole look|unlike|unlike others|unjoined) /u;

function ownNow(old: Uint8Array, bytes: Uint8Array, found: readonly Finding[]): Finding[] {
  const own = found.filter((f) => !OF_THE_OLD.test(f.key));
  // A deck PowerPoint stops at may have two slides of one id, which ao's own reading takes none of.
  if (own.length === found.length || found.some((f) => f.rank === 0)) return [...found];
  const [was, now] = [deckSaid(old), deckSaid(bytes)];
  return was !== null && now !== null && isAnother(was, now) ? own : [...found];
}

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<DeckLook>[] = [...SHOWN, insideWordsInDeck, stuttersInDeck, linksApartInDeck, narrowLayouts, scaledTwice, flatPlaces, twoMarks, hanging, letterHeads, deckCharts, chartFormats, chartColours, oneChart, chartMarks, chartAlts, drawnAlts, chartTold, chartNames, chartKeys, typedNumbers, tableCells, wordsLost, nextTold, slidesTwice, slidesLeft, oldPreview, deckMarkup, stretchedPictures, smallStartsInDeck, wrongDaysInDeck, offTotalsInDeck, newFoot, footsApart, footKeepsTitle, noTitles, offAnchor, headsUnmarked, apartInShow, ({ was, now }) => labelGone("pptx", was?.doc ?? null, now.doc)];

/** The faults a laid-out deck shows, less the places that it leaves empty as the deck it was, or one that was given, does. */
function shownFaults(shown: DeckLaid, was: DeckRead | null, toFill: boolean, env: NodeJS.ProcessEnv): Finding[] {
  const given = givenLike("pptx", env).map((path) => () => {
    const read = readOf(bytesOf(path));
    return typeof read === "string" ? null : read;
  });
  const isMeant = toFill ? isEmptyPlace : leftToFill(shown, [() => was, ...given]);
  const { drawn: { now }, now: { slides } } = shown;
  const isPoster = now !== null && slides.length === 1 && (now.deck.size.cy > now.deck.size.cx || now.deck.size.cx > HALL);
  const slideAt = now === null ? () => null : slidesOf(now, slides.map((s) => s.anchor));
  const slideOf = (f: StillFault) => slideAt(slides.find((s) => s.number === Number(/^slide (\d+)/u.exec(f.at)?.[1] ?? 0))?.anchor ?? "");
  return shown.faults.filter((f) => !isMeant(f)).flatMap((f) => {
    const said = besideDrawing(faultSaid(f, namedIn(shown.now)), f, slideOf(f), now?.deck);
    const fix = tableFoot(f, slideOf(f), said.fix);
    return fix === null ? [] : [{ ...said, fix: isPoster ? onOneSlide(fix) : fix }];
  });
}

const TO_ANOTHER = /(m)ove (?:its last (?:\d+ )?paragraphs?|part of (?:its words|them)) to another slide/iu;
/** A single slide on its end, or wider than this, 20 in, is a poster, which has no other slide to move words to. */
const HALL = 18_288_000;
const onOneSlide = (fix: string): string => fix.replace(TO_ANOTHER, (_, m: string) => `${m}ake room for them by moving what stands beside or under them`);

/** The parts of a deck's check. `old`: the deck as it was, null where none is known. */
export function deckParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: FileNames): Part[] {
  const opened = readOf(bytes);
  const now = typeof opened === "string" ? opened : (unreadXml(opened.doc) ?? opened);
  if (typeof now === "string") return [() => [unread("PowerPoint", now)], () => [], () => [], () => []];
  const read = old === null ? null : readOf(old);
  const was = typeof read === "string" ? null : read;
  const toFill = names !== undefined && toFillIn(names.now);
  const laid = once(async () => {
    try {
      return await deckLaid(was === null ? null : old, bytes, env);
    } catch (error) {
      if (error instanceof DeckUnreadable) return error;
      throw error;
    }
  });
  return [
    () => (was === null || old === null ? deckAlone(now) : ownNow(old, bytes, deckChange(was, now, joined))),
    () =>
      foundBy(FINDERS, {
        ...{ was, now, bytes: { was: old, now: bytes }, env, limit, toFill },
        laid: async () => {
          const shown = await laid();
          return shown instanceof DeckUnreadable ? null : shown;
        },
      }),
    async () => {
      const shown = await laid();
      return shown instanceof DeckUnreadable ? [unread("PowerPoint", shown.message)] : shownFaults(shown, was, toFill, env);
    },
    async () => {
      const shown = await laid();
      return shown instanceof DeckUnreadable ? [] : leftUntrue(shown, was === null ? undefined : numbersNow(was, now), names).filter(notOf(chartAlts({ was, now }).filter((f) => f.seen.includes("still gives")))).filter(notDrawn(chartTold({ was, now }))).filter(notSummed(offTotalsInDeck({ was, now })));
    },
  ];
}
