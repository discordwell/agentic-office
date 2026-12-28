// A Word file as it is now against the file as it was: what is gone from it, what it says of itself that is not so any
// more, looks lost, and, with none to go by, what is wrong in itself.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../../core/index.ts";
import { isCleanCopy, leavesDraft, pairedPlaces, toFillIn, unseenPlaces, untrueIn, type FileNames } from "../stale/index.ts";
import { bareTables, lostLines } from "./word-bare-table.ts";
import { handHeads } from "./word-hand-heads.ts";
import { plainHeads } from "./word-plain-heads.ts";
import { straightSigns } from "./word-straight-signs.ts";
import { apartFindings } from "./word-cells-apart.ts";
import { copiedSections, firstPageLost } from "./word-copied-sections.ts";
import { emptiedSections } from "./word-empty-pages.ts";
import { endedSections, NONE_ENDED } from "./word-ended-sections.ts";
import { listOrder } from "./word-list-order.ts";
import { filledMarks } from "./word-filled-marks.ts";
import { strayedFindings } from "./word-merged-rows.ts";
import { typedFields } from "./word-typed-fields.ts";
import { chartRowsLeft } from "./chart-left-behind.ts";
import { chartFindings } from "./charts-drawn.ts";
import { fontFindings } from "./word-fonts.ts";
import { partedFrames } from "./word-framed.ts";
import { leftInWord, movedIntoText } from "./word-left-behind.ts";
import { lookFindings } from "./word-looks.ts";
import { anotherOne, rebuiltFindings, sameFile } from "./word-rebuilt.ts";
import { leadsNowhere, type Homes } from "./leads-nowhere.ts";
import { wordStops } from "./word-opens.ts";
import { wordReadPlaces } from "./word-places.ts";
import { linesOf, pairedParas, wordRead } from "./word-read.ts";
import { propertiesLeft } from "./properties-left-behind.ts";
import { datedBehind } from "./properties-dated.ts";
import { propertiesRenamed } from "./properties-renamed.ts";
import { versionBehind } from "./properties-version.ts";
import { referenceFindings } from "./word-refs.ts";
import { withoutFilled, wordHolding } from "./word-things.ts";
import { unendedFindings } from "./word-unended.ts";
import { mostGone, unrecorded } from "./word-kept.ts";
import { lostWordLevels } from "./word-lost-levels.ts";
import { lostBreaks } from "./word-lost-breaks.ts";
import { newRows } from "./word-new-rows.ts";
import { lostStops } from "./word-lost-stops.ts";
import { lostTabs } from "./word-lost-tabs.ts";
import { untrueFindings, goneFrom, goneSaid, type Finding, type Thing } from "./things.ts";
import { overInWord } from "./written-over.ts";

const HOMES: readonly (readonly [RegExp, string])[] = [
  [/\/header$/u, "a page header"],
  [/\/footer$/u, "a page footer"],
  [/\/footnotes$/u, "the footnotes"],
  [/\/endnotes$/u, "the endnotes"],
  [/\/comments$/u, "the comments"],
];
function homes(doc: OpenDocument): Homes {
  const main = mainDocumentPart(doc);
  const beside = relationshipsOf(doc, main).flatMap((r) => {
    const home = HOMES.find(([type]) => type.test(r.type))?.[1];
    return r.part === null || home === undefined ? [] : [[r.part, home] as const];
  });
  return { doc, homes: new Map([[main, "the text"], ...beside]) };
}
/** What keeps Word from opening the file, then what else it names and does not hold, but for the links and the comments that are among the first. */
function stops(was: OpenDocument | null, now: OpenDocument): Finding[] {
  const stop = wordStops(now);
  const said = stop.some((f) => f.key === "stops Word link") ? /^leads nowhere (?:notes|link)/u : /^leads nowhere notes/u;
  // What stood in the old file already is no work of the change; the whole of a file that does not open is told once.
  const had = new Set(was === null || stop.length === 0 ? [] : wordStops(was).map((f) => `${f.key} ${f.at}`));
  return [...stop.filter((f) => !had.has(`${f.key} ${f.at}`)), ...leadsNowhere(was === null ? null : homes(was), homes(now)).filter((f) => !said.test(f.key))];
}

/** What a file with no old one says that is not so, by itself: words that say openly that something is not known yet are no fault of it. */
export function wordUntrueAlone(doc: OpenDocument, today: string, names?: FileNames): Finding[] {
  return untrueFindings(untrueIn({ before: [], after: wordReadPlaces(wordRead(doc)), names }, () => [], today).filter((u) => u.rank < 3));
}

/** What the change left untrue in words it did not touch. `today`: YYYY-MM-DD, which a day the file calls the last is weighed against. */
export function wordUntrue(old: OpenDocument, doc: OpenDocument, today: string, names?: FileNames): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const before = wordReadPlaces(was);
  const after = pairedPlaces(before, wordReadPlaces(now));
  const had = new Set(unseenPlaces(was.doc).map((p) => p.text));
  const unseen = () => unseenPlaces(now.doc).filter((p) => had.has(p.text));
  return untrueFindings(untrueIn({ before, after, names }, unseen, today));
}

/** What a blank made from a finished file, or a clean copy of one in review, is meant to be without. */
const OF_THE_REVIEW: ReadonlySet<Thing["kind"]> = new Set(["tracked change", "comment"]);

/** `joined`: `old` is one of several that `doc` was joined from. */
export function wordChange(old: OpenDocument, doc: OpenDocument, joined = false, names?: FileNames): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const pairs = pairedParas(was, now);
  const [held, holds] = [wordHolding(was, null), wordHolding(now, { was, pairs })];
  const isMoved = movedIntoText(was, now);
  const lost = goneFrom(withoutFilled(held, holds), holds).filter((t) => !((t.kind === "footnote" || t.kind === "endnote") && isMoved(t)));
  // One of several documents gives the joined one its look.
  const rebuilt = joined ? [] : rebuiltFindings(was, now, pairs);
  const ended = joined || rebuilt.length > 0 ? NONE_ENDED : endedSections(was, now, pairs);
  const left = joined ? { findings: [], told: new Set<Thing>() } : leftInWord(was, now, held, holds, lost, ended.heads);
  const lostOf = (kind: Thing["kind"]): number => lost.filter((t) => t.kind === kind).length;
  /** What the line on a section's end says already. */
  const isEnded = (t: Thing): boolean =>
    t.kind === "landscape section" ? ended.upright === lostOf(t.kind) : t.kind === "text columns" ? ended.single === lostOf(t.kind) : (t.kind === "header" || t.kind === "footer") && ended.heads.has(t.words);
  const blank = names !== undefined && toFillIn(names.now) && !toFillIn(names.was);
  // A draft that is finished is meant to be without its review, where none of that is left in it.
  const finished = names !== undefined && leavesDraft(names) && !holds.things.some((t) => OF_THE_REVIEW.has(t.kind));
  const reviewed = blank || finished || (names !== undefined && isCleanCopy(names));
  const looks = anotherOne(was, now, pairs) ? [] : [...lookFindings(was, now, pairs, rebuilt.length > 0), ...(rebuilt.length > 0 ? [] : [...plainHeads(was, now, pairs), ...handHeads(was, now, pairs)])];
  // A press release made from a speech has no "Speech, page 1" at its foot.
  const isOther = !sameFile(was, now, pairs);
  const isLoss = (t: Thing): boolean => !left.told.has(t) && !isEnded(t) && !(reviewed && OF_THE_REVIEW.has(t.kind)) && !(isOther && (t.kind === "header" || t.kind === "footer"));
  return [
    ...stops(old, doc),
    ...unendedFindings(was, now),
    ...goneSaid(lost.filter(isLoss), joined),
    ...left.findings,
    ...chartFindings(old, doc),
    ...(joined ? [] : chartRowsLeft(old, doc, now.paras.map((p) => p.words).join("\n"))),
    ...(joined ? [] : propertiesLeft(doc, was.paras.map((p) => p.words), now.paras.map((p) => p.words))),
    ...(joined ? [] : propertiesRenamed(doc, was.paras.map((p) => p.words), now.paras.map((p) => p.words), "word")),
    ...(joined ? [] : [versionBehind, datedBehind].flatMap((find) => find(doc, linesOf(was), linesOf(now), "word"))),
    ...referenceFindings(was, now),
    ...fontFindings(was, now),
    ...rebuilt,
    ...looks,
    ...apartFindings(was, now, pairs),
    ...strayedFindings(was, now, pairs),
    ...typedFields(was, now),
    ...(joined ? [] : copiedSections(was, now)),
    ...firstPageLost(was, now),
    ...ended.findings,
    ...(joined ? [] : emptiedSections(was, now)),
    ...filledMarks(was, now, pairs),
    ...(joined ? [] : listOrder(was, now)),
    ...(joined ? [] : partedFrames(was, now, pairs)),
    ...(joined ? [] : bareTables(was, now)),
    ...(joined || rebuilt.length > 0 ? [] : lostLines(was, now)),
    ...(joined ? [] : overInWord(was, now)),
    ...unrecorded(was, now),
    ...lostStops(was, now),
    ...(joined || rebuilt.length > 0 ? [] : newRows(was, now, pairs)),
    ...(joined || rebuilt.length > 0 ? [] : lostBreaks(was, now, pairs)),
    ...(joined || rebuilt.length > 0 ? [] : lostWordLevels(was, now)),
    ...(joined ? [] : lostTabs(was, now)),
    ...(joined ? [] : straightSigns(wordReadPlaces(was), wordReadPlaces(now))),
    ...(blank ? [] : mostGone(was, now, pairs)),
  ];
}

/** A Word file with no old one to go by. */
export function wordAlone(doc: OpenDocument): Finding[] {
  const now = wordRead(doc);
  return [...stops(null, doc), ...unendedFindings(null, now), ...referenceFindings(null, now), ...fontFindings(null, now)];
}
