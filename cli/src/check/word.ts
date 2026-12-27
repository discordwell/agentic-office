// A Word file as it is now against the file as it was: what the engine's check finds in the two files, and what their
// pages show drawn.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import type { FileNames } from "@agentic-office/service/ao";
import { barePages, bothTicked, boundBehind, closedGaps, daysTurnedIn, fromWeb, halfTurned, headAgain, leftNumbers, letterForPounds, numbersApart, oddItems, partedFrom, putTwice, typedBullets, unevenRows, untitled, wordAlone, wordChange, wordUntrue, wordUntrueAlone } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import { labelGone } from "./label-gone.ts";
import { insideWordsInWord } from "./inside-words.ts";
import { stuttersInWord } from "./stutter.ts";
import { linksApartInWord } from "./links-apart.ts";
import { foundBy, fresh, isWhole, once, type Finder, type Part, type WordLook } from "./parts.ts";
import type { Limit } from "../limit.ts";
import { unopenedWord } from "./say.ts";
import { wordsSigned } from "./signed-words.ts";
import { answerFindings } from "./word-answers.ts";
import { bareAnswerFindings } from "./word-bare-answers.ts";
import { calledClean } from "./word-called-clean.ts";
import { citedNames } from "./word-cited-names.ts";
import { columnTopFindings } from "./word-column-tops.ts";
import { controlsOffFindings } from "./word-controls-off.ts";
import { countingFindings } from "./word-counting.ts";
import { cutRowFindings } from "./word-cut-rows.ts";
import { emptiedFindings } from "./word-emptied.ts";
import { errorTextFindings } from "./word-error-text.ts";
import { flatEquationFindings } from "./word-flat-equations.ts";
import { wordPages } from "./word-laid.ts";
import { gridFindings, pastInWord } from "./word-grid.ts";
import { languageFindings } from "./word-language.ts";
import { lettersRunOn } from "./word-letters.ts";
import { lettersUnlike } from "./word-letters-alike.ts";
import { lostDois } from "./word-lost-dois.ts";
import { markFindings } from "./word-marks.ts";
import { markupFindings } from "./word-markup.ts";
import { noteLookFindings } from "./word-note-looks.ts";
import { numberSizeFindings } from "./word-number-size.ts";
import { notSummed, offTotalsInWord } from "./off-totals.ts";
import { oldStopFindings } from "./word-old-stops.ts";
import { pictureFindings } from "./word-pictures.ts";
import { plainContentsFindings } from "./word-plain-contents.ts";
import { softHyphenFindings } from "./word-soft-hyphens.ts";
import { smallStartsInWord } from "./small-starts.ts";
import { struckCommentFindings } from "./word-struck-comments.ts";
import { tableFindings } from "./word-tables.ts";
import { lostCaptionFindings } from "./word-lost-captions.ts";
import { typedCountFindings } from "./word-typed-counts.ts";
import { typedPageFindings } from "./word-typed-page.ts";
import { unseenFindings } from "./word-unseen.ts";
import { headKeepsTitle } from "./word-head-title.ts";
import { headsApart } from "./word-running-apart.ts";
import { wrongDaysInWord } from "./wrong-days.ts";

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<WordLook>[] = [
  errorTextFindings,
  unseenFindings,
  answerFindings,
  controlsOffFindings,
  markFindings,
  countingFindings,
  plainContentsFindings,
  bareAnswerFindings,
  tableFindings,
  cutRowFindings,
  gridFindings,
  pastInWord,
  ({ was, now }) => unevenRows(was, now),
  markupFindings,
  pictureFindings,
  typedPageFindings,
  headKeepsTitle,
  numberSizeFindings,
  noteLookFindings,
  lostDois,
  citedNames,
  flatEquationFindings,
  columnTopFindings,
  languageFindings,
  softHyphenFindings,
  struckCommentFindings,
  emptiedFindings,
  oldStopFindings,
  offTotalsInWord,
  typedCountFindings,
  ({ was, now }) => (was === null ? [] : leftNumbers(was, now)),
  lostCaptionFindings,
  headsApart,
  smallStartsInWord,
  wordsSigned,
  wrongDaysInWord,
  ({ was, now }) => (was === null ? [] : untitled(was, now)),
  insideWordsInWord,
  stuttersInWord,
  linksApartInWord,
  ({ was, now }) => boundBehind(was, now),
  ({ was, now }) => (was === null ? [] : barePages(was, now)),
  ({ was, now }) => (was === null ? [] : closedGaps(was, now)),
  ({ was, now }) => (was === null ? [] : [...putTwice(was, now), ...partedFrom(was, now)]),
  ({ was, now }) => headAgain(was, now),
  (at) => fresh(at, fromWeb),
  (at) => fresh(at, halfTurned),
  (at) => fresh(at, bothTicked),
  (at) => fresh(at, daysTurnedIn),
  ({ was, now }) => numbersApart(was, now),
  lettersRunOn,
  lettersUnlike,
  ({ was, now }) => (was === null ? letterForPounds(now) : []),
  // A file whose bullets were typed before keeps its way.
  ({ was, now }) => (was !== null && typedBullets(was).length > 0 ? [] : typedBullets(now)),
  ({ was, now }) => (was === null ? [] : oddItems(was, now)),
  ({ was, now }) => labelGone("docx", was, now),
];

/** The parts of a Word file's check. `old`: the file as it was, null where none is known. */
export function wordParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false, names?: FileNames): Part[] {
  const now = openPackage(bytes, DEFAULT_LIMITS);
  if (!now.ok) return [() => [unopenedWord(now.refusal)], () => [], () => [], () => []];
  const pages = once(() => wordPages(old, bytes, env, limit));
  const was = old === null ? null : openPackage(old, DEFAULT_LIMITS);
  const before = was?.ok === true ? was.doc : null;
  const others: Part = () => {
    // The program that draws them takes seconds, in which the finders look.
    if (isWhole(env)) void pages().catch(() => undefined);
    return foundBy(FINDERS, { was: before, now: now.doc, bytes: { was: old, now: bytes }, env, limit });
  };
  if (before === null) return [() => wordAlone(now.doc), others, () => wordUntrueAlone(now.doc, today(), names), pages];
  return [() => [...calledClean(bytes, names), ...wordChange(before, now.doc, joined, names)], others, () => wordUntrue(before, now.doc, today(), names).filter(notSummed(offTotalsInWord({ was: before, now: now.doc }))), pages];
}
