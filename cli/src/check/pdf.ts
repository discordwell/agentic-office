// A PDF as it is now against the PDF as it was: what the engine's check finds in the two files, and what the change
// left untrue in the answers of its form and in the words of its pages.
import { pairedPlaces, untrueIn, type Place } from "@agentic-office/service/ao";
import { joinedForms, untrueFindings, pdfAlone, pdfChange, pdfRead, printedPair, UNDER_PASSWORD, type PdfRead } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { insideWordsInPdf } from "./inside-words.ts";
import { linksApartInPdf } from "./links-apart.ts";
import { foundBy, once, type Finder, type Part, type PdfLook } from "./parts.ts";
import { answeredBeside } from "./pdf-beside-fields.ts";
import { offTotalsInPdf } from "./off-totals.ts";
import { stuttersInPdf } from "./stutter.ts";
import { contentsApart } from "./pdf-contents.ts";
import { unshownParts } from "./pdf-cut-answers.ts";
import { dimWords } from "./pdf-dim-words.ts";
import { headless } from "./pdf-headless.ts";
import { holesLeft } from "./pdf-holes.ts";
import { innerStreams } from "./pdf-inner-streams.ts";
import { leftWords } from "./pdf-left-words.ts";
import { linesCross } from "./pdf-lines-through.ts";
import { bareFonts } from "./pdf-bare-fonts.ts";
import { newFrames } from "./pdf-link-frames.ts";
import { lostMinus } from "./pdf-lost-minus.ts";
import { setOverPage } from "./pdf-notes.ts";
import { notesMet } from "./pdf-notes-met.ts";
import { notesOnWords } from "./pdf-notes-on-words.ts";
import { notesOff } from "./pdf-notes-off.ts";
import { notesTwice } from "./pdf-notes-twice.ts";
import { unlikeBeside } from "./pdf-new-page.ts";
import { numbersAsText } from "./pdf-number-text.ts";
import { oddAnswers } from "./pdf-odd-answers.ts";
import { otherFace } from "./pdf-other-face.ts";
import { pageNumbers } from "./pdf-page-numbers.ts";
import { pagesAskew } from "./pdf-pages.ts";
import { raggedAmounts } from "./pdf-ragged.ts";
import { inOneLayer } from "./pdf-second-layer.ts";
import { runningApart } from "./pdf-running-apart.ts";
import { lostSigns } from "./pdf-signs.ts";
import { smallNotes } from "./pdf-small-notes.ts";
import { undrawnTicks } from "./pdf-ticks.ts";
import { tinyAnswers } from "./pdf-tiny-answers.ts";
import { unprinted } from "./pdf-unprinted.ts";
import { pagesSigned } from "./signed-words.ts";
import { unopened } from "./say.ts";
import { PASSWORD_GONE, underPassword } from "./under-password.ts";
import { wrongDaysInPdf } from "./wrong-days.ts";

/** The answers of the form, each under the words printed beside it. */
const answersOf = ({ model }: PdfRead): Place[] =>
  (model.form?.fields ?? []).flatMap((f): Place[] => {
    const text = f.value.v === "text" ? f.value.text : f.value.v === "chosen" ? f.value.exports.join(", ") : "";
    const label = f.label.text ?? f.tooltip ?? f.fullName;
    return text === "" ? [] : [{ id: f.anchor, at: `the form's "${label}"`, text, kind: "line", label }];
  });

/**
 * What is said of words that the pages print: figures, dates and counts that no longer agree. Not a number that leads to a
 * part which another file has now, as a page taken out of a document leaves them, nor a blank to fill in.
 */
const PRINTED = /^(?:sum|made|said|told|cited|column|rate|leaves|scaled|shared out|letter|tongues|versions|apart) /u;
/** "16 · 6 = 10": a minus that the page's font has not, which pdf-lost-minus.ts names. */
const DOTTED = /\d · \d/u;

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<PdfLook>[] = [
  undrawnTicks,
  bareFonts,
  answeredBeside,
  pagesAskew,
  pageNumbers,
  setOverPage,
  tinyAnswers,
  numbersAsText,
  lostSigns,
  unprinted,
  inOneLayer,
  smallNotes,
  raggedAmounts,
  otherFace,
  contentsApart,
  unlikeBeside,
  unshownParts,
  holesLeft,
  newFrames,
  insideWordsInPdf,
  stuttersInPdf,
  offTotalsInPdf,
  linksApartInPdf,
  notesMet,
  notesOnWords,
  notesTwice,
  notesOff,
  lostMinus,
  leftWords,
  dimWords,
  headless,
  linesCross,
  pagesSigned,
  wrongDaysInPdf,
  runningApart,
  joinedForms,
  oddAnswers,
];

/** The parts of a PDF's check. `old`: the PDF as it was, null where none is known. */
export function pdfParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit, joined = false): Part[] {
  const read = once(async () => {
    const ports = aoPorts(env, null, limit);
    try {
      const engine = ports.of("pdf").pdfium;
      const now = await pdfRead(bytes, engine);
      const was = old === null ? null : await pdfRead(old, engine, typeof now === "string" ? null : now);
      const before = typeof was === "string" ? null : was;
      return { now, was: before, isOpened: was === UNDER_PASSWORD, inner: typeof now === "string" ? [] : innerStreams(before, now) };
    } finally {
      await ports.close();
    }
  });
  return [
    async () => {
      const { now, was, isOpened, inner } = await read();
      if (typeof now === "string") return [now.startsWith("it is encrypted") ? underPassword("pdf", now) : unopened("a PDF reader", now)];
      if (inner.length > 0) return inner;
      return was === null ? [...pdfAlone(now), ...(isOpened ? [PASSWORD_GONE] : [])] : pdfChange(was, now, joined);
    },
    async () => {
      const { now, was, inner } = await read();
      return typeof now === "string" || inner.length > 0 ? [] : foundBy(FINDERS, { was, now, bytes: { was: old, now: bytes }, env, limit });
    },
    async () => {
      const { now, was, inner } = await read();
      if (typeof now === "string" || was === null || inner.length > 0) return [];
      const before = answersOf(was);
      const printed = printedPair(was, now);
      return untrueFindings([
        ...untrueIn({ before, after: pairedPlaces(before, answersOf(now)) }, () => [], today()),
        ...(printed === null ? [] : untrueIn(printed, () => [], today()).filter((u) => PRINTED.test(u.key) && !DOTTED.test(u.seen))),
      ]);
    },
  ];
}
