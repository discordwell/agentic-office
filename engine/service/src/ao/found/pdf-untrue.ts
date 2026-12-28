// The figures, dates and counts that a change left as they were in a PDF, though they no longer agree: in the answers of
// its form and in the words of its pages.
import { pairedPlaces, untrueIn, type Place } from "../index.ts";
import { printedPair, untrueFindings, type Finding, type PdfRead } from "../check/index.ts";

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

export function pdfUntrue(was: PdfRead, now: PdfRead, today: string): Finding[] {
  const before = answersOf(was);
  const printed = printedPair(was, now);
  return untrueFindings([
    ...untrueIn({ before, after: pairedPlaces(before, answersOf(now)) }, () => [], today),
    ...(printed === null ? [] : untrueIn(printed, () => [], today).filter((u) => PRINTED.test(u.key) && !DOTTED.test(u.seen))),
  ]);
}
