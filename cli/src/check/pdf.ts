// A PDF as it is now against the PDF as it was: what the engine's check finds in the two files, and what the change
// left untrue in the answers of its form and in the words of its pages.
import { pairedPlaces, untrueIn, type Place } from "@agentic-office/service/ao";
import { joinedForms, untrueFindings, pdfAlone, pdfChange, pdfRead, printedPair, UNDER_PASSWORD, type PdfRead } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { type Finder, once, PDF_RULES, unopened } from "@agentic-office/service/ao/found";
import { foundBy, type Part, type PdfLook } from "./parts.ts";
import { innerStreams } from "./pdf-inner-streams.ts";
import { otherFace } from "./pdf-other-face.ts";
import { PASSWORD_GONE, underPassword } from "./under-password.ts";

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
const FINDERS: readonly Finder<PdfLook>[] = [...PDF_RULES, otherFace];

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
