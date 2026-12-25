// A PDF as it is now against the PDF as it was: what the engine's check finds in the two files, and what the change
// left untrue in the answers of its form.
import { pairedPlaces, untrueIn, type Place } from "@agentic-office/service/ao";
import { untrueFindings, pdfAlone, pdfChange, pdfRead, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { foundBy, once, type Finder, type Part, type PdfLook } from "./parts.ts";
import { answeredBeside } from "./pdf-beside-fields.ts";
import { contentsApart } from "./pdf-contents.ts";
import { unshownParts } from "./pdf-cut-answers.ts";
import { holesLeft } from "./pdf-holes.ts";
import { innerStreams } from "./pdf-inner-streams.ts";
import { linesCross } from "./pdf-lines-through.ts";
import { newFrames } from "./pdf-link-frames.ts";
import { lostMinus } from "./pdf-lost-minus.ts";
import { setOverPage } from "./pdf-notes.ts";
import { notesMet } from "./pdf-notes-met.ts";
import { notesOnWords } from "./pdf-notes-on-words.ts";
import { notesTwice } from "./pdf-notes-twice.ts";
import { unlikeBeside } from "./pdf-new-page.ts";
import { otherFace } from "./pdf-other-face.ts";
import { pagesAskew } from "./pdf-pages.ts";
import { raggedAmounts } from "./pdf-ragged.ts";
import { inOneLayer } from "./pdf-second-layer.ts";
import { runningApart } from "./pdf-running-apart.ts";
import { lostSigns } from "./pdf-signs.ts";
import { smallNotes } from "./pdf-small-notes.ts";
import { undrawnTicks } from "./pdf-ticks.ts";
import { tinyAnswers } from "./pdf-tiny-answers.ts";
import { pagesSigned } from "./signed-words.ts";
import { unopened } from "./say.ts";
import { wrongDaysInPdf } from "./wrong-days.ts";

/** The answers of the form, each under the words printed beside it. */
const answersOf = ({ model }: PdfRead): Place[] =>
  (model.form?.fields ?? []).flatMap((f): Place[] => {
    const text = f.value.v === "text" ? f.value.text : f.value.v === "chosen" ? f.value.exports.join(", ") : "";
    const label = f.label.text ?? f.tooltip ?? f.fullName;
    return text === "" ? [] : [{ id: f.anchor, at: `the form's "${label}"`, text, kind: "line", label }];
  });

/** A file under a password, or encrypted in a way ao does not read, which may open well elsewhere. */
const unread = (why: string): Finding => ({
  ...{ key: "not read", at: "the file", rank: 1 },
  seen: `nothing in it was checked, as ao does not read it: ${why}`,
  fix: "Open it in a PDF reader and look yourself, or check a copy saved without the password",
});

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<PdfLook>[] = [
  undrawnTicks,
  answeredBeside,
  pagesAskew,
  setOverPage,
  tinyAnswers,
  lostSigns,
  inOneLayer,
  smallNotes,
  raggedAmounts,
  otherFace,
  contentsApart,
  unlikeBeside,
  unshownParts,
  holesLeft,
  newFrames,
  notesMet,
  notesOnWords,
  notesTwice,
  lostMinus,
  linesCross,
  pagesSigned,
  wrongDaysInPdf,
  runningApart,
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
      return { now, was: before, inner: typeof now === "string" ? [] : innerStreams(before, now) };
    } finally {
      await ports.close();
    }
  });
  return [
    async () => {
      const { now, was, inner } = await read();
      if (typeof now === "string") return [now.startsWith("it is encrypted") ? unread(now) : unopened("a PDF reader", now)];
      if (inner.length > 0) return inner;
      return was === null ? pdfAlone(now) : pdfChange(was, now, joined);
    },
    async () => {
      const { now, was, inner } = await read();
      return typeof now === "string" || inner.length > 0 ? [] : foundBy(FINDERS, { was, now, bytes: { was: old, now: bytes }, env, limit });
    },
    async () => {
      const { now, was, inner } = await read();
      if (typeof now === "string" || was === null || inner.length > 0) return [];
      const before = answersOf(was);
      return untrueFindings(untrueIn({ before, after: pairedPlaces(before, answersOf(now)) }, () => [], today()));
    },
  ];
}
