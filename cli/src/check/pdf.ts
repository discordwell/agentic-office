// A PDF as it is now against the PDF as it was: what the engine's check finds in the two files, and what the change
// left untrue in the answers of its form.
import { pairedPlaces, untrueIn, type Place } from "@agentic-office/service/ao";
import { untrueFindings, pdfAlone, pdfChange, pdfRead, type PdfRead } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { foundBy, once, type Finder, type Part, type PdfLook } from "./parts.ts";
import { unopened } from "./say.ts";

/** The answers of the form, each under the words printed beside it. */
const answersOf = ({ model }: PdfRead): Place[] =>
  (model.form?.fields ?? []).flatMap((f): Place[] => {
    const text = f.value.v === "text" ? f.value.text : f.value.v === "chosen" ? f.value.exports.join(", ") : "";
    const label = f.label.text ?? f.tooltip ?? f.fullName;
    return text === "" ? [] : [{ id: f.anchor, at: `the form's "${label}"`, text, kind: "line", label }];
  });

/** The finders in files of their own, a line each. */
const FINDERS: readonly Finder<PdfLook>[] = [];

/** The parts of a PDF's check. `old`: the PDF as it was, null where none is known. */
export function pdfParts(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Part[] {
  const read = once(async () => {
    const ports = aoPorts(env, null, limit);
    try {
      const engine = ports.of("pdf").pdfium;
      const [now, was] = [await pdfRead(bytes, engine), old === null ? null : await pdfRead(old, engine)];
      return { now, was: typeof was === "string" ? null : was };
    } finally {
      await ports.close();
    }
  });
  return [
    async () => {
      const { now, was } = await read();
      if (typeof now === "string") return [unopened("a PDF reader", now)];
      return was === null ? pdfAlone(now) : pdfChange(was, now);
    },
    async () => {
      const { now, was } = await read();
      return typeof now === "string" ? [] : foundBy(FINDERS, { was, now, bytes: { was: old, now: bytes }, env, limit });
    },
    async () => {
      const { now, was } = await read();
      if (typeof now === "string" || was === null) return [];
      const before = answersOf(was);
      return untrueFindings(untrueIn({ before, after: pairedPlaces(before, answersOf(now)) }, () => [], today()));
    },
  ];
}
