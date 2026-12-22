// A PDF as it is now against the PDF as it was: what the engine's check finds in the two files, and what the change
// left untrue in the answers of its form.
import { pairedPlaces, untrueIn, type Place } from "@agentic-office/service/ao";
import { asFinding, pdfAlone, pdfChange, pdfRead, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { unopened } from "./say.ts";

/** The answers of the form, each under the words printed beside it. */
const answersOf = ({ model }: PdfRead): Place[] =>
  (model.form?.fields ?? []).flatMap((f): Place[] => {
    const text = f.value.v === "text" ? f.value.text : f.value.v === "chosen" ? f.value.exports.join(", ") : "";
    const label = f.label.text ?? f.tooltip ?? f.fullName;
    return text === "" ? [] : [{ id: f.anchor, at: `the form's "${label}"`, text, kind: "line", label }];
  });

/** `old`: the PDF as it was, null where none is known. */
export async function pdfFound(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Finding[]> {
  const ports = aoPorts(env, null, limit);
  try {
    const engine = ports.of("pdf").pdfium;
    const now = await pdfRead(bytes, engine);
    if (typeof now === "string") return [unopened("a PDF reader", now)];
    const read = old === null ? null : await pdfRead(old, engine);
    if (read === null || typeof read === "string") return pdfAlone(now);
    const before = answersOf(read);
    return [...pdfChange(read, now), ...untrueIn({ before, after: pairedPlaces(before, answersOf(now)) }, () => [], today()).map(asFinding)];
  } finally {
    await ports.close();
  }
}
