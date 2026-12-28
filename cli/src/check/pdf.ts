// A PDF as it is now against the PDF as it was: what the engine's check finds in the two files, and what the change
// left untrue in the answers of its form and in the words of its pages.
import { pdfAlone, pdfChange, pdfRead, UNDER_PASSWORD, type PdfRead } from "@agentic-office/service/ao/check";
import { today } from "../left-untrue.ts";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { type Finder, innerStreams, once, PDF_RULES, pdfUntrue, unopened } from "@agentic-office/service/ao/found";
import { foundBy } from "./found-by.ts";
import type { Part, PdfLook } from "./parts.ts";
import { otherFace } from "./pdf-other-face.ts";
import { PASSWORD_GONE, underPassword } from "./under-password.ts";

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
      return pdfUntrue(was, now, today());
    },
  ];
}
