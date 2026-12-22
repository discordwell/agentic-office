// Printed words of a PDF changed, outside a turn: the file read as a session reads it, the core's change of its pages'
// content (core/pdf/words), and the file written whole, so no revision of it keeps the old words. What was written is
// read again cold and drawn beside the old before it counts: each line as asked, and nothing else moved.
import type { DocSidecarStore, PdfEngine, RefusalReason } from "@agentic-office/contracts";
import type { AnchorMap, Entropy, PdfAnchorEntry, VersionId } from "@agentic-office/types";
import { carryPdfAnchors } from "../../core/anchors/index.ts";
import { forbiddenFor } from "../../core/pdf/fill/plan.ts";
import { wholeOf } from "../../core/pdf/notes/index.ts";
import { openObjects, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { openPdf, type PdfModel } from "../../core/pdf/read/index.ts";
import {
  asPlanned,
  changeWords,
  sameOutside,
  type Asked,
  type AskedAnswer,
  type WordsChange,
} from "../../core/pdf/words/index.ts";
import type { NewAnswer } from "../../core/pdf/print/index.ts";
import type { MachineFonts } from "../../core/pdf/print/shelf.ts";
import { asPackage, openVersion, openWith } from "./open.ts";

export type PdfWords =
  | {
      readonly k: "written";
      readonly bytes: Uint8Array;
      readonly anchors: AnchorMap<PdfAnchorEntry>;
      readonly answers: readonly AskedAnswer[];
      readonly printed: readonly NewAnswer[];
    }
  /** No line asked for could be written; each says why. */
  | { readonly k: "nothing"; readonly answers: readonly AskedAnswer[]; readonly printed: readonly NewAnswer[] }
  /** The file's rights forbid a change of its text. */
  | { readonly k: "refused"; readonly reason: RefusalReason }
  /** What was written does not read or draw as it should, so it is not kept. */
  | { readonly k: "failed"; readonly why: string };

interface Opening {
  readonly engine: PdfEngine;
  readonly sidecar: DocSidecarStore;
  readonly entropy: Entropy;
  /** The fonts new lines may be set in, where the file has none that holds their letters. */
  readonly fonts: MachineFonts;
}

/** The changes written into a file of its own, whole. */
async function written(doc: ObjectDoc, model: PdfModel, c: WordsChange): Promise<Uint8Array | null> {
  const r = await openObjects(doc.append(c.changes).bytes);
  return r.ok ? wholeOf(r.doc, model.formOwn) : null;
}

/** Why the written file does not show what was asked, read and drawn beside the old; null when it does. */
async function wrong(
  before: { readonly bytes: Uint8Array; readonly model: PdfModel },
  after: Uint8Array,
  c: WordsChange,
  engine: PdfEngine,
): Promise<string | null> {
  const [a, b] = [await openPdf(before.bytes, engine), await openPdf(after, engine)];
  if (!a.ok || !b.ok) return "the written file does not open again";
  try {
    for (const { index, boxes, letters } of c.pages) {
      const page = before.model.pages[index];
      if (!asPlanned(letters, await b.engine.chars(index)))
        return `page ${index + 1} does not read as asked once written`;
      if (page !== undefined && !(await sameOutside(a.engine, b.engine, page, index, boxes)))
        return `page ${index + 1} would be drawn differently outside its new words`;
    }
    return null;
  } finally {
    a.engine.close();
    b.engine.close();
  }
}

export async function changePdfWords(
  file: { readonly bytes: Uint8Array; readonly version: VersionId },
  asks: Asked,
  o: Opening,
): Promise<PdfWords> {
  const mine = await openVersion(file.bytes, file.version, o);
  if (!mine.ok) return { k: "failed", why: asPackage(mine.refusal).detail };
  const { doc, model, anchors } = mine.state;
  if (!model.writable.ok)
    return { k: "refused", reason: { code: "file_read_only", why: model.writable.why } };
  const forbidden = forbiddenFor(model, "text");
  if (forbidden !== null) return { k: "refused", reason: forbidden };
  const read = await openPdf(file.bytes, o.engine);
  if (!read.ok) return { k: "failed", why: asPackage(read.refusal).detail };
  const c = await changeWords(doc, model, read.engine, asks, o.fonts).finally(() => read.engine.close());
  if (c.changes.length === 0) return { k: "nothing", answers: c.answers, printed: c.printed };
  const bytes = await written(doc, model, c);
  if (bytes === null) return { k: "failed", why: "the file written whole does not read back" };
  const now = await openWith(bytes, o.engine, carryPdfAnchors(anchors), doc);
  if (!now.ok) return { k: "failed", why: asPackage(now.refusal).detail };
  const why = await wrong({ bytes: file.bytes, model }, bytes, c, o.engine);
  if (why !== null) return { k: "failed", why };
  return { k: "written", bytes, anchors: now.state.anchors, answers: c.answers, printed: c.printed };
}
