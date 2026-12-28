// Printed words of a PDF changed, outside a turn: the file read as a session reads it, the core's change of its pages'
// content (core/pdf/words), and the file written whole, so no revision of it keeps the old words. What was written is
// read again cold and drawn beside the old before it counts: each line as asked, and nothing else moved. A second
// reader reads the changed pages too, and what it misses of them is told (second-look.ts).
import type { DocSidecarStore, EngineDoc, PdfEngine, RefusalReason, SecondReader } from "@agentic-office/contracts";
import type { AnchorMap, Entropy, PdfAnchorEntry, VersionId } from "@agentic-office/types";
import { carryPdfAnchors } from "../../core/anchors/index.ts";
import { forbiddenFor } from "../../core/pdf/fill/plan.ts";
import { wholeOf } from "../../core/pdf/notes/index.ts";
import { openObjects, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { shownAgain, type PdfModel } from "../../core/pdf/read/index.ts";
import {
  asPlanned,
  changeWords,
  sameOutside,
  type Asked,
  type AskedAnswer,
  type WordsChange,
} from "../../core/pdf/words/index.ts";
import type { NewAnswer } from "../../core/pdf/print/index.ts";
import type { RunAnswer } from "../../core/pdf/running/index.ts";
import type { MachineFonts } from "../../core/pdf/print/shelf.ts";
import { asPackage, openVersion, openWith } from "./open.ts";
import { secondLook, type SecondLook } from "./second-look.ts";
import type { PdfDraft } from "./types.ts";

export type PdfWords =
  | {
      readonly k: "written";
      readonly bytes: Uint8Array;
      readonly anchors: AnchorMap<PdfAnchorEntry>;
      /** The file as it was read again. */
      readonly draft: PdfDraft;
      readonly answers: readonly AskedAnswer[];
      readonly printed: readonly NewAnswer[];
      readonly run: readonly RunAnswer[];
      readonly second: SecondLook;
    }
  /** No line asked for could be written; each says why. */
  | {
      readonly k: "nothing";
      readonly answers: readonly AskedAnswer[];
      readonly printed: readonly NewAnswer[];
      readonly run: readonly RunAnswer[];
    }
  /** The file's rights forbid a change of its text. */
  | { readonly k: "refused"; readonly reason: RefusalReason }
  /** What was written does not read or draw as it should, so it is not kept. */
  | { readonly k: "failed"; readonly why: string; /** The page it is of, from 1. */ readonly page?: number };

export interface Opening {
  readonly engine: PdfEngine;
  readonly second: SecondReader | null;
  readonly sidecar: DocSidecarStore;
  readonly entropy: Entropy;
  /** The fonts new lines may be set in, where the file has none that holds their letters. */
  readonly fonts: MachineFonts;
  /** The file as the caller has read it already. */
  readonly held?: PdfDraft | null;
}

/** The changes written into a file of its own, whole. */
async function written(doc: ObjectDoc, model: PdfModel, c: WordsChange): Promise<Uint8Array | null> {
  const r = await openObjects(doc.append(c.changes).bytes);
  return r.ok ? wholeOf(r.doc, model.formOwn) : null;
}

/** Of the pages that differ only in the figures of their running lines, changed one as the other, how many are drawn. */
const DRAWN = 4;
/** The changed pages that are drawn: all but such pages, and some of those, from the first to the last. */
function drawnOf(pages: WordsChange["pages"]): WordsChange["pages"] {
  const like = pages.filter((p) => p.recounted);
  const some = new Set(Array.from({ length: DRAWN }, (_, k) => like[Math.round((k * (like.length - 1)) / (DRAWN - 1))]));
  return pages.filter((p) => !p.recounted || some.has(p));
}

/** Why the written file does not show what was asked, read and drawn beside the old; null when it does. */
async function wrong(before: EngineDoc, after: EngineDoc, model: PdfModel, c: WordsChange): Promise<{ readonly why: string; readonly page: number } | null> {
  const drawn = new Set(drawnOf(c.pages));
  for (const touched of c.pages) {
    const { index, boxes, letters, moves } = touched;
    const page = model.pages[index];
    if (!asPlanned(letters, await after.chars(index)))
      return { why: `page ${index + 1} does not read as asked once written`, page: index + 1 };
    if (page !== undefined && drawn.has(touched) && !(await sameOutside(before, after, page, index, boxes, moves)))
      return { why: `page ${index + 1} would be drawn differently outside its new words`, page: index + 1 };
  }
  return null;
}

/** The written file looked at beside the old: why it is not to be kept, else what the second reader misses of it. */
async function looked(
  before: { readonly bytes: Uint8Array; readonly model: PdfModel; readonly engine: EngineDoc },
  after: ObjectDoc,
  c: WordsChange,
  o: Opening,
): Promise<{ readonly why: string; readonly page?: number } | { readonly second: SecondLook }> {
  const shown = await shownAgain(after, o.engine);
  if (shown === null) return { why: "the written file does not open again" };
  try {
    const why = await wrong(before.engine, shown, before.model, c);
    if (why !== null) return why;
    return { second: await secondLook({ before, after: after.bytes, pages: drawnOf(c.pages) }, o.second) };
  } finally {
    shown.close();
  }
}

/** The file with its words changed as `asks` has it, which may be made from the file as it is read. */
export async function changePdfWords(
  file: { readonly bytes: Uint8Array; readonly version: VersionId },
  asks: Asked | ((model: PdfModel) => Asked),
  o: Opening,
): Promise<PdfWords> {
  const mine = await openVersion(file.bytes, file.version, o);
  if (!mine.ok) return { k: "failed", why: asPackage(mine.refusal).detail };
  const { doc, model, anchors } = mine.state;
  if (!model.writable.ok)
    return { k: "refused", reason: { code: "file_read_only", why: model.writable.why } };
  const forbidden = forbiddenFor(model, "text");
  if (forbidden !== null) return { k: "refused", reason: forbidden };
  const asked = typeof asks === "function" ? asks(model) : asks;
  if (asked.changed.length + asked.fresh.length + (asked.running?.length ?? 0) === 0) return { k: "nothing", answers: [], printed: [], run: [] };
  const shown = await shownAgain(doc, o.engine);
  if (shown === null) return { k: "failed", why: "PDFium could not load the file" };
  const change = async (still: boolean): Promise<{ readonly r: PdfWords; readonly moved: boolean }> => {
    const c = await changeWords(doc, model, shown, { ...asked, still }, o.fonts);
    const { answers, printed, run } = c;
    const as = (r: PdfWords): { r: PdfWords; moved: boolean } => ({ r, moved: c.pages.some((p) => p.moves.length > 0) });
    if (c.changes.length === 0) return as({ k: "nothing", answers, printed, run });
    const bytes = await written(doc, model, c);
    if (bytes === null) return as({ k: "failed", why: "the file written whole does not read back" });
    const now = await openWith(bytes, o.engine, carryPdfAnchors(anchors), doc);
    if (!now.ok) return as({ k: "failed", why: asPackage(now.refusal).detail });
    const look = await looked({ bytes: file.bytes, model, engine: shown }, now.state.doc, c, o);
    if ("why" in look) return as({ k: "failed", ...look });
    return as({ k: "written", bytes, anchors: now.state.anchors, draft: now.state, answers, printed, run, second: look.second });
  };
  try {
    const { r, moved } = await change(false);
    // A page that does not take the move of its lines keeps them where they are, and the save its other words.
    return r.k === "failed" && moved ? (await change(true)).r : r;
  } finally {
    shown.close();
  }
}
