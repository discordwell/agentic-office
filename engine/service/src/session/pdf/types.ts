// What the PDF's FormatCore holds per draft and per call. A draft is the turn's base followed by one appended update
// that holds every live fill of the turn, so each write and each revert rebuilds that update from the base; a version
// the door holds has no update and is its own base. A call is its batch at draft `batch.base`, with the wire input a
// corrected call starts from.
import type {
  DraftView,
  PagesFacts,
  PdfApplied,
  PdfBatch,
  PdfEffect,
  PdfReceiptNote,
} from "@agentic-office/contracts";
import type {
  AnchorMap,
  ObjRef,
  OpId,
  PageTurn,
  PdfAnchorEntry,
  PdfBox,
} from "@agentic-office/types";
import type { FillApplied, FillBase, FillStep, PdfFillFacts } from "../../core/pdf/fill/index.ts";
import type { MarkSaid, NoteStep } from "../../core/pdf/notes/index.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import type { PdfModel } from "../../core/pdf/read/index.ts";

/** What the write that made a draft did, for its receipt. */
export interface WriteFacts {
  readonly asked: PdfApplied["asked"];
  readonly fill: PdfFillFacts;
  readonly notes: readonly PdfReceiptNote[];
  /** This call's note ops, and the new annotation each note the turn added is. */
  readonly sentNotes: readonly NoteStep[];
  /** Where each one's mark went (core/pdf/notes/place.ts). */
  readonly noted: readonly ({ readonly op: OpId; readonly ref: ObjRef } & MarkSaid)[];
  /** Where each changed printed note's box went, placed again for its new text. */
  readonly moved: readonly ({ readonly op: OpId; readonly ref: ObjRef } & MarkSaid)[];
  /** Each stamp the write printed or took out, and where it went. */
  readonly stamped: FillApplied["stamped"];
  readonly answered: FillApplied["answered"];
  /** What a page list carried and could not; none for any other write. */
  readonly pages?: PagesFacts;
}

/** What a page list wrote: its facts, and each page in order as the cold read must find it. */
export interface Paged {
  readonly facts: PagesFacts;
  readonly pages: readonly { readonly crop: PdfBox; readonly rotate: PageTurn }[];
}

export interface PdfDraft {
  /** The bytes as stored: an encrypted file stays encrypted. */
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  readonly anchors: AnchorMap<PdfAnchorEntry>;
  /** PDFium's reading of each field at open, by full name, which readers_disagree prints. */
  readonly pdfium: ReadonlyMap<string, string>;
  /** The turn's base the update was built on; null for a version as the door holds it, its own base. */
  readonly origin: FillBase | null;
  /** The fills the update holds, in op order. */
  readonly live: readonly FillStep[];
  /** The note ops the update holds, in op order. */
  readonly notes: readonly NoteStep[];
  /** What the update writes, which the effect guard and the turn-end checks hold it to; null with no update. */
  readonly effect: PdfEffect | null;
  /** The write that made this draft; null for an opened version, a replay or a rebase. */
  readonly facts: WriteFacts | null;
  /**
   * What the turn saves in place of `doc.bytes` (apply.ts savedOf): the file written whole when it replaced or removed
   * a value or a note, else the file from the revision before our earlier saves with what remains in one update
   * (core/pdf/notes/history.ts); null when it saves `doc.bytes`.
   */
  readonly folded: Uint8Array | null;
  /** The page list this draft's file was written whole from; null for any other draft. */
  readonly paged: Paged | null;
}

/** The tools a PDF call is sent as: the three writes and doc.revert. */
export type PdfTool = "pdf.fill" | "pdf.annotate" | "pdf.pages" | "doc.revert";

export interface PdfCall {
  readonly tool: PdfTool;
  readonly batch: PdfBatch;
  /** doc.revert's ops; null for a fill. */
  readonly revert: readonly OpId[] | null;
  /** The wire input after repairs, which a corrected call starts from. */
  readonly input: Readonly<Record<string, unknown>>;
}

export interface PdfParts {
  readonly state: PdfDraft;
  readonly batch: PdfCall;
  readonly target: string;
  readonly format: "pdf";
}
export type PdfView = DraftView<PdfDraft, string, "pdf">;

/** The turn's base of a draft: the version its update was built on, or the draft itself when it has none. */
export const baseOf = (d: PdfDraft): FillBase => d.origin ?? { doc: d.doc, model: d.model };
