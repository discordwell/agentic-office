// Notes of other copies brought into a PDF, outside a turn: the file and each copy opened and read as a session reads
// them, the core's bring (core/pdf/bring), and the written file read again cold in PDFium, under the anchors the file
// had, so a line of its folder read before the bring still names its note.
import type { DocSidecarStore, PdfEngine, RefusalReason } from "@agentic-office/contracts";
import type { AnchorMap, Entropy, PdfAnchorEntry, VersionId } from "@agentic-office/types";
import { carryPdfAnchors, mintPdfAnchors } from "../../core/anchors/index.ts";
import { bringNotes, type Asked, type NotesReport } from "../../core/pdf/bring/index.ts";
import { forbiddenFor } from "../../core/pdf/fill/plan.ts";
import { asPackage, openVersion, openWith } from "./open.ts";

export interface PdfCopy {
  readonly name: string;
  readonly bytes: Uint8Array;
}

export type PdfBrought =
  | {
      readonly k: "written";
      readonly bytes: Uint8Array;
      readonly anchors: AnchorMap<PdfAnchorEntry>;
      readonly report: NotesReport;
    }
  | { readonly k: "nothing"; readonly report: NotesReport }
  /** The bring's own check of the written file failed. */
  | { readonly k: "failed"; readonly why: string; readonly report: NotesReport }
  /** The file takes no note. */
  | { readonly k: "refused"; readonly reason: RefusalReason }
  /** The file or a copy does not open. */
  | { readonly k: "shut"; readonly name: string; readonly detail: string };

export async function bringIntoPdf(
  file: PdfCopy & { readonly version: VersionId },
  copies: readonly PdfCopy[],
  asked: Asked,
  o: { readonly engine: PdfEngine; readonly sidecar: DocSidecarStore; readonly entropy: Entropy },
): Promise<PdfBrought> {
  const mine = await openVersion(file.bytes, file.version, o);
  if (!mine.ok) return { k: "shut", name: file.name, detail: asPackage(mine.refusal).detail };
  const { doc, model, anchors } = mine.state;
  if (!model.writable.ok)
    return { k: "refused", reason: { code: "file_read_only", why: model.writable.why } };
  const forbidden = forbiddenFor(model, "annotate");
  if (forbidden !== null) return { k: "refused", reason: forbidden };
  const theirs = [];
  for (const c of copies) {
    const r = await openWith(c.bytes, o.engine, mintPdfAnchors(o.entropy));
    if (!r.ok) return { k: "shut", name: c.name, detail: asPackage(r.refusal).detail };
    theirs.push({ name: c.name, doc: r.state.doc, model: r.state.model });
  }
  const r = await bringNotes({ name: file.name, doc, model }, theirs, asked);
  if (!r.ok) return { k: "failed", why: r.why, report: r.report };
  if (r.bytes === null) return { k: "nothing", report: r.report };
  const now = await openWith(r.bytes, o.engine, carryPdfAnchors(anchors, o.entropy), doc);
  if (!now.ok)
    return {
      k: "failed",
      why: `the written file does not open again (${asPackage(now.refusal).detail})`,
      report: r.report,
    };
  const read = now.state.model.notes.length;
  if (read !== model.notes.length + r.notes)
    return {
      k: "failed",
      why: `the written file reads ${read} notes, not ${model.notes.length + r.notes}`,
      report: r.report,
    };
  return { k: "written", bytes: r.bytes, anchors: now.state.anchors, report: r.report };
}
