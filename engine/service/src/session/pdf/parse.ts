// A PDF write's parsed wire input as one PdfBatch at the base it names: pdf.fill's items as fill ops through
// core/pdf/fill's resolveFill, which names each field by anchor, full name or, in pdf-label, its printed label, and
// gives each typed refusal its item; pdf.annotate's as note ops through core/pdf/notes; pdf.pages's as one pages op
// (pages.ts). doc.revert is a call with its ops and no batch ops.
import type {
  Parsed,
  PdfAnnotateInput,
  PdfArmSwitches,
  PdfFillInput,
  PdfViewSwitches,
  RevertInput,
  SessionAttachments,
} from "@agentic-office/contracts";
import type { DraftRev, OpId } from "@agentic-office/types";
import { resolveFill } from "../../core/pdf/fill/index.ts";
import { resolveNotes } from "../../core/pdf/notes/index.ts";
import { stampRefused } from "../../core/pdf/stamp/resolve.ts";
import { parsePages } from "./pages.ts";
import type { PdfCall, PdfView } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;

export const isPdfTool = (tool: string): tool is PdfCall["tool"] =>
  tool === "pdf.fill" || tool === "pdf.annotate" || tool === "pdf.pages" || tool === "doc.revert";

export function parsePdfCall(
  tool: string,
  input: Input,
  view: PdfView,
  arm: { readonly view: PdfViewSwitches; readonly targets: PdfArmSwitches["targets"] },
  attached: SessionAttachments,
): Parsed<PdfCall, "pdf"> {
  if (!isPdfTool(tool)) throw new TypeError(`${tool} is not a PDF write tool`);
  const base = (typeof input["base"] === "number" ? input["base"] : 0) as DraftRev;
  if (tool === "doc.revert") {
    const ops = (input as unknown as RevertInput).ops.map((n) => n as OpId);
    return { ok: true, batch: { tool, batch: { base, ops: [] }, revert: ops, input }, notes: [] };
  }
  if (tool === "pdf.pages") return parsePages(input, view, attached);
  if (tool === "pdf.annotate") {
    const notes = input as unknown as PdfAnnotateInput;
    const r = resolveNotes(view.state.model, view.base.model, notes, arm.view);
    if (!r.ok) return { ok: false, reason: r.reason };
    const page = stampRefused(view.base.doc, view.base.model, r.ops);
    if (page !== null) return { ok: false, reason: page };
    const note = notes.note === undefined ? {} : { note: notes.note };
    return {
      ok: true,
      batch: { tool, batch: { base, ops: r.ops, ...note }, revert: null, input },
      notes: r.notes,
    };
  }
  const fill = input as unknown as PdfFillInput;
  const r = resolveFill(view.state.model, fill, arm);
  if (!r.ok) return { ok: false, reason: r.reason };
  const note = fill.note === undefined ? {} : { note: fill.note };
  return {
    ok: true,
    batch: { tool, batch: { base, ops: r.ops, ...note }, revert: null, input },
    notes: r.notes,
  };
}
