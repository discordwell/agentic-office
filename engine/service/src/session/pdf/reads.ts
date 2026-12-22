// The PDF's reads in the kernel's queue: pdf.read and pdf.find give core/pdf/projection's value and its text in the
// arm's view, sized by rendering it; pdf.render draws up to four pages of the draft through PDFium with the core's
// marks; doc.check runs the turn-end checks now and gives the card. A read never opens a refusal in the ledger. After
// the turn closed, its draft is what was saved.
import {
  CheckInputSchema,
  PdfFindInputSchema,
  PdfReadInputSchema,
  PdfRenderInputSchema,
  type PdfCheckReport,
  type PdfFindInput,
  type PdfFindOutput,
  type PdfProjection,
  type PdfReadInput,
  type PdfRenderInput,
  type PdfRenderOutput,
  type PdfViewSwitches,
  type Refused,
} from "@agentic-office/contracts";
import type { PdfReadContext } from "../../core/pdf/projection/index.ts";

/** How a result names the tools for the caller's surface. */
export type CallRenderer = PdfReadContext["render"];
import type { CallId } from "@agentic-office/types";
import { findPdf, projectPdf, renderPdfPages } from "../../core/pdf/projection/index.ts";
import { shownDoc } from "../../core/pdf/read/index.ts";
import { draftOf, resolveDoc } from "../kernel/docs.ts";
import { parseInput, type WireSchema } from "../kernel/input.ts";
import { refuse } from "../kernel/refuse.ts";
import { ledgerOf, type Draft, type KernelState } from "../kernel/state.ts";
import { pdfChecks, pdfStatement, PDF_COVERS, type CheckDeps } from "./checks.ts";
import { shutRefusal } from "./shut.ts";
import type { PdfParts } from "./types.ts";
import { PDF_FIELDS } from "./wire.ts";

type K = KernelState<PdfParts>;
type Tool = Refused["turn"]["openRefusals"][number]["tool"];
type Doc = Draft<PdfParts>;

/** About the most one result holds. */
export const PDF_BUDGET = 16_000;
const RENDER_MS = 20_000;

export interface PdfRead {
  readonly projection: PdfProjection;
  readonly text: string;
}
export interface PdfFound {
  readonly output: PdfFindOutput;
  readonly text: string;
}

const isRefused = (x: object): x is Refused => "outcome" in x && x.outcome === "refused";
const asInput = (raw: unknown): Readonly<Record<string, unknown>> =>
  typeof raw === "object" && raw !== null ? (raw as Readonly<Record<string, unknown>>) : {};

async function opened<T extends { readonly doc?: string }>(
  s: K,
  tool: Tool,
  schema: WireSchema<T>,
  raw: unknown,
  call: CallId,
): Promise<{ readonly value: T; readonly doc: Doc } | Refused> {
  const original = asInput(raw);
  s.calls.set(call, { seq: ++s.seq, tool, file: null, key: null });
  const parsed = parseInput(tool, schema, raw, PDF_FIELDS);
  if (!parsed.ok)
    return refuse(s, null, call, tool, { code: "invalid_input", issues: parsed.issues }, original);
  const r = await resolveDoc(s, parsed.value.doc);
  if (!r.ok) return refuse(s, null, call, tool, r.reason, original);
  const shut = await shutRefusal(s, r.file);
  if (shut !== null) return refuse(s, null, call, tool, shut, original);
  const closed = s.closed === null ? undefined : s.docs.get(r.file);
  return { value: parsed.value, doc: closed ?? (await draftOf(s, r.file, r.name)) };
}

const armOf = (s: K, doc: Doc): PdfViewSwitches => s.deps.policy.pdfView(doc.file);

export async function pdfReadOf(
  s: K,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<PdfRead | Refused> {
  const o = await opened<PdfReadInput>(s, "pdf.read", PdfReadInputSchema, raw, call);
  if (isRefused(o)) return o;
  const r = projectPdf(o.doc.state.model, o.value, {
    doc: o.doc.name,
    file: o.doc.file,
    draft: o.doc.draft,
    changedSinceBase: o.doc.changedSinceBase,
    arm: armOf(s, o.doc),
    budgetChars: s.deps.policy.wholeRead === true ? Number.POSITIVE_INFINITY : PDF_BUDGET,
    render,
  });
  if (!r.ok) return refuse(s, o.doc, call, "pdf.read", r.refusal, { ...o.value });
  return { projection: r.projection, text: r.text };
}

export async function pdfFindOf(
  s: K,
  raw: unknown,
  call: CallId,
  render: CallRenderer,
): Promise<PdfFound | Refused> {
  const o = await opened<PdfFindInput>(s, "pdf.find", PdfFindInputSchema, raw, call);
  if (isRefused(o)) return o;
  const r = findPdf(o.doc.state.model, o.value, {
    doc: o.doc.name,
    draft: o.doc.draft,
    arm: armOf(s, o.doc),
    budgetChars: PDF_BUDGET,
    render,
  });
  if (!r.ok) return refuse(s, o.doc, call, "pdf.find", r.refusal, { ...o.value });
  if (o.value.pages === undefined && r.output.total === 0 && r.output.notSearched.length === 0)
    s.searchedAbsent = true;
  return { output: r.output, text: r.text };
}

/** `longSide`: the pixels a host asks for a person's picture, past the cap on the images a model's call takes. */
export async function pdfRenderOf(
  s: K,
  raw: unknown,
  call: CallId,
  longSide?: number,
): Promise<PdfRenderOutput | Refused> {
  const o = await opened<PdfRenderInput>(s, "pdf.render", PdfRenderInputSchema, raw, call);
  if (isRefused(o)) return o;
  const engine = await s.deps.pdfium.open(o.doc.state.doc.plain, RENDER_MS);
  if ("refused" in engine)
    return refuse(
      s,
      o.doc,
      call,
      "pdf.render",
      {
        code: "core_fault",
        guard: "post_write_check",
        id: `PDFium could not open the draft: ${engine.refused}`,
      },
      { ...o.value },
    );
  try {
    const r = await renderPdfPages(shownDoc(o.doc.state.doc, engine), o.doc.state.model, o.value, {
      doc: o.doc.name,
      draft: o.doc.draft,
      arm: armOf(s, o.doc),
      longSide,
    });
    return r.ok ? r.output : refuse(s, o.doc, call, "pdf.render", r.refusal, { ...o.value });
  } finally {
    engine.close();
  }
}

export async function pdfCheckOf(
  s: K,
  raw: unknown,
  call: CallId,
  deps: CheckDeps,
): Promise<PdfCheckReport | Refused> {
  const o = await opened(s, "doc.check", CheckInputSchema, raw, call);
  if (isRefused(o)) return o;
  const results = await pdfChecks(o.doc, deps);
  return {
    doc: o.doc.name,
    draft: o.doc.draft,
    verdict: results.some((r) => r.state === "fail") ? "fail" : "pass",
    ran: results.map((r) => r.check),
    notChecked: PDF_COVERS.notChecked,
    results,
    card: pdfStatement(o.doc, ledgerOf(s, o.doc), deps).card,
  };
}
