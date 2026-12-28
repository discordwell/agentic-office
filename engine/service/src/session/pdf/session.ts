// A PDF session: the turn kernel over the PDF's FormatCore, with pdf.read, pdf.find, pdf.render and doc.check in the
// kernel's queue; pdf.fill and doc.revert are writes of this core, doc.finish the kernel's claim over its drafts.
import type {
  CloseReason,
  DocSession,
  DocSessionDeps,
  FinishResult,
  PdfApplied,
  PdfBatch,
  PdfCheckReport,
  PdfRenderOutput,
  PdfViewSwitches,
  RefusalFacts,
  Refused,
  TurnStatement,
} from "@agentic-office/contracts";
import type { CallId, FileId, SessionId, ToolActor, TurnId } from "@agentic-office/types";
import { resolveDoc } from "../kernel/docs.ts";
import { openKernel, type Kernel } from "../kernel/kernel.ts";
import { refuse } from "../kernel/refuse.ts";
import type { CheckDeps } from "./checks.ts";
import { pdfCore, type PdfHeld } from "./core.ts";
import { pdfClaimFix } from "./fix.ts";
import {
  pdfCheckOf,
  pdfFindOf,
  pdfReadOf,
  pdfRenderOf,
  type CallRenderer,
  type PdfFound,
  type PdfRead,
} from "./reads.ts";
import { shutRefusal } from "./shut.ts";
import type { PdfDraft, PdfParts, PdfTool } from "./types.ts";

type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;

export interface PdfSession {
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly actor: ToolActor;
  read(input: unknown, call: CallId, render: CallRenderer): Promise<PdfRead | Refused>;
  find(input: unknown, call: CallId, render: CallRenderer): Promise<PdfFound | Refused>;
  /** `longSide`: the pixels a host asks for a person's picture, past the cap on a model's images. */
  render(input: unknown, call: CallId, longSide?: number): Promise<PdfRenderOutput | Refused>;
  write(tool: PdfTool, input: unknown, call: CallId): Promise<PdfApplied | Refused>;
  /** What `write` would answer now, on a copy of the draft, which must be open: nothing is written or recorded. */
  trial(tool: PdfTool, input: unknown, call: CallId): Promise<PdfApplied | Refused>;
  /** A batch already in the core's terms, at draft `batch.base`: the same one write path, as a scripted driver sends it. */
  apply(
    doc: FileId,
    batch: PdfBatch,
    call: CallId,
  ): Promise<{ readonly result: PdfApplied | Refused; readonly draft: number }>;
  check(input: unknown, call: CallId): Promise<PdfCheckReport | Refused>;
  /** The kernel's finish, and for a claim not accepted, the claim the drafts support, as a call to send back. */
  finish(
    input: unknown,
    call: CallId,
  ): Promise<{ readonly result: FinishResult; readonly fix: CorrectedCall | null }>;
  /** The view switches of the file a call names, which every PDF result is rendered under. */
  viewOf(input: unknown): Promise<PdfViewSwitches>;
  clientUnknown: DocSession["clientUnknown"];
  turnCheck: DocSession["turnCheck"];
  closeTurn(why: CloseReason): Promise<TurnStatement>;
  drafts: DocSession["drafts"];
  /** The file as the turn's last write left it, read again; null before it is read. */
  now(): PdfDraft | null;
}

const docOf = (input: unknown): string | undefined =>
  typeof input === "object" && input !== null && "doc" in input && typeof input.doc === "string"
    ? input.doc
    : undefined;
const asInput = (raw: unknown): Readonly<Record<string, unknown>> =>
  typeof raw === "object" && raw !== null && !Array.isArray(raw)
    ? (raw as Readonly<Record<string, unknown>>)
    : {};

/** The PDF's doors on a kernel that holds its core. */
function pdfDoors(
  k: Kernel<PdfParts>,
  deps: DocSessionDeps,
  ids: { readonly session: SessionId; readonly turn: TurnId; readonly actor: ToolActor },
): PdfSession {
  const checkDeps: CheckDeps = {
    readers: { pdfium: deps.pdfium, pdfjs: deps.pdfjs },
    engine: deps.pdfium,
    arm: (file) => deps.policy.pdfView(file),
    shown: new WeakMap(),
  };
  return {
    ...ids,
    read: (input, call, render) => k.serial((s) => pdfReadOf(s, input, call, render)),
    find: (input, call, render) => k.serial((s) => pdfFindOf(s, input, call, render)),
    render: (input, call, longSide) => k.serial((s) => pdfRenderOf(s, input, call, longSide)),
    async write(tool, input, call) {
      const shut = await k.serial(async (s) => {
        const r = await resolveDoc(s, docOf(input));
        const reason = r.ok ? await shutRefusal(s, r.file) : null;
        return reason === null ? null : refuse(s, null, call, tool, reason, asInput(input));
      });
      return shut ?? (await k.write(tool, input, call));
    },
    trial: (tool, input, call) => k.trialWrite(tool, input, call),
    apply: (doc, batch, call) =>
      k.apply(doc, { tool: batch.ops[0]?.op === "pages" ? "pdf.pages" : "pdf.fill", batch, revert: null, input: {} }, call),
    check: (input, call) => k.serial((s) => pdfCheckOf(s, input, call, checkDeps)),
    async finish(input, call) {
      const result = await k.finish(input, call);
      const judged = !result.accepted && !("notJudged" in result) && !("invalid" in result);
      return {
        result,
        fix: judged ? await k.serial(async (s) => pdfClaimFix(s, input)) : null,
      };
    },
    viewOf: (input) =>
      k.serial(async (s) => {
        const r = await resolveDoc(s, docOf(input));
        return deps.policy.pdfView(r.ok ? r.file : ("" as FileId));
      }),
    clientUnknown: (call, cause) => k.clientUnknown(call, cause),
    turnCheck: () => k.turnCheck(),
    closeTurn: (why) => k.closeTurn(why),
    drafts: () => k.drafts(),
    now: () => k.states()[0] ?? null,
  };
}

export function openPdfSession(
  deps: DocSessionDeps,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
  given: PdfHeld = {},
): PdfSession {
  return pdfDoors(openKernel<PdfParts>(deps, [pdfCore(deps, given)], session, turn, actor), deps, {
    session,
    turn,
    actor,
  });
}
