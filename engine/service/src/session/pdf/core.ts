// The PDF's FormatCore: core/pdf/fill's plan and update under the turn kernel, so a PDF is a fourth format on the one
// kernel and shares its turn, ledger and claim with any other file of the session. Each write rebuilds the turn's one
// appended update from the turn's base, is read again cold, and is held to the effect guard's six checks
// (core/pdf/fill/verify.ts) before the draft moves. A version's anchors are kept in the sidecar beside it. Receipts
// are kept by key for the session, as the workbook's and the deck's are: the sidecar's journal types no PDF entry.
import {
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  derivePdfIdempotencyKey,
  keyOfNormalized,
  type DocSessionDeps,
  type FormatCore,
  type PdfApplied,
  type PdfArmSwitches,
  type PdfViewSwitches,
} from "@agentic-office/contracts";
import type { FileId, IdempotencyKey, OpId } from "@agentic-office/types";
import { verifyPdfEffect, type FillContext } from "../../core/pdf/fill/index.ts";
import type { MachineFonts } from "../../core/pdf/print/shelf.ts";
import { applyPdf, signedStamp } from "./apply.ts";
import { pdfChecks, pdfStatement, PDF_COVERS, type CheckDeps } from "./checks.ts";
import { judgePdfClaim, pdfLineText, pdfNetChanges } from "./claims.ts";
import { pdfUnverified } from "./fix.ts";
import { landPdfRevert, landPdfWrite } from "./land.ts";
import { asPackage, openVersion, reopenDraft } from "./open.ts";
import { applyPages, pagesFault } from "./pages.ts";
import { parsePdfCall } from "./parse.ts";
import { pdfRefusalFacts, quoteTarget } from "./refusal.ts";
import { keptNotes, keptSteps, markReverted, rebasePdf, rebuild, type Rebuilt } from "./replay.ts";
import { resolvePdf } from "./resolve.ts";
import { baseOf, type PdfCall, type PdfDraft, type PdfView } from "./types.ts";
import { pdfWire, type PdfSwitches } from "./wire.ts";

/** What a caller gives a PDF session beside its ports. */
export interface PdfHeld {
  /** The typefaces at hand for letters that a field's own lacks; none where such a value is refused. */
  readonly faces?: MachineFonts | null;
  /** The file as the caller has read it already (open.ts, readOnce). */
  readonly held?: PdfDraft | null;
  /** The pictures and other files that a batch's marks name (core/pdf/laid). */
  readonly beside?: FillContext["beside"];
}
export type PdfCore = FormatCore<PdfDraft, PdfCall, string, "pdf">;

/** The write tools whose refusals open in the ledger and whose lost answers stay unknown until resent. */
export const PDF_WRITES: readonly string[] = ["pdf.fill", "pdf.annotate", "pdf.pages", "doc.revert"];

type ReadBack = PdfApplied["readBack"];

export function pdfCore(deps: DocSessionDeps, { faces = null, held = null, beside = {} }: PdfHeld): PdfCore {
  const receipts = new Map<IdempotencyKey, PdfApplied>();
  const shown = new WeakMap<PdfDraft, ReadBack>();
  // What each replayed draft's revert left out and what its rebuild measured, for the revert's receipt.
  const replays = new WeakMap<
    PdfDraft,
    { reverting: readonly OpId[]; rebuilt: Rebuilt & { ok: true } }
  >();
  const switches = (file: FileId | null): PdfSwitches =>
    file === null
      ? { view: CONTROL_PDF_VIEW, arm: CONTROL_PDF_ARM }
      : { view: deps.policy.pdfView(file), arm: deps.policy.pdfArm(file) };
  const viewOf = (v: PdfView): PdfViewSwitches => switches(v.file).view;
  const armOf = (v: PdfView): PdfArmSwitches => switches(v.file).arm;
  const readers = { pdfium: deps.pdfium, pdfjs: deps.pdfjs };
  const checkDeps: CheckDeps = {
    readers,
    engine: deps.pdfium,
    arm: (file) => switches(file).view,
    shown,
  };
  const replayDeps = (v: PdfView) => ({ engine: deps.pdfium, readers, arm: viewOf(v), faces });
  return {
    format: "pdf",
    writes: PDF_WRITES,
    covers: PDF_COVERS,
    finishWithWrites: (file) => switches(file).arm.finishWithWrites,
    async open(bytes, version) {
      const r = await openVersion(bytes, version, {
        engine: deps.pdfium,
        sidecar: deps.sidecar,
        held,
      });
      return r.ok ? r : { ok: false, refusal: asPackage(r.refusal) };
    },
    save: (state) => state.folded ?? state.doc.bytes,
    saved: (version, state) => deps.sidecar.putAnchorMap(version, state.anchors),
    async reopen(next) {
      const r = await reopenDraft(next, deps.pdfium, true);
      return r.ok ? r : { ok: false, refusal: asPackage(r.refusal) };
    },
    wire: (tool, raw, file) => pdfWire(tool, raw, async () => switches(await file())),
    parse: (tool, input, view) =>
      parsePdfCall(
        tool,
        input,
        view,
        { view: viewOf(view), targets: armOf(view).targets },
        deps.attachments,
      ),
    key: (proposal, call) =>
      call.revert === null
        ? derivePdfIdempotencyKey(proposal, call.batch)
        : keyOfNormalized(proposal, ["doc.revert", call.batch.base, [...call.revert]]),
    toolOf: (call) => call.tool,
    size: (call) => (call.revert === null ? call.batch.ops.length : 1),
    targets: (call) => [
      ...call.batch.ops.flatMap((o) => {
        if (o.op === "fill") return [o.field];
        if (o.op === "note")
          return "field" in o.on ? [o.on.field] : [`page ${o.on.page}`, quoteTarget(o.on.quoted)];
        if (o.op === "reply") return [o.to];
        if (o.op === "stamp" || o.op === "unstamp") return o.stamp.pages.map((p) => `page ${p}`);
        if (o.op === "answer" || o.op === "lay" || o.op === "put_back") return [`page ${o.page}`];
        if (o.op === "pages") return ["pages"];
        return o.op === "edit_note" || o.op === "remove_note" || o.op === "relay" ? [o.note] : [];
      }),
      ...(call.revert ?? []).map((n) => `op:${n}`),
    ],
    reverts: (call) => call.revert,
    resolve: (view, call) => resolvePdf(view, call, viewOf(view)),
    apply: (view, call, ctx, callId) =>
      call.tool === "pdf.pages"
        ? applyPages(view, call, ctx, callId, {
            files: deps.attachments,
            converter: deps.converter ?? null,
            engine: deps.pdfium,
          })
        : applyPdf(view, call, ctx, callId, viewOf(view), { faces, beside }),
    async verify(before, reopened, effect) {
      if (reopened.paged !== null) {
        shown.set(reopened, { pdfium: 0, pdfjs: 0, of: 0 });
        return pagesFault(reopened.paged, reopened.model, effect);
      }
      const v = await verifyPdfEffect(baseOf(before), reopened.doc.bytes, effect, readers);
      shown.set(reopened, v.readBack);
      return v.diff === null
        ? null
        : `${v.diff.check}${v.diff.ref === null ? "" : ` ${v.diff.ref}`}: ${v.diff.detail}`;
    },
    land: (view, after, _call, applied, ctx) =>
      landPdfWrite({
        prev: view.state.model,
        after,
        applied,
        firstOp: ctx.firstOp,
        readBack: shown.get(after) ?? { pdfium: 0, pdfjs: 0, of: 0 },
        arm: viewOf(view),
      }),
    async replay(view, reverting, ctx) {
      const r = await rebuild(
        view.base,
        keptSteps(view.entries, reverting),
        keptNotes(view.entries, reverting, view.state.notes, signedStamp(ctx)),
        replayDeps(view),
        ctx,
      );
      if (!r.ok) return { ok: false, fault: r.fault };
      if (r.state.effect !== null) shown.set(r.state, r.readBack);
      replays.set(r.state, { reverting, rebuilt: r });
      return { ok: true, state: r.state, entries: markReverted(view.entries, reverting) };
    },
    reverted(view, after, op) {
      const r = replays.get(after);
      return landPdfRevert({
        view,
        after,
        op,
        reverting: r?.reverting ?? [],
        readBack: r?.rebuilt.readBack ?? { pdfium: 0, pdfjs: 0, of: 0 },
        written: r?.rebuilt.written ?? null,
        arm: viewOf(view),
      });
    },
    async rebase(view, theirs, by, ctx) {
      const r = await rebasePdf(
        { base: view.base, state: view.state, entries: view.entries, theirs, by, ctx },
        replayDeps(view),
      );
      return {
        state: r.state,
        entries: r.entries,
        displaced: r.displaced,
        blocks: r.blocks,
        history: {
          changed: r.blocks.map((b) => ({
            target: b.anchor as string,
            by: { kind: "person" as const, actor: by },
          })),
          coordinates: null,
        },
      };
    },
    check: (view) => pdfChecks(view, checkDeps),
    changed: (view) => view.entries.some((e) => e.state === "live"),
    statement: (view, ledger) => pdfStatement(view, ledger, checkDeps),
    claims: (j) => judgePdfClaim(j, viewOf),
    netChanges: (view) => pdfNetChanges(view, viewOf(view)),
    unverified: (view) => pdfUnverified(view, viewOf(view)),
    lineText: (view, target) => pdfLineText(view, target, viewOf(view)),
    refusal: (reason, tool, input) => pdfRefusalFacts(reason, tool, input),
    async journal(_proposal, a) {
      receipts.set(a.receipt.key, a.receipt);
    },
    stored: async (key) => receipts.get(key),
  };
}
