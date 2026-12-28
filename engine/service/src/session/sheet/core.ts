// The workbook's FormatCore: the core's cell operations (core/sheet-ops), line operations (core/refs) and sheet
// operations (core/sheet-ops/tabs) composed in a batch's phases under the turn kernel, recalculated through the host's
// Calculator, verified on the reopened bytes by the core's effect guard, and read back into a receipt in the person's
// words. The receipts are kept by key for the session: the sidecar's journal types no workbook entry, so a resend is
// answered from here.
import {
  CALC_DEADLINES,
  calcDeadlineOf,
  CONTROL_SHEET_ARM,
  deriveSheetIdempotencyKey,
  keyOfNormalized,
  type DocSessionDeps,
  type FormatCore,
  type SheetApplied,
  type SheetArmSwitches,
  type SheetProposalEntry,
} from "@agentic-office/contracts";
import type { FileId, IdempotencyKey, OpId, SheetKey, VersionId } from "@agentic-office/types";
import { checkAtOpen, keyOf, NOT_ASKED, trustWhenAsked, type TrustCheck } from "../../core/calc/index.ts";
import { openPackage, packAhead, reopenPackage, savePackage } from "../../core/opc/index.ts";
import { bookRecorded } from "../../core/own-record.ts";
import { takesDefault } from "../../core/printing/index.ts";
import { mended, verifySheetEffect } from "../../core/sheet-write/index.ts";
import { readWorkbook } from "../../core/sml/index.ts";
import { sheetChecks, SHEET_COVERS } from "./checks.ts";
import { numberedAs } from "./classes.ts";
import { judgeSheetClaim, sheetClaimNotes, sheetNetChanges } from "./claims.ts";
import { sheetUnverified } from "./fix.ts";
import { landWrite, landRevert } from "./land.ts";
import { withOrphansBlanked } from "./orphans.ts";
import { parseSheetCall } from "./parse-call.ts";
import { composeBatch } from "./phases.ts";
import { rebaseSheet } from "./rebase.ts";
import { sheetRefusalFacts } from "./refusal.ts";
import { replaySheet } from "./replay.ts";
import { resolveCall } from "./resolve-call.ts";
import { savedStatement, statementOf } from "./statement.ts";
import { landedOf } from "./targets.ts";
import { carried, trustedIn } from "./turn.ts";
import { whoseOf } from "./whose.ts";
import { NO_TURN, type SheetCall, type SheetState, type SheetView } from "./types.ts";
import { wireOf } from "./wire.ts";

export type SheetCore = FormatCore<SheetState, SheetCall, string, "xlsx">;

/** The write tools whose refusals open in the ledger and whose lost answers stay unknown until resent. */
export const SHEET_WRITES: readonly string[] = [
  "sheet.set",
  "sheet.fill",
  "sheet.insert",
  "sheet.delete",
  "sheet.format",
  "sheet.tabs",
  "sheet.chart",
  "doc.revert",
];

type Opened = { readonly doc: SheetState["doc"]; readonly model: SheetState["model"] };

type PackageRead = ReturnType<typeof openPackage>;

function readBook(opened: PackageRead) {
  if (!opened.ok) return opened;
  const read = readWorkbook(opened.doc);
  if (!read.ok) return { ok: false as const, refusal: read.refusal };
  return { ok: true as const, book: { doc: opened.doc, model: read.model } satisfies Opened };
}

/** The workbook as its draft starts: with what an earlier ao left broken in it mended, so that a save writes it so. */
function bookMended(opened: PackageRead) {
  const read = readBook(opened);
  if (!read.ok) return read;
  const doc = mended(read.book.doc, read.book.model.sheets.flatMap((s) => s.part ?? []));
  if (doc === read.book.doc) return read;
  const again = readBook({ ok: true, doc });
  return again.ok ? again : read;
}

/** The tool host's date for TODAY and NOW: "2026-11-24". */
const todayOf = (deps: DocSessionDeps): string => deps.clock.now().toISOString().slice(0, 10);

export function sheetCore(deps: DocSessionDeps): SheetCore {
  const receipts = new Map<IdempotencyKey, SheetApplied>();
  const checked = new Map<VersionId, TrustCheck>();
  // The wire input of a call rewritten to the current draft by its base rule, for its refusal's corrected call.
  const resolvedInput = new WeakMap<object, Readonly<Record<string, unknown>>>();
  const armOf = (file: FileId | null): SheetArmSwitches =>
    file === null ? CONTROL_SHEET_ARM : deps.policy.sheetArm(file);
  const opsContext = (view: SheetView, call: SheetCall, firstOp: OpId, draft: number) => {
    const arm = armOf(view.file);
    const onlyAsked = deps.policy.onlyAskedLayout === true;
    const fresh = (key: SheetKey): boolean =>
      !onlyAsked && takesDefault(view.base.model.sheets.find((s) => s.key === key));
    return {
      base: call.batch.base,
      draft: draft as never,
      actor: view.actor,
      firstOp,
      calculator: deps.calculator,
      whose: whoseOf(deps),
      deadlineMs: calcDeadlineOf(deps.policy, CALC_DEADLINES.batchMs),
      today: todayOf(deps),
      trusted: trustedIn(view),
      baseFlag: view.base.model.calc.fullCalcOnLoad,
      classes: arm.classes,
      expectOptional: arm.expect === "optional",
      printDefault: (key: SheetKey) => !view.state.turn.printAsked.has(key) && fresh(key),
      fresh,
      widenText: deps.policy.widenCutText !== false,
      keepWidths: onlyAsked,
      wholeSave: deps.policy.wholeSave === true,
      worksOutMissing: deps.policy.worksOutMissing === true,
      filterTakesRows: deps.policy.filterTakesRows === true,
      writesSpills: deps.policy.writesSpills === true,
    };
  };
  return {
    format: "xlsx",
    writes: SHEET_WRITES,
    covers: SHEET_COVERS,
    finishWithWrites: (file) => armOf(file).finishWithWrites,
    async open(bytes, version, limits) {
      const r = bookMended(openPackage(bytes, limits, ["spreadsheet"]));
      if (!r.ok) return r;
      const { doc, model } = r.book;
      const openMs = (): number => calcDeadlineOf(deps.policy, CALC_DEADLINES.openMs);
      // A whole save reads no formula to anybody: only those it reaches are checked, as it reaches them.
      const all = deps.policy.wholeSave !== true;
      const open = checked.get(version) ?? (all ? await checkAtOpen(doc, model, deps.calculator, openMs(), whoseOf(deps)) : NOT_ASKED);
      checked.set(version, open);
      const state: SheetState = {
        ...r.book,
        open,
        trusted: all
          ? () => Promise.resolve((at) => open.trust.get(keyOf(at)))
          : trustWhenAsked(doc, model, deps.calculator, openMs, whoseOf(deps)),
        engine: new Map(),
        turn: NO_TURN,
        facts: null,
        reverting: [],
      };
      return { ok: true, state };
    },
    save: (state) => savePackage(state.doc),
    closing: (view) => {
      const blanked = withOrphansBlanked(view, deps.limits);
      const state = blanked ?? view.state;
      const doc = bookRecorded(state.doc, state.model);
      // The state as it is was checked already.
      return doc === state.doc ? blanked : { ...state, doc };
    },
    saved: async () => undefined,
    async reopen(next) {
      await packAhead(next.doc);
      const r = readBook(reopenPackage(next.doc, deps.limits));
      if (!r.ok) return r;
      return {
        ok: true,
        state: { ...next, doc: r.book.doc, model: numberedAs(r.book.model, next.model.styles) },
      };
    },
    wire: (tool, raw, file) => wireOf(tool, raw, async () => armOf(await file())),
    parse: (tool, input, view) => parseSheetCall(tool, input, view),
    key: (proposal, call) =>
      call.revert === null
        ? deriveSheetIdempotencyKey(proposal, call.batch)
        : keyOfNormalized(proposal, ["doc.revert", call.batch.base, [...call.revert]]),
    toolOf: (call) => call.tool,
    size: (call) => (call.revert === null ? call.batch.ops.length : 1),
    targets: (call) => call.landed,
    reverts: (call) => call.revert,
    resolve(view, call) {
      const r = resolveCall(view, call, call.input);
      if (r.input !== null) resolvedInput.set(call.input, r.input);
      if (!r.ok) return { ok: false, reason: r.reason };
      return { ok: true, batch: { ...r.call, landed: landedOf(view, r.call) }, notes: r.notes };
    },
    async apply(view, call, ctx, callId) {
      const r = await composeBatch(
        view.state,
        call.batch.ops,
        opsContext(view, call, ctx.firstOp, ctx.draft),
      );
      if (!r.ok) return r;
      const entries: SheetProposalEntry[] = call.batch.ops.map((op, k) => ({
        op: (ctx.firstOp + k) as OpId,
        call: callId,
        source: { sheet: op, base: call.batch.base },
        state: "live",
      }));
      const next: SheetState = {
        ...view.state,
        ...r.next,
        engine: r.engine,
        turn: carried(view.state.turn, r.effect, r.facts.grown, call.batch.ops),
        facts: r.facts,
        reverting: [],
      };
      return { ok: true, next, effect: r.effect, notes: r.facts.notes, entries };
    },
    async verify(before, reopened, effect) {
      const first = verifySheetEffect(before, reopened, effect, reopened.engine)[0];
      return first === undefined ? null : `${first.what} ${first.at ?? ""}`.trim();
    },
    land: (view, after, call, applied, ctx) => landWrite(view, after, call, applied, ctx),
    replay: (view, reverting, ctx) => replaySheet(view, reverting, ctx, opsContext),
    reverted: (view, after, op) => landRevert(view, after, op),
    rebase: (view, theirs, by, ctx) => rebaseSheet(view, theirs, by, ctx, opsContext),
    check: (view) => sheetChecks(view, deps),
    changed: (view) => view.entries.some((e) => e.state === "live"),
    statement: (view, ledger) => (deps.policy.wholeSave === true ? savedStatement(view) : statementOf(view, ledger)),
    claims: (j) => judgeSheetClaim(j),
    claimNotes: (j) => sheetClaimNotes(j),
    netChanges: (view) => sheetNetChanges(view),
    unverified: (view) => sheetUnverified(view),
    refusal: (reason, tool, input) =>
      sheetRefusalFacts(reason, tool, resolvedInput.get(input) ?? input),
    async journal(_proposal, a) {
      receipts.set(a.receipt.key, a.receipt);
    },
    stored: async (key) => receipts.get(key),
  };
}
