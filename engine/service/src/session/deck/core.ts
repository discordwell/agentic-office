// The deck's FormatCore: core/deck-write's, core/deck-ops/look's and core/deck-ops/slides' phases composed under the
// turn kernel, verified on the reopened bytes by the effect guard, and read back into a receipt in the person's words.
// A version's anchors are kept in the sidecar beside it. Receipts are kept by key for the session, as the workbook's
// are: the sidecar's journal types no deck entry.
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  deriveDeckIdempotencyKey,
  keyOfNormalized,
  type DeckApplied,
  type DeckProposalEntry,
  type DocSessionDeps,
  type FormatCore,
} from "@agentic-office/contracts";
import type { AnchorId, FileId, IdempotencyKey, OpId } from "@agentic-office/types";
import { AnchorMapMismatch } from "../../core/anchors/bind.ts";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { deckAnchors, withDeckNames } from "../../core/anchors/deck-names.ts";
import { chartBooksFollowed } from "../../core/chart-book/index.ts";
import { verifyDeckEffect } from "../../core/deck-write/index.ts";
import { readLike, type LikeDeck } from "../../core/forms/index.ts";
import { openPackage, reopenPackage, savePackage } from "../../core/opc/index.ts";
import { deckRecorded } from "../../core/own-record.ts";
import { readDeck } from "../../core/pml/index.ts";
import { composeBatch, phaseSorted } from "./apply.ts";
import { deckChecks, deckStatement, DECK_COVERS } from "./checks.ts";
import { deckNetChanges, judgeDeckClaim } from "./claims.ts";
import { deckUnverified } from "./fix.ts";
import { landDeckRevert, landDeckWrite, slideOrderOf } from "./land.ts";
import { parseDeckCall } from "./parse.ts";
import { factsOf } from "./receipt.ts";
import { anchorsIn, classTargets, deckRefusalFacts } from "./refusal.ts";
import { rebaseDeck, replayDeck } from "./replay.ts";
import { resolveDeck } from "./resolve.ts";
import { lastDeckMap, storedDeckMap, storeDeckMap } from "./store.ts";
import { NO_DECK_TURN, turnWith, type DeckCall, type DeckDraft, type DeckView } from "./types.ts";
import { unitWords } from "./anchors.ts";
import { Shown } from "./views.ts";
import { deckWire, type DeckSwitches } from "./wire.ts";

export type DeckCore = FormatCore<DeckDraft, DeckCall, string, "pptx">;

/** The write tools whose refusals open in the ledger and whose lost answers stay unknown until resent. */
export const DECK_WRITES: readonly string[] = [
  "doc.edit",
  "doc.insert",
  "doc.delete",
  "doc.format",
  "deck.bullets",
  "deck.place",
  "deck.slides",
  "deck.table",
  "deck.shapes",
  "deck.picture",
  "deck.style",
  "deck.chart",
  "doc.revert",
];

function readOpen(opened: ReturnType<typeof openPackage>) {
  if (!opened.ok) return opened;
  const read = readDeck(opened.doc);
  if (!read.ok) return { ok: false as const, refusal: read.refusal };
  return { ok: true as const, doc: opened.doc, deck: read.model };
}

/** A stored map that fits the deck, else null. */
function fitting(
  deck: DeckDraft["deck"],
  map: DeckDraft["anchors"] | undefined,
): DeckDraft["anchors"] | null {
  if (map === undefined) return null;
  try {
    bindDeckAnchors(deck, map);
    return map;
  } catch (e) {
    if (e instanceof AnchorMapMismatch) return null;
    throw e;
  }
}

export function deckCore(deps: DocSessionDeps): DeckCore {
  const receipts = new Map<IdempotencyKey, DeckApplied>();
  // The draft each parsed input was read against, so a refusal's corrected call names pieces by their labels there.
  const readAt = new WeakMap<object, DeckDraft>();
  // The ops each replayed draft leaves out, so the revert's receipt names them.
  const reverted = new WeakMap<DeckDraft, readonly OpId[]>();
  const switches = (file: FileId | null): DeckSwitches =>
    file === null
      ? { view: CONTROL_DECK_VIEW, arm: CONTROL_DECK_ARM }
      : { view: deps.policy.deckView(file), arm: deps.policy.deckArm(file), ...(deps.policy.onlyAsked === undefined ? {} : { onlyAsked: deps.policy.onlyAsked }) };
  let like: LikeDeck | null | undefined;
  const applyDeps = {
    fonts: deps.fonts,
    attachments: deps.attachments,
    ...(deps.policy.onlyAsked === undefined ? {} : { onlyAsked: deps.policy.onlyAsked }),
    ...(deps.policy.literalText === true ? ({ literal: true } as const) : {}),
    like: () => {
      if (like === undefined) {
        const bytes = deps.policy.deckLike?.() ?? null;
        like = bytes === null ? null : readLike(bytes);
      }
      return like;
    },
  };
  const classesOf = (view: DeckView): boolean => switches(view.file).view.classes;
  return {
    format: "pptx",
    writes: DECK_WRITES,
    covers: DECK_COVERS,
    finishWithWrites: (file) => switches(file).arm.finishWithWrites,
    async open(bytes, version, limits) {
      const r = readOpen(openPackage(bytes, limits, ["presentation"]));
      if (!r.ok) return r;
      const stored = fitting(r.deck, await storedDeckMap(deps.sidecar, version));
      const anchors = stored ?? deckAnchors(r.deck, await lastDeckMap(deps.sidecar));
      if (stored === null) await storeDeckMap(deps.sidecar, version, anchors);
      const state: DeckDraft = {
        doc: r.doc,
        deck: r.deck,
        anchors,
        facts: null,
        used: new Set(),
        turn: NO_DECK_TURN,
      };
      return { ok: true, state };
    },
    save: (state) => savePackage(state.doc),
    closing: ({ base, state }) => {
      const doc = deckRecorded(chartBooksFollowed(base.doc, state.doc), state.deck);
      return doc === state.doc ? null : { ...state, doc };
    },
    saved(version, { deck, anchors }) {
      const fits = fitting(deck, anchors) !== null;
      return storeDeckMap(deps.sidecar, version, fits ? withDeckNames(deck, anchors) : anchors);
    },
    async reopen(next) {
      const r = readOpen(reopenPackage(next.doc, deps.limits));
      if (!r.ok) return r;
      return { ok: true, state: { ...next, doc: r.doc, deck: r.deck } };
    },
    wire: (tool, raw, file) => deckWire(tool, raw, async () => switches(await file())),
    parse(tool, input, view) {
      readAt.set(input, view.state);
      return parseDeckCall(tool, input, view, deps.attachments);
    },
    key: (proposal, call) =>
      call.revert === null
        ? deriveDeckIdempotencyKey(proposal, call.batch)
        : keyOfNormalized(proposal, ["doc.revert", call.batch.base, [...call.revert]]),
    toolOf: (call) => call.tool,
    size: (call) => (call.revert === null ? call.batch.ops.length : 1),
    targets: (call) => {
      const out = new Set<string>();
      anchorsIn(call.input, out);
      for (const c of classTargets(call.input)) out.add(c);
      for (const n of call.revert ?? []) out.add(`op:${n}`);
      return [...out];
    },
    reverts: (call) => call.revert,
    resolve: (view, call) => resolveDeck(view, call),
    async apply(view, call, ctx, callId) {
      const ops = phaseSorted(call.batch.ops).map((x, k) => ({
        ...x,
        id: (ctx.firstOp + k) as OpId,
      }));
      const r = await composeBatch(
        view.state,
        ops,
        {
          base: call.batch.base,
          draft: ctx.draft,
          proposal: ctx.proposal,
          firstOp: ctx.firstOp,
          classes: classesOf(view),
          usedParts: view.state.used,
          fonts: deps.fonts,
        },
        applyDeps,
      );
      if (!r.ok) return r;
      const facts = factsOf({
        start: view.state,
        composed: r.value,
        ops,
        switches: switches(view.file).view,
        fonts: deps.fonts,
      });
      const used = new Set([...view.state.used, ...r.value.runs.flatMap((x) => x.newParts)]);
      const next: DeckDraft = {
        ...r.value.next,
        facts,
        used,
        turn: turnWith(view.state.turn, facts),
      };
      const entries: DeckProposalEntry[] = ops.map((n) => ({
        op: n.id,
        call: callId,
        source: { deck: n.op, base: call.batch.base },
        state: "live",
      }));
      return { ok: true, next, effect: r.value.effect, notes: facts.notes, entries };
    },
    async verify(before, reopened, effect) {
      const first = verifyDeckEffect(before, reopened, effect, deps.fonts)[0];
      return first === undefined
        ? null
        : `${first.what} ${first.anchor ?? ""}: ${first.detail}`.trim();
    },
    land: (_view, after, _call, applied) => landDeckWrite(after, applied),
    async replay(view, reverting, ctx) {
      const r = await replayDeck(view.base, view.entries, reverting, {
        ctx,
        deps: applyDeps,
        classes: classesOf(view),
      });
      if (!r.ok) return r;
      const state: DeckDraft = { ...r.state, turn: view.state.turn };
      reverted.set(state, reverting);
      return { ok: true, state, entries: r.entries };
    },
    reverted: (view, after, op) =>
      landDeckRevert({
        view,
        after,
        op,
        reverting: reverted.get(after) ?? [],
        switches: switches(view.file).view,
        fonts: deps.fonts,
      }),
    async rebase(view, theirs, by, ctx) {
      const r = await rebaseDeck(view, theirs, by, {
        ctx,
        deps: applyDeps,
        classes: classesOf(view),
      });
      return {
        state: { ...r.state, turn: view.state.turn },
        entries: r.entries,
        displaced: r.displaced,
        blocks: r.blocks,
        history: {
          changed: r.blocks.map((b) => ({
            target: b.anchor as string,
            by: { kind: "person" as const, actor: by },
          })),
          coordinates: null,
          slideOrder: slideOrderOf(r.state),
        },
      };
    },
    check: (view) => deckChecks(view, deps),
    changed: (view) => view.entries.some((e) => e.state === "live"),
    statement: (view, ledger) => deckStatement(view, ledger, deps),
    claims: (j) =>
      judgeDeckClaim(j, {
        fonts: deps.fonts,
        flags: (v) => switches(v.file).view.geometry === "flags",
      }),
    netChanges: (view) => deckNetChanges(view),
    unverified: (view) => deckUnverified(view, deps.fonts),
    lineText(view, anchor) {
      const a = view.state.anchors.entries.find((e) => e.anchor === anchor)?.anchor;
      return a === undefined
        ? null
        : new Shown(view.state, switches(view.file).view, deps.fonts).words(a);
    },
    refusal: (reason, tool, input) => {
      const state = readAt.get(input);
      return deckRefusalFacts(reason, tool, input, (a) =>
        state === undefined ? "" : unitWords(state, a as AnchorId),
      );
    },
    async journal(_proposal, a) {
      receipts.set(a.receipt.key, a.receipt);
    },
    stored: async (key) => receipts.get(key),
  };
}
