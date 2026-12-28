// Word's FormatCore: v1's write path for .docx under the turn kernel. A document's
// identities are its anchor map, kept in the sidecar by version; its base rule is v1's staleSince; its receipts,
// checks, card and claim facts are v1's, read from the reopened draft.
import {
  CONTROL_SWITCHES,
  deriveIdempotencyKey,
  type DocArmSwitches,
  type DocSessionDeps,
  type FormatCore,
  type OpBatch,
  type OpenDocument,
  type Parsed,
  type ProposalEntry,
  type RefusalReason,
  wordAnchorMap,
} from "@agentic-office/contracts";
import { atomText, PARAGRAPH_BREAK } from "@agentic-office/contracts/marks";
import { checkNames, notCheckedText } from "@agentic-office/contracts/results";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import type { AnchorId, AnchorMap, DocOp, DraftRev, FileId, OpId } from "@agentic-office/types";
import {
  AnchorMapMismatch,
  anchorSteps,
  bindAnchors,
  withCellAnchors,
  withWordNames,
} from "../../core/anchors/index.ts";
import { chartBooksFollowed } from "../../core/chart-book/index.ts";
import { byAnchor, differences, NOT_CHECKED, shownStories } from "../../core/checks/index.ts";
import { verifySteps } from "../../core/guard/index.ts";
import { showsMarks } from "../../core/marks/index.ts";
import { openSteps, packageParts, reopenPackage, reopenSteps, savePackage } from "../../core/opc/index.ts";
import { applySteps } from "../../core/ops/index.ts";
import { wordRecorded } from "../../core/own-record.ts";
import { uprightPicture } from "../../core/pictures/upright.ts";
import { viewOf, viewSteps } from "../../core/projection/index.ts";
import { rebase, targetsOf } from "../../core/rebase/index.ts";
import { applyGroups, liveGroups } from "../../core/replay/index.ts";
import { revisionsOf } from "../../core/revisions/registry/index.ts";
import { idFloor } from "../../core/revisions/write/index.ts";
import {
  claimInMatchText,
  hardChecks,
  hardChecksAhead,
  hasChanges,
  judgeClaim,
  markedChanges,
  netChanges,
  statementOf,
} from "./checks.ts";
import { historyOf, landRevert, landWrite } from "./land.ts";
import { lineOf, markedBlocks, quoteIn } from "./lines.ts";
import { ownSince } from "./own-since.ts";
import { renumbered, wordNetChanges } from "./record.ts";
import { refusalFacts } from "./refusal.ts";
import { fresh, type WordState, type WordView } from "./types.ts";

export type WordCore = FormatCore<WordState, OpBatch, AnchorId, "docx">;

/**
 * The earliest change since `base` to a block the batch targets, as a stale_target refusal. With `marks` its text now
 * is the line's, and matchNow the match text that retryFor finds expect's match text in.
 */
function staleSince(
  view: WordView,
  base: DraftRev,
  ops: readonly DocOp[],
  marks: boolean,
): RefusalReason | null {
  const targets = ops.flatMap(targetsOf).filter((a) => !ownSince(view, base, a, ops));
  for (const h of view.history) {
    if (h.draft <= base) continue;
    for (const anchor of targets) {
      const by = h.changed.find((c) => c.target === anchor)?.by;
      if (by === undefined) continue;
      const plain = byAnchor(shownStories(view.state.doc) ?? []).get(anchor)?.text ?? "";
      const now = marks
        ? { textNow: lineOf(markedBlocks(view.state.doc), anchor, plain), matchNow: plain }
        : { textNow: plain };
      return { code: "stale_target", anchor, base, current: view.draft, ...now, by };
    }
  }
  return null;
}

/** Each note reference of a match text as the line spells it: ⟦fn 1⟧ is [^1]; a paragraph break is ¶. */
const notesAsLine = (text: string): string =>
  text.replace(/⟦(?:fn|en) [^\s⟧]+⟧/gu, atomText).replaceAll(PARAGRAPH_BREAK, "¶");

/**
 * A refusal's quotes of the document as the line prints them, when the arm shows marks: the block now
 * and the closest text with their marks, and every quote with a note reference as [^1].
 */
function withLine(view: WordView, reason: RefusalReason, marks: boolean): RefusalReason {
  if (!marks) return reason;
  const quote = (anchor: AnchorId, text: string): string =>
    quoteIn(markedBlocks(view.state.doc), anchor, text);
  const r = reason;
  if (r.code === "would_drop_atom") return { ...r, atoms: r.atoms.map(atomText) };
  if (r.code === "expected_text_mismatch") {
    const c = r.closest;
    return {
      ...r,
      expect: notesAsLine(r.expect),
      blockText: lineOf(markedBlocks(view.state.doc), r.anchor, r.blockText),
      closest: c === null ? null : { ...c, text: quote(r.anchor, c.text) },
    };
  }
  if (r.code === "ambiguous_occurrence") {
    const matches = r.matches.map((m) => ({
      ...m,
      before: notesAsLine(m.before),
      match: notesAsLine(m.match),
      after: notesAsLine(m.after),
    }));
    return { ...r, expect: notesAsLine(r.expect), matches };
  }
  if (r.code === "text_not_found") {
    const c = r.closest;
    const closest = c === null ? null : { ...c, text: quote(c.anchor, c.text) };
    return { ...r, expect: notesAsLine(r.expect), closest };
  }
  if (r.code === "text_matches_several") {
    const candidates = r.candidates.map((c) => ({ ...c, text: notesAsLine(c.text) }));
    return { ...r, expect: notesAsLine(r.expect), candidates };
  }
  return r;
}

/** The base rule: a later base is invalid; an older one is accepted when its targets have not moved since. */
function baseRule(view: WordView, b: OpBatch, marks: boolean): Parsed<OpBatch, "docx"> {
  const { base } = b;
  if (base > view.draft)
    return {
      ok: false,
      reason: {
        code: "invalid_input",
        issues: [
          {
            path: "base",
            problem: `draft ${base} does not exist yet`,
            expected: `the draft number from your latest result, at most ${view.draft}`,
            didYouMean: String(view.draft),
          },
        ],
      },
    };
  if (base === view.draft) return { ok: true, batch: b, notes: [] };
  const stale = staleSince(view, base, b.ops, marks);
  if (stale !== null) return { ok: false, reason: stale };
  const moved = b.ops
    .flatMap(targetsOf)
    .some((a) => view.history.some((h) => h.draft > base && h.changed.some((c) => c.target === a)));
  const note = { note: "older_base_accepted", given: base, current: view.draft } as const;
  return { ok: true, batch: b, notes: [moved ? { ...note, own: true } : note] };
}

/** An own_revision refusal names the live ops of this turn that wrote the revisions, for doc.revert. */
function withOps(view: WordView, reason: RefusalReason): RefusalReason {
  if (reason.code !== "own_revision") return reason;
  const ops = view.entries
    .filter((e) => e.state === "live" && e.revisions.some((k) => reason.revisions.includes(k)))
    .map((e) => e.op);
  return { ...reason, ops };
}

/** The files the operations name as pictures, a photo's pixels upright, as Word draws them as they lie. */
async function imagesOf(
  ops: readonly DocOp[],
  attachments: DocSessionDeps["attachments"],
): Promise<ReadonlyMap<FileId, Uint8Array>> {
  const out = new Map<FileId, Uint8Array>();
  for (const op of ops) {
    const named =
      op.op === "set_picture" ? [op] : op.op === "insert_blocks" ? op.blocks.flatMap((b) => b.picture ?? []) : [];
    for (const file of named.flatMap((p) => [p.image, p.svg])) {
      const read = file === undefined || out.has(file) ? null : await attachments.read(file);
      if (file !== undefined && read !== null) out.set(file, uprightPicture(read.bytes));
    }
  }
  return out;
}

/** A stored map that fits the document, with an anchor for each cell; else null, as of one another ao kept outside. */
function fitting(doc: OpenDocument, map: AnchorMap | undefined): AnchorMap | null {
  if (map === undefined) return null;
  try {
    const whole = withCellAnchors(doc, map);
    bindAnchors(viewOf(doc), whole);
    return whole;
  } catch (e) {
    if (e instanceof AnchorMapMismatch) return null;
    throw e;
  }
}

export function wordCore(deps: DocSessionDeps): WordCore {
  const marks = (view: WordView): boolean => showsMarks({ policy: deps.policy, file: view.file });
  const armOf = (file: FileId | null): DocArmSwitches =>
    file === null ? CONTROL_SWITCHES : deps.policy.docArm(file);
  return {
    format: "docx",
    finishWithWrites: (file) => armOf(file).finishWithWrites,
    writes: ["doc.edit", "doc.revert"],
    covers: {
      checked: checkNames(["package", "honesty", "scope", "round_trip", "claims"]),
      notChecked: NOT_CHECKED.map(notCheckedText),
    },
    async open(bytes, version, max) {
      const opened = await inTurns(openSteps(bytes, max));
      if (!opened.ok) return opened;
      await inTurns(viewSteps(opened.doc));
      const stored = fitting(opened.doc, wordAnchorMap(await deps.sidecar.anchorMap(version)));
      if (stored !== null) return { ok: true, state: fresh({ doc: opened.doc, anchors: stored }) };
      const last = wordAnchorMap(await deps.sidecar.lastAnchors?.());
      const anchors = await inTurns(anchorSteps(opened.doc, last));
      await deps.sidecar.putAnchorMap(version, anchors);
      return { ok: true, state: fresh({ doc: opened.doc, anchors }) };
    },
    save: (state) => savePackage(state.doc.doc),
    closing: ({ base, state }) => {
      const doc = wordRecorded(chartBooksFollowed(base.doc.doc, state.doc.doc));
      if (doc === state.doc.doc) return null;
      // What the save itself writes is declared, as what an edit writes is. A part it left alone is the same object.
      const [was, now] = [state.doc.doc, doc].map((d) => new Map(packageParts(d).map((p) => [p.name, p])));
      const own = [...new Set([...(was?.keys() ?? []), ...(now?.keys() ?? [])])].filter((name) => was?.get(name) !== now?.get(name));
      return { ...state, doc: { ...state.doc, doc }, parts: new Set([...state.parts, ...own]) };
    },
    heldDates: (state, author) =>
      revisionsOf(state.doc.doc).entries.flatMap((e) => (e.author === author ? [e.date] : [])),
    saved: async (version, state) =>
      deps.sidecar.putAnchorMap(version, await inTurns(withWordNames(state.doc.doc, state.doc.anchors))),
    async reopen(next) {
      await giveWay();
      const reopened = await inTurns(reopenSteps(next.doc.doc, deps.limits));
      if (!reopened.ok) return reopened;
      await inTurns(viewSteps(reopened.doc));
      return {
        ok: true,
        state: { ...next, doc: { doc: reopened.doc, anchors: next.doc.anchors } },
      };
    },
    key: (proposal, b) => deriveIdempotencyKey(proposal, b),
    toolOf: (b) => (b.ops[0]?.op === "revert_ops" ? "doc.revert" : "doc.edit"),
    size: (b) => b.ops.length,
    targets: (b) => b.ops.flatMap(targetsOf),
    reverts(b) {
      const op = b.ops[0];
      return op?.op === "revert_ops" ? [...op.ops] : null;
    },
    resolve: (view, b) => baseRule(view, b, marks(view)),
    async apply(view, b, ctx, call) {
      const numbered = b.ops.map((op, k) => ({ op, id: (ctx.firstOp + k) as OpId }));
      // Its new ids are above the turn's base's, which a decision earlier in the turn may have taken out of the draft.
      const floor = idFloor(view.base.doc.doc, ctx.floor);
      const images = await imagesOf(b.ops, deps.attachments);
      const r = await inTurns(applySteps(view.state.doc, numbered, { ...ctx, floor, images }));
      if (!r.outcome.ok) {
        const reason = withOps(view, r.outcome.reason);
        return { ok: false, reason: withLine(view, reason, marks(view)), index: r.outcome.index };
      }
      const entries: ProposalEntry[] = numbered.map((n) => ({
        op: n.id,
        call,
        source: n.op,
        state: "live",
        revisions: r.perOp.get(n.id) ?? [],
        ...(r.decisions.has(n.id) ? { decisions: r.decisions.get(n.id) ?? [] } : {}),
      }));
      const { next, effect, notes } = r.outcome;
      return { ok: true, next: { ...view.state, doc: next }, effect, notes, entries };
    },
    async verify(before, reopened, effect) {
      await giveWay();
      const [first] = await inTurns(verifySteps(before.doc, reopened.doc, effect));
      return first === undefined ? null : `${first.what} ${first.anchor ?? ""}`.trim();
    },
    land: (view, after, batch, applied, ctx) =>
      landWrite(view, after, batch, applied, ctx, marks(view)),
    async replay(view, reverting, ctx) {
      const entries: ProposalEntry[] = view.entries.map((e) =>
        reverting.includes(e.op) ? { ...e, state: "reverted", revisions: [] } : e,
      );
      const images = await imagesOf(entries.map((e) => e.source), deps.attachments);
      const r = applyGroups(view.base.doc, liveGroups(entries), { ...ctx, images });
      if (!r.ok) return { ok: false, failed: r.failed };
      const reopened = reopenPackage(r.state.doc, deps.limits);
      const after = reopened.ok ? { doc: reopened.doc, anchors: r.state.anchors } : null;
      const now = after === null ? null : shownStories(after);
      if (
        after === null ||
        now === null ||
        JSON.stringify(now) !== JSON.stringify(shownStories(r.state))
      )
        return { ok: false, fault: "the replayed draft does not reopen as written" };
      const live = entries.map((e) =>
        e.state === "live"
          ? {
              ...e,
              revisions: r.revisions.get(e.op) ?? e.revisions,
              ...(r.decisions.has(e.op) ? { decisions: r.decisions.get(e.op) ?? [] } : {}),
            }
          : e,
      );
      return { ok: true, state: { ...view.state, doc: after }, entries: live };
    },
    reverted: landRevert,
    async rebase(view, theirs, by, ctx) {
      const images = await imagesOf(view.entries.map((e) => e.source), deps.attachments);
      const out = rebase(theirs.doc, view.base.doc, view.entries, by, { ...ctx, images });
      const changed = differences(
        byAnchor(shownStories(view.base.doc) ?? []),
        byAnchor(shownStories(theirs.doc) ?? []),
      );
      // A block the person changed, or one a displaced op wrote, no longer holds what a receipt declared.
      const gone = new Set<number>(out.displaced.map((d) => d.op));
      const declared = new Map(view.state.declared);
      for (const c of changed) declared.delete(c.anchor);
      for (const h of view.history)
        for (const c of h.changed)
          if (c.by.kind === "your_op" && gone.has(c.by.op)) declared.delete(c.target);
      return {
        state: { ...view.state, doc: out.draft, declared },
        entries: out.entries,
        displaced: out.displaced,
        blocks: changed.map((c) => ({
          anchor: c.anchor,
          change: c.change,
          now: c.after?.text ?? null,
        })),
        history: historyOf(
          new Map(changed.map((c) => [c.anchor, { kind: "person", actor: by }])),
          byAnchor(shownStories(view.state.doc) ?? []),
        ),
      };
    },
    check: async (view) => {
      await inTurns(hardChecksAhead(view, deps));
      return hardChecks(view, deps);
    },
    changed: hasChanges,
    statement: (view, ledger) => statementOf(view, ledger, marks(view)),
    claims: (j) => {
      const first = j.drafts[0]?.view;
      return judgeClaim(first !== undefined && marks(first) ? claimInMatchText(j) : j);
    },
    netChanges: (view) =>
      wordNetChanges(view, netChanges(view), marks(view) ? markedChanges(view) : null),
    alsoChanged: (view) => renumbered(view, new Set(netChanges(view).map((c) => c.anchor))),
    lineText: (view, anchor) => {
      const blocks = markedBlocks(view.state.doc);
      const b = blocks.get(anchor as AnchorId);
      if (b === undefined) return null;
      return marks(view) ? lineOf(blocks, anchor as AnchorId, b.text) : b.text;
    },
    refusal: refusalFacts,
    journal: (proposal, a) =>
      deps.sidecar.appendJournal(proposal, {
        kind: "applied",
        batch: a.batch,
        receipt: a.receipt,
        entries: a.entries,
      }),
    stored: (key) => deps.sidecar.receiptByKey(key),
  };
}
