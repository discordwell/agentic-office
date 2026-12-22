// The slide phase of a deck batch: every slide and `expect` checked against the draft the batch names, the overlaps
// among slide ops refused (overlap.ts), then the ops in phase order: the deck's footers, the masters' new pictures,
// layout changes and new placeholders, then adds and duplicates in list order, and the masters' own pieces changed,
// after the new ones, so none takes the id, and with it the anchor, of a piece the batch deletes; then moves, hides
// and deletes; then docProps/app.xml. Each op runs on the draft the one before left (chain.ts), so a refusal anywhere
// writes nothing. FormatCore runs this after core/deck-write's and core/deck-ops/look's phases and owns the save, the
// reopen and the receipt text.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, SlideOp } from "@agentic-office/types";
import { bindDeckAnchors } from "../../anchors/deck-bind.ts";
import { appPropsSplices } from "../../deck-refs/app-props.ts";
import type { DeckWriteContext } from "../../deck-write/work.ts";
import type { DeckState } from "../../pieces/state.ts";
import { addSlide } from "./add.ts";
import { setBackground } from "./background.ts";
import { SlideChain } from "./chain.ts";
import { deleteSlide } from "./delete.ts";
import { duplicateSlide } from "./duplicate.ts";
import { finish, type SlideOpsOutcome } from "./finish.ts";
import { setFooters } from "./footers.ts";
import { setDrawnPicture } from "./drawn-pictures.ts";
import { setDrawnWords } from "./drawn-words.ts";
import { hideSlide } from "./hide.ts";
import { applyLayout } from "./layout.ts";
import { addMasterPicture, editMasterPiece } from "./master-pieces.ts";
import { moveSlide } from "./move.ts";
import { overlap } from "./overlap.ts";
import { addPlaceholder } from "./placeholder.ts";
import { slideAt } from "./resolve.ts";
import { editSection, sectionLines } from "./sections.ts";

/** A deck call holds up to 400 ops: a deck-wide rename is often more than 100 edits. */
const MAX_OPS = 400;

/** The slide ops' order, as above. */
const PHASE: Readonly<Record<SlideOp["op"], number>> = {
  set_footers: 0,
  add_master_picture: 0,
  apply_layout: 0,
  add_placeholder: 0,
  edit_master_piece: 1,
  set_drawn_picture: 1,
  set_drawn_words: 1,
  add_slide: 1,
  duplicate_slide: 1,
  move_slide: 2,
  set_background: 3,
  hide_slide: 3,
  unhide_slide: 3,
  delete_slide: 4,
  section_start: 5,
  section_rename: 5,
  section_delete: 5,
};

const refused = (reason: RefusalReason, index: number | null): SlideOpsOutcome => ({
  ok: false,
  reason,
  index,
});

/** Every slide an op names, with its `expect`, in the draft the batch names. */
function resolved(
  base: DeckState,
  ops: readonly SlideOp[],
): { reason: RefusalReason; index: number } | null {
  const bound = bindDeckAnchors(base.deck, base.anchors);
  for (const [index, op] of ops.entries()) {
    const named: { anchor: AnchorId; expect: string | null }[] = [];
    if ("slide" in op) named.push({ anchor: op.slide, expect: op.expect });
    if ("after" in op && op.after !== null && op.after !== "start")
      named.push({ anchor: op.after, expect: null });
    for (const n of named) {
      const r = slideAt(bound, n.anchor, n.expect);
      if (!r.ok) return { reason: r.reason, index };
    }
  }
  return null;
}

function run(chain: SlideChain, op: SlideOp, index: number, id: OpId): RefusalReason | null {
  switch (op.op) {
    case "set_footers":
      return setFooters(chain, op, index, id);
    case "add_master_picture":
      return addMasterPicture(chain, op, index);
    case "edit_master_piece":
      return editMasterPiece(chain, op, index);
    case "set_drawn_picture":
      return setDrawnPicture(chain, op, index);
    case "set_drawn_words":
      return setDrawnWords(chain, op, index);
    case "apply_layout":
      return applyLayout(chain, op, index, id);
    case "add_placeholder":
      return addPlaceholder(chain, op, index, id);
    case "add_slide":
      return addSlide(chain, op, id);
    case "duplicate_slide":
      return duplicateSlide(chain, op, id);
    case "move_slide":
      return moveSlide(chain, op, index, id);
    case "set_background":
      return setBackground(chain, op, index, id);
    case "hide_slide":
    case "unhide_slide":
      return hideSlide(chain, op, index, id);
    case "delete_slide":
      return deleteSlide(chain, op, id);
    case "section_start":
    case "section_rename":
    case "section_delete":
      return editSection(chain, op, index, id);
  }
}

/** The sections after the phase when an op named one, and each section the phase left empty. */
function sectionSaid(chain: SlideChain, ops: readonly SlideOp[]): string[] {
  const was = chain.start.deck.sections;
  const now = chain.state.deck.sections;
  if (JSON.stringify(was) === JSON.stringify(now)) return [];
  const named = ops.some(
    (o) => o.op.startsWith("section_") || ("section" in o && o.section !== undefined),
  );
  const empty = now.filter(
    (s) => s.slides.length === 0 && !was.some((w) => w.name === s.name && w.slides.length === 0),
  );
  return [
    ...(named ? sectionLines(chain) : []),
    ...empty.map(
      (s) => `⚑ section "${s.name}" is now empty; {"section":"${s.name}","remove":true} deletes it`,
    ),
  ];
}

/** docProps/app.xml for the deck the phase left: its counts and slide titles. */
function appProps(chain: SlideChain): RefusalReason | null {
  const edits = appPropsSplices(
    chain.state.doc,
    chain.start.deck.slides.map((s) => s.key),
    chain.state.deck,
  );
  if (edits === null) return null;
  const plan = chain.plan();
  for (const s of edits.splices) plan.splice(edits.part, s);
  const s = chain.step(plan);
  return s.ok ? null : s.reason;
}

/**
 * Applies a batch's slide ops to `draft`. Their anchors and `expect` name `base`, the draft the batch names, which is
 * `draft` itself unless earlier phases of the batch wrote it.
 */
export function applySlideOps(
  draft: DeckState,
  ops: readonly SlideOp[],
  ctx: DeckWriteContext,
  base: DeckState = draft,
): SlideOpsOutcome {
  if (ops.length === 0) return refused({ code: "no_change", index: 0, why: "empty_batch" }, null);
  if (ops.length > MAX_OPS)
    return refused(
      { code: "limit_exceeded", limit: "ops_per_call", max: MAX_OPS, got: ops.length },
      null,
    );
  const bad = resolved(base, ops);
  if (bad !== null) return refused(bad.reason, bad.index);
  const clash = overlap(draft, ops);
  if (clash !== null) return refused(clash.reason, clash.index);
  const chain = new SlideChain(draft, ctx);
  const order = ops
    .map((op, index) => ({ op, index }))
    .sort((a, b) => PHASE[a.op.op] - PHASE[b.op.op] || a.index - b.index);
  for (const { op, index } of order) {
    const r = run(chain, op, index, (ctx.firstOp + index) as OpId);
    if (r !== null) return refused(r, index);
  }
  const app = appProps(chain);
  if (app !== null) return refused(app, null);
  chain.said.push(...sectionSaid(chain, ops));
  return finish(chain);
}
