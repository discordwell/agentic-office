// The deck's base rule: anchors do not move, so a write at an older base applies when the units it names with expect
// have not changed since, or only the turn's own writes changed them and every quote of them still holds. Another op's
// or the person's change is stale_target with the unit's text now; a unit deleted since is left to the apply, which
// refuses it as anchor_not_found with its fate. pa-text's slide numbers are the base's, mapped to the draft's through
// each draft's slide order.
import { foldMap } from "@agentic-office/contracts/fold";
import type { DeckNote, Parsed, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DeckOp, DraftRev, SlideOp, StyleOp } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { signed } from "../../core/deck-write/expect.ts";
import { quotableWords, unitWords } from "./anchors.ts";
import type { DeckCall, DeckView } from "./types.ts";

interface Named {
  readonly anchor: AnchorId;
  /** The quotes the op sends of the unit; none for a place it lands at. */
  readonly quotes: readonly string[];
}

const pair = (anchor: AnchorId, expect: string | undefined): Named => ({
  anchor,
  quotes: expect === undefined || expect === "" ? [] : [expect],
});

/** The units an op names, each with its quotes. */
export function namedBy(op: DeckOp): Named[] {
  if (op.op === "replace_words") return op.anchor === null ? [] : [pair(op.anchor, op.expect)];
  if (op.op === "deck_format_runs") return [pair(op.anchor, op.expect)];
  if (
    op.op === "insert_paragraphs" ||
    op.op === "add_table" ||
    op.op === "add_shapes" ||
    op.op === "add_picture" ||
    op.op === "add_drawing"
  )
    return [pair(op.anchor, undefined)];
  if (op.op === "connect") {
    const own = op.connector === null ? [] : [pair(op.connector.anchor, op.connector.expect)];
    return [...own, ...[op.from, op.to].flatMap((e) => (e === null ? [] : [pair(e.anchor, undefined)]))];
  }
  if (op.op === "edit_table") return [pair(op.anchor, op.expect)];
  if (op.op === "delete_units" || op.op === "place" || op.op === "replace_picture")
    return op.targets.map((t) => pair(t.anchor, t.expect));
  if (op.op === "set_level" || op.op === "move_bullets")
    return op.items.map((t) => pair(t.anchor, t.expect));
  if (op.op === "chart_data" || op.op === "chart_look") return [pair(op.anchor, op.expect)];
  if (op.op === "add_chart") return [pair(op.slide, undefined)];
  return lookOrSlideNamed(op);
}

function lookOrSlideNamed(op: Extract<DeckOp, StyleOp | SlideOp>): Named[] {
  switch (op.op) {
    case "set_look":
      return op.targets.flatMap((t) => ("anchor" in t ? [pair(t.anchor, t.expect)] : []));
    case "match":
      return op.scope === "deck" ? [] : op.scope.map((a) => pair(a, undefined));
    case "set_theme":
    case "set_file":
    case "set_footers":
    case "add_master_picture":
    case "edit_master_piece":
    case "set_drawn_picture":
    case "set_drawn_words":
    case "add_slide":
    case "section_rename":
    case "section_delete":
      return [];
    case "section_start":
    case "duplicate_slide":
    case "move_slide":
    case "delete_slide":
    case "set_background":
    case "hide_slide":
    case "unhide_slide":
    case "apply_layout":
    case "add_placeholder":
      return [pair(op.slide, op.expect)];
  }
}

/** The slide anchors in order in draft `draft`: the base's own for draft 0. */
export function slideOrderAt(view: DeckView, draft: DraftRev): readonly AnchorId[] | null {
  if (draft === 0)
    return view.base.anchors.entries.filter((e) => e.kind === "slide").map((e) => e.anchor);
  return view.history.find((h) => h.draft === draft)?.slideOrder ?? null;
}

const badBase = (base: DraftRev, now: DraftRev): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: "base",
      problem: `draft ${base} does not exist yet`,
      expected: `the draft number from your latest result, at most ${now}`,
      didYouMean: String(now),
    },
  ],
});

/** pa-text: a slide number of draft base as the draft's own number. */
function mappedSlides(view: DeckView, call: DeckCall): DeckCall | RefusalReason {
  const { base } = call.batch;
  if (
    base === view.draft ||
    !call.batch.ops.some((o) => o.op === "replace_words" && o.slide !== undefined)
  )
    return call;
  const then = slideOrderAt(view, base) ?? [];
  const now = slideOrderAt(view, view.draft) ?? [];
  const ops: DeckOp[] = [];
  for (const [i, o] of call.batch.ops.entries()) {
    if (o.op !== "replace_words" || o.slide === undefined) {
      ops.push(o);
      continue;
    }
    const at = now.indexOf(then[o.slide - 1] ?? ("" as AnchorId));
    if (at < 0)
      return {
        code: "invalid_input",
        issues: [
          {
            path: `edits[${i}].slide`,
            problem: `slide ${o.slide} of draft ${base} is not in draft ${view.draft}`,
            expected: "a slide number from your latest result",
            didYouMean: null,
          },
        ],
      };
    ops.push({ ...o, slide: at + 1 });
  }
  return { ...call, batch: { ...call.batch, ops } };
}

export function resolveDeck(view: DeckView, call: DeckCall): Parsed<DeckCall, "pptx"> {
  const { base } = call.batch;
  if (base > view.draft) return { ok: false, reason: badBase(base, view.draft) };
  if (base === view.draft || call.revert !== null) return { ok: true, batch: call, notes: [] };
  const mapped = mappedSlides(view, call);
  if ("code" in mapped) return { ok: false, reason: mapped };
  let own = false;
  const bound = bindDeckAnchors(view.state.deck, view.state.anchors);
  for (const n of mapped.batch.ops.flatMap(namedBy)) {
    const changes = view.history
      .filter((h) => h.draft > base)
      .flatMap((h) => h.changed.filter((c) => c.target === n.anchor));
    if (changes.length === 0 || bound.nodeOf(n.anchor) === null) continue;
    const folded = foldMap(signed(quotableWords(view.state, n.anchor))).folded;
    const holds = n.quotes.every((q) => folded.includes(foldMap(signed(q)).folded));
    const last = changes.at(-1);
    if (changes.every((c) => c.by.kind === "your_op") && holds) {
      own = true;
      continue;
    }
    if (last === undefined) continue;
    return {
      ok: false,
      reason: {
        code: "stale_target",
        anchor: n.anchor,
        base,
        current: view.draft,
        textNow: unitWords(view.state, n.anchor),
        by: last.by,
      },
    };
  }
  const note: DeckNote = {
    note: "older_base_accepted",
    given: base,
    current: view.draft,
    ...(own ? { own: true } : {}),
  };
  return { ok: true, batch: mapped, notes: [note] };
}
