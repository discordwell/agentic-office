// The slide phase's result: the draft it left, and one effect against the draft it began on. Each named unit is checked
// against what its op meant where the op set its line, then declared by its line and look as the draft shows them; the
// slides are checked to stand in the order the ops meant; made anchors carry their slide numbers and labels in the
// draft after, a duplicate's each mapped from its source's; the fit is computed once, against the draft before the
// phase.
import type {
  DeckApplied,
  DeckEffect,
  DeckNote,
  DeclaredDeckUnit,
  FitFact,
  RefusalReason,
} from "@agentic-office/contracts";
import type { AnchorId, PartName, SlideKey } from "@agentic-office/types";
import { bindDeckAnchors } from "../../anchors/deck-bind.ts";
import { titleText } from "../../deck-refs/app-props.ts";
import { fitFacts } from "../../deck-write/fit.ts";
import { unitText } from "../../deck-write/lines.ts";
import { declaredLine, unitLook } from "../../deck-write/unit-look.ts";
import { unitAt } from "../../deck-write/units.ts";
import type { Facts } from "../../deck-write/work.ts";
import type { DeckState } from "../../pieces/state.ts";
import { fault, orderOf, type MadeUnit, type SlideChain } from "./chain.ts";

export type SlideOpsOutcome =
  | {
      readonly ok: true;
      readonly next: DeckState;
      readonly effect: DeckEffect;
      /** The receipt's slide rows: each slide added, copied, moved, deleted, hidden, shown or given a layout. */
      readonly slides: DeckApplied["slides"];
      readonly words: Facts["words"];
      readonly made: readonly MadeUnit[];
      /** "the link on slide 2 to slide 4", "slide 4 from custom show \"Short version\"". */
      readonly removedWith: readonly string[];
      readonly said: readonly string[];
      readonly notes: readonly DeckNote[];
      readonly fit: readonly FitFact[];
      /** Parts the phase added, for the names a replay must take again. */
      readonly newParts: readonly PartName[];
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

const failed = (reason: RefusalReason): SlideOpsOutcome => ({ ok: false, reason, index: null });

function declaredUnits(
  chain: SlideChain,
  live: ReadonlySet<AnchorId>,
): DeclaredDeckUnit[] | RefusalReason {
  const next = chain.state;
  const bound = bindDeckAnchors(next.deck, next.anchors);
  const out: DeclaredDeckUnit[] = [];
  for (const n of chain.named.values()) {
    if (!live.has(n.anchor)) continue;
    const u = unitAt(bound, n.anchor);
    if (!u.ok) return fault(`{${n.anchor}} names nothing in the written draft`);
    const text = declaredLine(next, u.value);
    if (n.want !== undefined && text !== n.want)
      return fault(`{${n.anchor}} shows "${text ?? ""}", the op meant "${n.want}"`);
    out.push({
      op: n.op,
      anchor: n.anchor,
      kind: n.kind,
      text,
      box: n.box,
      look: unitLook(next, u.value),
    });
  }
  return out;
}

function madeUnits(chain: SlideChain, live: ReadonlySet<AnchorId>): MadeUnit[] {
  const next = chain.state;
  const bound = bindDeckAnchors(next.deck, next.anchors);
  const seen = new Set<AnchorId>();
  return chain.made.flatMap((m) => {
    if (!live.has(m.anchor) || seen.has(m.anchor)) return [];
    seen.add(m.anchor);
    const u = unitAt(bound, m.anchor);
    if (!u.ok) return [];
    const slide = u.value.index + 1;
    const label =
      u.value.kind === "slide" ? (titleText(u.value.slide) ?? "") : (unitText(u.value) ?? m.label);
    return [{ ...m, slide, label }];
  });
}

function fitOf(chain: SlideChain, live: ReadonlySet<AnchorId>): FitFact[] {
  const bound = chain.bound();
  const changed = new Map<SlideKey, Set<AnchorId>>();
  for (const a of chain.fitted) {
    const n = live.has(a) ? bound.nodeOf(a) : null;
    if (n === null || (n.kind !== "piece" && n.kind !== "member")) continue;
    changed.set(n.slide, (changed.get(n.slide) ?? new Set()).add(a));
  }
  return fitFacts(chain.start, chain.state, changed, chain.ctx.fonts);
}

export function finish(chain: SlideChain): SlideOpsOutcome {
  const next = chain.state;
  const order = orderOf(next);
  if (order.length !== chain.order.length || order.some((a, i) => a !== chain.order[i]))
    return failed(
      fault(`the slides stand as ${order.join(", ")}, the ops meant ${chain.order.join(", ")}`),
    );
  const live = new Set(next.anchors.entries.map((e) => e.anchor));
  const declared = declaredUnits(chain, live);
  if (!Array.isArray(declared)) return failed(declared);
  const made = madeUnits(chain, live);
  const fit = fitOf(chain, live);
  const first = chain.ctx.firstOp;
  const removed = next.anchors.retired
    .slice(chain.start.anchors.retired.length)
    .map((r) => ({ op: r.byOp ?? first, anchor: r.anchor }));
  const before = orderOf(chain.start);
  const number = (list: readonly AnchorId[], a: AnchorId): number | null => {
    const i = list.indexOf(a);
    return i < 0 ? null : i + 1;
  };
  const slides = chain.rows.map((r) => ({
    ...r,
    number: { before: number(before, r.anchor), after: number(order, r.anchor) },
  }));
  const effect: DeckEffect = {
    format: "pptx",
    declared,
    made: made.map((m) => ({ op: m.op, anchor: m.anchor, kind: m.kind, from: m.from })),
    removed,
    slideOrder: order,
    fit,
    parts: [...chain.parts.values()],
  };
  return {
    ok: true,
    next,
    effect,
    slides,
    words: chain.words,
    made,
    removedWith: chain.removedWith,
    said: chain.said,
    notes: chain.notes,
    fit,
    newParts: chain.newParts,
  };
}
