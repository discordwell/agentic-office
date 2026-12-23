// The slide phase's working state: each op is one or more steps on the draft the step before left, each step a plan
// of package edits built, the model read back and the anchors inherited; a step of words is core/deck-write's own
// batch on that draft. The chain gathers every step's parts, units, anchors and facts into one effect against the
// draft the phase began on, which is what verifyDeckEffect holds the saved draft to.
import type { DeckNote, RefusalReason } from "@agentic-office/contracts";
import type {
  AnchorId,
  Box,
  DeckNodeKind,
  OpId,
  PartName,
  SlideKey,
} from "@agentic-office/types";
import { AnchorMapMismatch } from "../../anchors/bind.ts";
import { bindDeckAnchors, type BoundDeck } from "../../anchors/deck-bind.ts";
import { inheritDeckAnchors, type DeckAnchorEdits } from "../../anchors/deck-inherit.ts";
import { applyDeckWrites, type DeckTextOp } from "../../deck-write/apply.ts";
import { PartPlan } from "../../deck-write/parts.ts";
import type { DeckWriteContext, Facts } from "../../deck-write/work.ts";
import { packagePart, partKey } from "../../opc/index.ts";
import type { DeckState } from "../../pieces/state.ts";
import { readDeck, type DeckModel } from "../../pml/index.ts";

export const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

export type SlideChange =
  | "added"
  | "duplicated"
  | "moved"
  | "deleted"
  | "hidden"
  | "unhidden"
  | "relayout";
export type MadeUnit = Facts["made"][number];

/** A unit a step wrote, with its line as the op meant it where the op sets one. */
export interface Named {
  readonly op: OpId;
  readonly anchor: AnchorId;
  readonly kind: DeckNodeKind;
  readonly box: Box | null;
  readonly want?: string;
}

const NO_ANCHOR_EDITS: DeckAnchorEdits = { moved: [], made: [], slides: [], removed: [] };

export class SlideChain {
  state: DeckState;
  readonly start: DeckState;
  readonly ctx: DeckWriteContext;
  readonly parts: Map<string, PartName> = new Map();
  readonly named: Map<AnchorId, Named> = new Map();
  readonly made: MadeUnit[] = [];
  /** Pieces whose fit the result reports. */
  readonly fitted: Set<AnchorId> = new Set();
  readonly words: Facts["words"][number][] = [];
  readonly notes: DeckNote[] = [];
  readonly said: string[] = [];
  readonly removedWith: string[] = [];
  readonly rows: { op: OpId; anchor: AnchorId; change: SlideChange }[] = [];
  readonly newParts: PartName[] = [];
  /** The slide order the ops meant, by anchor. */
  order: AnchorId[];
  /** The same as it was, by which a person knows the slides. */
  readonly #first: readonly AnchorId[];
  /** The slides added after each `after`, so a second add after one slide lands after the first. */
  readonly landed: Map<string, AnchorId> = new Map();

  constructor(draft: DeckState, ctx: DeckWriteContext) {
    this.state = draft;
    this.start = draft;
    this.ctx = ctx;
    this.order = orderOf(draft);
    this.#first = this.order;
  }

  /** The number that the slide with this number in the draft had before; its own for a new one. */
  before(number: number): number {
    const anchor = orderOf(this.state)[number - 1];
    const at = anchor === undefined ? -1 : this.#first.indexOf(anchor);
    return at === -1 ? number : at + 1;
  }

  bound(): BoundDeck {
    return bindDeckAnchors(this.state.deck, this.state.anchors);
  }

  /** Part names the proposal and this phase used. */
  used(): Set<string> {
    return new Set([...this.ctx.usedParts, ...this.newParts]);
  }

  plan(): PartPlan {
    return new PartPlan(this.state.doc);
  }

  /** A plan built into the next draft; null, or why it cannot be. `unreached`: parts it took because nothing uses them. */
  step(
    plan: PartPlan,
    edits: (deck: DeckModel) => DeckAnchorEdits = () => NO_ANCHOR_EDITS,
  ):
    | { readonly ok: true; readonly unreached: readonly PartName[] }
    | { readonly ok: false; readonly reason: RefusalReason } {
    const built = plan.build();
    if (!built.ok)
      return {
        ok: false,
        reason: fault(`package: ${built.refusal.reason} ${built.refusal.detail}`),
      };
    const read = readDeck(built.doc);
    if (!read.ok)
      return {
        ok: false,
        reason: fault(`the model read back: ${read.refusal.reason} ${read.refusal.detail}`),
      };
    let anchors: DeckState["anchors"];
    try {
      anchors = inheritDeckAnchors(this.state.anchors, edits(read.model), this.ctx.draft);
      bindDeckAnchors(read.model, anchors);
    } catch (e) {
      if (e instanceof AnchorMapMismatch)
        return { ok: false, reason: fault(`anchors: ${e.message}`) };
      throw e;
    }
    for (const p of built.parts) {
      this.parts.set(partKey(p), p);
      if (packagePart(this.state.doc, p) === undefined && packagePart(built.doc, p) !== undefined)
        this.newParts.push(p);
    }
    this.state = { doc: built.doc, deck: read.model, anchors };
    return { ok: true, unreached: built.unreached };
  }

  /** core/deck-write's batch on the draft now, its every unit, anchor and fact the op `op`'s. */
  write(ops: readonly DeckTextOp[], op: OpId): RefusalReason | null {
    const out = applyDeckWrites(this.state, ops, {
      ...this.ctx,
      firstOp: op,
      usedParts: this.used(),
    });
    if (!out.ok) return out.reason;
    for (const p of out.effect.parts) this.parts.set(partKey(p), p);
    this.newParts.push(...out.newParts);
    for (const d of out.effect.declared)
      this.named.set(d.anchor, { op, anchor: d.anchor, kind: d.kind, box: d.box });
    this.made.push(...out.made.map((m) => ({ ...m, op })));
    this.words.push(...out.words.map((x) => ({ ...x, op })));
    for (const f of out.fit) this.fitted.add(f.anchor);
    this.notes.push(...out.notes);
    this.said.push(...out.said);
    this.removedWith.push(...out.removedWith);
    this.state = out.next;
    return null;
  }

  name(n: Named): void {
    this.named.set(n.anchor, { ...this.named.get(n.anchor), ...n });
  }

  row(op: OpId, anchor: AnchorId, change: SlideChange): void {
    this.rows.push({ op, anchor, change });
  }

  slideAnchor(key: SlideKey): AnchorId | null {
    return this.bound().anchorOf(key, "slide", []);
  }

  /** Every piece of a slide the phase made or gave a new layout reports its fit: each box is new to its place. */
  fitAll(key: SlideKey): void {
    for (const e of this.state.anchors.entries)
      if (e.slide === key && (e.kind === "piece" || e.kind === "member")) this.fitted.add(e.anchor);
  }
}

/** The draft's slides by anchor, in presentation order. */
export function orderOf(s: DeckState): AnchorId[] {
  const bound = bindDeckAnchors(s.deck, s.anchors);
  return s.deck.slides.flatMap((x) => bound.anchorOf(x.key, "slide", []) ?? []);
}
