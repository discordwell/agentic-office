// What a join knows while it writes: the three decks, both comparisons, whose words stand where two clash, which
// changes are wanted, and each part of `now` with the edits made to it so far.
import type { PartName } from "@agentic-office/types";
import type { Act, Acts, Place } from "../deck-compare/acts.ts";
import type { Ctx, SideCtx } from "../deck-compare/ctx.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import { Carrier, type Known } from "./carry.ts";
import { PartEdit } from "./edit.ts";
import type { Walked } from "./turn.ts";

/** A place that both changed: the act of `theirs`, where it is in `now`, and whose stands. */
export interface Clashed {
  readonly act: Act;
  readonly now: Place | null;
  readonly stands: "now" | "theirs";
}

export class Merge {
  /** What `theirs` made of the base, and what `now` did. */
  readonly t: Walked;
  readonly n: Walked;
  readonly plan: PartPlan;
  readonly carrier: Carrier;
  readonly prefer: "now" | "theirs";
  readonly clashes: Clashed[] = [];
  readonly notes: { readonly code: string; readonly said: string }[] = [];
  readonly #wanted: (act: Act) => boolean;
  readonly #edits = new Map<PartName, PartEdit>();

  constructor(t: Walked, n: Walked, plan: PartPlan, known: Known, prefer: "now" | "theirs", wanted: (act: Act) => boolean) {
    this.t = t;
    this.n = n;
    this.plan = plan;
    this.prefer = prefer;
    this.#wanted = wanted;
    this.carrier = new Carrier(t.diff.ctx.b.s, n.diff.ctx.b.s, plan, known);
  }

  get theirs(): SideCtx {
    return this.t.diff.ctx.b;
  }
  get now(): SideCtx {
    return this.n.diff.ctx.b;
  }
  /** The comparison of base and theirs, whose rule says what a person changed. */
  get rule(): Ctx {
    return this.t.diff.ctx;
  }

  #one: Act | null = null;
  /** Every difference that `write` meets is part of this one act, as all of a layout's are. */
  within(act: Act, write: () => void): void {
    this.#one = act;
    write();
    this.#one = null;
  }

  /** The act a difference of theirs is part of, where it is wanted. */
  act(node: object, part: string): Act | null {
    if (this.#one !== null) return this.#one;
    const acts: Acts = this.t.acts;
    const act = acts.of(node, part);
    return act !== undefined && this.#wanted(act) ? act : null;
  }

  edit(part: PartName): PartEdit {
    const had = this.#edits.get(part);
    if (had !== undefined) return had;
    const made = new PartEdit(part, this.now.tokens(part));
    this.#edits.set(part, made);
    return made;
  }

  /** Both changed what this act changed: whether theirs is to stand. An act is told once. */
  clash(act: Act, now: Place | null): boolean {
    if (!this.clashes.some((c) => c.act === act)) this.clashes.push({ act, now, stands: this.prefer });
    return this.prefer === "theirs";
  }

  /** The edits handed to the plan. */
  finish(): void {
    for (const [part, e] of this.#edits) for (const s of e.splices) this.plan.splice(part, s);
  }
}
