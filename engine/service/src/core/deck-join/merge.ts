// What a join knows while it writes: the three decks, both comparisons, whose words stand where two clash, which
// changes are wanted, and each part of `now` with the edits made to it so far.
import type { PartName } from "@agentic-office/types";
import type { Act, Acts, Place } from "../deck-compare/acts.ts";
import type { Ctx, SideCtx } from "../deck-compare/ctx.ts";
import type { PieceDiff } from "../deck-compare/pieces.ts";
import type { BodyDiff } from "../deck-compare/text.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import { Carried } from "./carried.ts";
import { Carrier, type Known } from "./carry.ts";
import { PartEdit } from "./edit.ts";
import type { TableAt } from "./spans.ts";
import type { Walked } from "./turn.ts";

/** A place that both changed: the act of `theirs`, where it is in `now`, and whose stands. */
export interface Clashed {
  readonly act: Act;
  readonly now: Place | null;
  readonly stands: "now" | "theirs";
  /** The words of new comments for which something stands that the other side took out. */
  readonly comments?: readonly string[];
  /** The other lines of now that it is over. */
  readonly more?: readonly Place[];
  /** What the base, theirs and now have there. */
  readonly texts?: readonly string[];
}

/** What a caller should know of the deck made; `at`: where in now, for what is of one line. */
export interface JoinNote {
  readonly code: string;
  readonly said: string;
  readonly at: Place | null;
}

/**
 * Where something of theirs goes that stands behind the line `a` of the base, now's line `to`, both -1 for the first
 * place: behind what now put in there too, whose own stands first. Where now took out the line after it, what now put
 * in stands for that one, and theirs before it.
 */
export function behindOwn(a: number, to: number, n: { readonly gone: readonly number[]; readonly added: readonly number[] } | null): number {
  if (n === null || n.gone.includes(a + 1)) return to;
  let at = to;
  while (n.added.includes(at + 1)) at++;
  return at;
}

/**
 * Whether `a` stands among the others as theirs has it, as when it was moved here too: the same ones before it. Both lists
 * are of things of the base, by their places in it, in the order that each deck has them.
 */
export function isInPlace(a: number, theirs: readonly number[], now: readonly number[]): boolean {
  const before = (own: readonly number[], other: readonly number[]): number[] => own.slice(0, own.indexOf(a)).filter((x) => other.includes(x));
  const [x, y] = [before(theirs, now), before(now, theirs)];
  return now.includes(a) && x.length === y.length && x.every((k) => y.includes(k));
}
/** The things of the base that pairs lead to, in the order of the other deck. */
export const orderIn = (pairs: Iterable<readonly [number, number]>): number[] => [...pairs].sort((x, y) => x[1] - y[1]).map(([a]) => a);

/** What the acts on whole lines, rows or columns are kept under. */
const linesOf = (l: { readonly gone: readonly number[]; readonly added: readonly number[]; readonly moved?: ReadonlySet<number> }): string[] => [...l.gone.map((n) => `gone ${n}`), ...l.added.map((n) => `added ${n}`), ...[...(l.moved ?? [])].map((n) => `moved ${n}`)];

export class Merge {
  /** What `theirs` made of the base, and what `now` did. */
  readonly t: Walked;
  readonly n: Walked;
  readonly plan: PartPlan;
  readonly carrier: Carrier;
  readonly prefer: "now" | "theirs";
  readonly clashes: Clashed[] = [];
  /** The tables whose rows, columns or joined cells theirs changed, to be looked through once all is written. */
  readonly tables: TableAt[] = [];
  readonly notes: JoinNote[] = [];
  readonly carried: Carried;
  readonly #wanted: (act: Act) => boolean;
  readonly #edits = new Map<PartName, PartEdit>();

  constructor(t: Walked, n: Walked, plan: PartPlan, known: Known, prefer: "now" | "theirs", wanted: (act: Act) => boolean) {
    this.t = t;
    this.n = n;
    this.plan = plan;
    this.prefer = prefer;
    this.#wanted = wanted;
    this.carried = new Carried(this);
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

  /** The act a difference of theirs is part of, where it is wanted. */
  act(node: object, part: string): Act | null {
    const acts: Acts = this.t.acts;
    const act = acts.of(node, part);
    return act !== undefined && this.#wanted(act) ? act : null;
  }

  isWanted(act: Act): boolean {
    return this.#wanted(act);
  }

  /** What theirs did has no place in now, whoever is preferred. An act is told once. */
  lost(act: Act): void {
    if (!this.clashes.some((c) => c.act === act)) this.clashes.push({ act, now: null, stands: "now" });
  }

  #named(node: object, parts: readonly string[]): Act[] {
    return parts.flatMap((p) => this.act(node, p) ?? []);
  }
  actsInBody(b: BodyDiff): Act[] {
    return [...this.#named(b, linesOf(b)), ...b.pairs.flatMap((k) => this.#named(k, ["moved", "text", "format"]))];
  }
  /** Every act that something of a piece's difference is part of. */
  actsIn(d: PieceDiff): Act[] {
    const bodies = [...(d.body === null ? [] : [d.body]), ...(d.table?.cells.map((c) => c.body) ?? [])];
    const named = this.#named.bind(this);
    return [
      ...new Set([
        ...named(d, ["place", "format", "alt", "diagram"]),
        ...(d.chart?.figures ?? []).flatMap((f) => named(f, ["figures"])),
        ...bodies.flatMap((b) => this.actsInBody(b)),
        ...(d.table === null ? [] : [...named(d.table.rows, linesOf(d.table.rows)), ...named(d.table.cols, linesOf(d.table.cols)), ...d.table.cells.flatMap((c) => named(c, ["text", "format", "joined"]))]),
      ]),
    ];
  }

  edit(part: PartName): PartEdit {
    const had = this.#edits.get(part);
    if (had !== undefined) return had;
    const made = new PartEdit(part, this.now.tokens(part));
    this.#edits.set(part, made);
    return made;
  }

  /**
   * Both changed what this act changed: whether theirs is to stand. An act is told once. `wrote`: whose words stand
   * there whatever is preferred, as the other took out what they were written into; `comments`: those that hold it;
   * `more`: the other lines of now it is over; `texts`: what each of the three has there.
   */
  clash(act: Act, now: Place | null, wrote: "now" | "theirs" | null = null, { comments = [], more = [], texts = [] }: { readonly comments?: readonly string[]; readonly more?: readonly Place[]; readonly texts?: readonly string[] } = {}): boolean {
    const stands = wrote ?? this.prefer;
    const others = more.filter((p, k) => [now, ...more.slice(0, k)].every((x) => JSON.stringify(x) !== JSON.stringify(p)));
    if (!this.clashes.some((c) => c.act === act)) this.clashes.push({ act, now, stands, ...(comments.length === 0 ? {} : { comments }), ...(others.length === 0 ? {} : { more: others }), ...(texts.length === 0 ? {} : { texts }) });
    return stands === "theirs";
  }

  /** The edits handed to the plan. */
  finish(): void {
    for (const [part, e] of this.#edits) for (const s of e.splices) this.plan.splice(part, s);
  }
}
