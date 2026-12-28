// What the elements of a part say that can be counted: ids, markers, names. A draft's count is that of the draft before
// it, less what the elements that are gone said, and what the new ones say: an element whose markup was copied stands
// among the same ones round it, and says the same.
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { earlier, others, TOKEN, type XmlTokens } from "../xml/index.ts";
import { nameElements, type Named } from "./names.ts";

export type Facts = (n: Named, i: number, say: (fact: string) => void) => void;

export interface Tally {
  (n: Named): ReadonlyMap<string, number>;
  steps(n: Named): Steps<ReadonlyMap<string, number>>;
}

/** By part, how many of its elements say each thing that `facts` says of one, which it says by it and what is round it. */
export function tally(facts: Facts): Tally {
  const kept = new WeakMap<XmlTokens, ReadonlyMap<string, number>>();
  const count = function* (into: Map<string, number>, n: Named, from: number, to: number, by: 1 | -1): Steps<void> {
    const say = (fact: string): void => {
      const now = (into.get(fact) ?? 0) + by;
      if (now === 0) into.delete(fact);
      else into.set(fact, now);
    };
    for (let i = from; i < to; i++) {
      if (i % 4096 === 0) yield;
      if (n.t.kind[i] === TOKEN.start || n.t.kind[i] === TOKEN.empty) facts(n, i, say);
    }
  };
  const steps = function* (n: Named): Steps<ReadonlyMap<string, number>> {
    const had = kept.get(n.t);
    if (had !== undefined) return had;
    const from = earlier(n.t, (was) => {
      const counts = kept.get(was);
      return counts === undefined ? undefined : { was, counts };
    });
    const out = new Map(from?.was.counts);
    if (from !== null) {
      const old = nameElements(from.was.was);
      for (const [a, b] of others(from.copied, old.t.count, (c) => c.from)) yield* count(out, old, a, b, -1);
    }
    for (const [a, b] of others(from?.copied ?? [], n.t.count, (c) => c.at)) yield* count(out, n, a, b, 1);
    kept.set(n.t, out);
    return out;
  };
  return Object.assign((n: Named) => kept.get(n.t) ?? atOnce(steps(n)), { steps });
}
