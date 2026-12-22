// How a piece's words are set, as its line asks it (para-looks.ts): each fact typed is set on every paragraph of the
// piece, one its line had and has no more goes off it, and its layout's holds again.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import type { PieceCtx } from "./diff-piece.ts";
import { lookOff } from "./own-looks.ts";
import { asksPara, PARA_KEYS, paraFact, samePara } from "./para-looks.ts";
import { isEmpty } from "./placeholder-form.ts";

export function paraChanges(
  c: PieceCtx,
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  return PARA_KEYS.flatMap((k) => {
    const [was, is] = [paraFact(base.facts, k), paraFact(now.facts, k)];
    if (is === undefined) return lookOff(c, a, at, base, now, k);
    if (was !== undefined && samePara(k, was, is)) return [];
    const ask = asksPara(k, is);
    if (typeof ask === "string" || (isEmpty(base) && isEmpty(now))) {
      const why = typeof ask === "string" ? ask : `{${a}} is empty, and ${q(is)} has no words to set: write the words with it`;
      problems.push({ at, why });
      return [];
    }
    const op = { set: ask.set, targets: [{ anchor: a, expect: c.names.get(a) ?? "" }], departure: true };
    return [change(at, `{${a}} ${ask.what}`, "deck.style", op, [a], c.slide)];
  });
}
