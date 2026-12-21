// Tab stops (ECMA-376 17.3.1.37, 17.3.1.38): a paragraph has its style chain's and its own. One of its own at a
// position a style has a stop replaces it, and one marked clear takes it off.
import { attr, child, children, intAttr, type Named } from "../wml/names.ts";

/** One w:tab of a w:tabs, `pos` in twentieths of a point; `val` "clear" takes the stop there off. */
export interface Stop {
  readonly pos: number;
  readonly val: string;
}

/** The w:tabs of a w:pPr, as written; none for a pPr of -1. */
export function readStops(n: Named, pPr: number): Stop[] {
  const tabs = pPr < 0 ? -1 : child(n, pPr, "w:tabs");
  return (tabs < 0 ? [] : children(n, tabs)).flatMap((t) => {
    const pos = n.name[t] === "w:tab" ? intAttr(n, t, "w", "pos") : null;
    return pos === null ? [] : [{ pos, val: attr(n, t, "w", "val") ?? "left" }];
  });
}

/** The stops left of `under` once `own` is laid over them, from the left. */
export function stopsOver(under: readonly Stop[], own: readonly Stop[]): Stop[] {
  const at = new Map(under.map((s) => [s.pos, s] as const));
  for (const s of own)
    if (s.val === "clear") at.delete(s.pos);
    else at.set(s.pos, s);
  return [...at.values()].sort((a, b) => a.pos - b.pos);
}
