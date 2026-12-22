// A cell cleared or written anew under tracking. The mark of a cell's last paragraph takes no tracked deletion, so of
// several paragraphs gone the last is only emptied, and one paired with the first left two once the changes were
// accepted. The agent's paragraph is paired with the last instead, and those before it are deleted with their marks, as
// Word records a cell cleared by hand.
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { formKey } from "./cell-form.ts";
import { likeness, type CellPlace, type Pair } from "./cells.ts";

/** Whether paragraphs `a` and `b` of the cell are of one style, list and look, their first words too. */
function alike(p: CellPlace, a: number, b: number): boolean {
  const key = (k: number): string => {
    const face = p.view.base.faces?.get(p.ids[k] as AnchorId)?.own ?? null;
    const first = p.base[k]?.find((t) => t.t === "text");
    const words = first?.t === "text" ? [first.marks, first.look ?? null] : [];
    return JSON.stringify([formKey(p.forms.base[k] ?? null), p.looks.base[k] ?? [], face, words]);
  };
  return key(a) === key(b);
}

/**
 * The pairs, with a last pair the paragraphs after which all go made one with the cell's last paragraph: under
 * tracking, where the agent's paragraph keeps no word of its own and names no {anchor}, and is empty or would look the
 * same there. `text`: whether a base part is a paragraph.
 */
export function pairedLast(
  p: CellPlace,
  pairs: readonly Pair[],
  text: (b: number) => boolean,
): readonly Pair[] {
  const k = pairs.findLastIndex((x) => x.n !== null);
  const { b = null, n = null } = pairs[k] ?? {};
  const after = pairs.slice(k + 1).flatMap((x) => (x.b === null ? [] : [x.b]));
  const last = after.at(-1);
  if (p.view.tracked !== true || b === null || n === null || last === undefined) return pairs;
  const [was, now] = [tokensMatchText(p.base[b] ?? []), tokensMatchText(p.now[n] ?? [])];
  const kept = (p.nowIds[n] ?? null) !== null || likeness(was, now) > 0 || was === now;
  if (kept || ![b, ...after].every(text) || (now !== "" && !alike(p, b, last))) return pairs;
  const gone = [b, ...after.slice(0, -1)].map((x) => ({ b: x, n: null }));
  return [...pairs.slice(0, k), ...gone, { b: last, n }];
}
