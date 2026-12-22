// The units a batch declares to the effect guard. Each is first checked against the draft the batch wrote: it holds
// the text, level, span marks and span colour its op meant, or the batch is a core fault. It is then declared by its
// line as the projection prints it, level, bullet, marks and coloured spans included, and by its look as the class
// compares it, which the saved draft must show again.
import type { DeclaredDeckUnit, InlineToken } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import type { DeckState } from "../pieces/state.ts";
import { paragraphTokens } from "../pieces/text.ts";
import { effectiveRun } from "../pml/index.ts";
import { unitText } from "./lines.ts";
import { unitAt, type Unit } from "./units.ts";
import { declaredLine, paragraphOf, runLength, unitLook } from "./unit-look.ts";
import type { Declared } from "./work.ts";

type Want = NonNullable<Declared["marks"]>[number];

/** The first text of [from, to) that does not show a mark as the format set it, or null. */
function unmarked(tokens: readonly InlineToken[], want: Want, at: { n: number }): string | null {
  for (const t of tokens) {
    if (t.t === "link") {
      const hit = unmarked(t.children, want, at);
      if (hit !== null) return hit;
      continue;
    }
    const text = t.t === "text" ? t.text : t.t === "atom" ? t.token : "↵";
    const from = at.n;
    at.n += text.length;
    if (t.t !== "text" || at.n <= want.from || from >= want.to) continue;
    for (const [mark, on] of want.set)
      if (t.marks.includes(mark) !== on) return `"${t.text}" ${on ? "lacks" : "has"} ${mark}`;
  }
  return null;
}

/** The first text run of [from, to) that does not draw the colour the format set, or null. */
function uncoloured(
  state: DeckState,
  at: NonNullable<ReturnType<typeof paragraphOf>>,
  want: Want,
): string | null {
  const c = want.color;
  if (c === undefined) return null;
  let n = 0;
  for (const [i, r] of at.para.runs.entries()) {
    const from = n;
    n += runLength(r);
    if (r.kind !== "text" || n === from || n <= want.from || from >= want.to) continue;
    const shown = effectiveRun(state.deck, at.loc.slide, at.loc.at, at.p, i).color;
    const same =
      "ref" in c
        ? shown.ref === c.ref
        : shown.ref === null && shown.rgb.toUpperCase() === c.rgb.toUpperCase();
    if (!same)
      return `"${r.text}" draws ${shown.ref ?? shown.rgb}, not ${"ref" in c ? c.ref : c.rgb}`;
  }
  return null;
}

/** Where the written unit departs from what its op meant, or null. */
function missed(state: DeckState, u: Unit, d: Declared): string | null {
  const text = unitText(u);
  if (d.text !== null && text !== null && text !== d.text)
    return `holds "${text}", the op wrote "${d.text}"`;
  const at = paragraphOf(u);
  if (at === null) return null;
  if (d.level !== undefined && at.para.level !== d.level)
    return `is at level ${at.para.level}, the op gave ${d.level}`;
  if (d.marks === undefined) return null;
  const tokens = paragraphTokens(state.doc, state.deck, at.loc.slide, at.loc.at, at.p, at.para);
  for (const want of d.marks) {
    const miss = unmarked(tokens, want, { n: 0 }) ?? uncoloured(state, at, want);
    if (miss !== null) return miss;
  }
  return null;
}

/** The declared units with their lines and looks in `next`, or why one does not hold what its op meant. */
export function declareUnits(
  next: DeckState,
  declared: readonly Declared[],
  live: ReadonlySet<AnchorId>,
): { ok: true; units: DeclaredDeckUnit[] } | { ok: false; why: string } {
  const bound = bindDeckAnchors(next.deck, next.anchors);
  const units: DeclaredDeckUnit[] = [];
  for (const d of declared) {
    if (!live.has(d.anchor)) continue;
    const r = unitAt(bound, d.anchor);
    if (!r.ok) return { ok: false, why: `{${d.anchor}} names nothing in the written draft` };
    const miss = missed(next, r.value, d);
    if (miss !== null) return { ok: false, why: `{${d.anchor}} ${miss}` };
    units.push({
      op: d.op,
      anchor: d.anchor,
      kind: d.kind,
      text: declaredLine(next, r.value),
      box: d.box,
      look: unitLook(next, r.value),
      ...(d.links === undefined ? {} : { links: d.links }),
    });
  }
  return { ok: true, units };
}
