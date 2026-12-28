// What a program that wrote a whole deck anew did to it that no person asked for: what it lost, and what it spells its
// own way wherever it stands. It is told once for the deck and is no change.
import type { PropDiff } from "./ctx.ts";
import type { DeckDiff } from "./deck.ts";
import { saidOf } from "./said.ts";

export interface DeckNote {
  readonly code: string;
  readonly said: string;
}

function propsIn(d: DeckDiff): PropDiff[] {
  const bodies = d.slides.flatMap((s) => [
    ...s.sheet.pieces.flatMap((p) => [...(p.body === null ? [] : [p.body]), ...(p.table?.cells.map((c) => c.body) ?? [])]),
    ...(s.notes === null || typeof s.notes === "string" ? [] : [s.notes]),
  ]);
  return [
    ...d.props,
    ...d.slides.flatMap((s) => [...s.props, ...s.sheet.pieces.flatMap((p) => [...p.props, ...(p.table === null ? [] : [...p.table.props, ...p.table.cells.flatMap((c) => c.props)])])]),
    ...bodies.flatMap((b) => b.pairs.flatMap((k) => [...k.props, ...k.looks])),
  ];
}

/** `turned`: the later deck is the comparison's first. */
export function notesOf(d: DeckDiff, turned: boolean): DeckNote[] {
  if (!d.ctx.rewritten) return [];
  const own = propsIn(d).filter((p) => !d.ctx.isChange(p));
  const nowOf = (p: PropDiff): string | null => (turned ? p.a : p.b);
  const lost = [...new Set(own.filter((p) => nowOf(p) === null && d.ctx.isLosable(p.key)).map((p) => saidOf(p, turned)))];
  const spelled = [...new Set(own.filter((p) => !(nowOf(p) === null && d.ctx.isLosable(p.key))).map((p) => saidOf(p, turned).replace(/ .* → .*$/u, "")))];
  return [
    ...(lost.length === 0 ? [] : [{ code: "lost_by_program", said: `The newer file was written anew by another program, which keeps none of these of any slide: ${lost.join(", ")}.` }]),
    ...(spelled.length === 0 ? [] : [{ code: "written_otherwise", said: `The newer file was written anew by another program, which spells these its own way everywhere, so no change of them is told: ${spelled.join(", ")}.` }]),
  ];
}
