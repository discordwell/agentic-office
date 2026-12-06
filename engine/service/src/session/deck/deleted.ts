// What a delete removed, as its receipt says it: each target by its anchor, where it was and what it showed, so
// the model need not read again to see a deleted piece gone. The first eight are listed and the rest counted.
import type { AnchorId, DeckOp } from "@agentic-office/types";
import type { Shown, ShownUnit } from "./views.ts";

type DeleteUnits = Extract<DeckOp, { op: "delete_units" }>;
const SHOWN = 8;
const WORDS = 80;

const cut = (s: string): string => {
  if (s.length <= WORDS) return s;
  const at = s.lastIndexOf(" ", WORDS);
  return `${s.slice(0, at > 20 ? at : WORDS)}…`;
};

/** "deleted: {nyxazr} slide 3, text box "Draft: numbers not final" · {2d0dhj} slide 5, bullet 5 "Bond …"". */
export function deletedLines(
  op: DeleteUnits,
  before: Shown,
  label: (u: ShownUnit, a: AnchorId) => string,
): string[] {
  const items = op.targets.flatMap((t) => {
    const u = before.unit(t.anchor);
    if (u === null) return [];
    const words = before.words(t.anchor);
    const what = words === null || words === "" ? "" : ` "${cut(words)}"`;
    return [`{${t.anchor}} slide ${u.slide.number}, ${label(u, t.anchor)}${what}`];
  });
  if (items.length === 0) return [];
  const more = items.length > SHOWN ? ` · and ${items.length - SHOWN} more` : "";
  return [`deleted: ${items.slice(0, SHOWN).join(" · ")}${more}`];
}
