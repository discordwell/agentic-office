// The typeface on the line of a piece that stands, compared with the base: one typed is set on all its words, one taken
// off goes and the font the deck gives them holds again (own-looks.ts).
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { q, type At, type Change, type Problem } from "./change.ts";
import type { PieceCtx } from "./diff-piece.ts";
import { lookOff } from "./own-looks.ts";
import { fontSet, fontTyped, isFont } from "./piece-font.ts";
import { isEmpty } from "./placeholder-form.ts";

export function fontChanges(c: PieceCtx, a: string, at: At, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  if (base.rows.length > 0 || base.chart !== null) return [];
  if (!now.facts.some(isFont)) return lookOff(c, a, at, base, now, "font");
  const fact = fontTyped(now.facts, base.facts.find(isFont));
  if (fact === undefined) return [];
  if (isEmpty(base) && isEmpty(now)) {
    problems.push({ at, why: `{${a}} is empty, and ${q(fact)} has no words to set: write the words with it` });
    return [];
  }
  const to = { anchor: a, expect: c.names.get(a) ?? "", slide: c.slide, after: null, of: `{${a}}` };
  return fontSet(at, to, fact, problems);
}
