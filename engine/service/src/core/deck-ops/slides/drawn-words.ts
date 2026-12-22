// New words for a text the masters and layouts draw on the slides: every paragraph of theirs that reads so, beside the
// placeholders, has its words written in its own look, or taken off where the new ones are none, its shape staying.
import type { RefusalReason } from "@agentic-office/contracts";
import type { SetDrawnWords } from "@agentic-office/types";
import { paraText, readPara, writePara } from "../../deck-write/para.ts";
import { rewriteRuns } from "../../deck-write/words.ts";
import { wordRegions } from "../../ops/diff.ts";
import { drawnWords } from "../../pieces/drawn-words.ts";
import { elementRange } from "../../xml/access.ts";
import type { SlideChain } from "./chain.ts";
import { invalid } from "./resolve.ts";

export function setDrawnWords(
  chain: SlideChain,
  op: SetDrawnWords,
  index: number,
): RefusalReason | null {
  const drawn = drawnWords(chain.state.deck).find((d) => d.words === op.was);
  if (drawn === undefined)
    return invalid(`ops[${index}].was`, `no master or layout draws "${op.was}"`, "words one of them draws, whole");
  if (op.was === op.words) return { code: "no_change", index, why: "same_text" };
  const plan = chain.plan();
  for (const { part, piece, paragraph } of drawn.at) {
    const token = piece.text?.paragraphs[paragraph]?.src.token;
    if (token === undefined) continue;
    const t = plan.tokens(part);
    const p = readPara(t, token);
    const text = paraText(p);
    const now = rewriteRuns(p, wordRegions(text, 0, op.words, true), () => []);
    plan.splice(part, { ...elementRange(t, token), text: writePara(now) });
  }
  const s = chain.step(plan);
  return s.ok ? null : s.reason;
}
