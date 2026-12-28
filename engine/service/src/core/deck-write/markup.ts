// What new words of a deck may hold: all, where a call gives them as they are to stand; all but HTML's tags in a folder's
// lines, which an agent types; and match notation alone in a typed tool's text (core/ops/text.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import { markupIn, tagIn } from "../ops/text.ts";
import type { DeckWriteContext } from "./work.ts";

/** The refusal for `text` that holds markup, or null; `given`: the words it stands for. */
export function markupOf(
  { literal, onlyAsked }: Pick<DeckWriteContext, "literal" | "onlyAsked">,
  text: string,
  index: number,
  path: string,
  atomsAllowed: boolean,
  given = "",
): RefusalReason | null {
  return (literal === true && onlyAsked !== true ? tagIn(text, index, given) : null) ?? markupIn(text, index, path, atomsAllowed, given, literal === true);
}
