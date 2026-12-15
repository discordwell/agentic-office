// An equation whose form a line changed: its new figures, symbols and words written in place (set_equation, core
// constructs/equation.ts), or a refusal that says why and what a line writes. The structure comes from the base
// (FolderBase.equations): a ( ) or / that is the equation's own text is never read as a sign. A new structure is no
// edit in place: text.ts makes the equation anew where its form parses.
import {
  equationEdit,
  equationForm,
  parseEquation,
  type EquationPart,
} from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { EQUATION_WHY } from "../../../core/constructs/equation.ts";
import { equationRefused, type Refusal } from "./problems.ts";

/**
 * Equation `equation` of the block (1-based, as the text before it leaves the block) written as the agent typed its
 * token; `parts`: its base form's, null where the line shows none.
 */
export function equationWrite(
  anchor: AnchorId,
  parts: readonly EquationPart[] | null | undefined,
  typed: string,
  equation: number,
): DocOp | Refusal {
  const text = equationForm(typed);
  if (parts === null || parts === undefined)
    return equationRefused(typed, "this equation has no form a line can change");
  if (text === null) return equationRefused(typed, "the token holds no form");
  const edit = equationEdit(parts, text);
  if (edit.ok) return { op: "set_equation", anchor, equation, text };
  const parsed = parseEquation(text);
  return equationRefused(typed, parsed.ok ? EQUATION_WHY[edit.why] : parsed.why);
}
