// An equation whose form a line changed: its new figures, symbols and words written in place (set_equation, core
// constructs/equation.ts), or a refusal that says what the form cannot say and what to write instead. The structure
// comes from the base (FolderBase.equations): a ( ) or / that is the equation's own text is never read as a sign.
import { equationEdit, equationForm, type EquationPart } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { EQUATION_WHY } from "../../../core/constructs/equation.ts";
import type { Refusal } from "./problems.ts";

const INSTEAD =
  "A line changes an equation's figures, symbols and words inside its parts, and keeps its signs, such as ( )/( ) _ ^ √, as they are. For a new structure, write the working as words in its place, which deletes the equation, or keep it as it was and say so in your reply.";

const refused = (typed: string, why: string): Refusal => ({
  code: "read_only_changed",
  capability: null,
  said: `${typed} was not written: ${why}. ${INSTEAD}`,
});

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
    return refused(typed, "this equation has no form a line can change");
  if (text === null) return refused(typed, "the token holds no form");
  const edit = equationEdit(parts, text);
  if (!edit.ok) return refused(typed, EQUATION_WHY[edit.why]);
  return { op: "set_equation", anchor, equation, text };
}
