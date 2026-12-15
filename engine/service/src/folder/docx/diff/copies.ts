// The tokens a line may type that the save makes, where it would refuse any other new atom: a copy of a body field
// (FolderBase.copies; core ops/field-copy.ts), and, in the body where set_equation is expressible, a new equation whose
// linear form parses (contracts marks/equation-form.ts; core ops/equation-copy.ts). NewBlock.fields and
// ReplaceText.fields carry them.
import { equationForm, isEquation, parseEquation } from "@agentic-office/contracts/marks";

export interface Makes {
  has(token: string): boolean;
}

/** A new equation's token whose form a line can write: its parse is the structure the save makes. */
const writable = (token: string): boolean => {
  const form = equationForm(token);
  return form !== null && parseEquation(form).ok;
};

export function copiesOf(fields: readonly string[], equations: boolean): Makes {
  const set = new Set(fields);
  return { has: (t) => set.has(t) || (equations && isEquation(t) && writable(t)) };
}

/** The tokens of a match text the save makes, each once. */
export const madeIn = (copies: Makes, text: string): string[] =>
  [...new Set(text.match(/⟦[^⟦⟧]*⟧/gu) ?? [])].filter((t) => copies.has(t));
