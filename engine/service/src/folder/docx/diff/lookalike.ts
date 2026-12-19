// Which look-alike an agent typed in a word the diff keeps (text.ts pair) is an edit. The folder shows the document's
// own characters, curly quotes, dashes, ⍽ and the rest, so a difference in a kept word is the agent's. A plain quote,
// apostrophe, space or ellipsis typed where the document has its curly, no-break or one-character form stands for the
// document's own, as an agent types the plain ones and a save types new words' quotes in the document's form
// (quotes.ts), and the receipt counts it in a note; a dash typed for another dash, or a look-alike that is not the
// plain form, is an edit, written as typed.
import { foldChar } from "@agentic-office/contracts/fold";
import type { Unit } from "./units.ts";

const isDash = (c: string): boolean => c === "-" || foldChar(c)?.kind === "dash";
const dashes = (us: readonly Unit[]): string => us.flatMap((u) => (isDash(u.ch) ? [u.ch] : [])).join("");

/** Whether the agent's character `typed` stands for the document's `doc`: the same, or its plain form, a dash aside. */
export function standsFor(doc: string, typed: string): boolean {
  if (doc === typed) return true;
  const d = foldChar(doc);
  return d !== null && d.kind !== "dash" && d.to === typed;
}

/**
 * The characters a kept word is written in, one per unit of the document's word: the document's where the agent's
 * stands for it, else the agent's. Null where the two differ in length (an ellipsis, an invisible character) and the
 * agent's is not the plain form of the document's: the agent's word is then written whole.
 */
export function keptChars(doc: readonly Unit[], typed: readonly Unit[]): string[] | null {
  if (doc.length === typed.length)
    return doc.map((u, i) => {
      const t = typed[i]?.ch ?? u.ch;
      return standsFor(u.ch, t) ? u.ch : t;
    });
  const plain = typed.every((u) => foldChar(u.ch) === null);
  return plain && dashes(doc) === dashes(typed) ? doc.map((u) => u.ch) : null;
}
