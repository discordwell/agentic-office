// A format's face fields as a receipt says them: a value set, or its style's where one is taken off.
import { scriptFont, SCRIPTS } from "@agentic-office/contracts/marks";
import type { FormatRuns, SetParagraph } from "@agentic-office/types";

/** Words cut to 60 characters, at a space, with "…". */
export function shortWords(words: string | undefined): string | undefined {
  if (words === undefined || words.length <= 60) return words;
  const cut = words.slice(0, 60);
  return `${cut.slice(0, Math.max(cut.lastIndexOf(" "), 40)).trimEnd()}…`;
}

/** The typefaces an op sets: one for every letter, and each script's of its own. */
export function fontsSet(op: Pick<FormatRuns, "font" | "fonts"> | Pick<SetParagraph, "font" | "fonts">): string[] {
  const out: string[] = [];
  if (op.font !== undefined) out.push(op.font === null ? "its style's font" : op.font);
  for (const s of SCRIPTS) {
    const font = op.fonts?.[s];
    if (font === null) out.push(`its style's ${scriptFont(s)}`);
    else if (font !== undefined) out.push(scriptFont(s, font));
  }
  return out;
}

export function faceSaid(op: FormatRuns): string[] {
  const out = fontsSet(op);
  if (op.size !== undefined) out.push(op.size === null ? "its style's size" : `${op.size} pt`);
  if (op.color !== undefined)
    out.push(op.color === null ? "its style's colour" : `colour ${op.color}`);
  if (op.highlight !== undefined)
    out.push(op.highlight === null ? "no highlight" : `highlight ${op.highlight}`);
  if (op.language !== undefined)
    out.push(op.language === null ? "its style's language" : `lang ${op.language}`);
  return out;
}
