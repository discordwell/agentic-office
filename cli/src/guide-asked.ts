// The form of a folder's guide a command asks for, picked here alone: --guide on ao open and ao new, else AO_GUIDE in
// the environment, which ao mcp's open and new read too. Nothing else is read for it, and nothing guesses it.
import { GUIDE_FORMS, type GuideForm } from "@agentic-office/contracts/folder";

export const GUIDE_VAR = "AO_GUIDE";

const isForm = (word: string): word is GuideForm =>
  (GUIDE_FORMS as readonly string[]).includes(word);

/** What is asked, spread into the call's Asked: nothing where neither is given. A word that is no form is refused. */
export function guideAsked(
  env: NodeJS.ProcessEnv,
  flag?: string,
): { readonly guide?: GuideForm } | { readonly refused: string } {
  const word = flag ?? (env[GUIDE_VAR] || undefined);
  if (word === undefined) return {};
  if (isForm(word)) return { guide: word };
  const [where, leave] = flag === undefined ? [GUIDE_VAR, "unset it"] : ["--guide", "leave it out"];
  return {
    refused: `ao: ${where} takes short or full, not "${word}": short is the guide's facts alone, full adds a worked example and the steps; ${leave} for the guide as it is`,
  };
}
