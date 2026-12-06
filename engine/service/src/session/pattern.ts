// A search's regex that does not compile is the caller's input, so every search refuses it as invalid_input, naming
// ignoreCase when it starts with another dialect's inline flag: (?i) and its kin are other dialects' flags, and
// JavaScript takes the flag as ignoreCase.
import type { RefusalReason } from "@agentic-office/contracts";

/** The refusal of a pattern whose compile threw `error`; null for any other error, which is the host's. */
export function patternRefusal(regex: string | undefined, error: unknown): RefusalReason | null {
  if (!(error instanceof SyntaxError)) return null;
  const flags = /^\(\?[a-z-]+[):]/iu.test(regex ?? "");
  return {
    code: "invalid_input",
    issues: [
      {
        path: "query.regex",
        problem: flags ? "inline flags such as (?i) are not JavaScript" : error.message,
        expected: flags
          ? "the pattern without them, and ignoreCase: true"
          : "a JavaScript regular expression",
        didYouMean: null,
      },
    ],
  };
}
