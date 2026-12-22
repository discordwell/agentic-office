// A line `new page` of page-order.md: a blank page there, of the paper and way up written after it, `new page · A4 ·
// landscape`, or of those of the page beside it. Its words are no part of the line: they are lines of the page's own
// file once the page is there.
import type { BlankPage } from "@agentic-office/types";

const NEW = /^(?:an?\s+|one\s+)?(?:(?:new\s+)?(?:blank|empty)|new)\s+page\b[\s.:·,(]*(.*?)\)?$/iu;

const FORMS = "`new page`, or with its paper after it, `new page · A4 · landscape`";

const WORDS: Readonly<Record<string, Partial<BlankPage>>> = {
  a4: { paper: "A4" },
  letter: { paper: "Letter" },
  landscape: { landscape: true },
  portrait: { landscape: false },
};

/** The page a line asks for, or why it is none; null for a line that asks for no new page. */
export function newPageOf(line: string): BlankPage | string | null {
  const m = NEW.exec(line);
  if (m === null) return null;
  let page: BlankPage = { paper: null, landscape: null };
  for (const word of (m[1] ?? "").split(/[\s·,]+/u).filter((w) => w !== "")) {
    const said = WORDS[word.toLowerCase()];
    if (said === undefined)
      return `a new page comes in blank: write ${FORMS}, and save; then write its words as lines of its own file, pages/NN.md, and save again`;
    page = { ...page, ...said };
  }
  return page;
}
