// The marks of Markdown and the codes of a program that stand as words in a Word file a script wrote: a line a kind,
// with the words that show it. What the old file showed is its owner's.
import { cut, markupIn, type Finding, type Markup, type MarkupKind } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;

const SAID: Readonly<Record<MarkupKind, { seen: (named: string, n: number) => string; fix: string }>> = {
  markdown: {
    seen: (named) => `Markdown's marks stand in the words: ${named}`,
    fix: "Give the words the look the marks mean, bold, a heading, a table or a link, and take the marks out",
  },
  codes: {
    seen: (named) => `a program's codes stand in the words: ${named}`,
    fix: 'Write what each stands for, a new line for \\n, "&" for &amp;',
  },
  empty: {
    seen: (named, n) => `${n === 1 ? "a cell shows" : `${n} cells show`} ${named}, a program's word for no value`,
    fix: "Write the value there, or leave the cell empty",
  },
};

function named(all: readonly Markup[]): string {
  const words = [...new Set(all.map((m) => m.words))];
  const more = words.length - NAMED;
  return `${words.slice(0, NAMED).map((w) => `"${cut(w, 40)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
}

export function markupFindings(at: WordLook): Finding[] {
  const had = new Set(at.was === null ? [] : markupIn(at.was).map((m) => m.words));
  const now = markupIn(at.now).filter((m) => !had.has(m.words));
  return [...Map.groupBy(now, (m) => m.kind)].map(([kind, all]) => ({
    key: `markup ${kind}`,
    at: "the text",
    seen: SAID[kind].seen(named(all), all.length),
    fix: SAID[kind].fix,
    rank: 2,
  }));
}
