// Words of a Word file in the colour of what is behind them, which nobody sees: typed in white on the page, a table's
// header in white whose fill was lost, or in black on black. Words the old file hid the same way are its owner's.
import { cut, unseenWords, type Finding, type Unseen } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 3;
const COLOURS: Readonly<Record<string, string>> = { FFFFFF: "white", "000000": "black" };
const colour = (hex: string): string => COLOURS[hex] ?? `the colour ${hex}`;

function finding(all: readonly Unseen[]): Finding {
  const [first] = all as readonly [Unseen];
  const words = [...new Set(all.map((u) => u.words))];
  const more = words.length - NAMED;
  const named = `${words.slice(0, NAMED).map((w) => `"${cut(w, 40)}"`).join(", ")}${more > 0 ? ` and ${more} more` : ""}`;
  const [one, table] = [words.length === 1, all.every((u) => u.cell)];
  return {
    key: `unseen ${first.ink} ${words.join("|")}`,
    at: table ? "a table" : "the text",
    seen: `${named} ${one ? "is" : "are"} there and nobody sees ${one ? "it" : "them"}: ${colour(first.ink)} on ${colour(first.ground)}`,
    fix: table ? "Fill the cells behind in a colour the words can be read on, or give the words the colour of the text" : "Give the words the colour of the text beside them",
    rank: 1,
  };
}

export function unseenFindings(at: WordLook): Finding[] {
  const had = new Set(at.was === null ? [] : unseenWords(at.was).map((u) => u.words));
  const now = unseenWords(at.now).filter((u) => !had.has(u.words));
  return [...Map.groupBy(now, (u) => `${u.ink} ${u.ground} ${u.cell}`).values()].map(finding);
}
