// Sentences that a change of a Word file or a deck starts with a small letter, where its others start with a capital.
import { deckProse, smallStarts, some, wordProse, type Finding } from "@agentic-office/service/ao/check";
import type { DeckLook, WordLook } from "./parts.ts";

function said(was: readonly string[], now: readonly string[]): Finding[] {
  const all = smallStarts(was, now);
  const [first] = all;
  if (first === undefined) return [];
  const one = all.length === 1;
  return [
    {
      key: `small starts ${all.map((s) => s.said).join("|")}`,
      at: "the text",
      seen: `${one ? "a sentence starts" : `${all.length} sentences start`} with a small letter, where the others have a capital: ${some(all.map((s) => `"${s.said}"`))}`,
      fix: one ? `Write "${first.start.charAt(0).toUpperCase()}${first.start.slice(1)}" there, or join the two sentences` : "Start each with a capital, or join it to the one before",
      rank: 2,
    },
  ];
}

export const smallStartsInWord = ({ was, now }: WordLook): Finding[] => (was === null ? [] : said(wordProse(was), wordProse(now)));
export const smallStartsInDeck = ({ was, now }: DeckLook): Finding[] => (was === null ? [] : said(deckProse(was), deckProse(now)));
