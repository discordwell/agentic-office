// The word as the diff takes it: each edge case is a choice, made from what Word's typing over a
// double-clicked word replaces and what reads right on a redline. The cases from memory of Word are inference.
import { foldChar } from "@agentic-office/contracts/fold";
import { expect, test } from "vitest";
import { tokenize } from "./diff.ts";

const shown = (text: string): string[] =>
  tokenize(text)
    .map((t) => t.text)
    .filter((t) => t.trim() !== "");

const CASES: readonly (readonly [string, string, readonly string[]])[] = [
  ["a full stop after a word is its own token", "pages.", ["pages", "."]],
  [
    "quotes and brackets around words are their own tokens",
    "(“see” it)",
    ["(", "“", "see", "”", "it", ")"],
  ],
  ["an apostrophe inside a word belongs to it", "don't don’t", ["don't", "don’t"]],
  ["a hyphen inside a word belongs to it", "re-read 2026-11-24", ["re-read", "2026-11-24"]],
  ["a full stop or a comma between digits belongs to the number", "9.75 1,000", ["9.75", "1,000"]],
  [
    "a leading currency sign and a trailing percent belong to a number",
    "$9.75 €1,000.50 7%.",
    ["$9.75", "€1,000.50", "7%", "."],
  ],
  ["a sign apart from its number is a mark", "$ 5 5 %", ["$", "5", "5", "%"]],
  [
    "a colon or a slash between digits belongs to the number",
    "9:30 11/24/2026",
    ["9:30", "11/24/2026"],
  ],
  ["a colon or a slash beside a letter is a mark", "and/or Note:", ["and", "/", "or", "Note", ":"]],
  ["an abbreviation's last full stop is a mark", "e.g. U.S.", ["e.g", ".", "U.S", "."]],
  ["a hyphen or a minus at a word's edge is a mark", "rock- -5", ["rock", "-", "-", "5"]],
  [
    "three full stops are one token, as an ellipsis",
    "wait...now wait…now",
    ["wait", "...", "now", "wait", "…", "now"],
  ],
  [
    "a combining mark and a soft hyphen stay in their word",
    "cafe\u0301 co\u00adoperate",
    ["cafe\u0301", "co\u00adoperate"],
  ],
];

test("a word is taken whole with the signs that belong to it, and each other sign by itself", () => {
  for (const [rule, text, tokens] of CASES) expect([rule, shown(text)]).toEqual([rule, tokens]);
});

test("a word joined by any look-alike of an apostrophe or a hyphen is one word, so a folded match keeps it", () => {
  const joiners: string[] = [];
  for (let c = 0; c < 0x10000; c++) {
    const ch = String.fromCharCode(c);
    const to = foldChar(ch)?.to;
    if (to === "'" || to === "-") joiners.push(ch);
  }
  expect(joiners.length).toBeGreaterThan(8);
  expect(joiners.filter((ch) => shown(`a${ch}b`).length !== 1)).toEqual([]);
});
