// Folding is idempotent and never changes letter case, and a miss names the character that differed.
import { expect, test } from "vitest";
import { caseProblems, fold, idempotenceProblems, missProblems } from "./fold.fixture.ts";
import { closestMiss, foldDifferences } from "./index.ts";

test("folding is idempotent, on every BMP character and on 1,000 seeded texts", () => {
  expect(idempotenceProblems(1_000)).toEqual([]);
});

test("folding never changes letter case: every cased character folds to itself", () => {
  expect(caseProblems()).toEqual([]);
  expect(fold("Straße “ABC” – ‘x’…")).toBe("Straße \"ABC\" - 'x'...");
});

test("a miss names the character that differed, wherever it is in expect", () => {
  expect(missProblems(1_000)).toEqual([]);
});
test("a match differing only by look-alikes notes each document character the caller did not type", () => {
  const notes = foldDifferences("“quoted” – it’s…", '"quoted" - it\'s...');
  expect(notes.map((n) => [n.documentChar, n.givenChar, n.kind])).toEqual([
    ["“", '"', "quote"],
    ["”", '"', "quote"],
    ["–", "-", "dash"],
    ["’", "'", "apostrophe"],
    ["…", ".", "ellipsis"],
  ]);
  expect(closestMiss("the fee is $4.95 a month", "the fee is $4.95 a month")).toBeNull();
});
