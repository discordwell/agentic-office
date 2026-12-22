// A word taken out of a PDF's page and another written over the gap: ao check names it where it is plainly of another
// size, weight or height than the line it stands in, and says nothing of one that looks as the old one did.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const page = (due: string): string[] => [
  words(72, 60, "Mooring licence", "B 20"),
  words(72, 90, "The licence runs for one year from the day it is signed."),
  words(72, 104, "The fee is due on"),
  due,
  words(230, 104, "and is paid to the harbour office."),
  words(72, 118, "A boat may lie at the berth for as long as the licence runs."),
];

it.each([
  ["smaller, bold and high", words(154, 101, "4 October", "B 7"), [/page 1: "4 October" does not look like .*: 7 pt, not 10 pt; bold; 3 pt higher\. .*Helvetica 10 pt/u]],
  ["as the old word was", words(154, 104, "4 October"), []],
])("names a word put in the place of another that is %s", async (_, due, lines) => {
  const old = written("Licence.pdf", drawnPdf([page(words(154, 104, "27 September"))]));
  const now = written("Licence, new day.pdf", drawnPdf([page(due)]));
  const { text } = await runAo(["check", now, "--against", old], {});
  expect(text.split("\n").filter((l) => l.includes("does not look like"))).toEqual(lines.map((l) => expect.stringMatching(l)));
});
