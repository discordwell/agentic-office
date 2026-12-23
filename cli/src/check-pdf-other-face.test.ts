// A word taken out of a PDF's page and another written over the gap: ao check names it where it is plainly of another
// size, weight or height than the line it stands in, and says nothing of one that looks as the old one did.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, inAny, words } from "./testing/drawn-pdf.ts";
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

it("says nothing of a slanted face whose record a program wrote without the mark that it slants", async () => {
  const slanted = (x: number, flags: string): Uint8Array =>
    new Uint8Array(Buffer.from(Buffer.from(drawnPdf([page(inAny(x, 104, "27 May", 10))])).toString("latin1").replaceAll("/Quoit", "/Qu-It").replace("/Flags 32", `/Flags ${flags}`), "latin1"));
  const [old, now] = [written("Licence.pdf", slanted(165, "96")), written("Licence, written again.pdf", slanted(167, "32"))];
  const { text } = await runAo(["check", now, "--against", old], {});
  expect(text.split("\n").filter((l) => l.includes("does not look like"))).toEqual([]);
});

it.each([
  ["larger alone", "Mooring licence", "B 24", []],
  ["larger and in other words", "Mooring licences", "B 24", [/page 1: "Mooring licences" does not look like .*: 24 pt, not 20 pt\. /u]],
  ["larger and no longer bold", "Mooring licence", "F 24", [/page 1: "Mooring licence" does not look like .*: 24 pt, not 20 pt; not bold\. /u]],
])("takes a heading that is set anew %s for a change of its size only where it says the same", async (_, head, font, lines) => {
  const rest = page(words(154, 104, "27 September")).slice(1);
  const old = written("Licence.pdf", drawnPdf([[words(72, 60, "Mooring licence", "B 20"), ...rest]]));
  const now = written("Licence, large.pdf", drawnPdf([[words(72, 62, head, font), ...rest]]));
  const { text } = await runAo(["check", now, "--against", old], {});
  expect(text.split("\n").filter((l) => l.includes("does not look like"))).toEqual(lines.map((l) => expect.stringMatching(l)));
});
