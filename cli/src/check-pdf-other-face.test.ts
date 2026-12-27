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

it("says nothing of words that were only made bold, or headings that were all made black, and names one of two", async () => {
  const lines = async (was: readonly string[], now: readonly string[]): Promise<string[]> => {
    const { text } = await runAo(["check", written("Licence, new.pdf", drawnPdf([now])), "--against", written("Licence.pdf", drawnPdf([was]))], {});
    return text.split("\n").filter((l) => l.includes("not look like"));
  };
  const day = (text: string, face: string): string[] => page(words(154, 104, text, face));
  expect(await lines(day("14 May 2032", "F 10"), day("14 May 2032", "B 10"))).toEqual([]);
  expect(await lines(day("14 May 2032", "F 10"), day("21 May 2032", "B 10"))).toEqual([expect.stringMatching(/does not look like .*: bold\. Set it as/u)]);
  expect(await lines(day("14 May 2032", "B 10"), day("14 May 2032", "F 10"))).toEqual([expect.stringMatching(/does not look like .*: not bold\. Set it as/u)]);
  // Its stop was no part of what was made bold.
  const ended = (face: string): string[] => [...day("27 May", "F 10"), words(72, 300, "It ends on"), ...(face === "F 10" ? [words(122, 300, "14 May 2032.")] : [words(122, 300, "14 May 2032", face), words(182.8, 300, ".")])];
  expect(await lines(ended("F 10"), ended("B 10"))).toEqual([]);
  const heads = (first: string, last: string): string[] => [...day("14 May 2032", "F 10"), ...[first, last].map((ink, k) => `q ${ink} rg ${words(72, 160 + 60 * k, k === 0 ? "What it costs" : "Who may sign", "B 14")} Q`)];
  const [BLUE, BLACK] = ["0.12 0.23 0.37", "0 0 0"];
  expect(await lines(heads(BLUE, BLUE), heads(BLACK, BLACK))).toEqual([]);
  expect(await lines(heads(BLUE, BLUE), heads(BLUE, BLACK))).toEqual([expect.stringMatching(/"Who may sign" does not look like .*: black, not #1f3b5e/u)]);
});

it("says nothing of words that stand where others stood in a file set anew under a longer text", async () => {
  const RULES = ["Keep the bow line clear of the steps.", "Tell the office before you change berth.", "Take your rubbish home with you.", "Leave the taps as you found them."];
  const guide = (first: readonly string[], shift: number, face = "F 10"): Uint8Array =>
    drawnPdf([[words(72, 60, "Mooring rules", "B 20"), ...first.map((l, k) => words(72, 90 + 14 * k, l)), words(72, 104 + shift, "Your duties", "B 14"), ...RULES.map((l, k) => words(72, 124 + shift + 14 * k, l, face)), words(72, 760, "Issued by the office"), ...[0, 1, 2, 3, 4, 5].map((k) => words(72, 400 + 14 * k, `Berth ${k + 1} lies at the long quay.`))]]);
  const [was, more] = [["The licence runs for one year."], ["The licence runs for one year.", "It ends on the last day of May."]];
  const lines = async (now: Uint8Array): Promise<string[]> => {
    const { text } = await runAo(["check", written("Rules, new.pdf", now), "--against", written("Rules.pdf", guide(was, 0))], {});
    return text.split("\n").filter((l) => l.includes("not look like"));
  };
  expect(await lines(guide(more, 20))).toEqual([]);
  // Written lower down by a script, in letters of its own.
  expect(await lines(guide(more, 20, "I 8"))).toEqual([expect.stringContaining("not look like the words they took the place of")]);
});
