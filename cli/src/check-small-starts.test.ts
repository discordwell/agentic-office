// A sentence that a change starts with a small letter, in a Word file or a deck whose others start with a capital.
// ao check names it with the words round it, and says nothing after a word cut short, a file's name or a figure, of
// one that stood so before, nor in a text that writes all small.
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LEASE = [
  "The boat shed is let to the rowing club for ten years. The rent is due in March, and it is paid to the harbour office.",
  "The slip is shared with the ferry. Nobody may leave a trailer on it for longer than an hour.",
  "The crane belongs to the harbour. It is booked by telephone, and the fee is paid on the day.",
];
const BESIDE = " The club may give notice after the fifth year.";
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], {})).text.split("\n").filter((l) => l.includes("small letter"));
const word = (name: string, ...lines: readonly string[]): string => wordFile(name, lines.map((l) => para(l)).join(""));
const changed = (name: string, end: string): string => word(name, `${LEASE[0] ?? ""}${end}`, ...LEASE.slice(1));

it("ao check names a new sentence of a Word file that starts with a small letter, and the word to write", async () => {
  const was = word("Lease.docx", ...LEASE);
  expect(await said(changed("Lease-notice.docx", " The shed is large enough for the first three years. we will need a second one then."), was)).toEqual([
    '- the text: a sentence starts with a small letter, where the others have a capital: "…is large enough for the first three years. we will need a second one then.". Write "We" there, or join the two sentences.',
  ]);
  expect(await said(changed("Lease-capital.docx", BESIDE), was)).toEqual([]);
});

it("ao check says nothing of small letters after what only looks like a sentence's end, nor of those that stood so", async () => {
  const was = word("Lease.docx", ...LEASE);
  const looks = " The shed holds approx. the same number of boats, incl. the two of the ferry. See lease-2031.docx. the plan is in annex 4. the map too, as J. van Aken drew it.";
  expect(await said(changed("Lease-short.docx", looks), was)).toEqual([]);
  const own = " The key hangs in the porch. it is not to be copied.";
  expect(await said(word("Lease-own.docx", `${LEASE[0] ?? ""}${own}${BESIDE}`, ...LEASE.slice(1)), changed("Lease.docx", own))).toEqual([]);
  const joined = word("Lease-joined.docx", ...LEASE, "The gate to the slip is shut. or", "The crane is let to another boat.");
  expect(await said(joined, was)).toEqual([]);
  const small = LEASE.map((l) => l.toLowerCase());
  expect(await said(word("Small-more.docx", ...small, "the shed is large enough for three years. we will need a second one then."), word("Small.docx", ...small))).toEqual([]);
});

it("ao check names one on a slide", async () => {
  const deck = (more: string): string => {
    const at = join(mkdtempSync(join(tmpdir(), "ao-small-")), "Lease.pptx");
    writeFileSync(at, smallDeck("Lease", LEASE.map((l, k) => ({ layout: "Title and Content" as const, pieces: [titleOf(`Part ${k + 1}`), contentOf([k === 1 ? `${l}${more}` : l])] }))));
    return at;
  };
  expect(await said(deck(" The ferry pays for the paint. the club pays for the wood."), deck(""))).toEqual([expect.stringContaining('The ferry pays for the paint. the club pays for the wood.". Write "The" there')]);
});

it("ao check names a paragraph that began with a figure and begins with a small word now, and none in a list that begins small", async () => {
  const list = (...lines: readonly string[]): string => word("Lent.docx", ...LEASE, ...lines);
  const was = list("6 boats with their oars", "Two ladders", "A crane");
  expect(await said(list("six boats with their oars", "Two ladders", "A crane"), was)).toEqual([
    '- the text: a paragraph starts with a small letter, where the others have a capital: "six boats with their oars". Write "Six" there.',
  ]);
  expect(await said(list("Six boats with their oars", "Two ladders", "A crane"), was)).toEqual([]);
  expect(await said(list("six boats with their oars", "two ladders", "a crane"), list("6 boats with their oars", "two ladders", "a crane"))).toEqual([]);
});
