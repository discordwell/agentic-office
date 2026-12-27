// Words a save typed to hold the place of others and that still stand at the end of the work, "[date]" or "TBC", are
// handed over once with their places, in a Word file, a workbook and a deck; the receipts say nothing of them, as a
// later save may well write the real ones. Other brackets, a file that held such words before and one with many of
// them, a form for a person to fill in, are not named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { edit } from "./testing/deck-folder.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, { PATH: "" });
const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const END = "Bring the key back to the hut.";

/** A Word file with these lines typed above its last and saved, and the faults its first close names. */
async function letter(typed: readonly string[], had: readonly string[] = []) {
  const file = wordFile("Hut key.docx", [...had, END].map(para).join(""));
  await ao("open", file);
  editBody(file, (ls) => ls.flatMap((l) => (l.includes(END) ? [...typed, l] : [l])));
  const saved = await ao("save", file);
  expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
  return { file, saved: saved.text, faults: await handed(file) };
}
async function handed(file: string): Promise<string[]> {
  return (await ao("close", file)).text.split("\n").filter((l) => l.startsWith("- "));
}
const SEEN = "for the real words. Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply.";

const OPEN = "for what is not known yet. Write it only if the request or the file gives it; else leave it as it stands and name it in your reply. Never make one up.";

it("of a letter are named once at its close, not by the save, and are gone once written", async () => {
  const { file, saved, faults } = await letter(["Dear [Name],", "The hut is yours from [start date] on."]);
  expect(saved).not.toContain("real words");
  const at = (words: string): number => bodyLines(file).findIndex((l) => l.includes(words)) + 1;
  expect(faults).toEqual([
    `- body.md line ${at("Dear")} ("Dear [Name],") and body.md line ${at("yours from")} ("The hut is yours from [start date] on."): "[Name]" and "[start date]" still stand there ${SEEN}`,
  ]);
  editBody(file, (ls) => ls.map((l) => l.replace(/\\?\[Name\\?\]/u, "Isbet").replace(/\\?\[start date\\?\]/u, "3 May")));
  expect((await ao("save", file)).exit).toBe(0);
  expect((await ao("close", file)).text).not.toContain("real words");
});

it("of a letter are filler Latin and a figure still open too", async () => {
  const { faults } = await letter([`${"L"}orem ipsum dolor sit amet.`, "The rent is NOK XXX a month."]);
  expect(faults).toEqual([expect.stringMatching(/"\w+ ipsum" and "XXX" still stand there for the real words/u)]);
});

it("of a workbook and a deck are named with the cell and the slide", async () => {
  const sheet = new XSheet("Hives");
  sheet.line(1, 1, [{ v: "Hive" }, { v: "Keeper" }]);
  sheet.line(2, 1, [{ v: "Alder" }, { v: "Isbet" }]);
  const book = bookFile("Hives.xlsx", [sheet]);
  await ao("open", book);
  const path = join(`${book}.ao`, "sheets/Hives.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nA3: Bramble\nB3: TBC\n`);
  await ao("save", book);
  expect(await handed(book)).toEqual([expect.stringMatching(new RegExp(`B3.*"TBC" stands there ${OPEN}$`, "u"))]);

  const deck = written(
    "Quay.pptx",
    smallDeck("Quay", [{ layout: "Title Only", pieces: [titleOf("The quay in winter"), boxOf("Fare", 2, "The fare is 40 kr")] }]),
  );
  await ao("open", deck);
  edit(deck, 1, /40 kr$/u, (l) => l.replace("40 kr", "XX kr"));
  await ao("save", deck);
  expect(await handed(deck)).toEqual([expect.stringMatching(/^- slides\/01-\w+\.md line \d+ \("The fare is XX kr"\): "XX" still stands there for the real words/u)]);
});

it("that say openly what is not known are not asked for as words left over are, nor is a day still to be confirmed named", async () => {
  const { faults } = await letter(["Dear [Name],", "Keeper: TBC-1, and TBA after June.", "Let from [date to be confirmed], at a rent to be agreed."]);
  expect(faults).toHaveLength(2);
  expect(faults[0]).toMatch(/\("Dear \[Name\],"\): "\[Name\]" still stands there for the real words\./u);
  expect(faults[1]?.endsWith(`"TBC" and "TBA" stand there ${OPEN}`), faults[1]).toBe(true);
});

it("are not other brackets, words the file held such before, or the many of a form", async () => {
  const brackets = ["The count [3] holds, as he wrote “recieved” [sic].", "Rent is due from [the Tenant], see [Isbet 2019] and [...]."];
  expect((await letter(brackets)).faults).toEqual([]);
  expect((await letter(["Room: TBC"], ["Keeper: TBC"])).faults).toEqual([]);
  const form = ["Dear [Name],", "Of [your address], [phone number]", "From [start date] to [end date].", "Signed [signature]"];
  expect((await letter(form)).faults).toEqual([]);
});

it("are a bracket that says its words are still to be added, but none that says a day is not settled or quotes a law", async () => {
  const [note, others] = ["[Opening hours to be added before printing.]", ["Open from [day to be confirmed].", "Read “the owner [to be taken as the keeper]”."]];
  const [was, now] = [[], [...others, note]].map((typed) => wordFile("Hut key.docx", [END, ...typed].map(para).join("")));
  const line = `- the text ("${note}"): "${note}" still stands there ${SEEN}`;
  for (const against of [[], ["--against", was]]) expect((await ao("check", now ?? "", ...against.flat().map(String))).text.split("\n").filter((l) => l.startsWith("- "))).toEqual([line]);
});

it.each(["[Source to be supplied by the keeper]", "[Fee to be provided]"])("are %s", async (note) => {
  const file = wordFile("Hut key.docx", [END, `The key hung there before the flood ${note}.`].map(para).join(""));
  expect((await ao("check", file)).text.split("\n").filter((l) => l.startsWith("- "))).toEqual([expect.stringContaining(`"${note}" still stands there ${SEEN}`)]);
});

it("are a bracket that notes where its words are, or why they are not there", async () => {
  const [from, why, order] = ["[Postal address from the hut register]", "[phone number: not in the file, add before posting]", "Read it with [Rule 4: the keeper’s duties] and [the letter from Isbet]."];
  const file = wordFile("Hut key.docx", [`To Isbet at ${from}`, `Ring ${why}.`, order, END].map(para).join(""));
  expect((await ao("check", file)).text.split("\n").filter((l) => l.startsWith("- "))).toEqual([expect.stringContaining(`"${from}" and "${why}" still stand there ${SEEN}`)]);
});
