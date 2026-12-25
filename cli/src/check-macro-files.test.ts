// ao check on a Word file, a workbook or a deck with macros, on a template and on a slide show: read by its name as its
// ordinary kind, with the same lines.
import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The main type of each ordinary kind, and what the other names of that kind have in its place. */
const OFFICE = "application/vnd.openxmlformats-officedocument.";
const TYPES: Readonly<Record<string, readonly [string, string]>> = {
  docm: [`${OFFICE}wordprocessingml.document.main+xml`, "application/vnd.ms-word.document.macroEnabled.main+xml"],
  dotx: [`${OFFICE}wordprocessingml.document.main+xml`, `${OFFICE}wordprocessingml.template.main+xml`],
  xltm: [`${OFFICE}spreadsheetml.sheet.main+xml`, "application/vnd.ms-excel.template.macroEnabled.main+xml"],
  pptm: [`${OFFICE}presentationml.presentation.main+xml`, "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"],
  potx: [`${OFFICE}presentationml.presentation.main+xml`, `${OFFICE}presentationml.template.main+xml`],
  ppsx: [`${OFFICE}presentationml.presentation.main+xml`, `${OFFICE}presentationml.slideshow.main+xml`],
};

const letter = (sign: string): Uint8Array => new Uint8Array(readFileSync(wordFile("Berth.docx", para("The berth is yours from May.") + para(sign))));
const deck = (words: string): Uint8Array => smallDeck("Berths", [{ layout: "Title Only", pieces: [titleOf("Berths"), boxOf("Note", 2, words)] }]);
function book(due: string): Uint8Array {
  const s = new XSheet("Dues");
  s.line(1, 1, [{ v: "Boat" }, { v: "Due" }]);
  s.line(2, 1, [{ v: "Curlew" }, due === "" ? { v: 40 } : { f: due }]);
  return writeXlsx({ title: "Dues", sheets: [s], names: [], date1904: false });
}

async function findings(ext: string, was: Uint8Array, now: Uint8Array): Promise<string[]> {
  const [plain, its] = TYPES[ext] ?? ["", ""];
  const of = (name: string, bytes: Uint8Array): string => written(`${name}.${ext}`, editedPart(bytes, "[Content_Types].xml", (text) => text.replace(plain, its)));
  const file = of("Berths", now);
  const { text } = await runAo(["check", file, "--against", of("Before", was)], { PATH: "" });
  expect(text).toContain(basename(file));
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it.each<[string, Uint8Array, Uint8Array, string]>([
  ["docm", letter("Signed: Ada Finch"), letter("Signed: [Name]"), '"[Name]" still stands there for the real words'],
  ["dotx", letter("Signed on Monday 3 May 2027"), letter("Signed on Monday 4 May 2027"), "4 May 2027 is a Tuesday"],
  ["xltm", book(""), book("B1/B9"), "stored value"],
  ["pptm", deck("The wall is dry"), deck("[Name] is the master"), '"[Name]" still stands there for the real words'],
  ["ppsx", deck("The wall is dry"), deck("[Name] is the master"), '"[Name]" still stands there for the real words'],
])("reads a .%s", async (ext, was, now, said) => {
  expect((await findings(ext, was, now)).join("\n")).toContain(said);
});

it.each<[string, Uint8Array, Uint8Array]>([
  ["dotx", letter("Signed: Ada Finch"), letter("Signed: [Name]")],
  ["potx", deck("The wall is dry"), deck("[Name] is the master")],
])("says nothing of the words that a .%s holds for others to fill in", async (ext, was, now) => {
  expect(await findings(ext, was, now)).toEqual([]);
});
