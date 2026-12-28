// Of "a key and a rope for" typed as "a key for", the text alone cannot tell whether " and a rope" or "and a rope " is
// taken out. Where a colleague's pending insertion is one of the two, that one is struck: with theirs rejected and ours
// accepted the sentence reads as it did before them, no space short.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const put = (words: string, id = 40, by = "Ines Ode"): string =>
  `<w:ins w:id="${id}" w:author="${by}" w:date="2026-05-04T09:00:00Z">${run(words)}</w:ins>`;

const wordsOf = (xml: string): string =>
  [...xml.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)<\/w:(?:t|delText)>/gu)].map((m) => m[1]).join("");
/** The sentence with the colleagues' insertions rejected and what is struck in the save taken out. */
const theirsRejected = (file: string): string => {
  const line = /<w:p>(?:(?!<\/w:p>).)*boatman.*?<\/w:p>/su.exec(mainXml(file))?.[0] ?? "";
  return wordsOf(
    line
      .replace(/<w:ins [^>]*w:author="(?:Ines Ode|Per Strand)"[^>]*>.*?<\/w:ins>/gsu, "")
      .replace(/<w:del [^>]*w:author="Agent"[^>]*>.*?<\/w:del>/gsu, ""),
  );
};
/** The words struck in the save. */
const struckIn = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:del [^>]*w:author="Agent"[^>]*>(.*?)<\/w:del>/gsu)].map((m) => wordsOf(m[1] ?? ""));

const BEFORE = "The boatman has a key for the loft.";

for (const [name, line, gone, struck] of [
  ["with the space before it", `${run("The boatman has a key")}${put(" and a rope")}${run(" for the loft.")}`, " and a rope", [" and a rope"]],
  ["with the space after it", `${run("The boatman has a key ")}${put("and a rope ")}${run("for the loft.")}`, " and a rope", ["and a rope "]],
  ["in two insertions of one hand", `${run("The boatman has a key")}${put(" and")}${put(" a rope", 41)}${run(" for the loft.")}`, " and a rope", [" and", " a rope"]],
  ["that says words of the sentence again", `${run("The boatman has a key")}${put(" and a key")}${run(" for the loft.")}`, " and a key", [" and a key"]],
  ["at the end of the sentence", `${run("The boatman has a key for the loft")}${put(" and the porch")}${run(".")}`, " and the porch", [" and the porch"]],
] as const)
  it(`an insertion ${name} is struck whole and nothing beside it`, async () => {
    const file = wordMadeFile("Boat rules.docx", [para("Oars are dried."), `<w:p>${line}</w:p>`, para("Ropes hang.")].join(""), {});
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    editBody(file, (lines) => lines.map((l) => (l.includes("boatman") ? l.replace(gone, "") : l)));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(struckIn(file)).toEqual(struck);
    expect(theirsRejected(file)).toBe(BEFORE);
  });

it("a part of an insertion that ends with it is struck without the space behind it", async () => {
  const line = `${run("The boatman has a key")}${put(" and a rope for tarring")}${run(" for the loft.")}`;
  const file = wordMadeFile("Boat rules.docx", `<w:p>${line}</w:p>`, {});
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => (l.includes("boatman") ? l.replace(" for tarring", "") : l)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(struckIn(file)).toEqual([" for tarring"]);
  expect(theirsRejected(file)).toBe(BEFORE);
});

it("words of the sentence itself are struck as before beside an insertion that stays", async () => {
  const line = `${run("The boatman has a key and a rope")}${put(" of hemp")}${run(" for the loft.")}`;
  const file = wordMadeFile("Boat rules.docx", `<w:p>${line}</w:p>`, {});
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => l.replace(" for the loft", "")));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(struckIn(file)).toEqual([" for the loft"]);
});

for (const [name, line, typed] of [
  ["before the new words", `${run("The boatman has a key")}${put(" and a rope")}${run(" for the loft.")}`, "to"],
  ["behind them", `${run("The boatman has a key ")}${put("and a rope ")}${run("for the loft.")}`, "to"],
] as const)
  it(`one space stays, with theirs rejected, where an insertion with its space ${name} goes for others`, async () => {
    const file = wordMadeFile("Boat rules.docx", `<w:p>${line}</w:p>`, {});
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    editBody(file, (lines) => lines.map((l) => l.replace("key and a rope for", `key ${typed}`)));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(theirsRejected(file)).toBe("The boatman has a key to the loft.");
  });
