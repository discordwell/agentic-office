// ao check on a new heading of a Word file that is one by its bold alone, where the file's other headings have a style:
// and on files that had such lines before, and bold lines that head nothing.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("by its bold alone") || l.includes("by their bold alone"));
}
const bold = (text: string): string => `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const KEYS = para("Keys", "Heading1") + para("Each berth holder has one key, and it is not lent.");
const WATER = para("Water", "Heading1") + para("The tap by the shed is shut in winter.");
const SIGNED = para("Visitors sign the book in the hut before they go down to the pontoon.");
const rules = (...parts: string[]): string => wordFile("Rules.docx", parts.join(""));

it("names a new heading that is bold and has the style of the text", async () => {
  expect(await said(rules(KEYS, WATER, bold("Visitors"), SIGNED), rules(KEYS, WATER))).toEqual([
    '- the text: "Visitors" is a heading by its bold alone, where the file\'s others have a heading\'s style: a contents list and Word\'s navigation pane pass it over. Give it a heading\'s style, "Heading 1" as the one over it or that of the level under it, and take the bold off its runs.',
  ]);
  expect(await said(rules(KEYS, WATER, para("Visitors", "Heading1"), SIGNED), rules(KEYS, WATER))).toEqual([]);
});

it("leaves alone a file that had such lines, and a bold line that is a sentence or stands over nothing", async () => {
  const had = [KEYS, WATER, bold("Dogs"), para("Dogs are kept on a lead from the gate to the pontoon.")];
  expect(await said(rules(...had, bold("Visitors"), SIGNED), rules(...had))).toEqual([]);
  expect(await said(rules(KEYS, WATER, bold("The gate is locked at dusk."), SIGNED), rules(KEYS, WATER))).toEqual([]);
  expect(await said(rules(KEYS, WATER, SIGNED, bold("The harbour office"), para("Quay Lane")), rules(KEYS, WATER))).toEqual([]);
  expect(await said(rules(para("Berth holders keep these rules from the day they sign."), bold("Visitors"), SIGNED), rules(para("Berth holders keep these rules from the day they sign.")))).toEqual([]);
});

it("leaves alone a bold line that gives a day or an hour, which is to be seen", async () => {
  for (const line of ["The hut is closed on 14 and 15 June", "Supper for all at 18.00 in the hut"]) expect(await said(rules(KEYS, WATER, bold(line), SIGNED), rules(KEYS, WATER))).toEqual([]);
  expect(await said(rules(KEYS, WATER, bold("4.10 Visitors"), SIGNED), rules(KEYS, WATER))).toHaveLength(1);
});
