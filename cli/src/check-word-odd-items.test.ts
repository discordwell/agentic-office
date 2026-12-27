// What a script leaves at a list of a Word file: an item whose words went and whose bullet or number stays, and a line
// set among the items with its number or bullet typed. And a paragraph or a cell written anew as a whole, which falls
// back from the look its letters had to the document's plain one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const said = async (now: string, was: string): Promise<string[]> =>
  (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

const styled = (style: string, words: string): string => `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${words === "" ? "" : `<w:r><w:t>${words}</w:t></w:r>`}</w:p>`;
const dots = (...items: readonly string[]): string => items.map((x) => styled("ListBullet", x)).join("");
const steps = (...items: readonly string[]): string => items.map((x) => styled("ListNumber", x)).join("");
const LEAD = para("Before a boat goes out, two people look it over together:");
const NEXT = para("Then it goes down the slip on its trolley, stern first:");

it("names an item of a list that holds no words now", async () => {
  const was = wordFile("Shed.docx", LEAD + dots("The bung", "The oars", "The jackets") + NEXT + steps("Hold the painter", "Step in", "Push off"));
  expect(await said(wordFile("Shed-2.docx", LEAD + dots("The bung", "", "The jackets") + NEXT + steps("Hold the painter", "Step in", "Push off")), was)).toEqual([
    '- the list with "The bung": the item next to that one holds no words now and shows its bullet alone. Take its paragraph out too (python-docx: p._p.getparent().remove(p._p)).',
  ]);
  expect(await said(wordFile("Shed-3.docx", LEAD + dots("The bung", "The oars", "The jackets") + NEXT + steps("Hold the painter", "", "Push off")), was)).toEqual([
    '- the list with "Hold the painter": the item next to that one holds no words now and shows its number, "2.", alone. Take its paragraph out too (python-docx: p._p.getparent().remove(p._p)).',
  ]);
  // A list made to be filled in.
  expect((await said(wordFile("Shed-4.docx", LEAD + dots("") + NEXT + steps("", "", "")), was)).filter((l) => l.includes("alone"))).toEqual([]);
});

it("names a line of a list whose number or bullet is typed", async () => {
  const was = wordFile("Slip.docx", LEAD + dots("The bung", "The oars") + NEXT + steps("Hold the painter", "Step in"));
  const typed = (blocks: string): Promise<string[]> => said(wordFile("Slip-2.docx", blocks), was);
  expect(await typed(LEAD + dots("The bung", "The oars") + NEXT + steps("Hold the painter", "Step in") + para("3. Push off gently"))).toEqual([
    '- the text: a line of a list has its "3." typed, where the items beside it get theirs from the list: "3. Push off gently". Take the typed mark out and give the line the style and the w:numPr of "Step in".',
  ]);
  expect(await typed(LEAD + dots("The bung") + para("• The rudder") + dots("The oars") + NEXT + steps("Hold the painter", "Step in"))).toEqual([
    '- the text: a line of a list has its "•" typed, where the items beside it get theirs from the list: "• The rudder". Take the typed mark out and give the line the style and the w:numPr of "The bung".',
  ]);
  // A numbered head behind a list with bullets, and a list's end before the paper's own next number.
  expect(await typed(LEAD + dots("The bung", "The oars") + para("1. On the water") + NEXT + steps("Hold the painter", "Step in") + para("7. On the way home"))).toEqual([]);
});

const FACE = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="19"/></w:rPr>';
const inArial = (words: string): string => `<w:p><w:r>${FACE}<w:t>${words}</w:t></w:r></w:p>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

it("names a paragraph and a cell that lost the look of their letters with their words", async () => {
  const text = (hour: string, price: string, one: (w: string) => string = inArial, cell: (w: string) => string = inArial): string =>
    one(`The shed opens at ${hour} on Saturdays and closes at dusk.`) +
    ["Members sign the book by the door.", "The key hangs behind the desk.", "Two people launch every boat."].map(inArial).join("") +
    table([[inArial("Boat"), inArial("A day")], [inArial("Dinghy"), cell(price)], [inArial("Skiff"), inArial("£6.00")]]) +
    inArial("Fees go into the tin.");
  const was = wordFile("Hours.docx", text("eight", "£4.00"));
  const plain = (await said(wordFile("Hours-2.docx", text("nine", "£5.00", para, para)), was)).filter((l) => l.includes("with new words"));
  expect(plain.map((l) => l.replace(/ in [A-Z][A-Za-z ]+ [\d.]+ now/u, " in another face now"))).toEqual([
    '- the text: a paragraph with new words shows in another face now, where it showed in Arial 9.5 as the document\'s others do: "The shed opens at nine on Saturdays and…". Write the words into the run that held the old ones (python-docx: p.runs[0].text, not p.text), or give them that typeface and size.',
    '- the text: a table cell with new words shows in another face now, where it showed in Arial 9.5 as the document\'s others do: "£5.00". Write the words into the run that held the old ones (python-docx: p.runs[0].text, not cell.text), or give them that typeface and size.',
  ]);
  expect(await said(wordFile("Hours-3.docx", text("nine", "£5.00")), was)).toEqual([]);
  const typed = (words: string): string => inArial(words).replaceAll(/w:(ascii|hAnsi)="Arial"/gu, 'w:$1="Consolas"');
  expect((await said(wordFile("Hours-4.docx", text("nine", "£4.00", typed)), was)).filter((l) => l.includes("with new words"))).toEqual([]);
});

it("names new words in another face than those beside them, and none in a face for code", async () => {
  const run = (words: string, face: string): string => `<w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>`;
  const line = (words = "", face = "Arial"): string => `<w:p>${run("Before you row, go to the desk by the door, type ", "Arial")}${run(words, face)}${run("and wait for the green lamp over the slip.", "Arial")}</w:p>`;
  const rest = ["Members sign the book by the door.", "The key hangs behind the desk.", "Two people launch every boat."].map(inArial).join("");
  const was = wordFile("Tide.docx", line() + rest);
  expect(await said(wordFile("Tide-2.docx", line("the hour of the tide ", "Georgia") + rest), was)).toEqual([expect.stringContaining("new words show in Georgia 9.5 beside words in Arial 9.5")]);
  expect(await said(wordFile("Tide-3.docx", line("tide --day=may ", "Courier New") + rest), was)).toEqual([]);
});
