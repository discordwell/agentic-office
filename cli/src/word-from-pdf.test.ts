// The text of a Word file made from a PDF that says nothing of its parts: its headings, lists, paragraphs and signs, read
// from where and how the words stand on the page.
import { expect, test } from "vitest";
import { drawnPdf, justified, turned, words } from "./testing/drawn-pdf.ts";
import { text, wordOf } from "./pdf/testing/made.ts";

const BODY = ["The path was walked on four mornings and each gate was opened and shut again,", "with a note of the hinges, the latch and the state of the ground on both sides."];
/** What stands on a page from its top: a line's type and its words, or a paragraph of two lines. */
function page(...lines: readonly (readonly [string, string] | "text")[]): string[] {
  let down = 60;
  return lines.flatMap((line) => {
    down += line === "text" ? 30 : 24;
    return line === "text" ? text(down - 14, ...BODY) : [words(72, down, line[1], line[0])];
  });
}
const linesOf = async (...pages: readonly (readonly string[])[]): Promise<string[]> => (await wordOf(pages)).lines.map((l) => (l === BODY.join(" ") ? "text" : l));

test("the largest line is the title, the line under it that heads nothing the subtitle, and headings take their level by their size; lines over the title and slanted ones are text", async () => {
  const gates = ["B 15", "Gate by gate"] as const;
  expect(await linesOf(page(["F 9", "At the mill"], ["B 22", "The gates in spring"], ["B 13", "Those who walk"], ["F 11", "Walked in May"], ["B 15", "In short"], "text", gates, ["B 12.5", "The first gate"], "text", ["I 11", "Written down by two of us"]))).toEqual([
    "At the mill", "Title: The gates in spring", "Subtitle: Those who walk", "Walked in May", "# In short", "text", "# Gate by gate", "## The first gate", "text", "*Written down by two of us*",
  ]);
  expect([await linesOf(page(["B 22", "The gates in spring"], ["B 12.5", "In short"], "text", "text", gates, "text")), await linesOf(page(["F 9", "At the mill"], ["B 14", "Gate by gate"], "text", "text"))]).toEqual([
    ["Title: The gates in spring", "## In short", "text", "text", "# Gate by gate", "text"],
    ["At the mill", "# Gate by gate", "text", "text"],
  ]);
});

test("a PDF's tags say what is a heading; one that they leave plain and is set larger stands over them", async () => {
  const lines = [["P", "B 22", "The gates in spring"], ["P", "B 15", "Gate by gate"], ["H2", "B 12", "The first gate"], ["P", "F 11", BODY[0]], ["P", "B 15", "What is left"], ["P", "F 11", BODY[1]]] as const;
  const drawn = lines.map(([tag, face, line], k) => `/${tag} << /MCID ${k} >> BDC\n${words(72, 80 + 30 * k, line ?? "", face)}\nEMC`);
  const tags = lines.map(([tag], k) => `<< /Type /StructElem /S /${tag} /K [<< /Type /MCR /Pg 3 0 R /MCID ${k} >>] >>`);
  const { lines: made } = await wordOf(drawnPdf([drawn], [612, 792], `<< /Type /StructTreeRoot /K [<< /Type /StructElem /S /Document /K [${tags.join(" ")}] >>] >>`));
  expect(made).toEqual(["Title: The gates in spring", "# Gate by gate", "## The first gate", BODY[0], "# What is left", BODY[1]]);
});

/** A line whose marker stands at one place and whose words at another. */
const item = (x: number, down: number, marker: string, line: string, face = "F 11"): string[] => [words(x, down, marker, face), words(x + 18, down, line, "F 11")];
const dot = (x: number, down: number, line: string): string[] => item(x, down, "\xb7", line, "S 11");

test("a PDF's list items are items of Word lists at their level, and a list that goes on after a paragraph or starts again is told apart; numbers, dates and dashes in the text stay words", async () => {
  const own = ["3.5 litres of water a head is the least to carry.", "2026. That was the year the path was washed out.", "14. Mai war ein warmer Tag, und das Boot lag oben.", "(c) 2031 Odd Barrow, and all of it may be copied.", "A. Hobb wrote the second part.", "1.1 The boat is for everyone who has paid."];
  const { lines } = await wordOf([
    [
      ...text(80, "Read these before the first walk of the year, all of them."),
      ...item(72, 104, "1.", "Ring the keeper and ask how high the water stands at the gate, and"),
      words(90, 118, "whether the lower path is open.", "F 11"),
      ...item(72, 132, "2.", "Pack the bag:"),
      ...item(108, 146, "a)", "the key to the shed"),
      ...item(108, 160, "b)", "two coils of rope"),
      ...item(72, 174, "3.", "Post the times on the board."),
      ...text(198, "The next steps are done on the day."),
      ...item(72, 222, "4.", "Count the walkers."),
      ...item(72, 236, "1.", "Then lock the other shed."),
      ...dot(108, 250, "with the old key"),
      `112 ${792 - 261} 3 3 re f`, words(126, 264, "or the new one", "F 11"),
      ...item(72, 278, "2.", "Lock up."),
      ...own.flatMap((l, k) => text(310 + 28 * k, l)),
    ],
  ]);
  expect(lines).toEqual([
    "Read these before the first walk of the year, all of them.",
    "(1) 1. Ring the keeper and ask how high the water stands at the gate, and whether the lower path is open.",
    "(1) 2. Pack the bag:",
    "  (1) a) the key to the shed",
    "  (1) b) two coils of rope",
    "(1) 3. Post the times on the board.",
    "The next steps are done on the day.",
    "(1) 4. Count the walkers.",
    "(2) 1. Then lock the other shed.",
    "  (2) • with the old key",
    "  (2) • or the new one",
    "(2) 2. Lock up.",
    ...own,
  ]);
});

test("a dash alone under an item is an inner list's, a full line that starts with one is the item's own; a list may be marked with the letter o, and an item goes on over the end of a page", async () => {
  const bag = (first: string, under: string): string[] => [...text(80, "Read these before the first walk of the year, all of them, and then again on the day itself."), ...dot(72, 104, first), words(90, 118, under, "F 11"), ...dot(72, 132, "Post the times.")];
  const long = "Pack the bag that hangs behind the door of the shed, and the long rope from the hook";
  expect([(await linesOf(bag("Pack the bag", "\x96 the key to the shed"))).slice(1), (await linesOf(bag(long, "\x96 the red one \x96 for the boat."))).slice(1)]).toEqual([
    ["(1) • Pack the bag", "  (1) • the key to the shed", "(1) • Post the times."],
    [`(1) • ${long} \u2013 the red one \u2013 for the boat.`, "(1) • Post the times."],
  ]);
  expect(await linesOf([words(72, 80, "What the shed holds:"), words(90, 98, "o salt for the steps"), words(90, 112, "o two lamps"), words(90, 126, "o the long rope, which goes back to the ferry as soon as the ice is off the river and"), words(90, 140, "the stage is out"), words(90, 154, "o a ladder")])).toEqual([
    "What the shed holds:", "(1) • salt for the steps", "(1) • two lamps", "(1) • the long rope, which goes back to the ferry as soon as the ice is off the river and the stage is out", "(1) • a ladder",
  ]);
  const filled = Array.from({ length: 22 }, (_, k) => text(80 + 28 * k, `Point ${k + 1} was read out and nobody had a word to say against it.`)).flat();
  const over = await linesOf([...filled, ...item(72, 700, "1.", "The gate at the lower end is to be hung again before the frost, and the")], [words(90, 80, "two posts beside it set in new stone, each as deep as a spade is long and", "F 11"), words(90, 94, "wedged on three sides.", "F 11"), ...item(72, 122, "2.", "The path is to be raised.")]);
  expect(over.slice(22)).toEqual(["(1) 1. The gate at the lower end is to be hung again before the frost, and the two posts beside it set in new stone, each as deep as a spade is long and wedged on three sides.", "(1) 2. The path is to be raised."]);
});

test("a word parted at a line's end is whole where the PDF has it whole, keeps a hyphen of its own, and is told where neither shows; a year's span is no word", async () => {
  const { lines, said } = await wordOf([
    [
      ...justified(90, ["From the first of March the office will pro-", "vide a berth for each boat, and in the long-", "term plan the north quay is kept for lar-", "ger boats of ten metres, both for the short-", "and long-term guests, from April until mid-", "June. The drop-in crane is not for 2002\u2013", "2004, and the gate there stays shut at night."]),
      ...justified(216, ["We provide water as well at each berth. The", "long-term fee is paid by the month, and a lit", "lamp marks the end of the quay."]),
    ],
  ]);
  expect(lines[0]?.replace("\u00ad", "|")).toBe("From the first of March the office will provide a berth for each boat, and in the long-term plan the north quay is kept for lar|ger boats of ten metres, both for the short- and long-term guests, from April until mid-June. The drop-in crane is not for 2002\u20132004, and the gate there stays shut at night.");
  expect(said.join("\n")).toContain('for you to check: page 1 "larger"');
});

test("a paragraph is one over its lines, also in a narrow column and over the end of a page; an address's lines, a line that ended early and a note in small type stay apart", async () => {
  const [address, wrapped] = [["Boats and Oars for Hire", "Lower Landing, Shed 2", "14 Cobbled Path North"], ["The boats are kept in the long", "shed from October on, and the", "key hangs with the keeper until", "the ice is off."]];
  const short = async (lines: readonly string[]): Promise<string[]> => (await linesOf([words(72, 80, "In June", "B 18"), ...text(120, ...lines), ...item(80, 200, "1.", "Bring the boat round to the lower landing before the tide turns, and tie it at both ends of it."), ...item(80, 214, "2.", "Count the oars.")])).slice(1, -2);
  expect([await short(address), await short(wrapped)]).toEqual([address, [wrapped.join(" ")]]);
  const [one, two] = ["The oars are counted when the boat comes in, and a count that does not come out at eight is", "written down in the book by the door, with the day and the name of whoever was the last to"];
  expect(await linesOf(text(716, one, two), [...text(72, "hold them."), ...text(640, "The hire: 1250 euros"), words(72, 730, "The beams were set by the first crew of the boat, who built the slope and laid the stones at its foot in a dry summer", "F 8")], text(72, "Two boats are out on the river today, and both of them are to be back before the lamps are lit", "on the bridge."))).toEqual([
    `${one} ${two} hold them.`, "The hire: 1250 euros", expect.stringMatching(/^The beams .* summer$/u), "Two boats are out on the river today, and both of them are to be back before the lamps are lit on the bridge.",
  ]);
});

test("a letter set over some lines is the first of its word, or a word of its own, and stays a line where it heads a list", async () => {
  const rest = [words(72, 142, "Each tool goes back to its hook the same evening, and the lamp by the door is put out by", "F 12"), words(72, 156, "whoever leaves last.", "F 12")];
  const beside = (x: number, ...lines: readonly string[]): string[] => lines.map((l, k) => words(x, 100 + 14 * k, l, "F 12"));
  const [first] = await linesOf([words(72, 114, "T", "F 32"), ...beside(94, "he gate stands open from April to October, and the keys are kept by the warden who", "lives beside it. A boat may lie at the steps for an hour, but no longer, as the ferry"), words(72, 128, "needs them.", "F 12"), ...rest]);
  const [own] = await linesOf([words(72, 128, "A", "B 50"), ...beside(110, " boat may lie at the steps for an hour, but no longer, as the ferry needs them, and", "the warden, who lives beside the gate and keeps the keys from April to October, may", "send it off."), ...rest]);
  const list = await linesOf([words(72, 114, "B", "F 32"), ...beside(98, "Boathook, on the wall by the door", "Bucket, under the bench"), ...rest]);
  expect([first?.slice(0, 24), own?.replaceAll("*", "").slice(0, 24), list.some((l) => l.includes("BB"))]).toEqual(["The gate stands open fro", "A boat may lie at the st", false]);
});

test("bold, slanted, raised and lowered words are marked so, a sign of the folder's is a word, and what has no letter or stands aslant is left out and told", async () => {
  const { lines, said } = await wordOf([
    [
      words(72, 80, "Boards", "B 18"), words(140, 80, "kept in the shed", "F 18"),
      ...text(120, "The oars are counted when the boat comes in,"), words(72, 134, "and all eight of them", "B 11"), words(192, 134, "go back on the wall.", "F 11"),
      ...text(170, "The tank holds 5 m"), words(163.7, 164.5, "3", "F 9"), words(168.7, 170, " of H", "F 11"), words(191.5, 175.5, "2", "F 9"), words(196.7, 170, "O a day.", "F 11"),
      ...text(200, "{name}, thank you for the ladder."),
      ...text(230, "A sum \u0001 of parts holds here."),
      `0.8 g ${turned(170, 560, 45, "NOT YET", "B 90")} 0 g`,
    ],
  ]);
  expect(lines).toEqual([expect.stringMatching(/\*\*Boards\*\* kept in the shed$/u), "The oars are counted when the boat comes in, **and all eight of them** go back on the wall.", "The tank holds 5 m<sup>3</sup> of H<sub>2</sub>O a day.", "{name}, thank you for the ladder.", "A sum of parts holds here."]);
  for (const left of ['"NOT YET" (page 1)', 'after "ladder. A sum" (page 1)']) expect(said.join("\n")).toContain(left);
});
