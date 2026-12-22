// ao new <file.docx> --from <file.pdf>: a PDF's list items are items of Word lists, at their level, in their form and
// with their number, hanging as the PDF sets them; the sign or number is Word's and not among the words, so an item put
// between two numbers those after it. Words that only start like an item stay words. The pages are drawn by hand on
// Letter paper, 612 pt by 792, a line every 14 pt.
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** A line of the page: its marker at one place and its words at another. */
const item = (x: number, down: number, marker: string, at: number, text: string, face = "F 11"): string[] => [
  words(x, down, marker, face),
  words(at, down, text, "F 11"),
];

/** The body's lines without anchors and looks, as the folder shows the file: "- ⟨4.⟩ words". */
const shown = (docx: string): string[] =>
  bodyLines(docx)
    .filter((l) => l !== "" && !l.includes("⟦end of the document⟧"))
    .map((l) => l.replace(/^\{\w+\} /u, "").replace(/^\[[^\]]*\]( ?)/u, ""));

async function made(pages: readonly (readonly string[])[]): Promise<{ docx: string; lines: string[] }> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return { docx, lines: shown(docx) };
}

/** Where each item's level starts and hangs, in points, by the item's words: its list's definition, or its own. */
function places(docx: string): Map<string, [left: number, hanging: number]> {
  const numbering = mainXml(docx, "word/numbering.xml");
  const out = new Map<string, [number, number]>();
  for (const [p] of mainXml(docx).matchAll(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu)) {
    const [, level, num] = /<w:ilvl w:val="(\d+)"\/><w:numId w:val="(\d+)"/u.exec(p) ?? [];
    if (num === undefined) continue;
    const abstract = new RegExp(`<w:num w:numId="${num}"[^>]*><w:abstractNumId w:val="(\\d+)"`, "u").exec(numbering)?.[1];
    const list = new RegExp(`<w:abstractNum w:abstractNumId="${abstract}"[\\s\\S]*?</w:abstractNum>`, "u").exec(numbering)?.[0] ?? "";
    const set = new RegExp(`<w:lvl w:ilvl="${level}"[\\s\\S]*?</w:lvl>`, "u").exec(list)?.[0] ?? "";
    const ind = /<w:ind w:left="(\d+)" w:hanging="(\d+)"/u.exec(/<w:pPr>[\s\S]*?<\/w:pPr>/u.exec(p)?.[0].match(/<w:ind /u) ? p : set);
    out.set([...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(""), [Number(ind?.[1]) / 20, Number(ind?.[2]) / 20]);
  }
  return out;
}

describe("a numbered list with a lettered one in it, a paragraph between two of its items", () => {
  const pages = [
    [
      words(72, 80, "Read these before the first walk of the year, all of them.", "F 11"),
      ...item(72, 104, "1.", 90, "Ring the keeper and ask how high the water stands at the gate, and"),
      words(90, 118, "whether the lower path is open.", "F 11"),
      ...item(72, 132, "2.", 90, "Pack the bag:"),
      ...item(108, 146, "a)", 126, "the key to the shed"),
      ...item(108, 160, "b)", 126, "two coils of rope"),
      ...item(72, 174, "3.", 90, "Post the times on the board."),
      words(72, 198, "The next steps are done on the day.", "F 11"),
      ...item(72, 222, "4.", 90, "Count the walkers."),
      ...item(72, 236, "5.", 90, "Count them again at the bridge."),
      words(72, 260, "3.5 litres of water a head is the least to carry.", "F 11"),
      words(72, 284, "2026. That was the year the path was washed out.", "F 11"),
    ],
  ];

  it("comes out as one list that counts on, its second level its own, and a decimal and a year as words", async () => {
    const { docx, lines } = await made(pages);
    expect(lines).toEqual([
      "Read these before the first walk of the year, all of them.",
      "- ⟨1.⟩ Ring the keeper and ask how high the water stands at the gate, and whether the lower path is open.",
      "- ⟨2.⟩ Pack the bag:",
      "  - ⟨a)⟩ the key to the shed",
      "  - ⟨b)⟩ two coils of rope",
      "- ⟨3.⟩ Post the times on the board.",
      "The next steps are done on the day.",
      "- ⟨4.⟩ Count the walkers.",
      "- ⟨5.⟩ Count them again at the bridge.",
      "3.5 litres of water a head is the least to carry.",
      "2026. That was the year the path was washed out.",
    ]);
    const at = places(docx);
    expect(at.get("Pack the bag:")).toEqual([18, 18]);
    expect(at.get("two coils of rope")).toEqual([54, 18]);
  }, MS);

  it("numbers the items after one that is put in", async () => {
    const { docx } = await made(pages);
    editBody(docx, inserted("Pack the bag:", "- Look at the sky."));
    const saved = await runAo(["save", docx], { PATH: "" });
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(docx).filter((l) => l.startsWith("- "))).toEqual([
      "- ⟨1.⟩ Ring the keeper and ask how high the water stands at the gate, and whether the lower path is open.",
      "- ⟨2.⟩ Pack the bag:",
      "- ⟨3.⟩ Look at the sky.",
      "- ⟨4.⟩ Post the times on the board.",
      "- ⟨5.⟩ Count the walkers.",
      "- ⟨6.⟩ Count them again at the bridge.",
    ]);
  }, MS);
});

it("bullets under numbers and numbers under bullets keep their kinds, and a list that starts again starts at 1", async () => {
  const { lines } = await made([
    [
      ...item(72, 80, "1.", 90, "Bring to the shed:"),
      ...item(108, 94, "\xb7", 126, "the oars", "S 11"),
      ...item(108, 108, "\xb7", 126, "the sail", "S 11"),
      ...item(72, 122, "2.", 90, "Lock up."),
      ...item(72, 136, "1.", 90, "Then the other shed."),
      ...item(72, 150, "2.", 90, "Lock that too."),
      words(72, 200, "By the door hang", "F 11"),
      ...item(72, 224, "\xb7", 90, "the lamps:", "S 11"),
      ...item(108, 238, "(i)", 126, "one with oil"),
      ...item(108, 252, "(ii)", 126, "one without"),
      ...item(72, 266, "\xb7", 90, "the bell", "S 11"),
    ],
  ]);
  expect(lines).toEqual([
    "- ⟨1.⟩ Bring to the shed:",
    "  - ⟨•⟩ the oars",
    "  - ⟨•⟩ the sail",
    "- ⟨2.⟩ Lock up.",
    "- ⟨1.⟩ Then the other shed.",
    "- ⟨2.⟩ Lock that too.",
    "By the door hang",
    "- ⟨•⟩ the lamps:",
    "  - ⟨(i)⟩ one with oil",
    "  - ⟨(ii)⟩ one without",
    "- ⟨•⟩ the bell",
  ]);
}, MS);

it("round bullets a page draws as shapes, as a browser does, are bullets", async () => {
  const disc = (x: number, down: number): string => `${x} ${792 - down} 3 3 re f`;
  const { lines } = await made([
    [
      words(72, 80, "In the bag go", "F 11"),
      disc(76, 101), words(90, 104, "a first aid box", "F 11"),
      disc(76, 115), words(90, 118, "a lamp", "F 11"),
      disc(76, 129), words(90, 132, "a whistle", "F 11"),
    ],
  ]);
  expect(lines).toEqual(["In the bag go", "- ⟨•⟩ a first aid box", "- ⟨•⟩ a lamp", "- ⟨•⟩ a whistle"]);
}, MS);

it("an item a page's end cuts goes on, and a paragraph set under an item's words stays one", async () => {
  const { docx, lines } = await made([
    [
      ...Array.from({ length: 22 }, (_, k) => words(72, 80 + 28 * k, `Point ${k + 1} was read out and nobody had a word to say against it.`, "F 11")),
      ...item(72, 700, "1.", 90, "The gate at the lower end is to be hung again before the frost, and the"),
    ],
    [
      words(90, 80, "two posts beside it set in new stone, each as deep as a spade is long and", "F 11"),
      words(90, 94, "wedged on three sides.", "F 11"),
      words(90, 118, "The old posts go to the yard to be sawn, and what is sound of them is kept", "F 11"),
      words(90, 132, "for the fence.", "F 11"),
      ...item(72, 156, "2.", 90, "The path is to be raised."),
    ],
  ]);
  expect(lines.slice(22)).toEqual([
    "- ⟨1.⟩ The gate at the lower end is to be hung again before the frost, and the two posts beside it set in new stone, each as deep as a spade is long and wedged on three sides.",
    "The old posts go to the yard to be sawn, and what is sound of them is kept for the fence.",
    "- ⟨2.⟩ The path is to be raised.",
  ]);
  expect(bodyLines(docx).find((l) => l.includes("The old posts"))).toContain("indent 18 pt");
}, MS);

it("words that start with a number, a letter or a dash and stand alone are no items", async () => {
  const own = [
    "14. Mai war ein warmer Tag, und das Boot lag oben.",
    "(c) 2031 Odd Barrow, and all of it may be copied.",
    "A. Hobb wrote the second part.",
    "- and that was all of it.",
    "1.1 The boat is for everyone who has paid.",
  ];
  const { docx, lines } = await made([own.map((l, k) => words(72, 80 + 28 * k, l, "F 11"))]);
  expect(lines).toEqual(own.map((l) => l.replace(/^- /u, "\\- ")));
  expect(mainXml(docx)).not.toContain("<w:numPr>");
}, MS);

describe("a dash alone under a list's item", () => {
  const list = (under: readonly string[]): string[] => [
    words(72, 80, "Read these before the first walk of the year, all of them, and then again on the day itself.", "F 11"),
    ...item(72, 104, "\xb7", 90, "Pack the bag", "S 11"),
    ...under,
    ...item(72, 132, "\xb7", 90, "Post the times on the board.", "S 11"),
    words(72, 156, "The next steps are done on the day.", "F 11"),
  ];

  it.each([90, 108])("set in at %s pt is the one item of an inner list", async (x) => {
    const { lines } = await made([list([words(x, 118, "\x96 the key to the shed", "F 11")])]);
    expect(lines).toEqual([
      "Read these before the first walk of the year, all of them, and then again on the day itself.",
      "- ⟨•⟩ Pack the bag",
      "  - ⟨–⟩ the key to the shed",
      "- ⟨•⟩ Post the times on the board.",
      "The next steps are done on the day.",
    ]);
  }, MS);

  it("that a full line of the item runs into is a word of the item", async () => {
    const { lines } = await made([
      [
        words(72, 80, "Read these before the first walk of the year, all of them, and then again on the day itself.", "F 11"),
        ...item(72, 104, "\xb7", 90, "Pack the bag that hangs behind the door of the shed, and the long rope from the hook", "S 11"),
        words(90, 118, "\x96 the red one \x96 for the boat.", "F 11"),
        ...item(72, 132, "\xb7", 90, "Post the times on the board.", "S 11"),
      ],
    ]);
    expect(lines).toEqual([
      "Read these before the first walk of the year, all of them, and then again on the day itself.",
      "- ⟨•⟩ Pack the bag that hangs behind the door of the shed, and the long rope from the hook – the red one – for the boat.",
      "- ⟨•⟩ Post the times on the board.",
    ]);
  }, MS);
});
