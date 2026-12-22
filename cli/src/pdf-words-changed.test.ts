// A printed word or figure of a PDF is changed by writing it in its line of pages/NN.md: the save writes the page's
// own content again with the new letters, in the page's own font, where the old ones stood, and nothing else of the
// page moves or is drawn differently.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, inAny, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { printedText, printedWords, wordAt, wordsMade, type PrintedWord } from "./testing/printed-words.ts";
import { HELVETICA } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const CARD = [
  words(72, 60, "Tandem hire", "B 20"),
  words(72, 100, "Half day: 18 pounds", "F 12"),
  words(72, 128, "Full day: 31 pounds", "F 12"),
];
const card = (): string => written("Tandem card.pdf", drawnPdf([CARD]));

/** Each figure of a column set to the right at x 400. */
const PRICES: readonly (readonly [string, string])[] = [
  ["Corner pitch", "120.00"],
  ["Middle pitch", "85.00"],
  ["Table alone", "7.50"],
];
/** How wide Helvetica sets a figure at 10 points. */
const wide = (s: string): number => [...s].reduce((n, c) => n + (c === "." ? 2.78 : 5.56), 0);
const table = (): string =>
  written(
    "Pitches.pdf",
    drawnPdf([
      PRICES.flatMap(([name, price], k) => [
        words(72, 100 + 20 * k, name),
        words(400 - wide(price), 100 + 20 * k, price),
        rule(72, 106 + 20 * k, 400, 106 + 20 * k),
      ]),
    ]),
  );

describe("a printed figure changed in its page's file", () => {
  it("is printed where the old one stood, in its font, and the rest of the page stays", async () => {
    const file = card();
    const before = await printedWords(file);
    const save = await wordsMade(file, [["31 pounds", "33 pounds"]]);
    expect({ exit: save.exit, text: await printedText(file) }).toEqual({
      exit: 0,
      text: "Tandem hire Half day: 18 pounds Full day: 33 pounds",
    });
    // A 3's ink ends further along than a 1's; every other word is as it was.
    const ended = (w: PrintedWord): object => (w.y === 128 && /^3\d$/u.test(w.text) ? { ...w, x1: 0, text: "33" } : w);
    expect((await printedWords(file)).map(ended)).toEqual(before.map(ended));
    expect(save.text).toContain('"31" is "33" now');
    expect(save.text).toMatch(/pages\/01\.md line \d+: .*Full day: 33 pounds/u);
  });

  it("leaves nothing of the old words in the file, which holds one revision", async () => {
    const file = card();
    await wordsMade(file, [["31 pounds", "33 pounds"]]);
    const bytes = readFileSync(file, "latin1");
    expect({ old: bytes.includes("31 pounds"), revisions: bytes.split("%%EOF").length - 1 }).toEqual({
      old: false,
      revisions: 1,
    });
  });

  it("is taken back by undo, and read by a new open", async () => {
    const file = card();
    const before = readFileSync(file);
    await wordsMade(file, [["31 pounds", "33 pounds"]]);
    const page = join(`${file}.ao`, "pages", "01.md");
    expect(readFileSync(page, "utf8")).toContain("Full day: 33 pounds");
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(readFileSync(file).equals(before)).toBe(true);
    await wordsMade(file, [["31 pounds", "33 pounds"]]);
    expect((await runAo(["close", file], {})).exit).toBe(0);
    expect(existsSync(`${file}.ao`)).toBe(false);
    await runAo(["open", file], {});
    expect(readFileSync(page, "utf8")).toContain("Full day: 33 pounds");
  });

  it("goes with a note and a value of the same save, and one undo takes back all", async () => {
    const file = card();
    const before = readFileSync(file);
    await runAo(["open", file], {});
    const page = join(`${file}.ao`, "pages", "01.md");
    const notes = join(`${file}.ao`, "notes.md");
    writeFileSync(page, readFileSync(page, "utf8").replace("31 pounds", "33 pounds"));
    writeFileSync(notes, `${readFileSync(notes, "utf8")}page 1 "33 pounds": As agreed in May.\n`);
    const save = await runAo(["save", file], {});
    expect({ exit: save.exit, words: save.text.includes('"31" is "33" now') }).toEqual({ exit: 0, words: true });
    expect(readFileSync(notes, "utf8")).toContain("As agreed in May.");
    await runAo(["undo", file], {});
    expect(readFileSync(file).equals(before)).toBe(true);
  });
});

describe("where the new words stand", () => {
  it("keeps the right side of a figure in a column set to the right", async () => {
    const file = table();
    const right = (await wordAt(file, "120.00")).x1;
    const save = await wordsMade(file, [["120.00", "95.50"]]);
    expect(save.exit).toBe(0);
    const word = await wordAt(file, "95.50");
    expect({ off: Math.abs(word.x1 - right) < 0.2, font: word.font }).toEqual({ off: true, font: "Helvetica" });
  });

  it("keeps the column of a table a word processor printed, its font a part that holds the letters it uses", async () => {
    const file = written(
      "Ledger.pdf",
      new Uint8Array(readFileSync(new URL("./testing/from-pdf/ledger.pdf", import.meta.url))),
    );
    const before = await printedWords(file);
    const save = await wordsMade(file, [["598.20", "1,184.40"]]);
    expect(save.exit, save.text).toBe(0);
    const after = await printedWords(file);
    const [old, now] = [before.find((w) => w.text === "598.20"), after.find((w) => w.text === "1,184.40")];
    expect({ off: Math.abs((now?.x1 ?? 0) - (old?.x1 ?? 99)) < 0.2, y: now?.y, font: now?.font }).toEqual({
      off: true,
      y: old?.y,
      font: old?.font,
    });
    const rest = (ws: typeof before, own: PrintedWord | undefined): string[] => ws.filter((w) => w !== own).map((w) => `${w.text} ${w.x0} ${w.y}`);
    expect(rest(after, now)).toEqual(rest(before, old));
  });

  it("closes up the rest of its line, and keeps the next line and the next column", async () => {
    const file = written(
      "Lines.pdf",
      drawnPdf([[
        words(72, 100, "The fair opens on 18 March at noon."),
        words(72, 114, "Bring a chair and a coat for the evening."),
        words(400, 100, "Gate 2"),
      ]]),
    );
    const before = await printedWords(file);
    const save = await wordsMade(file, [["18 March", "2 May"]]);
    const after = await printedWords(file);
    const at = (ws: typeof before, t: string): number => ws.find((w) => w.text === t)?.x0 ?? Number.NaN;
    expect(save.exit).toBe(0);
    expect(after.map((w) => w.text).join(" ")).toBe(
      "The fair opens on 2 May at noon. Bring a chair and a coat for the evening. Gate 2",
    );
    // One blank before the word after them, as before the change.
    const gap = (ws: typeof before, a: string, b: string): number => at(ws, b) - (ws.find((w) => w.text === a)?.x1 ?? 0);
    expect(Math.abs(gap(after, "May", "at") - gap(before, "March", "at"))).toBeLessThan(1);
    expect([at(after, "Gate"), at(after, "Bring")]).toEqual([at(before, "Gate"), at(before, "Bring")]);
  });
});

/** A page of Letter paper, its content `content` whose fonts are Helvetica as /F1 and whose /Resources gain `more`; then `objects`. */
const letter = (content: string, more = "", objects: readonly string[] = []): string =>
  written(
    "Letter.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> ${more} >> >>`,
      stream("", content),
      HELVETICA,
      ...objects,
    ]),
  );

describe("the ways a page draws its words", () => {
  const cases: readonly (readonly [string, string])[] = [
    ["kerned in one array", "BT /F1 12 Tf 72 700 Td [(Entry )-20(costs )(1)15(2)-3( pounds)] TJ ET"],
    ["split over several strings", "BT /F1 12 Tf 72 700 Td (Entry costs 1) Tj (2 po) Tj (unds) Tj ET"],
    ["on the next line's operator", "BT /F1 12 Tf 14 TL 72 714 Td (Entry costs 12 pounds) ' ET"],
    ["with the spaces its operator sets", 'BT /F1 12 Tf 14 TL 72 714 Td 2 0.3 (Entry costs 12 pounds) " ET'],
    ["scaled by its matrix", "q 0.5 0 0 0.5 0 0 cm BT /F1 1 Tf 24 0 0 24 144 1400 Tm (Entry costs 12 pounds) Tj ET Q"],
  ];
  it.each(cases)("changes a figure %s", async (_, content) => {
    const file = letter(`${content}\nBT /F1 12 Tf 72 600 Td (Pay at the gate.) Tj ET`);
    const before = await printedWords(file);
    const save = await wordsMade(file, [["12 pounds", "15 pounds"]]);
    expect(save.exit, save.text).toBe(0);
    const after = await printedWords(file);
    expect(after.map((w) => w.text).join(" ")).toBe("Entry costs 15 pounds Pay at the gate.");
    after.forEach((w, k) => expect(Math.abs(w.x0 - (before[k]?.x0 ?? Number.NaN))).toBeLessThan(0.2));
  });

  it("changes a figure of a font of two bytes a code, read by its map to text", async () => {
    const file = written("Any.pdf", drawnPdf([[inAny(72, 100, "Entry costs 12 pounds"), inAny(72, 130, "Gate 5")]]));
    expect((await wordsMade(file, [["12", "15"]])).exit).toBe(0);
    expect(await printedText(file)).toBe("Entry costs 15 pounds Gate 5");
  });

  it("changes a figure inside a form the page draws, and not where another page draws it", async () => {
    const page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /XObject << /Head 6 0 R >> /Font << /F1 7 0 R >> >> >>";
    const file = written(
      "Heads.pdf",
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
        page,
        page,
        stream("", "q /Head Do Q BT /F1 12 Tf 72 600 Td (Pay at the gate.) Tj ET"),
        stream(
          "/Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << /Font << /F1 7 0 R >> >>",
          "BT /F1 14 Tf 72 700 Td (Entry costs 12 pounds) Tj ET",
        ),
        HELVETICA,
      ]),
    );
    expect((await wordsMade(file, [["12 pounds", "15 pounds"]])).exit).toBe(0);
    expect([await printedText(file, 1), await printedText(file, 2)]).toEqual([
      "Entry costs 15 pounds Pay at the gate.",
      "Entry costs 12 pounds Pay at the gate.",
    ]);
  });
});

describe("a change a page does not take", () => {
  it("names a new line and ao's own line, writes neither, and writes the rest", async () => {
    const file = card();
    await runAo(["open", file], {});
    const page = join(`${file}.ao`, "pages", "01.md");
    const text = readFileSync(page, "utf8").replace("31 pounds", "33 pounds").replace("# Page 1 of 1", "# Page 1 of 2");
    writeFileSync(page, `${text}Children ride free.\n`);
    const save = await runAo(["save", file], {});
    expect(save.exit).toBe(1);
    expect(await printedText(file)).toBe("Tandem hire Half day: 18 pounds Full day: 33 pounds");
    expect(save.text).toContain("pages/01.md line 1: it is ao's own line about the page");
    expect(save.text).toMatch(/pages\/01\.md line \d+: the page prints no line there/u);
    expect(readFileSync(page, "utf8")).not.toContain("Children ride free.");
  });

  it("keeps the cells of a table's rows apart", async () => {
    const file = table();
    const save = await wordsMade(file, [["85.00 · ", "85.00 "]]);
    expect({ exit: save.exit, why: save.text.includes("another number of cells") }).toEqual({ exit: 1, why: true });
    expect(await printedText(file)).toContain("85.00");
  });
});

describe("a word in letters of more than one size", () => {
  const RAISED = "BT /F1 12 Tf 72 700 Td (The fair is on the 21) Tj 7 0 0 7 178.2 704 Tm /F1 1 Tf (st) Tj 1 0 0 1 187 700 Tm /F1 12 Tf (of May.) Tj ET";
  const INITIAL = [
    "BT /F1 48 Tf 72 665 Td (T) Tj ET",
    ...["he keeper of the lower lock", "opens the gates at high water", "and shuts them when it turns,"].map(
      (l, k) => `BT /F1 12 Tf 104 ${691 - 14 * k} Td (${l}) Tj ET`,
    ),
    "BT /F1 12 Tf 72 649 Td (whatever the hour of the night.) Tj ET",
  ].join("\n");
  const sizes = async (file: string, y: number): Promise<string[]> =>
    (await printedWords(file)).filter((w) => Math.abs(w.y - y) < 6 && w.size !== 12).map((w) => `${w.text} ${w.size}`);

  it("keeps the raised letters after a figure raised", async () => {
    const file = letter(RAISED);
    const save = await wordsMade(file, [["21st", "22nd"]]);
    expect(save.exit, save.text).toBe(0);
    expect({ text: (await printedText(file)).replace(/ /gu, ""), raised: await sizes(file, 88) }).toEqual({
      text: "Thefairisonthe22ndofMay.",
      raised: ["nd 7"],
    });
  });

  it("draws the first letter alone as large as the large one it stands for", async () => {
    const file = letter(INITIAL);
    const save = await wordsMade(file, [["The keeper", "Our keeper"]]);
    expect(save.exit, save.text).toBe(0);
    expect(await sizes(file, 127)).toEqual(["O 48"]);
    expect(await printedText(file)).toContain("ur keeper of the lower lock");
  });
});
