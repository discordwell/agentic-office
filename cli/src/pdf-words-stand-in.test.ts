// A printed word changed to one with a letter the page's font does not hold, as a file embeds only the letters it
// printed: the whole word is set in one other font at the same size, the same face where it is at hand, else the
// likest, and the save then names it.
import { rmSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { madeFont } from "./testing/made-font.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { linesMade, printedText, printedWords, wordAt, wordsMade } from "./testing/printed-words.ts";

afterEach(removeCopies);

const LETTERS = "The yard closes on 27 September 4 October";
/** A page with a line in a part of Stall Gothic, which holds the letters of that line alone. */
async function notice(): Promise<{ readonly file: string; readonly font: string }> {
  const file = written("Yard notice.pdf", drawnPdf([[words(72, 60, "Tandem yard", "B 20")]]));
  const font = join(dirname(file), "Stall Gothic.otf");
  writeFileSync(font, madeFont({ family: "Stall Gothic", letters: [...new Set(LETTERS.replaceAll(" ", ""))].join(""), outlines: "truetype", spare: 0 }));
  const made = await linesMade(file, (l) => [...l, '{"Stall Gothic", 12 pt} The yard closes on 27 September']);
  expect(made.exit, made.text).toBe(0);
  return { file, font };
}

describe("a word with a letter the page's font does not hold", () => {
  it("is set whole in the same face where that is at hand", async () => {
    const { file } = await notice();
    const [before, like] = [await printedWords(file), await wordAt(file, "closes")];
    const save = await wordsMade(file, [["27 September", "4 October"]]);
    expect({ exit: save.exit, text: await printedText(file) }).toEqual({ exit: 0, text: "Tandem yard The yard closes on 4 October" });
    expect(save.text).toContain("in the page's own letters");
    const now = await printedWords(file);
    expect(now.slice(0, -2)).toEqual(before.slice(0, -2));
    const word = now.at(-1);
    expect({ ...word, font: word?.font.replace(/^[A-Z]{6}\+/u, "") }).toMatchObject({ text: "October", y: like.y, size: like.size, font: like.font.replace(/^[A-Z]{6}\+/u, "") });
  });

  it("is set in one every reader has where no other is at hand, and the save says so", async () => {
    const { file, font } = await notice();
    rmSync(font);
    const none = { HOME: join(dirname(file), "none"), XDG_DATA_HOME: join(dirname(file), "none"), XDG_DATA_DIRS: join(dirname(file), "none") };
    await runAo(["open", file], none);
    const page = join(`${file}.ao`, "pages", "01.md");
    const text = readFileSync(page, "utf8");
    rmSync(page);
    writeFileSync(page, text.replace("27 September", "4 October"));
    const save = await runAo(["save", file], none);
    expect({ exit: save.exit, text: await printedText(file) }).toEqual({ exit: 0, text: "Tandem yard The yard closes on 4 October" });
    expect(save.text).toMatch(/"4" and "October" are set in Helvetica, as the part of Stall ?Gothic in the file holds no "4" and "O"/u);
    expect(save.text).not.toContain("in the page's own letters");
  });

  it("is set in another where the page's font, not in the file, says no width for the letter", async () => {
    // As Word writes a font it does not embed: a width for each letter it printed, and 0 between them.
    const printed = "Closed in May";
    const widths = Array.from({ length: 90 }, (_, k) => (printed.includes(String.fromCharCode(32 + k)) ? 556 : 0));
    const file = written(
      "Door sign.pdf",
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
        stream("", `BT /F1 12 Tf 72 700 Td (${printed} and in May) Tj ET`),
        `<< /Type /Font /Subtype /TrueType /BaseFont /ArialMT /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 121 /Widths [${widths.join(" ")}] /FontDescriptor 6 0 R >>`,
        "<< /Type /FontDescriptor /FontName /ArialMT /Flags 32 /FontBBox [-665 -325 2000 1006] /ItalicAngle 0 /Ascent 905 /Descent -212 /CapHeight 716 /StemV 80 >>",
      ]),
    );
    const save = await wordsMade(file, [["in May and", "in July and"]]);
    expect({ exit: save.exit, text: await printedText(file) }, save.text).toEqual({ exit: 0, text: "Closed in July and in May" });
    // Each letter on the one before it, the word would be half as wide.
    const july = await wordAt(file, "July");
    expect(july.x1 - july.x0).toBeGreaterThan(16);
  });
});
