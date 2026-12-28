// Letters that a drawing lacks, as their typeface is neither in the file nor on the machine: a look says so beside the
// page, and where the machine has a typeface for them it draws a PDF with it and says which.
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { madeFont } from "./testing/made-font.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { run, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const TENANT = "借主は田中です";
const WITNESS = "番号は山田です";
const hex = (text: string): string => [...text].map((ch) => ch.charCodeAt(0).toString(16).padStart(4, "0")).join("");

/** A page of two lines in a font that the file names and does not hold, under one in Helvetica. */
const lease = (base = "HeiseiMin-W3"): string =>
  written(
    "Lease.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >>",
      stream("", `BT /F1 12 Tf 72 700 Td (Slip Road) Tj ET BT /F2 12 Tf 72 660 Td <${hex(TENANT)}> Tj ET BT /F2 12 Tf 72 640 Td <${hex(WITNESS)}> Tj ET`),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
      `<< /Type /Font /Subtype /Type0 /BaseFont /${base} /Encoding /UniJIS-UCS2-H /DescendantFonts [7 0 R] >>`,
      `<< /Type /Font /Subtype /CIDFontType0 /BaseFont /${base} /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 2 >> /DW 1000 /FontDescriptor 8 0 R >>`,
      `<< /Type /FontDescriptor /FontName /${base} /Flags 6 /FontBBox [0 -200 1000 900] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >>`,
    ]),
  );

/** A machine whose fonts are those given alone. */
function machine(file: string, fonts: readonly { readonly family: string; readonly letters: string }[]): NodeJS.ProcessEnv {
  const home = join(dirname(file), "home");
  const dir = join(home, "share", "fonts");
  mkdirSync(dir, { recursive: true });
  for (const { family, letters } of fonts) writeFileSync(join(dir, `${family}.ttf`), madeFont({ family, letters: [...new Set(letters)].join(""), outlines: "truetype" }));
  return { HOME: home, XDG_DATA_HOME: join(home, "share"), XDG_DATA_DIRS: join(home, "none") };
}

/** How many dark pixels the drawing of page 1 has. */
function dark(file: string): number {
  const { rgb } = decodePng(new Uint8Array(readFileSync(join(`${file}.pages`, "page-01.png"))));
  let n = 0;
  for (let k = 0; k < rgb.length; k += 3) if ((rgb[k] ?? 255) < 128) n++;
  return n;
}

describe("a look at a PDF whose font is not in the file", () => {
  it("says how many lines of which page lack letters where no typeface here has them", async () => {
    const file = lease();
    const look = await runAo(["look", file], machine(file, [{ family: "Quay Sans", letters: "abc" }]));
    expect(look.exit, look.text).toBe(0);
    expect(look.text).toContain('2 lines of page 1 lack letters in the drawing: "HeiseiMin-W3" is not in the file, and no typeface here has its letters.');
  });

  it("draws them with a typeface that is here, and says which", async () => {
    const file = lease();
    await runAo(["look", file], machine(file, []));
    const without = dark(file);
    const look = await runAo(["look", file], machine(file, [{ family: "Quay Mincho", letters: TENANT + WITNESS }]));
    expect(look.text).toContain('"HeiseiMin-W3" is not in the file: its letters are drawn here with "Quay Mincho".');
    expect(look.text).not.toContain("lack");
    expect(dark(file)).toBeGreaterThan(without * 2);
  });

  it("says what is still missing where that typeface has some of the letters", async () => {
    const file = lease();
    const look = await runAo(["look", file], machine(file, [{ family: "Quay Mincho", letters: TENANT }]));
    expect(look.text).toContain('its letters are drawn here with "Quay Mincho"');
    expect(look.text).toContain('1 line of page 1 lacks letters in the drawing: "HeiseiMin-W3" is not in the file, and the typeface here for it lacks some of its letters.');
  });

  it("reads a font's name in the encoding it is written in", async () => {
    // "ＭＳ 明朝" in Shift JIS, as programs of that country write it.
    const file = lease("#82l#82r#20#96#BE#92#A9");
    const look = await runAo(["look", file], machine(file, []));
    expect(look.text).toContain('"ＭＳ 明朝" is not in the file');
  });

  it("calls a font that the file holds and nobody can read what it is", async () => {
    const file = lease("QUAYAB+HeiseiMin-W3");
    const look = await runAo(["look", file], machine(file, []));
    expect(look.text).toContain('2 lines of page 1 lack letters in the drawing: "HeiseiMin-W3" cannot be read in the file.');
  });

  it("has them in the drawing that opening the file makes too", async () => {
    const file = lease();
    await runAo(["look", file], machine(file, []));
    const without = dark(file);
    const open = await runAo(["open", file], machine(file, [{ family: "Quay Mincho", letters: TENANT + WITNESS }]));
    expect(open.text).toContain('"HeiseiMin-W3" is not in the file: its letters are drawn here with "Quay Mincho".');
    expect(dark(file)).toBeGreaterThan(without * 2);
  });

  it("says nothing of a page whose letters are all drawn", async () => {
    const file = written("Sign.pdf", drawnPdf([[words(72, 60, "Tandem yard", "B 20")]]));
    const look = await runAo(["look", file], machine(file, []));
    expect(look.text).not.toMatch(/not in the file|lacks? letters/u);
  });
});

describe("a look at a file that LibreOffice draws", () => {
  const SAID = "Not in the drawing, where boxes or gaps stand for them, as no typeface here has these letters:";
  const soffice = (): NodeJS.ProcessEnv => cannedSoffice([textPdf([["Berths for hire."]])]).env;

  it("names the letters of a slide that no typeface here has", async () => {
    const file = written("Berths.pptx", smallDeck("Berths", [{ layout: "Title Only", pieces: [titleOf("Berths ཡིག for hire")] }]));
    const without = await runAo(["look", file], { ...machine(file, [{ family: "Quay Sans", letters: "abc" }]), ...soffice() });
    expect(without.text).toContain(`${SAID} "ཡིག" on slide 1. The file has them.`);
    const having = await runAo(["look", file], { ...machine(file, [{ family: "Quay Uchen", letters: "ཡིག" }]), ...soffice() });
    expect(having.text).not.toContain(SAID);
  });

  it("names those of a Word file, and none that every text face has", async () => {
    const file = wordFile("Berths.docx", `<w:p>${run("Berths for hire. 😀 Zoë’s – 5 €")}</w:p>`);
    const look = await runAo(["look", file], { ...machine(file, [{ family: "Quay Sans", letters: "abc€" }]), ...soffice() });
    expect(look.text).toContain(`${SAID} "😀". The file has them.`);
  });
});
