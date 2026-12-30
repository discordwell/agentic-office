// Letters that a drawing lacks, as their typeface is neither in the file nor on the machine: a look says so beside the
// page, and where the machine has a typeface for them it draws a PDF with it and says which.
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { afterEach, expect, test } from "vitest";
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

const HERE = 'its letters are drawn here with "Quay Mincho"';

test("letters of a font that is not in the PDF are drawn with a typeface that is here, which is named, in a look and as the file is opened", async () => {
  const file = lease();
  const bare = await runAo(["look", file], machine(file, [{ family: "Quay Sans", letters: "abc" }]));
  expect(bare.text).toContain('2 lines of page 1 lack letters in the drawing: "HeiseiMin-W3" is not in the file, and no typeface here has its letters.');
  const without = dark(file);
  for (const verb of ["look", "open"]) {
    const drawn = lease();
    const said = await runAo([verb, drawn], machine(drawn, [{ family: "Quay Mincho", letters: TENANT + WITNESS }]));
    expect(said.text).toContain(`"HeiseiMin-W3" is not in the file: ${HERE}.`);
    expect(said.text).not.toMatch(/lacks? letters/u);
    expect(dark(drawn)).toBeGreaterThan(without * 2);
  }
  const some = lease();
  const half = await runAo(["look", some], machine(some, [{ family: "Quay Mincho", letters: TENANT }]));
  expect(half.text).toContain(HERE);
  expect(half.text).toContain('1 line of page 1 lacks letters in the drawing: "HeiseiMin-W3" is not in the file, and the typeface here for it lacks some of its letters.');
});

test("a font is named in the encoding its name is written in, one that the file holds and nobody can read as such, and none where all is drawn", async () => {
  // "ＭＳ 明朝" in Shift JIS, as programs of that country write it.
  for (const [file, says] of [
    [lease("#82l#82r#20#96#BE#92#A9"), '"ＭＳ 明朝" is not in the file'],
    [lease("QUAYAB+HeiseiMin-W3"), '2 lines of page 1 lack letters in the drawing: "HeiseiMin-W3" cannot be read in the file.'],
  ] as const) expect((await runAo(["look", file], machine(file, []))).text).toContain(says);
  const sign = written("Sign.pdf", drawnPdf([[words(72, 60, "Tandem yard", "B 20")]]));
  expect((await runAo(["look", sign], machine(sign, []))).text).not.toMatch(/not in the file|lacks? letters/u);
});

test("the letters of a slide or a Word file that no typeface here has are named beside LibreOffice's drawing, and none that one has", async () => {
  const SAID = "Not in the drawing, where boxes or gaps stand for them, as no typeface here has these letters:";
  const look = async (file: string, family: string, letters: string): Promise<string> =>
    (await runAo(["look", file], { ...machine(file, [{ family, letters }]), ...cannedSoffice([textPdf([["Berths for hire."]])]).env })).text;
  const deck = written("Berths.pptx", smallDeck("Berths", [{ layout: "Title Only", pieces: [titleOf("Berths ཡིག for hire")] }]));
  expect(await look(deck, "Quay Sans", "abc")).toContain(`${SAID} "ཡིག" on slide 1. The file has them.`);
  expect(await look(deck, "Quay Uchen", "ཡིག")).not.toContain(SAID);
  const file = wordFile("Berths.docx", `<w:p>${run("Berths for hire. 😀 Zoë’s – 5 €")}</w:p>`);
  expect(await look(file, "Quay Sans", "abc€")).toContain(`${SAID} "😀". The file has them.`);
});
