// A page as a picture to send: ao look takes a size on a Word file and a PDF as on a workbook and a deck, says it in
// pixels, and --clean leaves off the anchors a PDF's look draws over its fields.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { inflateSync } from "node:zlib";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { pages } from "./testing/stamp-pages.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/** A page 500 by 1,000 points with one line of black words and one empty field: grey but for what a look adds. */
const slip = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [4 0 R] /Count 1 >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 1000] /Resources << /Font << /H 3 0 R >> >> /Contents 5 0 R /Annots [6 0 R] >>",
    stream("", "BT /H 12 Tf 50 646 Td (Mooring asked for) Tj ET"),
    "<< /Type /Annot /Subtype /Widget /F 4 /P 4 0 R /Rect [50 600 300 630] /FT /Tx /T (mooring) /DA (/Helv 9 Tf 0 g) >>",
  ]);

/** A drawing's size, and how many of its pixels are neither black, grey nor white. */
function drawn(path: string): { width: number; height: number; coloured: number } {
  const png = readFileSync(path);
  const [width, height] = [png.readUInt32BE(16), png.readUInt32BE(20)];
  const data: Buffer[] = [];
  for (let at = 8; at < png.length; at += 12 + png.readUInt32BE(at))
    if (png.toString("latin1", at + 4, at + 8) === "IDAT")
      data.push(png.subarray(at + 8, at + 8 + png.readUInt32BE(at)));
  const raw = inflateSync(Buffer.concat(data));
  const row = raw.length / height;
  const depth = Math.floor(row / width);
  let coloured = 0;
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++) {
      const at = y * row + 1 + x * depth;
      if (raw[at] !== raw[at + 1] || raw[at] !== raw[at + 2]) coloured++;
    }
  return { width, height, coloured };
}

it("draws a PDF's page at the size asked, with no anchor over it where --clean asks for none", async () => {
  const file = written("Mooring slip.pdf", slip());
  const out = join(dirname(file), "pictures");
  const marked = await runAo(["look", file, "--zoom", "1.5", "--out", out], {});
  expect(marked.text.split("\n")[0]).toBe(
    "1 page of Mooring slip.pdf, at 750 × 1,500 pixels, each form field outlined with its anchor of fields.md (--clean draws none):",
  );
  const outlined = drawn(join(out, "page-01.png"));
  expect(outlined).toMatchObject({ width: 750, height: 1500 });
  expect(outlined.coloured).toBeGreaterThan(0);
  const clean = await runAo(
    ["look", file, "--pages", "1", "--zoom", "2", "--clean", "--out", out],
    {},
  );
  expect(clean.exit, clean.text).toBe(0);
  expect(clean.text.split("\n")[0]).toBe(
    "Page 1 of the 1 page of Mooring slip.pdf, at 1,000 × 2,000 pixels, with no anchors drawn:",
  );
  expect(drawn(join(out, "page-01.png"))).toEqual({ width: 1000, height: 2000, coloured: 0 });
});

it("draws a Word file's page at the size asked and says it", async () => {
  const file = wordFile("Moorings.docx", "<w:p><w:r><w:t>Moorings to let.</w:t></w:r></w:p>");
  const { env } = cannedSoffice([
    pages(["BT /F1 11 Tf 72 700 Td (Moorings to let.) Tj ET", "BT /F1 11 Tf 72 700 Td (Terms.) Tj ET"]),
  ]);
  const said = await runAo(["look", file, "--pages", "2", "--zoom", "3"], env);
  expect(said.exit, said.text).toBe(0);
  const { width, height } = drawn(join(`${file}.pages`, "page-02.png"));
  expect(height).toBe(3000);
  expect(said.text.split("\n")[0]).toBe(
    `2 pages of Moorings.docx, at ${width.toLocaleString("en-US")} × 3,000 pixels:`,
  );
});

it("refuses a size it does not draw and a workbook's switch on a PDF, with what to write", async () => {
  const file = written("Mooring slip.pdf", slip());
  expect(await runAo(["look", file, "--zoom", "9"], {})).toEqual({
    exit: 2,
    text: "ao look: --zoom takes a number from 1 to 4, such as 1.5: 1 draws a page's long side 1,000 pixels long",
  });
  const range = await runAo(["look", file, "--range", "A1:B2"], {});
  expect({ exit: range.exit, text: range.text }).toEqual({
    exit: 2,
    text: `ao look: --range draws a part of a workbook or a deck, and ${file} is neither: --pages 3 --zoom 2 draws one page larger`,
  });
});

it("takes the size and the clean page over MCP too", async () => {
  const file = written("Mooring slip.pdf", slip());
  const s = aoServer({ PATH: process.env["PATH"] ?? "" });
  try {
    const looked = await s.service.call("look", { path: file, zoom: 2, clean: true });
    expect(looked.isError, looked.text).toBe(false);
    expect(looked.images).toHaveLength(1);
    expect(drawn(join(`${file}.pages`, "page-01.png"))).toEqual({
      width: 1000,
      height: 2000,
      coloured: 0,
    });
  } finally {
    await s.close();
  }
});
