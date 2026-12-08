// A box grows within its printed cell, whatever another row draws near the cell's border. LibreOffice draws a table's
// lines as separate paths and a tick box as a square: a square in a lower row whose side lies under a cell's border,
// within a point and a half, read first, swallowed the border's piece in the row above (padron form, M2: the birth
// date found no cell, kept its 12.9 pt box, and Preview cut it through the middle).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/**
 * A Letter page that sets /NeedAppearances: a row from 700 to 675 pt of two cells parted at x 220, a tick box and a
 * label in the first, a several-line box 54.85 by 12.9 pt at 9.5 pt in the second; under it a row from 675 to 650 pt
 * of one cell with a tick box whose left side lies at x 220.5. Each tick box is a stroked square, as LibreOffice
 * draws one.
 */
const form = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /NeedAppearances true /DR << /Font << /TiRo 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream(
      "",
      [
        "0.5 0.5 0.5 RG 0.5 w",
        "100 700 m 400 700 l S",
        "100 675 m 400 675 l S",
        "100 650 m 400 650 l S",
        "100 700 m 100 650 l S",
        "400 700 m 400 650 l S",
        "220 700 m 220 675 l S",
        "0 0 0 RG 0.95 w 105 680 9.55 9.55 re S",
        "220.5 655 9.55 9.55 re S",
        "BT /F1 9 Tf 120 682 Td (Born) Tj ET",
      ].join("\n"),
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (Born) /TU (Born) /Ff 4096 /DA (0.5 g /TiRo 9.5 Tf) /Subtype /Widget /P 3 0 R /F 4 /Rect [224 677 278.85 689.9] >>",
  ]);

const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");

/** The field's body as the file's last revision writes it. */
const fieldOf = (file: string): string =>
  [...readFileSync(file, "latin1").matchAll(/6 0 obj\b([\s\S]*?)endobj/gu)].at(-1)?.[1] ?? "";

describe("a box in a printed cell another row draws near", () => {
  it("grows within its cell to show the value at the form's size", async () => {
    const file = written("Cell.pdf", form());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = readFileSync(fieldsPath(file), "utf8").split("\n");
    const filled = lines.map((l) =>
      l.startsWith("{") && l.includes("} Born") ? `${l} 09/04/1952` : l,
    );
    writeFileSync(fieldsPath(file), filled.join("\n"));
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).not.toContain("Left to fix");
    const body = fieldOf(file);
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "")
      .trim()
      .split(/\s+/u)
      .map(Number);
    // Inside the second cell, taller than the form drew it, at the form's 9.5 pt: Preview sets a 10 pt line's
    // baseline 13 pt under the box's top and shows digits whole 3.1 pt above its bottom (macOS 26.5's PDFKit).
    expect(x0 >= 220 && x1 <= 400 && y0 >= 675 && y1 <= 700).toBe(true);
    expect(y1 - y0).toBeGreaterThanOrEqual(13 + 0.2 + 3.1);
    const size = Number(/\/DA\s*\(([^)]*)\)/u.exec(body)?.[1]?.match(/([\d.]+)\s+Tf/u)?.[1]);
    expect(size).toBe(9.5);
  });
});
