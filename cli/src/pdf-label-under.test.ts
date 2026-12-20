// A box with nothing printed at its left or over it is named by the caption printed right under it, though the box
// below that caption, named by its own words, reads the caption as the line over it. A key such as /R#65ct holds one
// letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Each box: its left, bottom, width and height, and its name. */
const BOXES: readonly (readonly [number, number, number, number, string])[] = [
  [48, 700, 200, 16, "first"],
  [100, 676, 80, 14, "first_date"],
  [48, 630, 200, 16, "second"],
  [100, 606, 80, 14, "second_date"],
];

function pledge(): Uint8Array {
  const text = [
    "0.5 w 0 G",
    "BT /H 10 Tf 48 760 Td (Part 5. Signing) Tj ET",
    "BT /H 8 Tf 48 744 Td (I confirm that the answers above are true.) Tj ET",
    "BT /H 7 Tf 48 692 Td (Signature of the first owner) Tj ET",
    "BT /H 8 Tf 48 680 Td (Date of signing) Tj ET",
    "BT /H 7 Tf 48 622 Td (Signature of the second owner) Tj ET",
    "BT /H 8 Tf 48 610 Td (Date of signing) Tj ET",
    ...BOXES.map(([x, y, w, h]) => `${x} ${y} ${w} ${h} re S`),
  ].join("\n");
  const widgets = BOXES.map(
    ([x, y, w, h, name]) =>
      `<< /Type /Ann#6Ft /Sub#74ype /Widget /F 4 /P 4 0 R /R#65ct [${x} ${y} ${x + w} ${y + h}] /FT /Tx /T (${name}) /DA (/Helv 0 Tf 0 g) >>`,
  );
  const refs = widgets.map((_, k) => `${6 + k} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [4 0 R] /Count 1 >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /H 3 0 R >> >> /Contents 5 0 R /Ann#6Fts [${refs}] >>`,
    stream("", text),
    ...widgets,
  ]);
}

it("names a box with no words at its left or over it by the caption printed right under it", async () => {
  const file = written("Pledge.pdf", pledge());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = readFileSync(join(`${file}.ao`, "fields.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("{"))
    .map((l) => l.replace(/^\{\w+\} /u, ""));
  expect(lines.filter((l) => l.startsWith("Signature of the "))).toEqual([
    "Signature of the first owner (label printed below the line):",
    "Signature of the second owner (label printed below the line):",
  ]);
  expect(lines.filter((l) => l.startsWith("Date of signing")).length).toBe(2);
});
