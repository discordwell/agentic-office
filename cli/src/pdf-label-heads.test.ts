// A form's table whose column headings sit close together in neighbouring ruled cells gives each box the heading of
// its own column, not the two run together, and its row's label: "2 · Years owned". A key such as /R#65ct holds one
// letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Each column: its left edge, its width and its heading, the last two set close in their cells. */
const COLUMNS: readonly (readonly [number, number, string])[] = [
  [48, 190, "Thing stolen"],
  [238, 50, "Years owned"],
  [288, 55, "Cost new (\\243)"],
];
const TOP = 660;
const ROWS = [TOP - 44, TOP - 64];

function losses(): Uint8Array {
  const text = [
    "0.5 w 0 G",
    "BT /H 11 Tf 48 690 Td (3. What was taken) Tj ET",
    ...COLUMNS.flatMap(([x, w, head]) => [
      `${x} ${TOP - 24} ${w} 24 re S`,
      `BT /H 8 Tf ${x + 2} ${TOP - 10} Td (${head}) Tj ET`,
    ]),
    ...ROWS.flatMap((y, i) => [
      `BT /H 7 Tf 36 ${y + 7} Td (${i + 1}) Tj ET`,
      ...COLUMNS.map(([x, w]) => `${x} ${y} ${w} 20 re S`),
    ]),
  ].join("\n");
  const boxes = ROWS.flatMap((y, i) =>
    COLUMNS.map(
      ([x, w], j) =>
        `<< /Type /Ann#6Ft /Sub#74ype /Widget /F 4 /P 4 0 R /R#65ct [${x} ${y} ${x + w} ${y + 20}] /FT /Tx /T (r${i + 1}c${j + 1}) /DA (/Helv 8 Tf 0 g) >>`,
    ),
  );
  const refs = boxes.map((_, k) => `${7 + k} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [4 0 R] /Count 1 >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /H 3 0 R >> >> /Contents 5 0 R /Ann#6Fts [${refs}] >>`,
    stream("", text),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...boxes,
  ]);
}

it("labels each box of a table by its own column's heading and its row", async () => {
  const file = written("Losses.pdf", losses());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const labels = readFileSync(join(`${file}.ao`, "fields.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("{"))
    .map((l) =>
      l
        .replace(/^\{\w+\} /u, "")
        .replace(/:$/u, "")
        .replace(/ \(label uncertain[^)]*\)$/u, ""),
    );
  expect(labels).toEqual(
    [1, 2].flatMap((row) =>
      ["Thing stolen", "Years owned", "Cost new (£)"].map((head) => `${row} · ${head}`),
    ),
  );
});
