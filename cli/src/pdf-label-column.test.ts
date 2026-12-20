// A form's labels set one under another at the left, each on the line of its own box, read as one block of running
// text by the page's reader, still name their boxes: each box takes the words on its line, not the line above.
// Where a label stays uncertain and the field's tooltip says other words, the receipt names the field by its tooltip
// first, then by the printed label. A key such as /R#65ct holds one letter as # and its hex code, which a reader reads
// as the letter (ISO 32000-1 7.3.5).
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Each field: its label at the left of its box, its name, its tooltip, and its box's left, bottom and right. */
type Row = readonly [string, string, string, number, number, number];

const ROWS: readonly Row[] = [
  ["Your full name", "own_name", "Your full name", 202, 560, 543],
  ["Your tenant's full name, if you have one", "tenant", "Your tenant's full name, if you have one", 221, 538, 543],
  ["Number of hens kept at the croft", "hens", "Number of hens kept at the croft", 202, 516, 262],
  ["Hamlet", "hamlet", "Hamlet", 202, 494, 543],
  ["Your weekly pay", "pay", "Your weekly pay", 202, 442, 322],
  ["Your tenant's weekly rent", "rent", "Your tenant's weekly rent", 202, 420, 322],
  ["Feed bought", "feed", "Feed bought", 202, 398, 322],
];

const esc = (s: string): string => s.replace(/[()\\]/gu, "\\$&");

/** A page of ROWS (and `extra`, a box under a line of other words than its tooltip's) as a form. */
function form(rows: readonly Row[], extra: boolean): Uint8Array {
  const all: Row[] = [...rows, ...(extra ? [["", "spare", "Feed bought in winter", 202, 300, 322] as const] : [])];
  const text = [
    ...all.flatMap(([label, , , x0, y0, x1]) => [
      ...(label === "" ? [] : [`BT 0 g /H 9 Tf 52 ${y0 + 7} Td (${esc(label)}) Tj ET`]),
      `q 0.6 w 0.96 0.97 1 rg 0.3 G ${x0} ${y0} ${x1 - x0} 16 re B Q`,
    ]),
    ...(extra ? ["BT 0 g /H 9 Tf 205 334 Td (Other costs this year) Tj ET"] : []),
  ].join("\n");
  const first = 6;
  const refs = all.map((_, i) => `${first + i} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 4 0 R >> >> /DA (/Helv 9 Tf 0 g) >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 5 0 R /Resources << /Font << /H 4 0 R >> >> /Ann#6Fts [${refs}] >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    stream("", text),
    ...all.map(
      ([, name, tip, x0, y0, x1]) =>
        `<< /Type /Ann#6Ft /Sub#74ype /Widget /FT /Tx /T (${name}) /TU (${esc(tip)}) /R#65ct [${x0} ${y0} ${x1} ${y0 + 16}] /F 4 /P 3 0 R /DA (/Helv 9 Tf 0 g) /V () >>`,
    ),
  ]);
}

/** fields.md's lines of fields, each from its anchor on. */
const fieldLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "fields.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("{"));

it("labels each box of a column of labels with the words on its own line", async () => {
  const file = written("Smallholding.pdf", form(ROWS, false));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const labels = fieldLines(file).map((l) => l.replace(/^\{\w+\} /u, "").replace(/:.*$/u, ""));
  expect(labels).toEqual(ROWS.map(([label]) => label));
});

it("names a field whose label is uncertain by its tooltip first in the receipt", async () => {
  const file = written("Smallholding.pdf", form(ROWS, true));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const fields = join(`${file}.ao`, "fields.md");
  const spare = fieldLines(file).find((l) => l.includes('tooltip: "Feed bought in winter"')) ?? "";
  expect(spare).toMatch(/label uncertain/u);
  writeFileSync(fields, readFileSync(fields, "utf8").replace(spare, `${spare} 40`));
  const saved = await runAo(["save", file], {});
  expect(saved.text).toMatch(/fields\.md line \d+ Feed bought in winter \(printed: [^)]*\): "" → "40"/u);
});
