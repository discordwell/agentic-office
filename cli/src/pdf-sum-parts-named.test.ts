// A total a form's own script computes (AFSimple_Calculate SUM) is shown in fields.md with the parts it adds, each
// named so it is one field of the form: by its label where no other field carries that label, else by its {anchor}.
// A key such as /R#65ct holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1 7.3.5).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const COLUMNS = [
  ["plums", "Plums", 200],
  ["quinces", "Quinces", 300],
  ["damsons", "Damsons", 400],
] as const;
const ROWS = [
  ["one", "round one at the orchard", 640],
  ["two", "round two at the orchard", 610],
  ["total", "orchard total", 580],
] as const;

/**
 * A Letter page with a grid of fields, ROWS by COLUMNS, row labels at the left and column heads on top; each column's
 * total is the form's sum of its two rounds. Objects 1 to 6 are the form; the fields are 7 on, column by column.
 */
function form(): Uint8Array {
  const printed = [
    "BT /F1 14 Tf 40 740 Td (Brackenfold orchard pickings) Tj ET",
    ...COLUMNS.map(([, head, x]) => `BT /F1 10 Tf ${x} 665 Td (${head}) Tj ET`),
    ...ROWS.map(([, label, y]) => `BT /F1 9 Tf 40 ${y + 6} Td (${label}) Tj ET`),
  ].join("\n");
  const fields = COLUMNS.flatMap(([col, head, x]) =>
    ROWS.map(([row, label, y]) => {
      const sum = `/AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\("SUM", new Array \\("one_${col}", "two_${col}"\\)\\);) >> >> /Ff 1`;
      return `<< /Sub#74ype /Widget /FT /Tx /T (${row}_${col}) /TU (${label}, ${head}) /R#65ct [${x} ${y} ${x + 90} ${y + 20}] /P 4 0 R /F 4 /DA (/Helv 0 Tf 0 g) /MK << /BC [0 0 0] >> ${row === "total" ? sum : ""} >>`;
    }),
  );
  const refs = fields.map((_, i) => `${i + 7} 0 R`);
  const totals = refs.filter((_, i) => i % 3 === 2);
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm 3 0 R >>",
    "<< /Type /Pages /Kids [4 0 R] /Count 1 >>",
    `<< /Fields [${refs.join(" ")}] /CO [${totals.join(" ")}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 6 0 R >> >> >>`,
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 6 0 R >> >> /Contents 5 0 R /Annots [${refs.join(" ")}] >>`,
    stream("", printed),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...fields,
  ]);
}

it("names each part a total adds by a label only it has, else by its anchor", async () => {
  const file = written("Orchard.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = readFileSync(join(`${file}.ao`, "fields.md"), "utf8")
    .split("\n")
    .filter((l) => /^\{\w{6}\} /u.test(l));
  const anchorOf = (l: string): string => l.slice(1, 7);
  // A line's label: what follows its anchor up to a tooltip, its brackets or its colon.
  const labelOf = (l: string): string => /^\{\w{6}\} (.*?)(?: \(|\s\[|:)/u.exec(l)?.[1] ?? "";
  const sums = lines.flatMap((l) => {
    const parts = /sum of (.*?), computed/u.exec(l)?.[1];
    return parts === undefined ? [] : [parts.split(/, | and /u)];
  });
  expect(sums).toHaveLength(3);
  for (const parts of sums) {
    expect(parts).toHaveLength(2);
    // Each part names one field: the lines its quoted label heads, or the line its anchor starts.
    const named = parts.map((p) =>
      p.startsWith("{")
        ? lines.filter((l) => anchorOf(l) === p.slice(1, -1)).length
        : lines.filter((l) => `"${labelOf(l)}"` === p).length,
    );
    expect(named).toEqual([1, 1]);
  }
});
