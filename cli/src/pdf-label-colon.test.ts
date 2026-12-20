// A label the form prints with a colon at its end reads with one colon on its fields.md line and in the receipt, the
// line's own, not two.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Two boxes, each with its label at its left: "Date sown:" and "Plot". */
function form(): Uint8Array {
  const rows = [
    ["Date sown:", "sown", 560],
    ["Plot", "plot", 538],
  ] as const;
  const text = rows
    .flatMap(([label, , y]) => [
      `BT 0 g /H 9 Tf 52 ${y + 7} Td (${label}) Tj ET`,
      `q 0.6 w 0.96 0.97 1 rg 0.3 G 202 ${y} 200 16 re B Q`,
    ])
    .join("\n");
  const refs = rows.map((_, i) => `${6 + i} 0 R`).join(" ");
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 4 0 R >> >> /DA (/Helv 9 Tf 0 g) >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 5 0 R /Resources << /Font << /H 4 0 R >> >> /Ann#6Fts [${refs}] >>`,
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    stream("", text),
    ...rows.map(
      ([label, name, y]) =>
        `<< /Type /Ann#6Ft /Sub#74ype /Widget /FT /Tx /T (${name}) /TU (${label}) /R#65ct [202 ${y} 402 ${y + 16}] /F 4 /P 3 0 R /DA (/Helv 9 Tf 0 g) /V () >>`,
    ),
  ]);
}

it("writes a label that ends in a colon with one colon, on its line and in the receipt", async () => {
  const file = written("Seedbed.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const fields = lines.filter((l) => l.startsWith("{"));
  expect(fields.map((l) => l.replace(/^\{[a-z0-9]+\} /u, ""))).toEqual(["Date sown:", "Plot:"]);
  writeFileSync(path, lines.map((l) => (l.endsWith(" Date sown:") ? `${l} 3 May` : l)).join("\n"));
  const save = await runAo(["save", file], {});
  expect({
    exit: save.exit,
    named: save.text.includes('Date sown: "" → "3 May"'),
    twice: save.text.includes("::"),
  }).toEqual({ exit: 0, named: true, twice: false });
  expect(readFileSync(path, "utf8")).toContain(" Date sown: 3 May");
});
