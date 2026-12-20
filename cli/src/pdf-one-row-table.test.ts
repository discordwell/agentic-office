// A ruled table of a head row and one row under it is a table, as one of more rows is: pages/NN.md prints it on one
// line, its cells joined by " | " and its rows by " · ", not its head cells as headings and its cells a line each.
// A name such as /Sub#74ype holds one letter as # and its hex code, which a reader reads as the letter (ISO 32000-1
// 7.3.5).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const COLUMNS = [72, 252, 380];
const RIGHT = 520;
const ROW = 18;
const TOP = 700;

/** A Letter page with a ruled table of `rows`, its head row bold on grey, each word a text object of its own. */
function sheet(rows: readonly (readonly string[])[]): Uint8Array {
  const ops = ["BT /B 13 Tf 72 740 Td (Kiln run, cone eight) Tj ET"];
  rows.forEach((cells, r) => {
    const bottom = TOP - (r + 1) * ROW;
    if (r === 0) ops.push(`q 0.85 g 72 ${bottom} ${RIGHT - 72} ${ROW} re f Q`);
    ops.push(`q 0.5 w 0 G 72 ${bottom} ${RIGHT - 72} ${ROW} re S Q`);
    cells.forEach((words, c) => {
      const x0 = (COLUMNS[c] ?? 0) + 3;
      if (c > 0) ops.push(`q 0.5 w 0 G ${COLUMNS[c]} ${bottom} m ${COLUMNS[c]} ${bottom + ROW} l S Q`);
      let x = x0;
      for (const w of words.split(" ")) {
        ops.push(`BT /${r === 0 ? "B" : "R"} 9 Tf ${x} ${bottom + 5} Td (${w}) Tj ET`);
        x += (w.length + 1) * 5;
      }
    });
  });
  ops.push("BT /R 9 Tf 72 600 Td (Each bar was fired once.) Tj ET");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /R 5 0 R /B 6 0 R >> >> >>",
    stream("", ops.join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica-#42old /Encoding /WinAnsiEncoding >>",
  ]);
}

async function pageText(rows: readonly (readonly string[])[]): Promise<string> {
  const file = written("Kiln run.pdf", sheet(rows));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8");
}

const HEAD = ["Bar", "Shrink (mm)", "Warp"];

describe("a ruled table in a PDF's page text", () => {
  it("prints a head row and one row under it as one table", async () => {
    const text = await pageText([HEAD, ["Celadon slip", "4.5", "none"]]);
    expect(text).toContain("Bar | Shrink (mm) | Warp · Celadon slip | 4.5 | none");
    expect(text).not.toMatch(/^# Bar$/mu);
  });

  it("prints a head row and two rows under it as one table, as before", async () => {
    const text = await pageText([HEAD, ["Celadon slip", "4.5", "none"], ["Ochre wash", "3.9", "slight"]]);
    expect(text).toContain("Bar | Shrink (mm) | Warp · Celadon slip | 4.5 | none · Ochre wash | 3.9 | slight");
  });
});
