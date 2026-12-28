// A number or formula written in a new cell right under a block takes the number format its column shows, as a cell
// of a `+ |` row does, so a `→ 6.9%` the line was written with is what the cell shows; under a total row too, whose
// number format is its column's, while the total's bold stays the total's. A look line of the same save comes first.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const BOLD = { font: { bold: true } };
const COUNT = { numFmt: "#,##0" };
const RATE = { numFmt: "0.0%" };

/** Sheet "Combs": combs a yard in two years and the change, the counts shown #,##0 and the change 0.0%, a bold total. */
function combs(): XSheet {
  const s = new XSheet("Combs");
  s.line(1, 1, ["yard", "2025", "2026", "change"].map((v) => ({ v, s: BOLD })));
  const yards: [string, number, number][] = [
    ["Ostrel", 1200, 1350],
    ["Brindwell", 860, 817],
    ["Tavish", 540, 612],
  ];
  yards.forEach(([yard, was, now], k) =>
    s.line(k + 2, 1, [
      { v: yard },
      { v: was, s: COUNT },
      { v: now, s: COUNT },
      { f: `C${k + 2}/B${k + 2}-1`, v: now / was - 1, s: RATE },
    ]),
  );
  s.line(5, 1, [
    { v: "all", s: BOLD },
    { f: "SUM(B2:B4)", v: 2600, s: { ...COUNT, ...BOLD } },
    { f: "SUM(C2:C4)", v: 2779, s: { ...COUNT, ...BOLD } },
    { f: "C5/B5-1", v: 2779 / 2600 - 1, s: { ...RATE, ...BOLD } },
  ]);
  return s;
}

const NEW = ["A6: outyard, not in the three", "B6: =B5*2.5 → 6,500", "C6: =C5*2.5 → 6,948", "D6: =C6/B6-1 → 6.9%"];

/** Row 6's cells B to D as saved: each one's number format, and bold where it is. */
function saved(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 3, 4].map((col) => {
    const k = m.model.styles.classOf(s?.cells.get(6, col)?.xf ?? (0 as never));
    return `${k?.numberFormat.code ?? "General"}${k?.font.bold === true ? " bold" : ""}`;
  });
}

/** The workbook opened, the new cells written after the total's line, `format` added to format.md, saved. */
async function written(format: string): Promise<{ file: string; receipt: string; sheet: string }> {
  const file = bookFile("Combs.xlsx", [combs()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Combs.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${NEW.join("\n")}\n`);
  const looks = join(`${file}.ao`, "format.md");
  if (format !== "") writeFileSync(looks, `${readFileSync(looks, "utf8").trimEnd()}\n${format}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text, sheet: readFileSync(sheet, "utf8") };
}

it("takes the number format of the cell above, not the total's bold, and shows what its line said", async () => {
  const { file, receipt, sheet } = await written("");
  expect(saved(file)).toEqual(["#,##0", "#,##0", "0.0%"]);
  expect(receipt).toContain("number 0.0% from D5");
  expect(sheet).toMatch(/^D6: =C6\/B6-1 → 6\.9%$/mu);
});

it("leaves a cell the same save's look line names to that line", async () => {
  const { file } = await written("D6: number 0.00%");
  expect(saved(file)[2]).toBe("0.00%");
});
