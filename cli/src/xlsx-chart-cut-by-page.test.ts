// A chart a save adds where a printed page ends prints its top on one page and the rest on the next: the receipt says
// so, with the row the page ends at and the line that prints it whole, as it says a chart that runs past the first page
// across. It said nothing, and neither did the folder.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Tilth": forty plots and their bushels, rows 2 to 41, which print on one page and some of a second. */
function plots(): XSheet {
  const s = new XSheet("Tilth");
  s.line(1, 1, [{ v: "Plot" }, { v: "Bushels" }]);
  for (let k = 1; k <= 40; k++) s.line(k + 1, 1, [{ v: `Plot ${k}` }, { v: 10 + ((k * 7) % 13) }]);
  return s;
}

/** The workbook opened, a column chart of the plots added at `at`, saved: the receipt. */
async function charted(at: string): Promise<string> {
  const file = bookFile("Tilth.xlsx", [plots()]);
  await runAo(["open", file], COMMAND_ENV);
  const charts = join(`${file}.ao`, "charts.md");
  const line = `chart: column "Bushels" · at ${at} · categories A2:A41 · series B2:B41 named B1`;
  writeFileSync(charts, `${readFileSync(charts, "utf8").replace(/\n*$/u, "\n")}## Tilth\n${line}\n`);
  return (await savedByCommand(file)).text;
}

describe("a chart a save adds", () => {
  it("across the end of a printed page is named with the row the page ends at", async () => {
    const receipt = await charted("D39:I58");
    expect(receipt).toMatch(
      /^- Tilth chart 1 "Bushels" at D39:I58 prints cut across pages 1 and 2 down, as page 1 ends at row \d+: an `at` on its line in charts\.md within one page's rows prints it whole$/mu,
    );
  });

  it("within one page's rows is not", async () => {
    const receipt = await charted("D2:I20");
    expect(receipt).toMatch(/^Saved Tilth\.xlsx: 1 change written/u);
    expect(receipt).not.toContain("prints cut across");
  });
});
