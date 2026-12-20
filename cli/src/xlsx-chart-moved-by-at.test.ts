// A chart the workbook holds is moved by a changed `at` on its line in charts.md, as the receipt's advice for a chart
// cut by a printed page's end says: the save sets its frame over the cells the `at` names and leaves its chart part,
// series, title and look, as they were, and the receipt says where it moved from and to. It refused the line.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Trellis": forty casks and their bines, rows 2 to 41, which print on one page and some of a second. */
function casks(): XSheet {
  const s = new XSheet("Trellis");
  s.line(1, 1, [{ v: "Cask" }, { v: "Bines" }]);
  for (let k = 1; k <= 40; k++) s.line(k + 1, 1, [{ v: `Cask ${k}` }, { v: 12 + ((k * 5) % 11) }]);
  return s;
}

const CORNER =
  /<xdr:(from|to)><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/gu;

/** The parts of the saved file a chart is made of: its frame's corners and its chart part. */
function chartParts(file: string): { corners: string[]; chart: string } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = (name: string): string => {
    const read = partXml(opened.doc, name);
    return read?.ok === true ? read.xml.text : "";
  };
  const corners = [...part("/xl/drawings/drawing1.xml").matchAll(CORNER)].map(
    (m) => `${m[1] ?? ""} col ${m[2] ?? ""} row ${m[3] ?? ""}`,
  );
  return { corners, chart: part("/xl/charts/chart1.xml") };
}

describe("a chart's `at` changed on its line in charts.md", () => {
  it("moves the chart's frame to those cells and keeps its chart part", async () => {
    const file = bookFile("Trellis.xlsx", [casks()]);
    await runAo(["open", file], COMMAND_ENV);
    const charts = join(`${file}.ao`, "charts.md");
    const line = 'chart: column "Bines" · at D39:I58 · categories A2:A41 · series B2:B41 named B1';
    writeFileSync(charts, `${readFileSync(charts, "utf8").replace(/\n*$/u, "\n")}## Trellis\n${line}\n`);
    expect((await savedByCommand(file)).text).toContain("prints cut across pages 1 and 2 down");
    const before = chartParts(file);
    expect(before.corners).toEqual(["from col 3 row 38", "to col 9 row 58"]);

    const laid = readFileSync(charts, "utf8");
    expect(laid).toContain(" · at D39:I58 · ");
    writeFileSync(charts, laid.replace(" · at D39:I58 · ", " · at D2:I20 · "));
    const r = await savedByCommand(file);
    expect(r.text).toMatch(/^Saved Trellis\.xlsx: 1 change written/u);
    expect(r.text).toContain("chart 1 moved from D39:I58 to D2:I20");
    expect(r.text).not.toContain("prints cut across");
    const after = chartParts(file);
    expect(after.corners).toEqual(["from col 3 row 1", "to col 9 row 20"]);
    expect(after.chart).toBe(before.chart);
    expect(readFileSync(charts, "utf8")).toContain(" · at D2:I20 · ");
  });
});
