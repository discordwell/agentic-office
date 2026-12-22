// ao look of a workbook names a chart its pages show empty, and why; a chart that draws its figures is not named. A
// stand-in soffice draws the page.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/toc.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/** Sheet "Hives": the honey of three hives, with a chart of it. */
function hives(honey: readonly (XCell | null)[]): string {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hive" }, { v: "Honey" }]);
  ["North", "Orchard", "Wall"].forEach((v, i) => s.line(i + 2, 1, [{ v }, honey[i] ?? null]));
  s.chart = { title: "Honey by hive", from: [4, 0], to: [11, 14], series: [{ name: "Hives!$B$1", cat: "Hives!$A$2:$A$4", val: "Hives!$B$2:$B$4" }], cache: [{ cat: ["North", "Orchard", "Wall"], val: [12, 9, 15] }] };
  return written("Hives.xlsx", writeXlsx({ title: "Hives", sheets: [s], names: [], date1904: false }));
}

async function charts(file: string): Promise<string[]> {
  const { env } = cannedSoffice([textPdf([["Hive Honey", "Honey by hive"]])]);
  const { text } = await runAo(["look", file], env);
  expect(text).toContain("1 page of Hives.xlsx");
  return text.split("\n").filter((l) => l.includes('chart 1 "'));
}

describe("ao look of a workbook with a chart that draws nothing", () => {
  it("names it with the cells that give it nothing", async () => {
    expect(await charts(hives([]))).toEqual(['sheet "Hives", chart 1 "Honey by hive": it draws nothing: Hives!B2:B4 is empty. Point it at the cells that hold its figures.']);
    expect(await charts(hives([{ v: "12 kg" }, { v: "9 kg" }, { v: "15 kg" }]))).toEqual([
      'sheet "Hives", chart 1 "Honey by hive": it draws nothing: Hives!B2:B4 holds words, not numbers ("12 kg"). Store them as numbers, the unit in the heading or the number format.',
    ]);
  });

  it("says nothing of one that draws its figures", async () => {
    expect(await charts(hives([{ v: 12 }, { v: 9 }, { v: 15 }]))).toEqual([]);
  });
});
