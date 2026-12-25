// ao check on a workbook whose change left two sheets selected together, as Excel then types into both; and not where
// the old file had them so, or where the other one is hidden.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** Sheets "Boats", "Crew" and "Tides", those of `selected` selected, opening on the last of them or on `opens`. */
function book(selected: readonly number[], hidden?: number, opens = selected.at(-1) ?? 0): string {
  const sheets = ["Boats", "Crew", "Tides"].map((name, k) => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "Name" }, { v: "Berth" }]);
    s.line(2, 1, [{ v: `${name} one` }, { v: 4 + k }]);
    return s;
  });
  let bytes: Uint8Array = readFileSync(bookFile("Regatta.xlsx", sheets));
  for (const k of [0, 1, 2])
    bytes = editedPart(bytes, `xl/worksheets/sheet${k + 1}.xml`, (xml) => {
      const bare = xml.replace(/ tabSelected="1"/gu, "");
      const view = `<sheetView${selected.includes(k) ? ' tabSelected="1"' : ""} workbookViewId="0"/>`;
      return /<sheetView[ >]/u.test(bare) ? bare.replace(/<sheetView /u, selected.includes(k) ? '<sheetView tabSelected="1" ' : "<sheetView ") : bare.replace(/<sheetData/u, `<sheetViews>${view}</sheetViews><sheetData`);
    });
  bytes = editedPart(bytes, "xl/workbook.xml", (xml) => {
    const views = `<bookViews><workbookView activeTab="${opens}"/></bookViews>`;
    const shown = /<bookViews>.*?<\/bookViews>/su.test(xml) ? xml.replace(/<bookViews>.*?<\/bookViews>/su, views) : xml.replace("<sheets>", `${views}<sheets>`);
    return hidden === undefined ? shown : shown.replace(new RegExp(`<sheet (name="${["Boats", "Crew", "Tides"][hidden] ?? ""}")`, "u"), '<sheet state="hidden" $1');
  });
  return written("Regatta.xlsx", bytes);
}

it("names sheets that a change left selected together, with the one to leave so", async () => {
  const was = book([0]);
  expect(await findings(book([0, 2]), was)).toEqual([
    '- sheets "Boats" and "Tides": are selected together, so that Excel opens them as a group and what is typed into one goes into the same cells of the other. Leave "Tides" alone selected (openpyxl: sheet.sheet_view.tabSelected = False for "Boats").',
  ]);
  expect(await findings(book([0, 1, 2]), was)).toEqual([expect.stringMatching(/the same cells of the others\. Leave "Tides" alone selected .* for "Boats" and "Crew"\)\.$/u)]);
});

it("names the old sheet left selected beside the one a script opens the workbook on, which says nothing of itself", async () => {
  expect(await findings(book([0], undefined, 2), book([0]))).toEqual([
    expect.stringMatching(/^- sheets "Boats" and "Tides": are selected together, .* Leave "Tides" alone selected \(openpyxl: sheet\.sheet_view\.tabSelected = False for "Boats"\)\.$/u),
  ]);
  expect(await findings(book([0], undefined, 2), copied(book([0], undefined, 2), "was.xlsx"))).toEqual([]);
});

it("says nothing of one sheet selected, of a hidden one, or where the old file had them so", async () => {
  expect(await findings(book([2]), book([0]))).toEqual([]);
  expect((await findings(book([0, 2], 0), book([2], 0))).filter((l) => l.includes("selected"))).toEqual([]);
  const grouped = book([0, 2]);
  expect(await findings(grouped, copied(book([0, 1]), "was.xlsx"))).toEqual([]);
});
