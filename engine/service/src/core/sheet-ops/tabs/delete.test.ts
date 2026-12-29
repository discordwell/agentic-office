import { describe, expect, test } from "vitest";
import { items, ITEMS, row, sheetData } from "../../refs/refs.fixture.ts";
import { book, withActiveTab } from "../ops.fixture.ts";
import { remove, tabbed, tabRefusal, xmlOf } from "./tabs.fixture.ts";

describe("delete_sheet", () => {
  test("a delete refuses while a formula, a name or a structured reference elsewhere reads the sheet", async () => {
    const notes = sheetData(
      row(1, [["A1", "<f>SUM(Items!D2:D6)</f><v>0</v>"]]),
      row(2, [["A2", "<f>SUM(T[Total])</f><v>0</v>"]]),
    );
    const names = '<definedName name="Qty">Items!$B$2:$B$6</definedName>';
    const r = await tabRefusal(
      items({ notes, names, table: "T[[#This Row],[Qty]]*2" }),
      [remove(ITEMS, "A1:D7")],
      "would_break_references",
    );
    expect(r.readers.map((x) => [x.at, x.reads])).toEqual([
      ["Notes!A1", "Items!D2:D6"],
      ["Notes!A2", "T[Total]"],
      ["name Qty", "Items!$B$2:$B$6"],
    ]);
  });

  test("a delete of the active sheet hands the tab to the next visible sheet", async () => {
    const b = book({
      sheets: [
        { name: "A", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
        { name: "B", body: sheetData(), state: "hidden" },
        {
          name: "C",
          body: `<sheetViews><sheetView workbookViewId="0"/></sheetViews>${sheetData()}`,
        },
      ],
    });
    const after = await tabbed(withActiveTab(b, 0), [remove(1, "A1")]);
    expect([
      /activeTab="(\d+)"/u.exec(xmlOf(after, "/xl/workbook.xml") ?? "")?.[1],
      (xmlOf(after, after.model.sheets[1]?.part ?? "") ?? "").includes('tabSelected="1"'),
    ]).toEqual(["1", true]);
  });
});
