import { describe, expect, test } from "vitest";
import { packagePart } from "../../opc/index.ts";
import { items, ITEMS, NOTES, row, sheetData } from "../../refs/refs.fixture.ts";
import { book, withActiveTab } from "../ops.fixture.ts";
import { remove, tabbed, tabRefusal, xmlOf } from "./tabs.fixture.ts";

describe("delete_sheet", () => {
  test("a delete takes the sheet, its scoped names and every part only it reaches, and renumbers the rest", async () => {
    const names =
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Items!$A$1:$D$7</definedName>' +
      '<definedName name="Here" localSheetId="1">Notes!$A$1</definedName>';
    const b = await tabbed(withActiveTab(items({ names, table: "$F$1*2" }), 0), [
      remove(ITEMS, "A1:D7"),
    ]);
    const types = xmlOf(b, "/[Content_Types].xml") ?? "";
    expect([
      b.model.sheets.map((s) => s.name),
      b.model.names.map((n) => [n.name, n.scope]),
      packagePart(b.doc, "/xl/worksheets/sheet1.xml") === undefined,
      packagePart(b.doc, "/xl/tables/table1.xml") === undefined,
      types.includes("table1.xml") || types.includes("sheet1.xml"),
      /activeTab="(\d+)"/u.exec(xmlOf(b, "/xl/workbook.xml") ?? "")?.[1] ?? "0",
      b.outcome.effect.coordinates.removed,
      b.outcome.structure[0]?.removed,
    ]).toEqual([
      ["Notes"],
      [["Here", NOTES]],
      true,
      true,
      false,
      "0",
      [{ sheet: ITEMS, op: 1 }],
      ["name _xlnm.Print_Area, scoped to Items"],
    ]);
  });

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

  test("a delete whose expectUsed is not the sheet's used range refuses, showing the used range", async () => {
    const r = await tabRefusal(items(), [remove(ITEMS, "A1:D6")], "expected_value_mismatch");
    expect([r.at, r.expect, r.now.shown]).toEqual(["Items", "A1:D6", "A1:D7"]);
  });

  test("the last visible sheet cannot be deleted", async () => {
    const b = book({
      sheets: [
        { name: "A", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
        { name: "B", body: sheetData(), state: "hidden" },
      ],
    });
    const r = await tabRefusal(b, [remove(1, "A1")], "last_visible_sheet");
    expect(r.sheet).toBe("A");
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
