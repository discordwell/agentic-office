import { describe, expect, test } from "vitest";
import { inputAt, items, ITEMS, NOTES, row, sheetData } from "../../refs/refs.fixture.ts";
import { NS, parts, pivot, type PartsSpec } from "../../refs/parts/parts.fixture.ts";
import { book, withActiveTab } from "../ops.fixture.ts";
import { move, rename, tabbed, tabRefusal, xmlOf } from "./tabs.fixture.ts";

const readers =
  sheetData(row(1, [["A1", "<f>SUM(Items!D2:D6)</f><v>0</v>"]])) +
  '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Items!$B$2&gt;1</formula></cfRule></conditionalFormatting>' +
  '<hyperlinks><hyperlink ref="A1" location="Items!A1" display="back"/></hyperlinks>';

/** A pivot table on "Other" whose cache holds `source`. */
function cached(source: string): PartsSpec {
  const spec = pivot("Other", "C3:D6", "Data", "A1:C5");
  const at = "xl/pivotCache/pivotCacheDefinition1.xml";
  const part = spec.parts?.[at];
  const text = `<pivotCacheDefinition xmlns="${NS.sml}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><cacheSource type="worksheet">${source}</cacheSource></pivotCacheDefinition>`;
  return part === undefined ? spec : { ...spec, parts: { ...spec.parts, [at]: { ...part, text } } };
}

describe("rename_sheet", () => {
  test("a rename prints the new name, quoted, in every formula, name, rule, hyperlink and table formula that named the sheet", async () => {
    const b = await tabbed(
      items({
        notes: readers,
        names: '<definedName name="Qty">Items!$B$2:$B$6</definedName>',
        table: "Items!$F$1*2",
      }),
      [rename(1, "FY 27")],
    );
    const notes = xmlOf(b, b.model.sheets[1]?.part ?? "") ?? "";
    expect([
      b.model.sheets.map((s) => s.name),
      inputAt(b, NOTES, "A1"),
      b.model.names.map((n) => n.formula),
      b.model.sheets[1]?.conditional[0]?.rules[0]?.formulas,
      notes.includes(`location="'FY 27'!A1"`),
      b.model.sheets[0]?.tables[0]?.columns[3]?.calculated,
      b.outcome.effect.coordinates.renames.map((r) => [r.from, r.to]),
    ]).toEqual([
      ["FY 27", "Notes"],
      "=SUM('FY 27'!D2:D6)",
      ["'FY 27'!$B$2:$B$6"],
      ["'FY 27'!$B$2>1"],
      true,
      "'FY 27'!$F$1*2",
      [["Items", "FY 27"]],
    ]);
  });

  test("a change of case alone renames; the same name is no change; a taken or a bad name refuses with a free one", async () => {
    const b = await tabbed(items(), [rename(1, "ITEMS")]);
    const same = await tabRefusal(items(), [rename(1, "Items")], "no_change");
    const taken = await tabRefusal(items(), [rename(1, "notes")], "sheet_name_invalid");
    const bad = await tabRefusal(items(), [rename(1, "a/b")], "sheet_name_invalid");
    expect([
      b.model.sheets[0]?.name,
      same.why,
      [taken.why, taken.free],
      [bad.why, bad.free],
    ]).toEqual(["ITEMS", "same_text", ["taken", "notes (2)"], ["bad_character", "ab"]]);
  });

  test("a pivot cache's source takes the sheet's new name, given by itself or in a range's name, and another workbook's keeps its own", async () => {
    const at = "/xl/pivotCache/pivotCacheDefinition1.xml";
    const source = async (xml: string): Promise<string | undefined> => {
      const b = await tabbed(parts(cached(xml)), [rename(1, "Q1 '31")]);
      expect(b.model.kept.filter((k) => k.kind === "pivot_table").map((k) => k.occupies[0]?.sheet)).toEqual([2]);
      return /<cacheSource[^>]*>(.*)<\/cacheSource>/u.exec(xmlOf(b, at) ?? "")?.[1];
    };
    expect([
      await source('<worksheetSource ref="A1:C5" sheet="Data"/>'),
      await source('<worksheetSource name="Data!$A$1:$C$5"/>'),
      await source('<worksheetSource ref="A1:C5" sheet="data"/><worksheetSource ref="A1:C5" sheet="Other"/>'),
      await source('<worksheetSource ref="A1:C5" sheet="Data" r:id="rId9"/>'),
    ]).toEqual([
      `<worksheetSource ref="A1:C5" sheet="Q1 '31"/>`,
      `<worksheetSource name="'Q1 ''31'!$A$1:$C$5"/>`,
      `<worksheetSource ref="A1:C5" sheet="Q1 '31"/><worksheetSource ref="A1:C5" sheet="Other"/>`,
      '<worksheetSource ref="A1:C5" sheet="Data" r:id="rId9"/>',
    ]);
  });

  test("a formula the tokenizer cannot read that names the sheet refuses the rename", async () => {
    const notes = sheetData(row(1, [["A1", "<f>SUM(Items!B2:B4</f><v>0</v>"]]));
    const r = await tabRefusal(items({ notes }), [rename(1, "Lines")], "formula_unparsed");
    expect(r.cells).toEqual(["Notes!A1"]);
  });
});

describe("move_sheet", () => {
  test("a move puts the sheet after another, and every position that counts sheets follows it", async () => {
    const names =
      '<definedName name="_xlnm.Print_Area" localSheetId="1">Notes!$A$1:$B$2</definedName>';
    const b = await tabbed(withActiveTab(items({ names }), 1), [move(ITEMS, NOTES)]);
    const wb = xmlOf(b, "/xl/workbook.xml") ?? "";
    expect([
      b.model.sheets.map((s) => s.name),
      b.model.names.map((n) => [n.name, n.scope]),
      /activeTab="(\d+)"/u.exec(wb)?.[1],
    ]).toEqual([["Notes", "Items"], [["_xlnm.Print_Area", NOTES]], "0"]);
  });

  test("a move that changes the sheets of a 3D reference refuses; one that keeps them applies", async () => {
    const one = (name: string, body: string) => ({ name, body });
    const three = book({
      sheets: [
        one("Jan", sheetData(row(1, [["A1", "<v>1</v>"]]))),
        one("Feb", sheetData(row(1, [["A1", "<v>2</v>"]]))),
        one("Sum", sheetData(row(1, [["A1", "<f>SUM(Jan:Feb!A1)</f><v>3</v>"]]))),
      ],
    });
    const r = await tabRefusal(three, [move(1, 3)], "three_d_reference");
    const b = await tabbed(three, [move(3, null)]);
    expect([r.formulas, b.model.sheets.map((s) => s.name)]).toEqual([
      ["Sum!A1: =SUM(Jan:Feb!A1)"],
      ["Sum", "Jan", "Feb"],
    ]);
  });

  test("a move to where the sheet stands is no change", async () => {
    const r = await tabRefusal(items(), [move(NOTES, ITEMS)], "no_change");
    expect(r.why).toBe("already_formatted");
  });
});
