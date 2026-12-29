import { describe, expect, test } from "vitest";
import { row, sheetData } from "../../refs/refs.fixture.ts";
import { NS, parts, pivot, type PartsSpec } from "../../refs/parts/parts.fixture.ts";
import { book } from "../ops.fixture.ts";
import { move, rename, tabbed, tabRefusal, xmlOf } from "./tabs.fixture.ts";

/** A pivot table on "Other" whose cache holds `source`. */
function cached(source: string): PartsSpec {
  const spec = pivot("Other", "C3:D6", "Data", "A1:C5");
  const at = "xl/pivotCache/pivotCacheDefinition1.xml";
  const part = spec.parts?.[at];
  const text = `<pivotCacheDefinition xmlns="${NS.sml}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><cacheSource type="worksheet">${source}</cacheSource></pivotCacheDefinition>`;
  return part === undefined ? spec : { ...spec, parts: { ...spec.parts, [at]: { ...part, text } } };
}

describe("rename_sheet", () => {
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

});

describe("move_sheet", () => {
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

});
