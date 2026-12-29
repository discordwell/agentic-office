import { expect, test } from "vitest";
import { model, sheetData } from "./fixtures/book.fixture.ts";
import type { SheetModel } from "./model.ts";

const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const styles = '<fonts><font/></fonts><fills><fill/></fills><borders><border/></borders><cellXfs><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>';
const sheet = (rest: string, ext: string): SheetModel => model({ styles, sheets: [{ name: "S", body: `${sheetData()}${rest}<extLst>${ext}</extLst>` }] }).sheets[0]!;

test("what may be typed into cells is read with its cells, its bounds and its choices, also where a newer Excel wrote it", () => {
  const rules = '<dataValidation type="list" allowBlank="1" sqref="B2:B10 D2"><formula1>"Yes,No"</formula1></dataValidation><dataValidation type="whole" operator="between" sqref="C2:C10"><formula1>1</formula1><formula2>10</formula2></dataValidation><dataValidation sqref="E1" promptTitle="Note"/>';
  const newer = `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ${X14}><x14:dataValidations count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>F1:F5</xm:sqref></x14:dataValidation></x14:dataValidations></ext>`;
  expect(sheet(`<dataValidations count="3">${rules}</dataValidations>`, newer).validations).toMatchObject([
    { type: "list", at: [{ top: 2, left: 2, bottom: 10, right: 2 }, { top: 2, left: 4, bottom: 2, right: 4 }], formula1: '"Yes,No"', listValues: ["Yes", "No"], allowBlank: true, from: "main" },
    { type: "whole", operator: "between", formula1: "1", formula2: "10" },
    { type: "any", at: [{ top: 1, left: 5, bottom: 1, right: 5 }] },
    { type: "list", at: [{ top: 1, left: 6, bottom: 5, right: 6 }], formula1: "Lists!$A$1:$A$3", listValues: null, from: "x14" },
  ]);
});

test("a colour rule is read with its cells and said as a person would", () => {
  const rules = '<conditionalFormatting sqref="F5:F211"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>0.1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="1"><formula>$B1="x"</formula></cfRule><cfRule type="colorScale" priority="3"><colorScale/></cfRule></conditionalFormatting>';
  const newer = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" priority="4" id="{1}"><x14:dataBar/></x14:cfRule><xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>`;
  expect(sheet(rules, newer).conditional).toMatchObject([
    { at: [{ top: 5, left: 6, bottom: 211, right: 6 }], from: "main", summary: "red fill when value > 0.1", rules: [{ type: "cellIs", formulas: ["0.1"], dxf: 0, priority: 2 }] },
    { summary: 'when $B1="x"; colour scale' },
    { at: [{ top: 1, left: 3, bottom: 9, right: 3 }], from: "x14", summary: "data bar" },
  ]);
});

test("a block that a newer program added is known to name cells or not, also one that nobody knows", () => {
  const lines = `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" ${X14}><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>S!A1:E1</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>`;
  const others = '<ext uri="{EBBEE5A4-8FC8-4ae8-9BB8-6C8D7CB04F7C}" xmlns:mx="http://schemas.microsoft.com/office/mac/excel/2008/main"><mx:PLV Mode="0" OnePage="0" WScale="0"/></ext><ext uri="{11111111-2222-3333-4444-555555555555}" xmlns:q="urn:q"><q:range sqref="A1:B2"/></ext>';
  expect(sheet("", lines + others).ext.map((e) => [e.known, e.refs])).toEqual([["sparklines", true], [null, false], [null, true]]);
});
