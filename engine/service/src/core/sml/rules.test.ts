import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { model, sheetData } from "./fixtures/book.fixture.ts";

const S = 1 as SheetKey;
const at = (top: number, left: number, bottom: number, right: number) => ({
  sheet: S,
  top,
  left,
  bottom,
  right,
});
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM = "http://schemas.microsoft.com/office/excel/2006/main";

const DXFS =
  '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>';
const sheet = (rest: string, ext = ""): string =>
  `${sheetData()}${rest}${ext === "" ? "" : `<extLst>${ext}</extLst>`}`;

describe("data validation, main and x14", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: sheet(
          '<dataValidations count="3"><dataValidation type="list" allowBlank="1" sqref="B2:B10 D2"><formula1>"Yes,No"</formula1></dataValidation><dataValidation type="whole" operator="between" sqref="C2:C10"><formula1>1</formula1><formula2>10</formula2></dataValidation><dataValidation sqref="E1" promptTitle="Note"/></dataValidations>',
          `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations count="1" xmlns:xm="${XM}"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>F1:F5</xm:sqref></x14:dataValidation></x14:dataValidations></ext>`,
        ),
      },
    ],
  });
  const v = m.sheets[0]?.validations ?? [];

  test("a literal list gives its values, over every range of its sqref", () => {
    expect(v[0]).toMatchObject({
      type: "list",
      at: [at(2, 2, 10, 2), at(2, 4, 2, 4)],
      formula1: '"Yes,No"',
      listValues: ["Yes", "No"],
      allowBlank: true,
      from: "main",
    });
  });

  test("a whole-number rule keeps its operator and both formulas; a rule with no type is any", () => {
    expect(v[1]).toMatchObject({
      type: "whole",
      operator: "between",
      formula1: "1",
      formula2: "10",
    });
    expect(v[2]).toMatchObject({ type: "any", at: [at(1, 5, 1, 5)] });
  });

  test("an x14 rule from extLst reads xm:f and xm:sqref; a list from a range has no literal values", () => {
    expect(v[3]).toMatchObject({
      type: "list",
      at: [at(1, 6, 5, 6)],
      formula1: "Lists!$A$1:$A$3",
      listValues: null,
      from: "x14",
    });
  });
});

describe("conditional formats, main and x14, with a summary a person reads", () => {
  const m = model({
    styles: `<fonts><font/></fonts><fills><fill/></fills><borders><border/></borders><cellXfs><xf/></cellXfs>${DXFS}`,
    sheets: [
      {
        name: "S",
        body: sheet(
          '<conditionalFormatting sqref="F5:F211"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>0.1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="1"><formula>$B1="x"</formula></cfRule><cfRule type="colorScale" priority="3"><colorScale/></cfRule></conditionalFormatting>',
          `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="dataBar" priority="4" id="{1}"><x14:dataBar/></x14:cfRule><xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>`,
        ),
      },
    ],
  });
  const c = m.sheets[0]?.conditional ?? [];

  test("a cellIs rule with a red dxf reads as red fill when value > 0.1", () => {
    expect(c[0]).toMatchObject({
      at: [at(5, 6, 211, 6)],
      from: "main",
      rules: [{ type: "cellIs", formulas: ["0.1"], dxf: 0, priority: 2 }],
    });
    expect(c[0]?.summary).toBe("red fill when value > 0.1");
  });

  test("an expression and a colour scale in one block", () => {
    expect(c[1]?.summary).toBe('when $B1="x"; colour scale');
  });

  test("an x14 data bar from extLst", () => {
    expect(c[2]).toMatchObject({ at: [at(1, 3, 9, 3)], from: "x14", summary: "data bar" });
  });
});

describe("the worksheet's extLst blocks: known by URI, and whether each holds a reference", () => {
  const m = model({
    sheets: [
      {
        name: "S",
        body: sheet(
          "",
          `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>S!A1:E1</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext><ext uri="{EBBEE5A4-8FC8-4ae8-9BB8-6C8D7CB04F7C}" xmlns:mx="http://schemas.microsoft.com/office/mac/excel/2008/main"><mx:PLV Mode="0" OnePage="0" WScale="0"/></ext><ext uri="{11111111-2222-3333-4444-555555555555}" xmlns:q="urn:q"><q:range sqref="A1:B2"/></ext>`,
        ),
      },
    ],
  });

  test("sparklines are known and hold references; a page-layout setting holds none; an unknown block with a sqref does", () => {
    expect(m.sheets[0]?.ext.map((e) => [e.known, e.refs])).toEqual([
      ["sparklines", true],
      [null, false],
      [null, true],
    ]);
  });
});
