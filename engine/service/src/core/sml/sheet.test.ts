import { describe, expect, test } from "vitest";
import type { SheetKey } from "@agentic-office/types";
import { model, row, sheetData, type BookSpec } from "./fixtures/book.fixture.ts";

const DATA = 1 as SheetKey;
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/** A check box from 0-based col 1 row 2 to col 3 row 4: B3:D5. */
const control = (anchor: boolean): string =>
  `<control shapeId="1025" r:id="rIdC" name="Check Box 1">${
    anchor
      ? '<controlPr defaultSize="0"><anchor moveWithCells="1"><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></controlPr>'
      : ""
  }</control>`;

function book(controls: string): BookSpec {
  return {
    sheets: [
      {
        name: "Data",
        body: `${sheetData(row(1, [["A1", "<v>1</v>"]]))}${controls}`,
        rels: [{ id: "rIdC", type: "ctrlProp", target: "../ctrlProps/ctrlProp1.xml" }],
      },
    ],
    parts: {
      "xl/ctrlProps/ctrlProp1.xml": {
        contentType: "application/vnd.ms-excel.controlproperties+xml",
        text: `<formControlPr xmlns="${X14}" objectType="CheckBox" fmlaLink="$E$5"/>`,
      },
    },
  };
}

const occupied = (spec: BookSpec) =>
  model(spec).kept.find((k) => k.part === "/xl/ctrlProps/ctrlProp1.xml")?.occupies;
const B3_D5 = [{ sheet: DATA, range: { top: 3, left: 2, bottom: 5, right: 4 } }];

describe("worksheet children inside mc:AlternateContent are read as the worksheet's own", () => {
  test("a form control wrapped as Excel writes it occupies the cells its anchor covers", () => {
    const wrapped = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:xdr="${XDR}"><mc:Choice Requires="x14"><controls><mc:AlternateContent><mc:Choice Requires="x14">${control(true)}</mc:Choice><mc:Fallback>${control(false)}</mc:Fallback></mc:AlternateContent></controls></mc:Choice></mc:AlternateContent>`;
    expect(occupied(book(wrapped))).toEqual(B3_D5);
  });

  test("with no mc:Choice, the mc:Fallback's children are read", () => {
    const fallback = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:xdr="${XDR}"><mc:Fallback><controls>${control(true)}</controls></mc:Fallback></mc:AlternateContent>`;
    expect(occupied(book(fallback))).toEqual(B3_D5);
  });

  test("only the first mc:Choice is read", () => {
    const two = `<mc:AlternateContent xmlns:mc="${MC}" xmlns:xdr="${XDR}"><mc:Choice Requires="x14"><controls>${control(true)}</controls></mc:Choice><mc:Choice Requires="x15"><sheetProtection sheet="1"/></mc:Choice></mc:AlternateContent>`;
    const m = model(book(two));
    expect(m.sheets[0]?.protected).toBe(false);
    expect(m.kept.find((k) => k.kind === "control")?.occupies).toEqual(B3_D5);
  });
});
