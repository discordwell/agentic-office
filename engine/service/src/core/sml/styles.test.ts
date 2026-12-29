import { expect, test } from "vitest";
import type { XfIndex } from "@agentic-office/types";
import { model, row, sheetData } from "./fixtures/book.fixture.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const THEME = `<a:theme xmlns:a="${A}"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`;
const font = (inner: string): string => `<font>${inner}<sz val="11"/><name val="Calibri"/></font>`;
// fonts: 0 plain, 1 bold, 2 struck, 3 accent1 darker 25%, 4 blue. xf 0 plain; 1 plain unlocked; 2 struck; 3 0.00% bold;
// 4 the named style Input; 5 date 14; 6 accent1 font; 7 $#,##0 blue font; 8 h:mm; 9 @, never used.
const STYLES = `<numFmts count="2"><numFmt numFmtId="164" formatCode="$#,##0"/><numFmt numFmtId="165" formatCode="h:mm"/></numFmts><fonts>${font("")}${font("<b/>")}${font("<strike/>")}${font('<color theme="4" tint="-0.249977111117893"/>')}${font('<color rgb="FF0070C0"/>')}</fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders><border/></borders><cellStyleXfs><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="0"/></cellStyleXfs><cellXfs><xf fontId="0"/><xf fontId="0" applyProtection="1"><protection locked="0"/></xf><xf fontId="2"/><xf numFmtId="10" fontId="1"/><xf fontId="0" xfId="1"/><xf numFmtId="14" fontId="0"/><xf fontId="3"/><xf numFmtId="164" fontId="4"/><xf numFmtId="165" fontId="0"/><xf numFmtId="49" fontId="0"/></cellXfs><cellStyles><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Input" xfId="1" builtinId="20"/></cellStyles>`;

const cell = (style: number, k: number): [string, string, string] => [`${"ABCDEF".charAt(k)}1`, "<v>1</v>", `s="${style}"`];
const m = model({
  styles: STYLES,
  bookRels: [{ id: "rIdTheme", type: "theme", target: "theme/theme1.xml" }],
  parts: { "xl/theme/theme1.xml": { contentType: "application/vnd.openxmlformats-officedocument.theme+xml", text: THEME } },
  sheets: [{ name: "One", body: sheetData(row(1, [3, 0, 1].map(cell))) }, { name: "Two", body: sheetData(row(1, [2, 4, 5, 6, 7, 8].map(cell))) }],
});
const cls = (xf: number) => m.styles.classOf(xf as XfIndex);

test("cells that look the same are of one class, though one may be typed into, and the classes are counted in the order of the tabs", () => {
  expect([cls(1)?.xfs, cls(1)?.id, cls(0)?.cells]).toEqual([[0, 1], cls(0)?.id, 2]);
  expect([m.styles.xf(0 as XfIndex)?.protection.locked, m.styles.xf(1 as XfIndex)?.protection.locked]).toEqual([true, false]);
  expect([cls(3)?.id, cls(0)?.id, cls(2)?.id, cls(9)?.id, cls(9)?.cells]).toEqual(["S1", "S2", "S3", `S${m.styles.classes.length}`, 0]);
});

test("a look is said by its number format, its weight, its colour or the style's name", () => {
  const labels = [[3, "0.00% · bold", "percent"], [4, "Input", "general"], [5, "m/d/yyyy", "date"], [7, "$#,##0 · blue font", "currency"], [8, "h:mm", "time"], [9, "@", "text"], [0, "General", "general"]] as const;
  expect(labels.map(([xf]) => [xf, cls(xf)?.label, cls(xf)?.numberFormat.kind])).toEqual(labels);
  // Accent 1 of the theme, 4F81BD, a quarter darker, as Excel's own palette has it; a font that names no colour has none.
  expect([cls(6)?.font.color, cls(0)?.font.color, cls(2)?.font.strike]).toEqual(["376092", null, true]);
});
