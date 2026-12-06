import { describe, expect, test } from "vitest";
import type { XfIndex } from "@agentic-office/types";
import { model, row, sheetData } from "./fixtures/book.fixture.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const THEME = `<a:theme xmlns:a="${A}"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`;
const font = (inner: string): string => `<font>${inner}<sz val="11"/><name val="Calibri"/></font>`;
// fonts: 0 plain, 1 bold, 2 struck, 3 accent1 darker 25%, 4 blue. xf 0 plain; 1 plain unlocked; 2 struck; 3 0.00% bold;
// 4 the named style Input; 5 date 14; 6 accent1 font; 7 $#,##0 blue font; 8 h:mm; 9 @, never used.
const STYLES = `<numFmts count="2"><numFmt numFmtId="164" formatCode="$#,##0"/><numFmt numFmtId="165" formatCode="h:mm"/></numFmts><fonts>${font("")}${font("<b/>")}${font("<strike/>")}${font('<color theme="4" tint="-0.249977111117893"/>')}${font('<color rgb="FF0070C0"/>')}</fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders><border/></borders><cellStyleXfs><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="0"/></cellStyleXfs><cellXfs><xf fontId="0"/><xf fontId="0" applyProtection="1"><protection locked="0"/></xf><xf fontId="2"/><xf numFmtId="10" fontId="1"/><xf fontId="0" xfId="1"/><xf numFmtId="14" fontId="0"/><xf fontId="3"/><xf numFmtId="164" fontId="4"/><xf numFmtId="165" fontId="0"/><xf numFmtId="49" fontId="0"/></cellXfs><cellStyles><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Input" xfId="1" builtinId="20"/></cellStyles>`;

const m = model({
  styles: STYLES,
  bookRels: [{ id: "rIdTheme", type: "theme", target: "theme/theme1.xml" }],
  parts: {
    "xl/theme/theme1.xml": {
      contentType: "application/vnd.openxmlformats-officedocument.theme+xml",
      text: THEME,
    },
  },
  sheets: [
    {
      name: "One",
      body: sheetData(
        row(1, [
          ["A1", "<v>1</v>", 's="3"'],
          ["B1", "<v>1</v>", 's="0"'],
          ["C1", "<v>1</v>", 's="1"'],
        ]),
      ),
    },
    {
      name: "Two",
      body: sheetData(
        row(1, [
          ["A1", "<v>1</v>", 's="2"'],
          ["B1", "<v>1</v>", 's="4"'],
          ["C1", "<v>1</v>", 's="5"'],
          ["D1", "<v>1</v>", 's="6"'],
          ["E1", "<v>1</v>", 's="7"'],
          ["F1", "<v>1</v>", 's="8"'],
        ]),
      ),
    },
  ],
});
const cls = (xf: number) => m.styles.classOf(xf as XfIndex);

describe("style classes group the xf entries a reader cannot tell apart", () => {
  test("an entry that differs only in protection shares its class; a struck-through font does not", () => {
    expect(cls(1)?.id).toBe(cls(0)?.id);
    expect(cls(1)?.xfs).toEqual([0, 1]);
    expect(cls(2)?.id).not.toBe(cls(0)?.id);
    expect(cls(2)?.font.strike).toBe(true);
  });

  test("a write still names an exact xf: each entry keeps its own protection", () => {
    expect([
      m.styles.xf(0 as XfIndex)?.protection.locked,
      m.styles.xf(1 as XfIndex)?.protection.locked,
    ]).toEqual([true, false]);
  });

  test("classes are numbered by first use in tab order, and the unused ones come last", () => {
    expect([cls(3)?.id, cls(0)?.id, cls(2)?.id]).toEqual(["S1", "S2", "S3"]);
    expect(cls(9)?.id).toBe(`S${m.styles.classes.length}`);
    expect(cls(0)?.cells).toBe(2);
    expect(cls(9)?.cells).toBe(0);
  });
});

describe("a class's label, number format kind, font and colours", () => {
  test.each([
    [3, "0.00% · bold", "percent"],
    [4, "Input", "general"],
    [5, "m/d/yyyy", "date"],
    [7, "$#,##0 · blue font", "currency"],
    [8, "h:mm", "time"],
    [9, "@", "text"],
    [0, "General", "general"],
  ])("xf %s is labelled %j and its number format is a %s", (xf, label, kind) => {
    expect(cls(xf)?.label).toBe(label);
    expect(cls(xf)?.numberFormat.kind).toBe(kind);
  });

  test("a theme colour with a tint: accent 1 4F81BD darkened 25% is 376092, as Excel's palette names it", () => {
    expect(cls(6)?.font.color).toBe("376092");
  });

  test("a font with no colour is automatic: null", () => {
    expect(cls(0)?.font.color).toBeNull();
  });
});
