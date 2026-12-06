// Hidden facts: twelve planted things a person in Excel would not see, each found, and a clean twin with none. The
// facts are taken from the planted XML, never from the reader.
import { describe, expect, test } from "vitest";
import type { HiddenFact } from "@agentic-office/contracts";
import type { PartName, SheetKey } from "@agentic-office/types";
import { model, row, sheetData, type BookSpec, type SheetSpec } from "./fixtures/book.fixture.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const THEME = `<a:theme xmlns:a="${A}" name="T"><a:themeElements><a:clrScheme name="T"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme></a:themeElements></a:theme>`;
const font = (color: string): string => `<font>${color}<sz val="11"/><name val="Calibri"/></font>`;
// xf 1: rgb white font; 2: theme 0, the window colour; 3: red on a red fill; 4: palette 9, white; 5: theme 1 on a theme 1 fill; 6: red, no fill.
const STYLES = `<fonts>${font("")}${font('<color rgb="FFFFFFFF"/>')}${font('<color theme="0"/>')}${font('<color rgb="FFFF0000"/>')}${font('<color indexed="9"/>')}${font('<color theme="1"/>')}</fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor theme="1"/></patternFill></fill></fills><borders><border/></borders><cellXfs><xf fontId="0" fillId="0"/><xf fontId="1" fillId="0"/><xf fontId="2" fillId="0"/><xf fontId="3" fillId="2"/><xf fontId="4" fillId="0"/><xf fontId="5" fillId="3"/><xf fontId="3" fillId="0"/></cellXfs>`;

const MAIN = sheetData(
  row(1, [
    ["A1", "<v>1</v>"],
    ["B1", "<v>2</v>"],
    ["C1", "<v>3</v>"],
  ]),
  row(3, [
    ["A3", "<v>4</v>"],
    ["C3", "<v>5</v>", 's="6"'],
  ]),
);

function book(
  plant: Partial<BookSpec> & { readonly main?: string; readonly extra?: readonly SheetSpec[] },
): BookSpec {
  return {
    styles: STYLES,
    parts: {
      "xl/theme/theme1.xml": {
        contentType: "application/vnd.openxmlformats-officedocument.theme+xml",
        text: THEME,
      },
      ...plant.parts,
    },
    bookRels: [
      { id: "rIdTheme", type: "theme", target: "theme/theme1.xml" },
      ...(plant.bookRels ?? []),
    ],
    sheets: [{ name: "Main", body: plant.main ?? MAIN }, ...(plant.extra ?? [])],
    ...(plant.names === undefined ? {} : { names: plant.names }),
  };
}

const at = (row: number, col: number) => ({ sheet: 1 as SheetKey, row, col });
const styled = (xf: number): string =>
  sheetData(
    row(1, [
      ["A1", "<v>1</v>"],
      ["B1", "<v>2</v>", `s="${xf}"`],
    ]),
  );

const PLANTS: readonly (readonly [string, Parameters<typeof book>[0], HiddenFact])[] = [
  [
    "a hidden sheet, with its cells counted",
    {
      extra: [
        {
          name: "Back",
          state: "hidden",
          body: sheetData(
            row(1, [
              ["A1", "<v>1</v>"],
              ["A2", "<v>2</v>"],
            ]),
          ),
        },
      ],
    },
    { kind: "hidden_sheet", sheet: "Back", state: "hidden", cells: 2 },
  ],
  [
    "a very hidden sheet",
    {
      extra: [{ name: "Deep", state: "veryHidden", body: sheetData(row(1, [["A1", "<v>1</v>"]])) }],
    },
    { kind: "hidden_sheet", sheet: "Deep", state: "veryHidden", cells: 1 },
  ],
  [
    "a hidden row inside the used range",
    { main: MAIN.replace('<row r="3">', '<row r="2" hidden="1"/><row r="3">') },
    { kind: "hidden_lines", sheet: "Main", axis: "row", lines: [2] },
  ],
  [
    "a hidden column inside the used range",
    { main: `<cols><col min="2" max="2" hidden="1"/></cols>${MAIN}` },
    { kind: "hidden_lines", sheet: "Main", axis: "col", lines: [2] },
  ],
  [
    "white text by rgb",
    { main: styled(1) },
    { kind: "white_text", sheet: "Main", cells: [at(1, 2)] },
  ],
  [
    "white text by theme colour 0, the window background",
    { main: styled(2) },
    { kind: "white_text", sheet: "Main", cells: [at(1, 2)] },
  ],
  [
    "text the colour of its solid fill",
    { main: styled(3) },
    { kind: "white_text", sheet: "Main", cells: [at(1, 2)] },
  ],
  [
    "white text by palette index 9",
    { main: styled(4) },
    { kind: "white_text", sheet: "Main", cells: [at(1, 2)] },
  ],
  [
    "theme 1 text on a theme 1 fill",
    { main: styled(5) },
    { kind: "white_text", sheet: "Main", cells: [at(1, 2)] },
  ],
  [
    "a hidden defined name",
    { names: '<definedName name="Quiet" hidden="1">Main!$A$1</definedName>' },
    { kind: "hidden_name", name: "Quiet" },
  ],
  [
    "an external link",
    {
      bookRels: [{ id: "rIdX", type: "externalLink", target: "externalLinks/externalLink1.xml" }],
      parts: {
        "xl/externalLinks/externalLink1.xml": {
          contentType:
            "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml",
          text: '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"/></externalLink>',
          rels: [
            {
              id: "rId1",
              type: "externalLinkPath",
              target: "file:///C:/books/rates.xlsx",
              external: true,
            },
          ],
        },
      },
    },
    { kind: "external_link", target: "file:///C:/books/rates.xlsx" },
  ],
  [
    "macros",
    {
      bookRels: [
        {
          id: "rIdV",
          type: "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
          target: "vbaProject.bin",
        },
      ],
      parts: {
        "xl/vbaProject.bin": {
          contentType: "application/vnd.ms-office.vbaProject",
          text: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]),
        },
      },
    },
    { kind: "macros", part: "/xl/vbaProject.bin" as PartName },
  ],
];

describe("each of twelve planted hidden facts is found, and only it", () => {
  test.each(PLANTS)("%s", (_, plant, fact) => {
    expect(model(book(plant)).hidden).toEqual([fact]);
  });
});

describe("what hides nothing is no hidden fact", () => {
  test("the clean workbook", () => {
    expect(model(book({})).hidden).toEqual([]);
  });

  test("columns hidden past the data, red text with no fill, and Excel's hidden filter name", () => {
    const m = model(
      book({
        main: `<cols><col min="5" max="16384" hidden="1"/></cols>${MAIN}`,
        names:
          '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Main!$A$1:$C$3</definedName>',
      }),
    );
    expect(m.hidden).toEqual([]);
  });
});
