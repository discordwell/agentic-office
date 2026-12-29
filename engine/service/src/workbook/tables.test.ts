// A workbook of plain tables: its header bold and held in view, its columns as wide as their values, its codes marked as
// no fault.
import { expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "../core/opc/index.ts";
import { readWorkbook } from "../core/sml/index.ts";
import { tableBook, type TableCell } from "./index.ts";
import { sheetNames } from "./names.ts";

const words = (value: string, format: string | null = null): TableCell => ({ value, format, shown: value });
const number = (value: number, format: string, shown: string): TableCell => ({ value, format, shown });

function opened(book: Uint8Array) {
  const file = openPackage(book, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!file.ok) throw new Error("the package does not open");
  const read = readWorkbook(file.doc);
  if (!read.ok) throw new Error("the workbook does not open");
  const xml = (n: number): string => {
    const part = partXml(file.doc, `/xl/worksheets/sheet${n}.xml`);
    return part?.ok === true ? part.xml.text : "";
  };
  return { model: read.model, xml };
}

it("a table's header is bold and held in view, over its numbers at the right, and its codes are no fault", () => {
  const { model, xml } = opened(
    tableBook([
      {
        name: "Stock",
        header: 0,
        rows: [
          [words("Code"), words("Qty"), words("Note")],
          [words("0073", "@"), number(1250, "#,##0", "1,250"), words("A rope of forty metres, kept dry")],
          [words("0074", "@"), number(3, "#,##0", "3"), null],
        ],
      },
      { name: "Stock", header: null, rows: [[words("Skelder")]] },
    ]),
  );
  expect(model.sheets.map((s) => s.name)).toEqual(["Stock", "Stock (2)"]);
  const xf = (row: number, col: number) => model.sheets[0]?.cells.get(row, col)?.xf ?? (0 as never);
  expect([model.styles.classOf(xf(1, 1))?.font.bold, model.styles.classOf(xf(2, 1))?.font.bold]).toEqual([true, false]);
  expect([model.styles.xf(xf(2, 1))?.code, model.styles.xf(xf(2, 2))?.code]).toEqual(["@", "#,##0"]);
  expect(xml(1)).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>');
  expect(xml(1)).toContain('<ignoredErrors><ignoredError sqref="A2:A3" numberStoredAsText="1"/></ignoredErrors></worksheet>');
  expect(model.sheets.map(({ print }) => [print.fitWidth, print.landscape, print.titleRows])).toEqual([
    [true, false, { first: 1, last: 1 }],
    [true, false, null],
  ]);
  const widths = [...xml(1).matchAll(/<col [^>]*width="([\d.]+)"/gu)].map((m) => Number(m[1]));
  expect(widths.at(-1)).toBeGreaterThan(25);
  expect(widths.at(-1)).toBeLessThan(40);
  expect(xml(2)).not.toContain("<pane");
  expect(xml(2)).not.toContain("ignoredErrors");
});

it("a wide table prints on its side one page wide, and one no page's width could show stays at its size", () => {
  const wide = (columns: number) => ({ name: `Wide ${columns}`, header: 0, rows: [Array.from({ length: columns }, (_, k) => words(`Heading ${k + 1}`))] });
  const { model } = opened(tableBook([wide(12), wide(60)]));
  expect(model.sheets.map(({ print }) => [print.fitWidth, print.landscape])).toEqual([
    [true, true],
    [false, true],
  ]);
});

it("a sheet's name is mended to one that Excel takes, and numbered where another has it", () => {
  const long = "a".repeat(40);
  expect(sheetNames(["Flu/lab:results?", "x", "X", "", "'q'", long, long])).toEqual(["Flu lab results", "x", "X (2)", "Sheet", "q", "a".repeat(31), `${"a".repeat(27)} (2)`]);
});
