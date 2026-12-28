// Workbooks and a context for core/sheet-ops' tests, written part by part: a priced list with a header, five data
// rows, a formula column and a total row, so region detection gives it a number column and a formula column.
import type { Calculator } from "@agentic-office/contracts";
import type {
  CellAt,
  DraftRev,
  OpId,
  PartName,
  RangeAt,
  SheetKey,
} from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "../opc/index.ts";
import { readWorkbook } from "../sml/index.ts";
import {
  book,
  num,
  row,
  scripted,
  sheet,
  sheetData,
  type Book,
} from "../calc/fixtures/calc.fixture.ts";
import type { BookSpec } from "../sml/fixtures/book.fixture.ts";
import type { SheetOpsContext } from "./types.ts";

export { book, num, row, scripted, sheet, sheetData, type Book };

export const STYLES: string =
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="$#,##0"/></numFmts>' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>';

const t = (s: number): string => `<v>${s}</v>`;

/** "Items": A1:D1 headers; rows 2 to 6 an item (shared text), a quantity, a price in $#,##0, and Total = B*C
 * written as one shared group; row 7 the total. Shared strings: Item, Qty, Price, Total, x2..x6. */
export function priced(
  extra: Partial<BookSpec> = {},
  more: readonly string[] = [],
  tail = "",
): Book {
  const strings = ["Item", "Qty", "Price", "Total", "x2", "x3", "x4", "x5", "x6", "Sum"];
  const rows = [
    row(1, [
      ["A1", t(0), 't="s"'],
      ["B1", t(1), 't="s"'],
      ["C1", t(2), 't="s"'],
      ["D1", t(3), 't="s"'],
    ]),
    ...[2, 3, 4, 5, 6].map((r) =>
      row(r, [
        [`A${r}`, t(r + 2), 't="s"'],
        [`B${r}`, t(r)],
        [`C${r}`, t(10 * r), 's="1"'],
        [
          `D${r}`,
          r === 2
            ? `<f t="shared" ref="D2:D6" si="0">B2*C2</f>${t((20 * r * r) / 2)}`
            : `<f t="shared" si="0"/>${t(10 * r * r)}`,
          's="1"',
        ],
      ]),
    ),
    row(7, [
      ["A7", t(9), 't="s"'],
      ["D7", `<f>SUM(D2:D6)</f>${t(900)}`, 's="1"'],
    ]),
    ...more,
  ];
  return book({
    sheets: [
      { name: "Items", body: `${sheetData(...rows)}${tail}` },
      { name: "Notes", body: sheetData() },
    ],
    styles: STYLES,
    strings,
    ...extra,
  });
}

export const at = (row: number, col: number, sheet: number = 1): CellAt => ({
  sheet: sheet as SheetKey,
  row,
  col,
});
export const range = (
  top: number,
  left: number,
  bottom: number = top,
  right: number = left,
  sheet: number = 1,
): RangeAt => ({
  sheet: sheet as SheetKey,
  top,
  left,
  bottom,
  right,
});

export function context(
  over: Partial<SheetOpsContext> = {},
  calculator: Calculator = scripted({}),
): SheetOpsContext {
  return {
    base: 0 as DraftRev,
    draft: 1 as DraftRev,
    actor: { principal: "user:test", kind: "agent", author: "Test" },
    firstOp: 1 as OpId,
    calculator,
    deadlineMs: 3_000,
    today: "2026-11-23",
    trusted: () => Promise.resolve(() => "agrees"),
    baseFlag: false,
    classes: true,
    expectOptional: false,
    printDefault: () => false,
    fresh: () => false,
    widenText: true,
    keepWidths: false,
    ...over,
  };
}

/** The book with a <bookViews> whose active tab is the sheet at `active`, as Excel writes one. */
export function withActiveTab(b: Book, active: number): Book {
  const part = "/xl/workbook.xml" as PartName;
  const read = partXml(b.doc, part);
  if (read === undefined || !read.ok) throw new Error("no workbook part");
  const views = `<bookViews><workbookView activeTab="${active}"/></bookViews><sheets>`;
  const r = replaceParts(b.doc, [{ part, text: read.xml.text.replace("<sheets>", views) }]);
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  const m = readWorkbook(r.doc);
  if (!m.ok) throw new Error(`${m.refusal.reason}: ${m.refusal.detail}`);
  return { doc: r.doc, model: m.model };
}

/** The draft saved and opened again, as the kernel does before the effect guard. */
export function reopen(doc: Book["doc"]): Book {
  const opened = openPackage(savePackage(doc), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(`${opened.refusal.reason}: ${opened.refusal.detail}`);
  const read = readWorkbook(opened.doc);
  if (!read.ok) throw new Error(`${read.refusal.reason}: ${read.refusal.detail}`);
  return { doc: opened.doc, model: read.model };
}
