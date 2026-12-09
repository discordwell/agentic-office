import * as fc from "fast-check";
import { describe, expect, it } from "vitest";
import type {
  WorkbookCell,
  WorkbookColumnType,
  WorkbookLimits,
  WorkbookRecord,
  WorkbookSheet,
} from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { compoundFile, zip } from "../core/opc/packages.fixture.ts";
import { readWorkbook } from "../core/sml/index.ts";
import { docxStarter } from "../core/starters/docx.ts";
import { sheetNames } from "./names.ts";
import { openWorkbook, writeWorkbook } from "./index.ts";

const LIMITS: WorkbookLimits = { maxBytes: 64 * 1024 * 1024, maxRows: 100_000, maxColumns: 300 };

const isoDate = (d: Date): string => d.toISOString().slice(0, 10);
const isoInstant = (d: Date): string => `${d.toISOString().slice(0, 19)}Z`;
/** From 1 March 1900, past Excel's 29 February 1900, to the last day a serial shows; fc.date also makes Invalid Date. */
const dates = fc.date({
  min: new Date("1900-03-01T00:00:00Z"),
  max: new Date("9999-12-31T23:59:59Z"),
  noInvalidDate: true,
});

const cellOf = (type: WorkbookColumnType): fc.Arbitrary<WorkbookCell> => {
  switch (type) {
    case "text":
      return fc.string({ minLength: 1 }).map((value) => ({ type, value }));
    case "number":
      return fc.double({ noNaN: true, noDefaultInfinity: true }).map((value) => ({ type, value }));
    case "boolean":
      return fc.boolean().map((value) => ({ type, value }));
    case "date":
      return dates.map((d) => ({ type, value: isoDate(d) }));
    case "datetime":
      return dates.map((d) => ({ type, value: isoInstant(d) }));
  }
};
const typeArb = fc.constantFrom<WorkbookColumnType>(
  "text",
  "number",
  "boolean",
  "date",
  "datetime",
);
const sheetArb: fc.Arbitrary<WorkbookSheet> = fc
  .tuple(
    fc.string({ minLength: 1, maxLength: 20 }),
    fc.array(typeArb, { minLength: 1, maxLength: 6 }),
  )
  .chain(([name, types]) =>
    fc
      .array(
        fc.tuple(
          ...types.map((t) => fc.oneof(cellOf(t), fc.constant<WorkbookCell>({ type: "empty" }))),
        ),
        { maxLength: 8 },
      )
      .map((rows) => ({
        name,
        columns: types.map((type, i) => ({ header: `Column ${i + 1}`, type })),
        rows,
      })),
  );

function written(sheets: readonly WorkbookSheet[]): Uint8Array {
  const w = writeWorkbook(sheets);
  if (!w.ok) throw new Error(w.refusal.detail);
  return w.bytes;
}

function recordsOf(bytes: Uint8Array, sheet: string): WorkbookRecord[] {
  const opened = openWorkbook(bytes, LIMITS);
  if ("refused" in opened) throw new Error(opened.detail);
  const r = opened.records(sheet);
  if ("refused" in r) throw new Error(r.detail);
  return [...r];
}

/** The cells a reader gives back for a written row, by column; a cell the writer left out reads as empty. */
const valuesOf = (r: WorkbookRecord): WorkbookCell[] => r.cells.map((c) => c.value);
/** What a written cell reads back as: Excel has no -0, so the writer stores it as 0 and the reader gives 0. */
const asRead = (c: WorkbookCell): WorkbookCell =>
  c.type === "number" && Object.is(c.value, -0) ? { type: "number", value: 0 } : c;

describe("round trip", () => {
  it("every sheet written and read back gives the same headers, types and values", () => {
    fc.assert(
      fc.property(fc.array(sheetArb, { minLength: 1, maxLength: 3 }), (sheets) => {
        const bytes = written(sheets);
        const opened = openWorkbook(bytes, LIMITS);
        if ("refused" in opened) throw new Error(opened.detail);
        const names = sheetNames(sheets.map((s) => s.name));
        expect(opened.sheets.map((s) => s.name)).toEqual(names);
        sheets.forEach((sheet, k) => {
          const name = names[k] ?? "";
          const info = opened.sheets[k];
          const records = recordsOf(bytes, name);
          expect(records[0]?.cells.map((c) => c.shown)).toEqual(sheet.columns.map((c) => c.header));
          const held = sheet.rows.filter((row) => row.some((c) => c.type !== "empty"));
          expect(records.slice(1).map(valuesOf)).toEqual(
            held.map((row) => sheet.columns.map((_, i) => asRead(row[i] ?? { type: "empty" }))),
          );
          // A column whose cells are all empty has no type to read: the reader says text.
          const wanted = sheet.columns.map((c, i) =>
            held.some((row) => row[i] !== undefined && row[i].type !== "empty") ? c.type : "text",
          );
          expect(info?.types).toEqual(wanted);
          for (const r of records)
            expect(r.cells.map((c) => c.at.sheet)).toEqual(r.cells.map(() => name));
        });
      }),
      { numRuns: 30 },
    );
  });

  it("a date shows as its ISO day and a datetime as its day and clock, with its address", () => {
    const sheet: WorkbookSheet = {
      name: "Dates",
      columns: [
        { header: "Day", type: "date" },
        { header: "At", type: "datetime" },
        { header: "N", type: "number" },
      ],
      rows: [
        [
          { type: "date", value: "2026-10-04" },
          { type: "datetime", value: "2026-10-04T09:30:15Z" },
          { type: "number", value: 1234.5 },
        ],
      ],
    };
    const [, row] = recordsOf(written([sheet]), "Dates");
    expect(row?.cells.map((c) => [c.at.cell, c.shown])).toEqual([
      ["A2", "2026-10-04"],
      ["B2", "2026-10-04 09:30:15"],
      ["C2", "1234.5"],
    ]);
  });

  it("the header row is bold and frozen, and each column is as wide as its longest text, 8 to 60", () => {
    const sheet: WorkbookSheet = {
      name: "Widths",
      columns: [
        { header: "Id", type: "text" },
        { header: "A long header of a column", type: "number" },
        { header: "Note", type: "text" },
      ],
      rows: [
        [
          { type: "text", value: "x" },
          { type: "number", value: 1 },
          { type: "text", value: "y".repeat(200) },
        ],
      ],
    };
    const opened = openPackage(written([sheet]), DEFAULT_LIMITS, ["spreadsheet"]);
    if (!opened.ok) throw new Error(opened.refusal.detail);
    const read = readWorkbook(opened.doc);
    if (!read.ok) throw new Error(read.refusal.detail);
    const s = read.model.sheets[0];
    expect(s?.frozen).toEqual({ rows: 1, cols: 0 });
    expect([1, 2, 3].map((c) => s?.cols.get(c)?.size)).toEqual([
      8,
      "A long header of a column".length + 2,
      60,
    ]);
    const header = s?.cells.get(1, 1);
    expect(header && read.model.styles.classOf(header.xf)?.font.bold).toBe(true);
    expect(read.model.styles.classOf(s?.cells.get(2, 1)?.xf ?? header!.xf)?.font.bold).toBe(false);
  });

  it("a fully empty row is skipped and the next record keeps its row number", () => {
    const sheet: WorkbookSheet = {
      name: "Gaps",
      columns: [{ header: "A", type: "text" }],
      rows: [[{ type: "text", value: "x" }], [{ type: "empty" }], [{ type: "text", value: "y" }]],
    };
    expect(recordsOf(written([sheet]), "Gaps").map((r) => r.row)).toEqual([1, 2, 4]);
  });

  it("no sheets give one empty Sheet1", () => {
    const opened = openWorkbook(written([]), LIMITS);
    if ("refused" in opened) throw new Error(opened.detail);
    expect(opened.sheets).toEqual([
      { name: "Sheet1", hidden: false, rows: 0, columns: 0, types: [] },
    ]);
  });

  it("a sheet past Excel's grid is refused, not written", () => {
    const wide: WorkbookSheet = {
      name: "W",
      columns: Array.from({ length: 16_385 }, (_, i) => ({ header: String(i), type: "text" })),
      rows: [],
    };
    const w = writeWorkbook([wide]);
    expect(!w.ok && w.refusal.refused).toBe("too_many_columns");
  });

  it("a sheet of more rows than Excel's grid holds is refused before any write, and one inside it is written", () => {
    const tall = (n: number): WorkbookSheet => ({
      name: "T",
      columns: [{ header: "A", type: "text" }],
      rows: Array.from({ length: n }, () => []),
    });
    // ECMA-376 Part 1, 18.3.1.73: 1,048,576 rows, one of them the header.
    const over = writeWorkbook([tall(1_048_576)]);
    expect(!over.ok && over.refusal.refused).toBe("too_many_rows");
    expect(writeWorkbook([tall(130_000)]).ok).toBe(true);
  });
});

describe("refusals", () => {
  it("names the reason", () => {
    const refused = (bytes: Uint8Array, limits: WorkbookLimits = LIMITS): string => {
      const o = openWorkbook(bytes, limits);
      return "refused" in o ? o.refused : "opened";
    };
    expect(refused(new Uint8Array([1, 2, 3, 4, 5]))).toBe("damaged");
    expect(refused(zip({ "a.txt": "hello" }))).toBe("damaged");
    expect(refused(docxStarter("letter"))).toBe("not_a_workbook");
    expect(refused(compoundFile(["Workbook"]))).toBe("binary_workbook");
    expect(refused(compoundFile(["EncryptionInfo", "EncryptedPackage"]))).toBe("encrypted");
    expect(refused(written([]), { ...LIMITS, maxBytes: 100 })).toBe("too_large");
  });

  it("a sheet over the row or column limit refuses when its records are asked for", () => {
    const sheet: WorkbookSheet = {
      name: "S",
      columns: [
        { header: "A", type: "number" },
        { header: "B", type: "number" },
      ],
      rows: [1, 2, 3].map((n) => [
        { type: "number", value: n },
        { type: "number", value: n },
      ]),
    };
    const bytes = written([sheet]);
    const ask = (limits: WorkbookLimits): string => {
      const o = openWorkbook(bytes, limits);
      if ("refused" in o) return o.refused;
      const r = o.records("S");
      return "refused" in r ? r.refused : `${[...r].length} records`;
    };
    expect(ask({ ...LIMITS, maxRows: 2 })).toBe("too_many_rows");
    expect(ask({ ...LIMITS, maxColumns: 1 })).toBe("too_many_columns");
    expect(ask({ ...LIMITS, maxRows: 3 })).toBe("4 records");
  });
});

describe("sheet names", () => {
  it("are mended as Excel takes them and numbered when they repeat", () => {
    expect(
      sheetNames(["Flu/lab:results?", "x", "X", "", "'q'", "a".repeat(40), "a".repeat(40)]),
    ).toEqual([
      "Flu lab results",
      "x",
      "X (2)",
      "Sheet",
      "q",
      "a".repeat(31),
      `${"a".repeat(27)} (2)`,
    ]);
  });
});

describe("a workbook with inline strings and no styles part", () => {
  it("reads its text and numbers under General", () => {
    const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
    const T = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    const is = (s: string): string =>
      `<c t="inlineStr"><is><t xml:space="preserve">${s}</t></is></c>`;
    const bytes = zip({
      "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${T}.worksheet+xml"/></Types>`,
      "_rels/.rels": `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      "xl/workbook.xml": `<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="Results" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      "xl/worksheets/sheet1.xml": `<worksheet xmlns="${MAIN}"><sheetData><row r="1">${is("Case ID")}${is("  County ")}${is("Age")}</row><row r="2">${is("LR-001")}${is("MARION ")}<c><v>27</v></c></row></sheetData></worksheet>`,
    });
    const records = recordsOf(bytes, "Results");
    expect(records.map((r) => r.cells.map((c) => c.shown))).toEqual([
      ["Case ID", "  County ", "Age"],
      ["LR-001", "MARION ", "27"],
    ]);
    expect(records[1]?.cells[2]?.value).toEqual({ type: "number", value: 27 });
  });
});
