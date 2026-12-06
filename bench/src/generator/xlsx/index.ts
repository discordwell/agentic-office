// The seeded workbook generator. Its own SpreadsheetML writer: the writing path never imports the core or the bench's
// reader, so neither is tested on its own output. readFeatures reads a written workbook back with the bench's reader.
// The same spec always gives the same bytes.
import { writeXlsx } from "./write.ts";
import { countFeatures } from "./counts.ts";
import type { SheetFamily, SheetFixture, SheetSpec } from "./fixture.ts";
import { budget } from "./families/budget.ts";
import { dataTable } from "./families/data-table.ts";
import type { Family } from "./families/family.ts";
import { irregular } from "./families/irregular.ts";
import { model } from "./families/model.ts";
import { rates } from "./families/rates.ts";
import { roster } from "./families/roster.ts";
import { spills } from "./families/spills.ts";
import { table } from "./families/table.ts";

export type {
  DepartureKind,
  LineSpan,
  RegionLabel,
  SheetFamily,
  SheetFeature,
  SheetFixture,
  SheetSpec,
} from "./fixture.ts";
export { SHEET_FEATURES } from "./fixture.ts";
export {
  CONSTRUCT_MATRIX,
  FAMILIES,
  findBook,
  XLSX_LADDER,
  XLSX_MATRIX,
  XLSX_SAMPLES,
  type MatrixBook,
} from "./matrix.ts";
export { readFeatures } from "./read-features.ts";
export { draw, seedOf, type Draw } from "./random.ts";
// The writer and its model, for a script that writes a whole workbook once.
export { cellName, columnName, rangeName } from "./a1.ts";
export {
  qualified,
  XSheet,
  type XBook,
  type XCell,
  type XChart,
  type XDxf,
  type XName,
  type XNote,
  type XPicture,
  type XSparklines,
  type XStyle,
  type XTable,
} from "./book.ts";
export type { StyleName } from "./styles.ts";
// A chart's two parts, for a script that adds a sheet with a chart to a real workbook's package.
export { chartXml, drawingXml } from "./write-parts.ts";
export { writeXlsx };

const BUILDERS: Readonly<Record<SheetFamily, Family>> = {
  budget_lines: budget,
  roster,
  rates_form: rates,
  multi_sheet_model: model,
  excel_table: table,
  spills,
  data_table: dataTable,
  irregular_model: irregular,
};

export function generateWorkbook(spec: SheetSpec): {
  readonly xlsx: Uint8Array;
  readonly fixture: SheetFixture;
} {
  const { book, ...decl } = BUILDERS[spec.family](spec);
  return { xlsx: writeXlsx(book), fixture: { spec, counts: countFeatures(book), ...decl } };
}

/** A workbook's fixture as fixture.json text. */
export function sheetFixtureJson(fixture: SheetFixture): string {
  return `${JSON.stringify(fixture, null, 2)}\n`;
}
