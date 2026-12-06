// The workbook reader: a package opened under the core's limits and read into the core's model (core/sml), then
// each worksheet's rows that hold a value as records over its used range, every cell with its shown text, typed
// value and address. The whole file is parsed at open, as a zip's directory sits at its end; the row and column
// limits are checked when a sheet's records are asked for.
import type {
  PackageRefusal,
  WorkbookColumnType,
  WorkbookLimits,
  WorkbookOpened,
  WorkbookReadCell,
  WorkbookRecord,
  WorkbookRefusal,
  WorkbookSheetInfo,
} from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../core/sml/index.ts";
import { readCell } from "./cells.ts";

const REFUSED: Partial<Record<PackageRefusal["reason"], WorkbookRefusal["refused"]>> = {
  encrypted: "encrypted",
  binary_workbook: "binary_workbook",
  unsupported_main_part: "not_a_workbook",
  binary_presentation: "not_a_workbook",
  too_large: "too_large",
  ratio_exceeded: "too_large",
};

const refusalOf = (r: PackageRefusal): WorkbookRefusal => ({
  refused: REFUSED[r.reason] ?? "damaged",
  detail: `${r.reason}: ${r.detail}`,
});

function* recordsOf(sheet: SheetModel, model: WorkbookModel): Generator<WorkbookRecord> {
  const used = sheet.used;
  if (used === null) return;
  for (const row of sheet.cells.rowNumbers()) {
    if (row < used.top || row > used.bottom) continue;
    const cells: WorkbookReadCell[] = [];
    let held = false;
    for (let col = used.left; col <= used.right; col++) {
      const c = readCell(sheet.cells.get(row, col), model, sheet.name, row, col);
      held ||= c.value.type !== "empty";
      cells.push(c);
    }
    if (held) yield { row, cells };
  }
}

/** Each column's type from the records after the first: one kind gives it, none or a mix gives text. */
function typesOf(records: readonly WorkbookRecord[], width: number): WorkbookColumnType[] {
  const out: WorkbookColumnType[] = [];
  for (let i = 0; i < width; i++) {
    const kinds = new Set<WorkbookColumnType>();
    for (const r of records.slice(1)) {
      const v = r.cells[i]?.value;
      if (v !== undefined && v.type !== "empty") kinds.add(v.type);
    }
    const [only] = kinds;
    out.push(kinds.size === 1 && only !== undefined ? only : "text");
  }
  return out;
}

function infoOf(sheet: SheetModel, model: WorkbookModel): WorkbookSheetInfo {
  const records = [...recordsOf(sheet, model)];
  const width = sheet.used === null ? 0 : sheet.used.right - sheet.used.left + 1;
  return {
    name: sheet.name,
    hidden: sheet.state !== "visible",
    rows: records.length,
    columns: width,
    types: typesOf(records, width),
  };
}

export function openWorkbook(
  bytes: Uint8Array,
  limits: WorkbookLimits,
): WorkbookOpened | WorkbookRefusal {
  if (bytes.length > limits.maxBytes)
    return {
      refused: "too_large",
      detail: `the file is ${bytes.length} bytes; at most ${limits.maxBytes} are read`,
    };
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) return refusalOf(opened.refusal);
  const read = readWorkbook(opened.doc);
  if (!read.ok) return refusalOf(read.refusal);
  const model = read.model;
  const worksheets = model.sheets.filter((s) => s.kind === "worksheet" && s.part !== null);
  const infos = worksheets.map((s) => infoOf(s, model));
  return {
    sheets: infos,
    records(name) {
      const at = worksheets.findIndex((s) => s.name === name);
      const sheet = worksheets[at];
      const info = infos[at];
      if (sheet === undefined || info === undefined)
        throw new RangeError(`the workbook has no worksheet named ${name}`);
      if (info.columns > limits.maxColumns)
        return {
          refused: "too_many_columns",
          detail: `${name} spans ${info.columns} columns; at most ${limits.maxColumns} are read`,
        };
      if (info.rows - 1 > limits.maxRows)
        return {
          refused: "too_many_rows",
          detail: `${name} holds ${info.rows - 1} data rows; at most ${limits.maxRows} are read`,
        };
      return recordsOf(sheet, model);
    },
  };
}
