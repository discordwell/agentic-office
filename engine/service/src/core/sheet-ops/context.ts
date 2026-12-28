// What every cell operation reads while it plans: the draft, the sheet a target names, the region and column
// profile a cell sits in, its row label and column header, and how it shows. Planning reads the draft only; the
// writer runs once every operation of the batch has passed its guards.
import type {
  CellInput,
  RefusalReason,
  SheetReceiptNote,
  ShownCell,
} from "@agentic-office/contracts";
import {
  type Area,
  columnLetters,
  formatA1,
  type CellAt,
  type DraftRev,
  type OpId,
  type RangeAt,
  type SheetKey,
  type XfIndex,
} from "@agentic-office/types";
import type { OpenDocument } from "@agentic-office/contracts";
import { regionAt, rowLabel } from "../regions/find-hits.ts";
import { isFilled } from "../regions/grid.ts";
import { defaultClass, shownCell, shownText } from "../regions/shown.ts";
import { formatKind } from "../sml/index.ts";
import type { CellModel, ColumnProfile, Region, SheetModel, WorkbookModel } from "../sml/index.ts";
import type { CellContent } from "../sheet-write/index.ts";
import type { StyleWriter } from "../sheet-write/index.ts";
import type { RuleGrowth } from "./fill-rules.ts";
import { allFree, freeCells } from "./free-cells.ts";
import type { TablesComing } from "./own-table.ts";

export interface PlanContext {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  /** The draft the call's corrected calls name. */
  readonly base: DraftRev;
  /** false: arm wb-noclass, with no column rules: no column style, formula or type guard for data cells, no rule 6. */
  readonly classes: boolean;
  /** true: arm wb-expect-optional, where an overwrite needs no expect. */
  readonly expectOptional: boolean;
  readonly styles: StyleWriter;
  readonly notes: SheetReceiptNote[];
  /** A whole save's: the xf an earlier op of the batch gives the cell, which a format starts from. */
  readonly xfBefore?: (at: CellAt) => XfIndex | undefined;
  /** A whole save's: the cells earlier ops of the batch write on the sheet, which a look on whole lines reaches. */
  readonly writtenBefore?: (sheet: SheetKey) => readonly CellAt[];
  /** A whole save's: whether a cell holds something once the earlier ops are in; undefined for one they leave. */
  readonly holdsBefore?: (at: CellAt) => boolean | undefined;
  /** The tables the batch makes, which its formulas may read (tables.ts). */
  readonly tablesComing?: TablesComing;
  /** A whole save's: a set answers with the refusal of every item, so that the save leaves them all out at once. */
  readonly everyRefusal?: boolean;
  /** The looks earlier ops of the batch give whole rows and columns. */
  readonly linesBefore?: () => readonly LineWrite[];
  /** DocPolicy.writesSpills: a formula may fill several cells. */
  readonly writesSpills?: boolean;
  /** The conditional formats and lists earlier ops of the batch grew or moved, as they leave them. */
  readonly rulesBefore?: () => readonly RuleGrowth[];
}

/** A whole row or column of a sheet. */
export interface LineAt {
  readonly sheet: SheetKey;
  readonly axis: "rows" | "cols";
  readonly n: number;
}

/** The look an operation gives a whole row or column: a row's s with customFormat, a column's <col> style. */
export interface LineWrite {
  readonly op: OpId;
  readonly line: LineAt;
  readonly xf: XfIndex;
}

/** One cell an operation writes: a new content with its declared input, a new xf, or both. */
export interface CellWrite {
  readonly op: OpId;
  readonly at: CellAt;
  readonly content?: CellContent;
  /** The input the reopened cell must hold, when content is given. */
  readonly input?: CellInput;
  readonly xf: XfIndex;
  readonly how: "written" | "filled";
}

export type Planned =
  | {
      readonly ok: true;
      readonly writes: readonly CellWrite[];
      /** The conditional formats and validations a fill carries to the cells it fills. */
      readonly rules?: readonly RuleGrowth[];
      /** The whole rows and columns a format gives a look. */
      readonly lines?: readonly LineWrite[];
    }
  /** `also`: the refusals of the operation's further items, where the context asks for each. */
  | { readonly ok: false; readonly reason: RefusalReason; readonly also?: readonly RefusalReason[] };

export const refuse = (reason: RefusalReason, also: readonly RefusalReason[] = []): Planned => ({
  ok: false,
  reason,
  also,
});

export function cellsOf(range: RangeAt): CellAt[] {
  const out: CellAt[] = [];
  for (let row = range.top; row <= range.bottom; row++)
    for (let col = range.left; col <= range.right; col++)
      out.push({ sheet: range.sheet, row, col });
  return out;
}

export const sizeOf = (r: RangeAt): number => (r.bottom - r.top + 1) * (r.right - r.left + 1);

export const a1 = (at: CellAt): string => `${columnLetters(at.col)}${at.row}`;

export function sheetOf(model: WorkbookModel, key: SheetKey): SheetModel | undefined {
  return model.sheets.find((s) => s.key === key);
}

/** "Lines!D6": a cell with its sheet's name, quoted as it needs. */
export function addressAt(model: WorkbookModel, at: CellAt): string {
  return formatA1(
    { top: at.row, left: at.col, bottom: at.row, right: at.col },
    sheetOf(model, at.sheet)?.name ?? null,
  );
}

export function rangeText(model: WorkbookModel, r: RangeAt): string {
  return formatA1(r, sheetOf(model, r.sheet)?.name ?? null);
}

/** Open cells named in a refusal, at most. */
const NAMED = 8;

/**
 * The sheet a write names, if a worksheet that is neither protected nor read-only, with the workbook writable. `over`:
 * the cells whose values the write sets, which it may on a protected sheet whose owner left them open.
 */
export function writableSheet(model: WorkbookModel, key: SheetKey, over?: Area): SheetModel | RefusalReason {
  const sheet = sheetOf(model, key);
  if (sheet === undefined) {
    const names = model.sheets.filter((s) => s.kind === "worksheet").map((s) => s.name);
    return { code: "sheet_not_found", sheet: String(key), candidates: names };
  }
  if (model.strict) return { code: "unsupported_in_v1", capability: "strict_write", anchor: null };
  if (sheet.kind !== "worksheet")
    return { code: "read_only_sheet", sheet: sheet.name, kind: sheet.kind };
  if (sheet.protected && (over === undefined || !allFree(model, sheet, over))) {
    const free = freeCells(model, sheet).map((a) => formatA1(a, null));
    return { code: "protected_sheet", sheet: sheet.name, ...(free.length === 0 ? {} : { free: free.slice(0, NAMED), more: Math.max(0, free.length - NAMED) }) };
  }
  return sheet;
}

export interface Column {
  readonly region: Region | undefined;
  readonly profile: ColumnProfile | undefined;
  /** The cell is one of the region's data rows. */
  readonly data: boolean;
}

export function columnAt(model: WorkbookModel, sheet: SheetModel, at: CellAt): Column {
  const region = regionAt(sheet, model, at.row, at.col);
  const profile = region?.columns.find((p) => p.col === at.col);
  const data = region !== undefined && at.row >= region.data.first && at.row <= region.data.last;
  return { region, profile, data };
}

export function labelOf(model: WorkbookModel, sheet: SheetModel, at: CellAt): string | null {
  return dayOf(model, sheet, at) ?? rowLabel(sheet, regionAt(sheet, model, at.row, at.col), at.row);
}

/** The day or month that the filled cells before this one begin with, an empty one on their left and no words among them: a table by month beside a list, whose words say nothing of it. */
function dayOf(model: WorkbookModel, sheet: SheetModel, at: CellAt): string | null {
  let first: CellModel | null = null;
  for (let col = at.col - 1; col > 0; col--) {
    const c = sheet.cells.get(at.row, col);
    if (!isFilled(c)) break;
    if (c.cached?.kind === "text" || col === 1) return null;
    first = c;
  }
  if (first === null || formatKind(model.styles.xf(first.xf)?.code ?? "General") !== "date") return null;
  return shownText(first, model).shown;
}

/** A cell's row label and column header, as a receipt and the card print them beside its address. */
export function placeOf(
  model: WorkbookModel,
  at: CellAt,
): { label: string | null; header: string | null } {
  const sheet = sheetOf(model, at.sheet);
  if (sheet === undefined) return { label: null, header: null };
  return {
    label: labelOf(model, sheet, at),
    header: columnAt(model, sheet, at).profile?.header ?? null,
  };
}

/** A cell as the view shows it, an empty one included. */
export function shownAt(model: WorkbookModel, sheet: SheetModel, at: CellAt): ShownCell {
  const c: CellModel | undefined = sheet.cells.get(at.row, at.col);
  if (c !== undefined) return shownCell(c, { model, sheet, untrusted: new Set() });
  const merge = sheet.merges.find((m) => m.top === at.row && m.left === at.col);
  return {
    at: a1(at),
    shown: "",
    raw: "",
    formula: null,
    numberFormat: "General",
    style: defaultClass(model),
    merge: merge === undefined ? null : formatA1(merge, null),
    names: [],
    flags: [],
  };
}
