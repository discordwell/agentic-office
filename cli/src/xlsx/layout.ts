// A workbook laid out as its folder, from the file's bytes alone: the engine's own reader (core/sml) and region
// finder (core/regions), so a layout is the same every time for the same file, and a save lays out the version it
// was opened from again to know each line's key. README.md, book.md, names.md, format.md, charts.md and one file a
// sheet under sheets/.
import type { OpenDocument } from "@agentic-office/contracts";
import type { GuideForm } from "@agentic-office/contracts/folder";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import {
  bookText,
  chartsLayout,
  drawingsOf,
  looksLayout,
  namesText,
  sheetLayout,
  sheetLineOf,
  withSigns,
  xlsxGuide,
  type ChartsLayout,
  type LooksLayout,
  type SheetLayout,
  type SheetLine,
} from "@agentic-office/service/ao/xlsx";
import { readWorkbook, type WorkbookModel } from "@agentic-office/service/core/sml";
import type { LaidFile } from "../laid.ts";

export interface WorkbookLayout {
  readonly model: WorkbookModel;
  readonly doc: OpenDocument;
  readonly book: readonly SheetLine[];
  /** Each sheet's file, by its path, in tab order. */
  readonly sheets: ReadonlyMap<string, SheetLayout>;
  readonly looks: LooksLayout;
  readonly charts: ChartsLayout;
  readonly files: ReadonlyMap<string, LaidFile>;
}

/** The files the agent may change, beside sheets/. */
export const EDITABLE = ["book.md", "format.md", "charts.md"] as const;
export const isEditable = (path: string): boolean =>
  (EDITABLE as readonly string[]).includes(path) || /^sheets\/[^/]+\.md$/u.test(path);

/** A sheet's file: its name with what no file system takes in a name made `_`, a no-break space as the folder shows it. */
export const sheetPath = (name: string): string =>
  `sheets/${withSigns(name).replace(/[<>:"|?*\\/]/gu, "_").replace(/^\./u, "_")}.md`;

/** Why the bytes are no workbook ao can lay out, or the model. */
export function modelOf(
  bytes: Uint8Array,
): { readonly doc: OpenDocument; readonly model: WorkbookModel } | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) return `${opened.refusal.reason}: ${opened.refusal.detail}`;
  const read = readWorkbook(opened.doc);
  if (!read.ok) return `${read.refusal.reason}: ${read.refusal.detail}`;
  return { doc: opened.doc, model: read.model };
}

export function layoutOf(
  name: string,
  opened: { readonly doc: OpenDocument; readonly model: WorkbookModel },
  guide?: GuideForm,
): WorkbookLayout {
  const { model } = opened;
  const book = model.sheets.map((s, k) => sheetLineOf(s, k + 1));
  const drawings = drawingsOf(opened.doc, model);
  const sheets = new Map(
    model.sheets.map((s) => [sheetPath(s.name), sheetLayout(model, s, drawings)] as const),
  );
  const looks = looksLayout(model);
  const charts = chartsLayout(model, guide);
  const files = new Map<string, LaidFile>([
    ["README.md", { text: `${xlsxGuide(name, model, guide)}\n`, editable: false }],
    ["book.md", { text: bookText(name, book), editable: true }],
    ["names.md", { text: namesText(model), editable: false }],
    ["format.md", { text: looks.text, editable: true }],
    ["charts.md", { text: charts.text, editable: true }],
    ...[...sheets].map(([path, s]) => [path, { text: s.text, editable: true }] as const),
  ]);
  return { ...opened, book, sheets, looks, charts, files };
}
