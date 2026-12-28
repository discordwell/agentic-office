// A workbook laid out as its folder, from the file's bytes alone: the engine's own reader (core/sml) and region
// finder (core/regions), so a layout is the same every time for the same file, and a save lays out the version it
// was opened from again to know each line's key. README.md, book.md, names.md, format.md, charts.md and one file a
// sheet under sheets/.
import type { OpenDocument } from "@agentic-office/contracts";
import type { GuideForm } from "@agentic-office/contracts/folder";
import { DEFAULT_LIMITS, openPackage } from "../../core/index.ts";
import { later } from "../../core/later.ts";
import {
  bookText,
  chartsLayout,
  drawingsOf,
  looksLayout,
  namesText,
  sheetLayout,
  sheetLinesOf,
  sheetPath,
  xlsxGuide,
  type ChartsLayout,
  type LooksLayout,
  type SheetLayout,
  type SheetLine,
} from "../../ao/xlsx/index.ts";
import { readWorkbook, type WorkbookModel } from "../../core/sml/index.ts";

export { sheetPath };

/** A file of the folder as it is laid out. */
export interface LaidFile {
  readonly text: string;
  /** Whether the agent may change it. */
  readonly editable: boolean;
}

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

/** The folder of an opened workbook: each file's text, and what a sheet, the looks and the charts are laid out as, is made as it is first asked for. */
export function layoutOf(
  name: string,
  opened: { readonly doc: OpenDocument; readonly model: WorkbookModel },
  guide?: GuideForm,
): WorkbookLayout {
  const { model } = opened;
  const book = later(() => sheetLinesOf(model));
  const drawings = later(() => drawingsOf(opened.doc, model));
  const sheets = later(() => new Map(model.sheets.map((s) => [sheetPath(s.name), sheetLayout(model, s, drawings())] as const)));
  const looks = later(() => looksLayout(model));
  const charts = later(() => chartsLayout(model, guide));
  const file = (editable: boolean, text: () => string): LaidFile => {
    const made = later(text);
    return {
      get text() {
        return made();
      },
      editable,
    };
  };
  const files = later(
    () =>
      new Map<string, LaidFile>([
        ["README.md", file(false, () => `${xlsxGuide(name, model, guide)}\n`)],
        ["book.md", file(true, () => bookText(name, book()))],
        ["names.md", file(false, () => namesText(model))],
        ["format.md", file(true, () => looks().text)],
        ["charts.md", file(true, () => charts().text)],
        ...[...sheets()].map(([path, s]) => [path, file(true, () => s.text)] as const),
      ]),
  );
  return {
    ...opened,
    get book() {
      return book();
    },
    get sheets() {
      return sheets();
    },
    get looks() {
      return looks();
    },
    get charts() {
      return charts();
    },
    get files() {
      return files();
    },
  };
}
