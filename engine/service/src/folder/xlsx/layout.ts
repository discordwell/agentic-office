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
  sheetFrame,
  sheetLayout,
  sheetLinesOf,
  sheetPath,
  xlsxGuide,
  type ChartsLayout,
  type LooksLayout,
  type SheetLayout,
  type SheetLine,
} from "../../ao/xlsx/index.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";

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
  /** A sheet's file as it is but for the lines of its rows, of which it has those from one to another (sheetLayout). */
  part(sheet: SheetModel, first: number, last: number): SheetLayout;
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

/** A map whose values are made as they are asked for, each once. */
class Made<V> implements ReadonlyMap<string, V> {
  readonly #make: ReadonlyMap<string, () => V>;
  readonly #made = new Map<string, V>();

  constructor(make: readonly (readonly [string, () => V])[]) {
    this.#make = new Map(make);
  }

  get size(): number {
    return this.#make.size;
  }
  has = (key: string): boolean => this.#make.has(key);
  isMade = (key: string): boolean => this.#made.has(key);
  keys = (): MapIterator<string> => this.#make.keys();
  get(key: string): V | undefined {
    const make = this.#make.get(key);
    if (make === undefined || this.#made.has(key)) return this.#made.get(key);
    const value = make();
    this.#made.set(key, value);
    return value;
  }
  *entries(): MapIterator<[string, V]> {
    for (const key of this.#make.keys()) yield [key, this.get(key) as V];
  }
  *values(): MapIterator<V> {
    for (const [, v] of this.entries()) yield v;
  }
  [Symbol.iterator] = (): MapIterator<[string, V]> => this.entries();
  forEach(each: (value: V, key: string, map: ReadonlyMap<string, V>) => void): void {
    for (const [key, v] of this.entries()) each(v, key, this);
  }
}

/** The folder of a workbook. Each of its files is laid out as it is asked for: a large sheet's takes seconds. */
export function layoutOf(
  name: string,
  opened: { readonly doc: OpenDocument; readonly model: WorkbookModel },
  guide?: GuideForm,
): WorkbookLayout {
  const { model } = opened;
  const book = sheetLinesOf(model);
  const [looksOnce, chartsOnce, drawings] = [later(() => looksLayout(model)), later(() => chartsLayout(model, guide)), later(() => drawingsOf(opened.doc, model))];
  const frames = new Map(model.sheets.map((s) => [s, sheetFrame(model, s, drawings)] as const));
  const sheets = new Made([...frames].map(([s, frame]) => [sheetPath(s.name), () => sheetLayout(frame)] as const));
  const file = (text: () => string, editable = true): (() => LaidFile) => () => ({ text: text(), editable });
  return {
    ...opened,
    book,
    sheets,
    part(sheet, first, last) {
      const path = sheetPath(sheet.name);
      const isWhole = sheet.used !== null && first <= sheet.used.top && last >= sheet.used.bottom;
      const whole = isWhole || sheets.isMade(path) ? sheets.get(path) : undefined;
      return whole ?? sheetLayout(frames.get(sheet) ?? sheetFrame(model, sheet, drawings), { first, last });
    },
    get looks() {
      return looksOnce();
    },
    get charts() {
      return chartsOnce();
    },
    files: new Made<LaidFile>([
      ["README.md", file(() => `${xlsxGuide(name, model, guide)}\n`, false)],
      ["book.md", file(() => bookText(name, book))],
      ["names.md", file(() => namesText(model), false)],
      ["format.md", file(() => looksOnce().text)],
      ["charts.md", file(() => chartsOnce().text)],
      ...[...sheets.keys()].map((path) => [path, file(() => sheets.get(path)?.text ?? "")] as const),
    ]),
  };
}
