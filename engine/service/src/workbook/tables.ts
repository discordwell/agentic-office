// A new workbook of plain tables, a sheet each: values with their number formats, a bold header row held in view and
// printed atop each page, the widths the values need, one page wide in print where that can be read, and words that look
// like numbers kept from being marked as faults. Made of a list in a text
// file, or of a table found in another file.
import type { ErrorValue } from "@agentic-office/contracts";
import { columnLetters, type XfIndex } from "@agentic-office/types";
import { packFace } from "../core/fit/fonts.ts";
import { savePackage, type PartEdit } from "../core/opc/index.ts";
import { MAX_WIDTH, PADDING, textWidth, widthFor } from "../core/regions/widths.ts";
import { StringTable, StyleWriter, writeCells, type CellChange, type CellContent } from "../core/sheet-write/index.ts";
import { layoutEdit } from "../core/sheet-write/layout.ts";
import { printEdits, type PrintAsk } from "../core/sheet-write/print.ts";
import type { SheetModel } from "../core/sml/index.ts";
import { sheetNames } from "./names.ts";
import { model, replaced, withSheets } from "./start.ts";

export interface TableCell {
  readonly value: string | number | boolean | { readonly error: ErrorValue };
  /** Its number format's code, or null for General; "@" keeps what is typed there later as words. */
  readonly format: string | null;
  /** What it shows, by which its column is measured. */
  readonly shown: string;
}

export interface TableSheet {
  readonly name: string;
  readonly rows: readonly (readonly (TableCell | null)[])[];
  /** The header's row, from 0, bold and held in view with the rows above it; null for none. */
  readonly header: number | null;
  /** Each column's width where it is asked for, in digits; what stands in it decides where it is not. */
  readonly widths?: readonly (number | null)[];
}

const LEAST_WIDTH = 9;
/** What a column has beside its widest value, so that no two columns run into one another. */
export const AIR = 1.5;

/** A text's width in digits of the workbook's font, its longest line's. */
export function widthOf(text: string, bold: boolean): number {
  const face = packFace("Calibri", bold, false)?.metrics;
  const zero = packFace("Calibri", false, false)?.metrics.advance(48) ?? 0;
  const line = (s: string): number => {
    if (face === undefined || zero <= 0) return textWidth(s);
    let units = 0;
    for (const ch of s) units += face.advance(ch.codePointAt(0) ?? 32) ?? zero;
    return units / zero;
  };
  return Math.max(...text.split("\n").map(line));
}

interface Column {
  readonly width: number;
  readonly wraps: boolean;
  /** Most of its values under the header are numbers, so its header stands over them. */
  readonly right: boolean;
  /** The rows whose words look like a number. */
  readonly codes: readonly number[];
}

const looksNumber = (c: TableCell): boolean => typeof c.value === "string" && /^[-+]?\d[\d,. ]*$/u.test(c.value);

function columnOf(sheet: TableSheet, col: number): Column {
  let [need, breaks, numbers, words] = [0, false, 0, 0];
  const codes: number[] = [];
  sheet.rows.forEach((row, r) => {
    const c = row[col] ?? null;
    if (c === null) return;
    if (looksNumber(c)) codes.push(r);
    // A title above the table runs on over the cells beside it.
    if (sheet.header !== null && r < sheet.header) return;
    need = Math.max(need, widthOf(c.shown, r === sheet.header));
    if (c.shown.includes("\n")) breaks = true;
    if (typeof c.value === "number") numbers++;
    else if (r !== sheet.header) words++;
  });
  const wraps = breaks || need + PADDING > MAX_WIDTH;
  const asked = sheet.widths?.[col] ?? null;
  return { width: asked ?? Math.max(LEAST_WIDTH, widthFor(need + PADDING + AIR)), wraps: wraps || (asked !== null && need + PADDING > asked), right: numbers > words, codes };
}

/** The width in digits a page takes upright and on its side, A4 or Letter with the margins a new workbook has. */
const [UPRIGHT, SIDEWAYS] = [90, 130];
/** Print at less than half its size is not read. */
const LEAST_SCALE = 0.5;

/** How a table prints: its header atop each page, on its side where it is wider than a page, and one page wide. */
function printOf(sheet: SheetModel, index: number, table: TableSheet, columns: readonly Column[]): PrintAsk {
  const width = columns.reduce((n, c) => n + c.width, 0);
  const row = table.header === null ? null : table.header + 1;
  const to = {
    ...sheet.print,
    landscape: width > UPRIGHT,
    fitWidth: width * LEAST_SCALE <= SIDEWAYS,
    titleRows: row === null ? null : { first: row, last: row },
  };
  return { sheet, index, to };
}

/** The rows of a column that follow one another, as ranges: A2:A9 A12. */
function rangesOf(letters: string, rows: readonly number[]): string[] {
  const out: [number, number][] = [];
  for (const r of rows) {
    const last = out.at(-1);
    if (last !== undefined && last[1] === r - 1) last[1] = r;
    else out.push([r, r]);
  }
  return out.map(([a, b]) => (a === b ? `${letters}${a + 1}` : `${letters}${a + 1}:${letters}${b + 1}`));
}

/** The sheet's widths and held rows, and its words that look like numbers named as no fault, which Excel would mark. */
function laidOut(doc: Parameters<typeof layoutEdit>[0], sheet: SheetModel, table: TableSheet, columns: readonly Column[]): PartEdit {
  const widths = new Map(columns.map((c, k) => [k + 1, c.width] as const));
  const held = { rows: table.header === null ? 0 : table.header + 1, cols: 0 };
  const edit = layoutEdit(doc, sheet, widths, held);
  const codes = columns.flatMap((c, k) => rangesOf(columnLetters(k + 1), c.codes));
  if (codes.length === 0 || !("text" in edit)) return edit;
  const ignored = `<ignoredErrors><ignoredError sqref="${codes.join(" ")}" numberStoredAsText="1"/></ignoredErrors></worksheet>`;
  return { ...edit, text: edit.text.replace(/<\/worksheet>\s*$/u, ignored) };
}

const contentOf = (value: TableCell["value"]): CellContent =>
  typeof value === "string" ? { kind: "text", s: value } : typeof value === "number" ? { kind: "number", n: value } : typeof value === "boolean" ? { kind: "bool", b: value } : { kind: "error", e: value.error };

/** How a cell looks beside its number format. */
interface Look {
  readonly bold: boolean;
  readonly right: boolean;
  readonly wrap: boolean;
  /** Words beside a column of numbers stand a step off them. */
  readonly step: boolean;
}

/** The cell format of each look the tables use, each made once. */
function looksOf(styles: StyleWriter): (format: string | null, look: Look) => XfIndex {
  const made = new Map<string, XfIndex>();
  return (format, { bold, right, wrap, step }) => {
    const key = `${format ?? ""}|${Number(bold)}${Number(right)}${Number(wrap)}${Number(step)}`;
    const xf =
      made.get(key) ??
      styles.withProps(0 as XfIndex, {
        ...(format === null ? {} : { numberFormat: format }),
        ...(bold ? { bold } : {}),
        ...(right ? { align: "right" } : {}),
        ...(wrap ? { wrap } : {}),
        ...(step ? { indent: 1 } : {}),
      });
    made.set(key, xf);
    return xf;
  };
}

/** The workbook of the tables, a sheet each in their order. */
export function tableBook(tables: readonly TableSheet[]): Uint8Array {
  const bare = withSheets(sheetNames(tables.map((t) => t.name)));
  const columns = tables.map((t) =>
    Array.from({ length: t.rows.reduce((n, r) => Math.max(n, r.length), 1) }, (_, col) => columnOf(t, col)),
  );
  const plain = model(bare);
  const start = replaced(bare, printEdits(bare, plain, tables.flatMap((t, k) => {
    const sheet = plain.sheets[k];
    return sheet === undefined ? [] : [printOf(sheet, k, t, columns[k] ?? [])];
  })));
  const sheets = model(start).sheets;
  const doc = replaced(
    start,
    tables.flatMap((t, k) => {
      const sheet = sheets[k];
      return sheet === undefined ? [] : [laidOut(start, sheet, t, columns[k] ?? [])];
    }),
  );
  const now = model(doc);
  const [strings, styles] = [new StringTable(doc, now), new StyleWriter(doc, now)];
  const look = looksOf(styles);
  const changes: CellChange[] = [];
  tables.forEach((t, k) => {
    const sheet = now.sheets[k];
    if (sheet === undefined) return;
    t.rows.forEach((row, r) => {
      const bold = r === t.header;
      row.forEach((c, col) => {
        if (c === null) return;
        const column = columns[k]?.[col];
        const words = typeof c.value === "string" && r >= (t.header ?? 0);
        const right = column?.right === true;
        const xf = look(c.format, {
          bold,
          right: bold && right,
          wrap: words && column?.wraps === true,
          step: words && !right && columns[k]?.[col - 1]?.right === true,
        });
        changes.push({ at: { sheet: sheet.key, row: r + 1, col: col + 1 }, content: contentOf(c.value), ...(xf === 0 ? {} : { xf }) });
      });
    });
  });
  const edits = [...writeCells(doc, now, changes, strings), strings.edit(), styles.edit()].filter((e) => e !== null);
  return savePackage(replaced(doc, edits));
}
