// Workbooks for the tests of a workbook's folder: each sheet's rows as plain values, and what the generator adds to them.
import { writeXlsx, XSheet, type XBook, type XCell } from "@agentic-office/bench/generator/xlsx";

export type Typed = XCell | string | number | boolean | null;
export type Rows = readonly (readonly Typed[])[];
export const BOLD = { font: { bold: true } } as const;
export const HEAD = { font: { bold: true }, fill: "D9E1F2" } as const;

const sheetOf = (name: string, rows: Rows): XSheet => {
  const s = new XSheet(name);
  rows.forEach((row, k) => s.line(k + 1, 1, row.map((v) => (v === null || typeof v === "object" ? v : { v }))));
  return s;
};

export function made(rows: Readonly<Record<string, Rows>>, more: (...sheets: XSheet[]) => void = () => undefined, names: XBook["names"] = []): Uint8Array {
  const sheets = Object.entries(rows).map(([name, r]) => sheetOf(name, r));
  more(...sheets);
  return writeXlsx({ title: "Made", sheets, names, date1904: false });
}
/** Rows of a formula by their numbers, `from` to `to`. */
export const rows = <T>(from: number, to: number, of: (r: number) => T): T[] => Array.from({ length: to - from + 1 }, (_, k) => of(from + k));
