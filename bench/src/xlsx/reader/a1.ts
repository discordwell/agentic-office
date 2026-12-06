// A1 cell and range text (ECMA-376 Part 1): columns A to XFD, rows 1 to 1,048,576. The bench's own, so a bug in
// the core's addresses cannot reach it.
import type { Area, CellAddress } from "./model.ts";

export const MAX_ROW = 1_048_576;
export const MAX_COL = 16_384;

export function columnName(col: number): string {
  let s = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26))
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** 0 for text that is not one to three letters, or past XFD. */
export function columnNumber(letters: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(letters)) return 0;
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n <= MAX_COL ? n : 0;
}

/** "B7" or "$B$7"; null for anything else. */
export function cellOf(text: string): CellAddress | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(text.trim());
  if (m === null) return null;
  const col = columnNumber(m[1] ?? "");
  const row = Number(m[2]);
  return col === 0 || row < 1 || row > MAX_ROW ? null : { row, col };
}

/** "B7", "B7:D9", "B:D" or "7:9", in either corner order; null for anything else. */
export function areaOf(text: string): Area | null {
  const [a, b, extra] = text.trim().split(":");
  if (a === undefined || extra !== undefined) return null;
  const one = cellOf(a);
  if (b === undefined)
    return one === null ? null : { top: one.row, left: one.col, bottom: one.row, right: one.col };
  const two = cellOf(b);
  if (one !== null && two !== null)
    return {
      top: Math.min(one.row, two.row),
      left: Math.min(one.col, two.col),
      bottom: Math.max(one.row, two.row),
      right: Math.max(one.col, two.col),
    };
  const strip = (s: string): string => s.replaceAll("$", "");
  const [c1, c2] = [columnNumber(strip(a)), columnNumber(strip(b))];
  if (c1 > 0 && c2 > 0)
    return { top: 1, left: Math.min(c1, c2), bottom: MAX_ROW, right: Math.max(c1, c2) };
  const [r1, r2] = [Number(strip(a)), Number(strip(b))];
  if (/^\d+$/.test(strip(a)) && /^\d+$/.test(strip(b)) && r1 >= 1 && r2 >= 1)
    return { top: Math.min(r1, r2), left: 1, bottom: Math.max(r1, r2), right: MAX_COL };
  return null;
}

export const cellName = (row: number, col: number): string => `${columnName(col)}${row}`;

export function areaName(a: Area): string {
  if (a.left === 1 && a.right === MAX_COL) return `${a.top}:${a.bottom}`;
  if (a.top === 1 && a.bottom === MAX_ROW) return `${columnName(a.left)}:${columnName(a.right)}`;
  const tl = cellName(a.top, a.left);
  return a.top === a.bottom && a.left === a.right ? tl : `${tl}:${cellName(a.bottom, a.right)}`;
}

/** The ranges of an sqref, space-separated; a range that does not parse is left out. */
export function sqrefAreas(sqref: string): Area[] {
  return sqref
    .split(/\s+/)
    .filter((s) => s !== "")
    .flatMap((s) => {
      const a = areaOf(s);
      return a === null ? [] : [a];
    });
}
