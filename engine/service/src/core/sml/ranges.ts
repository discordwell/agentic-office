// Cell and range text as parts write it: a ref, an sqref of ranges split by spaces, and a 0-based anchor.
import { parseA1, type Area, type RangeAt, type SheetKey } from "@agentic-office/types";

export function areaOf(ref: string | undefined): Area | null {
  if (ref === undefined) return null;
  const p = parseA1(ref);
  return p.ok && p.sheet === null ? p.range : null;
}

export function cellOf(
  ref: string | undefined,
): { readonly row: number; readonly col: number } | null {
  const a = areaOf(ref);
  return a === null || a.top !== a.bottom || a.left !== a.right
    ? null
    : { row: a.top, col: a.left };
}

export function sqrefOf(text: string | undefined): Area[] {
  if (text === undefined) return [];
  return text
    .split(/\s+/u)
    .filter((s) => s !== "")
    .flatMap((s) => {
      const a = areaOf(s);
      return a === null ? [] : [a];
    });
}

export function onSheet(sheet: SheetKey, a: Area): RangeAt {
  return { sheet, top: a.top, left: a.left, bottom: a.bottom, right: a.right };
}

export function cells(a: Area): number {
  return (a.bottom - a.top + 1) * (a.right - a.left + 1);
}

export function inside(a: Area, row: number, col: number): boolean {
  return row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;
}
