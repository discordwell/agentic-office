// A sheet as it would be with some columns at other widths, to reckon what a width a line asks for comes to in print.
import type { SheetModel } from "../../core/sml/index.ts";

export const widthOf = (s: SheetModel, col: number): number => s.cols.get(col)?.size ?? s.defaultWidth;

export const atWidths = (s: SheetModel, sizes: ReadonlyMap<number, number>): SheetModel => ({
  ...s,
  cols: new Map([
    ...s.cols,
    ...[...sizes].map(([col, size]) => {
      const was = s.cols.get(col) ?? { hidden: false, outline: 0, xf: null };
      return [col, { ...was, size }] as const;
    }),
  ]),
});
