// What the form itself sets each box, which a save of ours may change to show a value whole: the size in a widget's /DA,
// its /Rect, and the flag that lets a field wrap. read/form-own.ts reads it from the file as it came in; a later value
// starts from it (fill/form-own.ts), and the write checks let a fill go back to it (checks.ts).
import type { ObjRef, PdfBox } from "@agentic-office/types";

/** Bit 13 of /Ff: a text field that wraps over several lines. */
export const MULTILINE: number = 1 << 12;

export interface FormOwn {
  /** The size each widget's /DA sets. */
  readonly sizes: ReadonlyMap<ObjRef, number>;
  /** Each field's flags: its own /Ff, null where it has none, and `all`, its own or its parents'. */
  readonly flags: ReadonlyMap<ObjRef, { readonly own: number | null; readonly all: number }>;
  /** Each widget's /Rect. */
  readonly boxes: ReadonlyMap<ObjRef, PdfBox>;
}

export const NO_FORM: FormOwn = { sizes: new Map(), flags: new Map(), boxes: new Map() };

/** Whether two boxes are the same to a thousandth of a point. */
export const sameBox = (a: PdfBox, b: PdfBox): boolean =>
  a.every((n, i) => Math.abs(n - (b[i] ?? Number.NaN)) <= 1e-3);

/** Whether box `b` holds `a` and is larger: a box a fit grows is never moved, nor shrunk on any side. */
export const grownFrom = (a: PdfBox, b: PdfBox): boolean =>
  b[0] <= a[0] + 1e-3 &&
  b[1] <= a[1] + 1e-3 &&
  b[2] >= a[2] - 1e-3 &&
  b[3] >= a[3] - 1e-3 &&
  !sameBox(a, b);
