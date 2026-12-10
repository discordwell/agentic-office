// A /DA string's font size is the number before its last Tf (ISO 32000-2 12.7.4.3). A fill that draws a fixed size
// smaller to fit writes that size there, and nothing else, so viewers that lay the value out themselves agree with the
// drawing. The size goes no lower than DA_FLOOR of the form's, unless only a smaller size shows a box's value whole
// (fill/fit.ts), and never under the least an automatic size takes. An automatic size (0) that a viewer would cut
// becomes the fixed size drawn, within the automatic range. A value written again starts from the form's own size,
// not one an earlier save stored, and may set it back. The write checks (checks.ts) allow nothing more.
import { latin1Bytes } from "./syntax.ts";

/** The share of a form's fixed size a value is drawn at, at the least. */
export const DA_FLOOR = 0.7;
/** The sizes an automatic size takes, and so the fixed sizes one may become. */
export const AUTO_SIZES = { least: 4, most: 12 } as const;

const SIZE_BEFORE_TF = /(?<=^|\s)[-+]?(?:\d+\.?\d*|\.\d+)(?=\s+Tf(?:\s|$))/gu;

const latin1 = (bytes: Uint8Array): string => String.fromCharCode(...bytes);

/** The last Tf's size and where its number sits, or null. */
function sizeAt(
  da: string,
): { readonly size: number; readonly from: number; readonly to: number } | null {
  const m = [...da.matchAll(SIZE_BEFORE_TF)].at(-1);
  if (m === undefined) return null;
  return { size: Number(m[0]), from: m.index, to: m.index + m[0].length };
}

/** The /DA bytes with the last Tf's size set to `size`, every other byte kept; null when it names no size. */
export function withDaSize(da: Uint8Array, size: number): Uint8Array | null {
  const text = latin1(da);
  const at = sizeAt(text);
  if (at === null) return null;
  const n = String(Math.round(size * 1000) / 1000);
  return latin1Bytes(`${text.slice(0, at.from)}${n}${text.slice(at.to)}`);
}

/** The size a /DA string sets, 0 for automatic; null when it names none. */
export const daSize = (da: string): number | null => sizeAt(da)?.size ?? null;

/**
 * True when `after` is `before` with only its size changed as a fill may: from `before`'s size or from `form`, the
 * size the form itself sets the widget (read/form-sizes.ts), a fixed size lowered, to no less than the least of
 * AUTO_SIZES, or an automatic size made a fixed one within AUTO_SIZES; or set back to `form` itself.
 */
export function daResized(
  before: Uint8Array,
  after: Uint8Array,
  form: number | null = null,
): boolean {
  const a = latin1(before);
  const b = latin1(after);
  const was = sizeAt(a);
  const now = sizeAt(b);
  if (was === null || now === null || was.size < 0) return false;
  const from = (size: number): boolean =>
    size === 0
      ? now.size >= AUTO_SIZES.least && now.size <= AUTO_SIZES.most
      : now.size < size && now.size >= AUTO_SIZES.least - 1e-6;
  const allowed =
    from(was.size) ||
    (form !== null && form >= 0 && (from(form) || Math.abs(now.size - form) < 1e-6));
  return (
    allowed && a.slice(0, was.from) + a.slice(was.to) === b.slice(0, now.from) + b.slice(now.to)
  );
}
