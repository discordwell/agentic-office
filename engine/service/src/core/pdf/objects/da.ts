// A /DA string's font size is the number before its last Tf (ISO 32000-2 12.7.4.3). A fill that draws a fixed size
// smaller to fit writes that size there, and nothing else, so viewers that lay the value out themselves agree with the
// drawing. The size goes no lower than DA_FLOOR of the form's, unless only a smaller size shows a box's value whole
// (fill/fit.ts), and never under the least an automatic size takes. An automatic size (0) that a viewer would cut
// becomes the fixed size drawn, within the automatic range. The write checks (checks.ts) allow nothing more.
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

/** A fixed /DA's kind and size: its text with the size taken out, which /DA strings of one kind share; null for none. */
export function daKind(da: string): { readonly kind: string; readonly size: number } | null {
  const at = sizeAt(da);
  return at === null || at.size <= 0
    ? null
    : { kind: `${da.slice(0, at.from)}${da.slice(at.to)}`, size: at.size };
}

/**
 * True when `after` is `before` with only its size changed as a fill may: a fixed size lowered, to no less than the
 * least of AUTO_SIZES, or raised to no more than `most`, the largest size the form sets a /DA of its kind (fill/
 * kind-size.ts); or an automatic size made a fixed one within AUTO_SIZES.
 */
export function daResized(before: Uint8Array, after: Uint8Array, most = 0): boolean {
  const a = latin1(before);
  const b = latin1(after);
  const was = sizeAt(a);
  const now = sizeAt(b);
  if (was === null || now === null || was.size < 0) return false;
  const allowed =
    was.size === 0
      ? now.size >= AUTO_SIZES.least && now.size <= AUTO_SIZES.most
      : (now.size < was.size && now.size >= AUTO_SIZES.least - 1e-6) ||
        (now.size > was.size && now.size <= most + 1e-6);
  return (
    allowed && a.slice(0, was.from) + a.slice(was.to) === b.slice(0, now.from) + b.slice(now.to)
  );
}
