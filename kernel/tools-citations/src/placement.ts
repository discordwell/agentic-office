// The handle placement mark. A tool with its own text rendering writes a mark where each block's citable id goes,
// and writes no id itself: a host gives handles only when it records the result, after the text was rendered, and
// then writes each anchor's handle at its mark. A mark names an anchor by its place among the result's anchors, in
// the order the output holds them, which is the order the handles are given in. A mark can name only an anchor of
// its own result.
import { isHandle } from "./handle.ts";
import type { Handle } from "./types.ts";

const MARK = /\[\[anchor:(0|[1-9][0-9]{0,5})\]\]/g;

/** The mark for the result's anchor at `index`, from 0: "[[anchor:0]]". The host writes "[S7]" in its place. */
export function placementMark(index: number): string {
  if (!Number.isInteger(index) || index < 0 || index > 999_999)
    throw new RangeError(
      `an anchor index is a whole number from 0 to 999999, not ${String(index)}`,
    );
  return `[[anchor:${index}]]`;
}

export interface PlacedHandles {
  readonly text: string;
  /** The indexes of the anchors whose handle the text now holds. */
  readonly placed: ReadonlySet<number>;
}

/**
 * Writes `[S7]` at each mark whose index names one of `handles`, the result's handles in anchor order. A mark whose
 * index names no anchor is removed: an id the host never gave must not reach the model as text.
 */
export function placeHandles(text: string, handles: readonly Handle[]): PlacedHandles {
  const placed = new Set<number>();
  const written = text.replace(MARK, (_mark, digits: string) => {
    const index = Number(digits);
    const handle = handles[index];
    if (handle === undefined || !isHandle(handle)) return "";
    placed.add(index);
    return `[${handle}]`;
  });
  return { text: written, placed };
}
