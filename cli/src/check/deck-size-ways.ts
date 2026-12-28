// The size at which a piece's words stay in a box, or how many of its last paragraphs have to go, as a mend says it.
import type { Box } from "@agentic-office/types";
import { packMetrics } from "@agentic-office/service/core/fit";
import { bodyWays, sizedRuns } from "@agentic-office/service/core/pieces";
import type { TextBody } from "@agentic-office/service/core/pml";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import type { Slide } from "./drawn-slide.ts";

export interface Words {
  readonly path: readonly number[];
  readonly text: TextBody;
  /** Where they have to stay. */
  readonly box: Box;
  /** Their placeholder's type, null for none. */
  readonly role: string | null;
}

const range = (least: number, most: number): string => `${least === most ? least : `${least}–${most}`} pt`;

/** The least and the largest size of a piece's words. */
function sizesNow(d: DrawnDeck, s: Slide, { path, text }: Pick<Words, "path" | "text">): readonly [number, number] {
  const now = sizedRuns(d.deck, s.fit.slide, { piece: path }, text).map((r) => r.pt);
  return [Math.min(...now), Math.max(...now)];
}

/** "set its text at 14 pt, not 16 pt"; null where no legible size keeps them in. */
export function sizeWay(d: DrawnDeck, s: Slide, { path, text, box, role }: Words): string | null {
  const { pt, upTo } = bodyWays(d.deck, s.fit.slide, path, text, box, packMetrics(), role);
  return pt == null ? null : `set its text at ${range(pt, upTo ?? pt)}, not ${range(...sizesNow(d, s, { path, text }))}`;
}

/** A smaller text than this, in points, is no way to hold words on one line. */
export const SMALLEST = 12;

/** The same for words that do not wrap and are to take `share` of the width they take now. */
export function shareWay(d: DrawnDeck, s: Slide, w: Pick<Words, "path" | "text">, share: number): string | null {
  const now = sizesNow(d, s, w);
  const [least, most] = now.map((pt) => Math.floor(pt * share)) as [number, number];
  return least < SMALLEST ? null : `set its text at ${range(least, most)}, not ${range(...now)}`;
}

/** The same with the paragraphs that would go to another slide first; null where neither keeps them in. */
export function sizeWays(d: DrawnDeck, s: Slide, w: Words): string | null {
  const { paras } = bodyWays(d.deck, s.fit.slide, w.path, w.text, w.box, packMetrics(), w.role);
  const move = paras === null || paras === 0 ? [] : [`move its last ${paras === 1 ? "paragraph" : `${paras} paragraphs`} to another slide`];
  const size = sizeWay(d, s, w);
  return [...move, ...(size === null ? [] : [size])].join(", or ") || null;
}
