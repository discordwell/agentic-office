// The look a file lost as a whole, in one line, each part of it with what it was: what a script that writes a file again
// from an empty document leaves as its library has it.
import type { Finding } from "./things.ts";

/** The typefaces that libraries and Office start a file in, or that a script sets without a wish for them. */
const STOCK = new Set(["", "calibri", "cambria", "aptos", "arial", "helvetica", "times new roman", "liberation sans", "liberation serif"]);
const family = (font: string): string => font.toLowerCase().replace(/ (?:light|display|narrow)$/u, "");
/** Whether a stock typeface stands where another family's did. */
export const isStock = (now: string, was: string): boolean => STOCK.has(family(now)) && family(now) !== family(was);
export const faceName = (font: string): string => (font === "" ? "the default font" : font);

export interface Face {
  readonly font: string;
  readonly size: number;
}
/** How most letters of what stands in both files show, in the old one and the new one. */
export type Turn<T> = readonly [was: T, now: T];

/** What the most letters share. */
export class Most<T> {
  readonly #counts = new Map<string, { readonly is: T; n: number }>();
  add(is: T, n: number): void {
    const key = JSON.stringify(is);
    const had = this.#counts.get(key);
    if (had === undefined) this.#counts.set(key, { is, n });
    else had.n += n;
  }
  get(): T | null {
    return [...this.#counts.values()].reduce<{ is: T; n: number } | null>((a, b) => (a === null || b.n > a.n ? b : a), null)?.is ?? null;
  }
}

/** A stock typeface in place of the file's own, or another size of the same one. */
export function faceTurned(turn: Turn<Face> | null): string[] {
  if (turn === null) return [];
  const [a, b] = turn;
  const face = isStock(b.font, a.font);
  if (!face && (a.font !== b.font || Math.abs(a.size - b.size) < 0.5)) return [];
  return [`text in ${faceName(b.font)} ${b.size} (${face ? `${faceName(a.font)} ` : ""}${a.size} before)`];
}

export const wholeLook = (at: string, turned: readonly string[]): Finding[] =>
  turned.length === 0
    ? []
    : [
        {
          ...{ key: `whole look ${turned.join("|")}`, at, rank: 1, turned },
          seen: `its look as a whole is another now: ${turned.join(", ")}`,
          fix: "Where nobody asked for that, make the changes in a copy of the file as it was, or set each as it was",
        },
      ];
