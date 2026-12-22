// What a new size asks of words drawn at several, kept together (`upTo` of set_look and size_text): the size each of
// them takes, or why the op writes nothing.
import type { RefusalReason } from "@agentic-office/contracts";
import { sizesTogether, type AskedSize, type SizedRun } from "../pieces/text-sizes.ts";

/** An op's size: every word takes `pt`, or, with `upTo`, words of several sizes stay apart. */
export interface OpSize {
  readonly pt: number;
  readonly upTo?: AskedSize["upTo"] | undefined;
}

/**
 * What a word drawn at a size takes, null where every word takes the op's. Refused: a smallest and a largest size for
 * words of one, and, of an op that sets the size alone, the size most of the words have.
 */
export function askedSize(
  runs: readonly SizedRun[],
  size: OpSize,
  index: number,
  alone: boolean,
): { readonly becomes: ((pt: number) => number) | null } | RefusalReason {
  const { pt, upTo } = size;
  if (upTo === undefined) return { becomes: null };
  const becomes = sizesTogether(runs, { pt, upTo });
  if (becomes === null) return upTo === "in proportion" ? { becomes } : oneSize(index, runs[0]?.pt ?? pt, `${pt} to ${upTo}`);
  const same = alone && runs.every((r) => becomes(r.pt) === r.pt);
  return same ? { code: "no_change", index, why: "already_formatted" } : { becomes };
}

/** Why a smallest and a largest size are not written on words of one: no word of them is the larger. */
const oneSize = (index: number, now: number, sent: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].upTo`,
      problem: `sizes ${sent}`,
      expected: `one size, as every word here is ${now} pt`,
      didYouMean: null,
    },
  ],
});
