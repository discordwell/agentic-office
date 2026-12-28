// Which of several edits a refusal is of, where what refused them names none.
import type { Refusal } from "./types.ts";

type Numbered<E> = readonly (readonly [number, E])[];

/**
 * What was refused, by edit: where a check of the whole file names none, it is the last of the fewest first edits that fail so
 * without the others. `refusals`: what is refused of some of the edits, made by themselves from the file as it was given.
 */
export async function blamed<E>(edits: Numbered<E>, refused: readonly Refusal[], refusals: (some: Numbered<E>) => Promise<readonly Refusal[]>): Promise<readonly Refusal[]> {
  const nameless = (all: readonly Refusal[]): Refusal | undefined => all.find((r) => r.edit === null);
  let why = nameless(refused);
  if (why === undefined) return refused;
  let [passes, fails] = [0, edits.length];
  while (fails - passes > 1) {
    const half = (passes + fails) >> 1;
    const its = nameless(await refusals(edits.slice(0, half)));
    if (its === undefined) passes = half;
    else [fails, why] = [half, its];
  }
  return [...refused.filter((r) => r.edit !== null), { ...why, edit: edits[fails - 1]?.[0] ?? null }];
}
