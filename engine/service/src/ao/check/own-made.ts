// What a document holds that an older version of it did not. Whoever put that in may take it out again: a finding that
// it is gone is no news to them.
import type { Lines } from "./lines.ts";
import { goneAmong, saysGone, type Finding } from "./things.ts";

/** Whether a finding of a check against `was` says only of things that `older` did not hold that they are gone. */
export function putInSince<R>(kind: Lines<R>, older: R, was: R): (f: Finding) => boolean {
  const stood = kind.same(was, older);
  const parts = new Set(kind.parts(was).filter((p) => !stood.has(p.of)).map((p) => p.name));
  const sheets = [...parts].flatMap((name) => /^sheet "(.*)"$/su.exec(name)?.[1] ?? []).map((same) => ({ kind: "sheet", home: "the workbook", same }) as const);
  const isPutIn = goneAmong([...kind.gone(was, older, true), ...sheets]);
  return (f) => isPutIn(f) || (saysGone(f) && parts.has(f.at));
}
