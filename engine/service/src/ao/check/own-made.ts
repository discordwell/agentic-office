// What a document holds that an older version of it did not. Whoever put that in may take it out again or say it anew: a
// finding that it is gone, or that a note no longer says what stood in it, is no news to them.
import type { Lines } from "./lines.ts";
import { signedIn } from "./signed.ts";
import { goneAmong, saysGone, type Finding } from "./things.ts";

const plain = (t: string): string => t.replace(/\s+/gu, " ").trim();

/** Whether a finding of a check against `was` says only of things that `older` did not hold that they are gone, or say something else. */
export function putInSince<R>(kind: Lines<R>, older: R, was: R): (f: Finding) => boolean {
  const stood = kind.same(was, older);
  const parts = new Set(kind.parts(was).filter((p) => !stood.has(p.of)).map((p) => p.name));
  const sheets = [...parts].flatMap((name) => /^sheet "(.*)"$/su.exec(name)?.[1] ?? []).map((same) => ({ kind: "sheet", home: "the workbook", same }) as const);
  const added = kind.gone(was, older, { cutToo: true });
  const isPutIn = goneAmong([...added, ...sheets]);
  const notes = new Set(added.flatMap((t) => (t.kind === "comment" || t.kind === "note" ? [plain(t.words)] : [])));
  return (f) => isPutIn(f) || (saysGone(f) && parts.has(f.at)) || notes.has(signedIn(f) ?? "");
}
