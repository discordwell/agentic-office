// The agent's files as a pass of a save reads them: each slide's file with its head line's anchor (heads.ts) and its
// blocks' lines under them (flush.ts). A save's second pass, which writes the copied slides' other lines (copies.ts),
// reads those slides' files alone: a line of another file the first pass did not write was answered there, so it
// stays as it is in the folder, and is neither sent again nor said twice.
import type { Noted } from "./change.ts";
import { flushed } from "./flush.ts";
import type { DeckBase } from "./folder.ts";
import { headed } from "./heads.ts";

export interface AsRead {
  readonly mine: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
  /** Why a file is refused whole, by the file. */
  readonly refused: ReadonlyMap<string, string>;
  /** The files that stay in the folder as they are typed. */
  readonly whole: ReadonlyMap<string, string>;
}

/** `copies`: the copied slides' files, in a second pass; null in a first. */
export function asRead(
  base: DeckBase,
  typed: ReadonlyMap<string, string>,
  copies: ReadonlySet<string> | null,
): AsRead {
  const heads = headed(base, typed);
  const lines = flushed(heads.files);
  const others = [...typed].filter(([f]) => copies !== null && f.startsWith("slides/") && !copies.has(f));
  const mine = new Map(lines.files);
  if (copies !== null) {
    for (const [f] of others) mine.delete(f);
    for (const s of base.slides) if (!mine.has(s.file)) mine.set(s.file, base.files[s.file] ?? "");
  }
  const refused = new Map([...heads.refused].filter(([f]) => mine.has(f) && !others.some(([o]) => o === f)));
  return {
    mine,
    noted: [...heads.noted, ...lines.noted].filter((n) => copies === null || copies.has(n.at.file)),
    refused,
    whole: new Map([
      ...[...refused.keys()].map((f) => [f, typed.get(f) ?? ""] as const),
      ...others.filter(([f, text]) => text !== base.files[f]),
    ]),
  };
}
