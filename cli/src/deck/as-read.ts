// The agent's files as a pass of a save reads them: each slide's file with its head line's anchor (heads.ts), its
// blocks' lines under them (flush.ts) and its pieces' facts on their lines (typed-facts.ts). A save's later pass, which
// writes the copied slides' other lines (copies.ts) and what the lines of the pieces it copied still ask
// (copy-lines.ts), reads those lines' files alone: a line of another file an earlier pass did not write was answered
// there, so it stays as it is in the folder, and is neither sent again nor said twice.
import type { Noted } from "./change.ts";
import { flushed } from "./flush.ts";
import type { DeckBase } from "./folder.ts";
import { headed } from "./heads.ts";
import { factsOnLines } from "./typed-facts.ts";

export interface AsRead {
  readonly mine: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
  /** Why a file is refused whole, by the file. */
  readonly refused: ReadonlyMap<string, string>;
  /** The files that stay in the folder as they are typed. */
  readonly whole: ReadonlyMap<string, string>;
}

/** `only`: the files a later pass writes; null in a first. */
export function asRead(
  base: DeckBase,
  typed: ReadonlyMap<string, string>,
  only: ReadonlySet<string> | null,
): AsRead {
  const heads = headed(base, typed);
  const lines = flushed(heads.files);
  const others = [...typed].filter(([f]) => only !== null && f.startsWith("slides/") && !only.has(f));
  const facts = factsOnLines(base, lines.files);
  const mine = new Map(facts.files);
  if (only !== null) {
    for (const [f] of others) mine.delete(f);
    for (const s of base.slides) if (!mine.has(s.file)) mine.set(s.file, base.files[s.file] ?? "");
  }
  const refused = new Map([...heads.refused].filter(([f]) => mine.has(f) && !others.some(([o]) => o === f)));
  return {
    mine,
    noted: [...heads.noted, ...lines.noted, ...facts.noted].filter((n) => only === null || only.has(n.at.file)),
    refused,
    whole: new Map([
      ...[...refused.keys()].map((f) => [f, typed.get(f) ?? ""] as const),
      ...others.filter(([f, text]) => text !== base.files[f]),
    ]),
  };
}
