// One word on the body's last ↳ lines accepts or rejects every pending change of one author: it is read as that word on
// each ↳ line of theirs the agent left as it was, in any file a save reads, so each change is decided, refused and told
// on its own line. A line of theirs the agent turned itself keeps its own word.
import type { FolderLine } from "@agentic-office/contracts/folder";
import { readAttach } from "../parse/attach.ts";
import type { BaseView } from "./base.ts";

type Word = "accept" | "reject";

/** The agent's lines with each author's one word written on every line of theirs that has none. */
export function readEvery(
  view: BaseView,
  now: ReadonlyMap<string, readonly FolderLine[]>,
): ReadonlyMap<string, readonly FolderLine[]> {
  const words = new Map<string | null, Word>();
  for (const lines of now.values())
    for (const l of lines) {
      const fact = l.kind === "attach" ? readAttach(l.raw) : null;
      if (fact?.k === "every" && fact.verb !== "pending") words.set(fact.author, fact.verb);
    }
  if (words.size === 0) return now;
  const decided = (l: FolderLine): FolderLine => {
    const fact = l.kind === "attach" ? readAttach(l.raw) : null;
    if (l.kind !== "attach" || fact?.k !== "pending" || fact.verb !== "pending") return l;
    const word = words.get(fact.yours ? null : fact.author);
    return word === undefined ? l : { ...l, raw: l.raw.replace("pending", word) };
  };
  return new Map([...now].map(([path, lines]) => [path, view.readOnly.has(path) ? lines : lines.map(decided)]));
}
