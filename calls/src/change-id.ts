// A change's id, the same for every format and whoever tells the change: worked out from what the change says, its part
// and the two texts, in whichever order the files were given, and from which one it is among those that say the same.
import { digest } from "@agentic-office/crypto/keyless";
import type { Note } from "./types.ts";

interface Says {
  readonly part: string | null;
  readonly was: string | null;
  readonly now: string | null;
}

const UTF8 = new TextEncoder();

/** What `of` gives for a change that says this, the first of those that do. */
export function changeId({ part, was, now }: Says): string {
  const texts = [was, now].map((t) => (t === null ? "-" : `=${t}`)).sort();
  return `c${digest("sha256", UTF8.encode([part ?? "", ...texts].join("\u0000"))).slice("sha256:".length, "sha256:".length + 11)}`;
}

/** The changes between two files, in the order of the files, each with its id. */
export function withIds<C extends Says>(changes: readonly C[]): (C & { readonly id: string })[] {
  const had = new Map<string, number>();
  return changes.map((c) => {
    const id = changeId(c);
    const n = (had.get(id) ?? 0) + 1;
    had.set(id, n);
    return { ...c, id: n === 1 ? id : `${id}-${String(n)}` };
  });
}

/** Of the ids that a join is asked for alone, those that name no change: they do nothing, and the others are done. */
export const unknownIds = (ids: readonly string[]): Note[] =>
  ids.map((id) => ({ code: "change_unknown", line: null, said: `The two files \`base\` and \`theirs\` have no change ${id} between them.` }));
