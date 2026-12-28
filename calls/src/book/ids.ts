// A change's id, worked out from what the change says and nothing else, so that a later call on the same two files gives
// it again, whichever of them is called the older.
import { digest } from "@agentic-office/crypto/keyless";

interface Says {
  readonly part: string | null;
  /** What names its place in each file, and its text there. */
  readonly was: readonly (string | null)[];
  readonly now: readonly (string | null)[];
}

/** The ids of changes in the file's order: of several that say the same, each by which one it is. */
export function idsOf(changes: readonly Says[]): string[] {
  const seen = new Map<string, number>();
  return changes.map(({ part, was, now }) => {
    const sides = [JSON.stringify(was), JSON.stringify(now)].sort();
    const id = digest("sha256", new TextEncoder().encode(JSON.stringify([part, ...sides]))).slice("sha256:".length, "sha256:".length + 12);
    const nth = (seen.get(id) ?? 0) + 1;
    seen.set(id, nth);
    return nth === 1 ? id : `${id}.${nth}`;
  });
}
