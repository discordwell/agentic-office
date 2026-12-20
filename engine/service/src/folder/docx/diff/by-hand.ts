// styles.md's "Set by hand:" line, which ao writes from the body (render/styles.ts byHand): an edit of it is no change
// a save makes, so it is noted, not refused.
import type { FolderNote } from "@agentic-office/contracts/folder";

/** The line's start. */
export const BY_HAND = "Set by hand:";

const STYLES = "styles.md";

/** A note where the agent changed or took out the "Set by hand:" line: ao's own, which the save writes anew. */
export function byHandEdited(was: string, now: string): FolderNote[] {
  const at = (text: string): number => text.split("\n").findIndex((l) => l.startsWith(BY_HAND));
  const line = (text: string, k: number): string | undefined => text.split("\n")[k];
  const [a, b] = [at(was), at(now)];
  if (a < 0 || line(was, a) === line(now, b)) return [];
  return [{ note: "by_hand_kept", at: { file: STYLES, line: (b >= 0 ? b : a) + 1 } }];
}
