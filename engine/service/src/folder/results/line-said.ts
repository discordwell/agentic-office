// The lines of the agent's files a sentence names, each at the number it has once the files are written again.
import type { LineAt } from "@agentic-office/contracts/folder";

/** "line 12", "styles.md line 4" or "body.md lines 4 to 6, 9", but "was line 3", the base's. */
const LINE_SAID =
  /(was )?(?:(\S+\.md) )?(?:line \d+|lines \d+(?:(?: to |, | and )\d+)*)\b/gu;

/** The line a refusal offers for an empty one's space (diff/problems.ts spacer): the document's own words. */
const OFFERED = / its space: .*$/su;

/** A sentence with each line it names at the line `now` gives it, `file` where it names none; none in quotes. */
export function saidNow(said: string, file: string, now: (at: LineAt) => LineAt): string {
  const offered = OFFERED.exec(said)?.[0] ?? "";
  const moved = (all: string, was?: string, named?: string): string =>
    was !== undefined
      ? all
      : (named ?? "") +
        all
          .slice(named?.length ?? 0)
          .replace(/\d+/gu, (n) => String(now({ file: named ?? file, line: Number(n) }).line));
  return (
    said
      .slice(0, said.length - offered.length)
      .split('"')
      .map((part, k) => (k % 2 === 1 ? part : part.replace(LINE_SAID, moved)))
      .join('"') + offered
  );
}
