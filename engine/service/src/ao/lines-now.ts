// A ↳ line the save put back, as the folder it left shows it: comments are numbered in reading order, so one the save
// deleted moves every number after it, and an edit of the words a comment is on changes the quote in its line. A
// receipt that names the line of before cannot be followed.
import type { LineAt } from "@agentic-office/contracts/folder";
import { readCommentLine } from "../folder/docx/render/attach.ts";

/** What a save leaves of a ↳ line as it was: a comment's author and words, any other line's words but a number. */
function lasting(line: string): string {
  const raw = line.trim().replace(/^↳ /u, "");
  const c = readCommentLine(raw)?.read ?? null;
  return c === null ? raw.replace(/^reply #\S+/u, "reply #") : `comment\u0000${c.author}\u0000${c.text}`;
}

/** A ↳ line as the folder now has it, and where. */
export interface LineNow {
  readonly line: string;
  readonly at: LineAt;
}
/** Given a ↳ line as the folder had it before the save: that line now; null where the folder no longer shows it. */
export type NowOf = (was: string) => LineNow | null;

/** The ↳ lines of the folder as saved, each found once. */
export function linesNow(files: ReadonlyMap<string, string>): NowOf {
  const found = new Map<string, LineNow[]>();
  for (const [file, text] of files)
    text.split("\n").forEach((raw, k) => {
      const line = raw.trim();
      if (!line.startsWith("↳ ")) return;
      const key = lasting(line);
      found.set(key, [...(found.get(key) ?? []), { line, at: { file, line: k + 1 } }]);
    });
  return (was) => found.get(lasting(was))?.shift() ?? null;
}
