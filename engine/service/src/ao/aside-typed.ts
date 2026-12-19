// Words a save typed that a set-aside change holds: a comment that says a reviewer's change (core/bring/aside.ts) sits
// under a line, and the save typed that change's words in the line (or took out the words it deletes) as the agent's
// own. Said in the receipt with the edits that make it the reviewer's change instead, under their name and date: those
// words put back in a save, then the comment turned in a save of its own, which keeps the rest of the save as ao undo
// would not.
import { readAside } from "../core/bring/aside.ts";
import { readCommentWords } from "../folder/docx/render/attach.ts";

const ANCHORED = /^\{([0-9a-z]{6})\}\+? ?(.*)$/u;
const COMMENT = /^\s*↳ (comment #[\s\S]*)$/u;

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** A set-aside change's comment under a line: where it is, its number, whose change, and its words. */
interface Aside {
  readonly at: string;
  readonly n: string;
  readonly reviewer: string;
  readonly deleted: string;
  readonly inserted: string;
}

/** A ↳ comment line under a line, and where it is. */
interface Under {
  readonly at: string;
  readonly line: string;
}

/** Each anchored line's words, its {anchor}+ lines joined; and the ↳ comment lines under each. */
function read(files: ReadonlyMap<string, string>): {
  readonly words: Map<string, string>;
  readonly comments: Map<string, Under[]>;
} {
  const words = new Map<string, string>();
  const comments = new Map<string, Under[]>();
  for (const [path, text] of files) {
    if (!isBody(path)) continue;
    let owner: string | null = null;
    text.split("\n").forEach((line, k) => {
      const a = ANCHORED.exec(line);
      if (a !== null) {
        owner = a[1] ?? "";
        words.set(owner, `${words.get(owner) ?? ""} ${a[2] ?? ""}`);
        return;
      }
      const m = COMMENT.exec(line);
      if (owner === null || m === null) return;
      comments.set(owner, [...(comments.get(owner) ?? []), { at: `${path} line ${k + 1}`, line: m[1] ?? "" }]);
    });
  }
  return { words, comments };
}

/** The set-aside change a comment line says; null for a comment whose words say none. */
function asideOf({ at, line }: Under): Aside | null {
  const c = readCommentWords(line);
  const said = c === null ? null : readAside(c.text);
  if (c === null || said === null) return null;
  return {
    at,
    n: c.n,
    reviewer: said.reviewer ?? c.author,
    deleted: said.said.deleted,
    inserted: said.said.inserted,
  };
}

const count = (text: string, words: string): number => text.split(words).length - 1;

/** The edit that puts back the words this save typed or took out, given whether it took out the words deleted. */
const putBack = (a: Aside, out: boolean): string =>
  a.inserted === ""
    ? `put "${a.deleted}" back where this save took it out`
    : a.deleted !== "" && out
      ? `write "${a.deleted}" again where this save typed "${a.inserted}"`
      : `take out the "${a.inserted}" this save typed`;

/** The receipt's words for each set-aside change whose words this save typed as the agent's; none when none. */
export function asideTyped(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string[] {
  const was = read(base);
  const is = read(now);
  return [...was.comments].flatMap(([anchor, comments]) => {
    const [before, after] = [was.words.get(anchor) ?? "", is.words.get(anchor) ?? ""];
    if (before === after) return [];
    return comments.flatMap((u) => asideOf(u) ?? []).flatMap((a) => {
      const out = a.deleted !== "" && count(after, a.deleted) < count(before, a.deleted);
      const typed = a.inserted !== "" ? count(after, a.inserted) > count(before, a.inserted) : out;
      const what = a.inserted !== "" ? `"${a.inserted}", typed` : `"${a.deleted}", taken out`;
      return typed
        ? [
            `${what} by this save, is what comment #${a.n} (${a.at}) says ${a.reviewer} suggested; this save wrote it as yours. To make it ${a.reviewer}'s change instead, under their name and date, and keep the rest of this save: ${putBack(a, out)} and save, then turn that ↳ line's "comment" into "pending" and save.`,
          ]
        : [];
    });
  });
}
