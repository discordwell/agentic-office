// Words a save typed that a set-aside change holds: a comment that says a reviewer's change (core/bring/aside.ts) sits
// under a line, and the save typed that change's words in the line (or took out the words it deletes) as the agent's
// own. Said in the receipt with the one edit that makes it the reviewer's change instead, under their name and date.
import { readAside } from "../core/bring/aside.ts";

const ANCHORED = /^\{([0-9a-z]{6})\}\+? ?(.*)$/u;
const COMMENT = /^\s*↳ comment #(\S+) by (.+?)(?: on "[\s\S]*?"(?: \([^()]*\))?)?: ([\s\S]*)$/u;

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** A set-aside change's comment under a line: where it is, its number, whose change, and its words. */
interface Aside {
  readonly at: string;
  readonly n: string;
  readonly reviewer: string;
  readonly deleted: string;
  readonly inserted: string;
}

/** Each anchored line's words, its {anchor}+ lines joined; and the set-aside comments under each. */
function read(files: ReadonlyMap<string, string>): {
  readonly words: Map<string, string>;
  readonly asides: Map<string, Aside[]>;
} {
  const words = new Map<string, string>();
  const asides = new Map<string, Aside[]>();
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
      const c = COMMENT.exec(line);
      const said = c === null ? null : readAside(c[3] ?? "");
      if (owner === null || c === null || said === null) return;
      asides.set(owner, [
        ...(asides.get(owner) ?? []),
        {
          at: `${path} line ${k + 1}`,
          n: c[1] ?? "",
          reviewer: said.reviewer ?? c[2] ?? "",
          deleted: said.said.deleted,
          inserted: said.said.inserted,
        },
      ]);
    });
  }
  return { words, asides };
}

const count = (text: string, words: string): number => text.split(words).length - 1;

/** The receipt's words for each set-aside change whose words this save typed as the agent's; none when none. */
export function asideTyped(
  name: string,
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string[] {
  const was = read(base);
  const is = read(now);
  return [...was.asides].flatMap(([anchor, asides]) => {
    const [before, after] = [was.words.get(anchor) ?? "", is.words.get(anchor) ?? ""];
    if (before === after) return [];
    return asides.flatMap((a) => {
      const typed =
        a.inserted !== ""
          ? count(after, a.inserted) > count(before, a.inserted)
          : count(after, a.deleted) < count(before, a.deleted);
      const what = a.inserted !== "" ? `"${a.inserted}", typed` : `"${a.deleted}", taken out`;
      return typed
        ? [
            `${what} by this save, is what comment #${a.n} (${a.at}) says ${a.reviewer} suggested; this save wrote it as yours. To make it ${a.reviewer}'s change instead, under their name and date, run ao undo "${name}", then turn that ↳ line's "comment" into "pending" and save.`,
          ]
        : [];
    });
  });
}
