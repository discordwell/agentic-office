// The note marks of the lines a partial save kept as the agent wrote them. The save numbers the document's notes on, so
// a mark of a note the document has takes that note's number now, and a new note's mark keeps the number typed unless
// a note of the document took it: then its mark and its notes.md line take the next number no note has.
import type { FolderBase } from "@agentic-office/contracts/folder";
import { MARK, marksOf } from "../docx/note-marks.ts";
import { groupsOf } from "./groups.ts";

/**
 * Each mark on the lines the save did not write (`lines`, "file:line" in the agent's files) that reads otherwise in the
 * folder the save leaves, by the mark as written. `before`, `after`: the base the agent wrote against, and the
 * rendering now.
 */
export function heldMarks(
  agent: ReadonlyMap<string, string>,
  lines: ReadonlySet<string>,
  before: FolderBase,
  after: FolderBase,
): Map<string, string> {
  const held = [...agent].flatMap(([file, text]) =>
    groupsOf(text).flatMap((g) => (lines.has(`${file}:${g.line}`) ? g.lines : [])),
  );
  const written = new Set(held.flatMap((l) => l.match(MARK) ?? []));
  const now = marksOf(after);
  const known = new Map([...marksOf(before)].map(([a, mark]) => [mark, now.get(a)] as const));
  const drawn = new Set(now.values());
  const top = new Map<string, number>();
  for (const [, e = "", n] of [...drawn, ...written].join("").matchAll(MARK))
    top.set(e, Math.max(top.get(e) ?? 0, Number(n)));
  const next = (e: string): string => {
    const n = (top.get(e) ?? 0) + 1;
    top.set(e, n);
    return `[^${e}${n}]`;
  };
  const out = new Map<string, string>();
  for (const mark of written) {
    const free = drawn.has(mark) ? next(mark.startsWith("[^e") ? "e" : "") : mark;
    const reads = known.get(mark) ?? free;
    if (reads !== mark) out.set(mark, reads);
  }
  return out;
}
