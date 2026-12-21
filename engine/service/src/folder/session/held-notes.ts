// The note marks of the lines a partial save kept as the agent wrote them. The save numbers the document's notes on, so
// a mark of a note the document has takes that note's number now, and a new note's mark keeps the number typed unless
// a note of the document took it: then its mark and its notes.md line take the next number no note has.
import type { FolderBase, LineAt } from "@agentic-office/contracts/folder";
import { atomText } from "@agentic-office/contracts/marks";
import { MARK, marksOf } from "../docx/note-marks.ts";
import { groupsOf } from "./groups.ts";
import type { ReadDoc } from "./read.ts";

/**
 * By a kept line's "file:line", the marks that read otherwise in the folder the save leaves, by the mark as written: its
 * own, and the base's other notes', which a refusal's words name.
 */
export type HeldMarks = ReadonlyMap<string, ReadonlyMap<string, string>>;

interface Held {
  readonly key: string;
  /** Each mark as written, and as the base numbers its note. */
  readonly marks: ReadonlyMap<string, string>;
}

/** Each kept line's marks (`lines`, "file:line" in the agent's files) with the note each names in the base. */
function heldLines(d: ReadDoc, lines: ReadonlySet<string>): Held[] {
  return [...d.agent].flatMap(([file, text]) =>
    groupsOf(text).flatMap((g): Held[] => {
      const key = `${file}:${g.line}`;
      if (!lines.has(key)) return [];
      const at: LineAt = { file, line: g.line };
      const reads = new Map([...d.marksOn(at)].map(([a, b]) => [atomText(a), atomText(b)]));
      const marks = new Set(g.lines.flatMap((l) => l.match(MARK) ?? []));
      return [{ key, marks: new Map([...marks].map((m) => [m, reads.get(m) ?? m])) }];
    }),
  );
}

/** `before`, `after`: the base the agent wrote against, and the rendering now. */
export function heldMarks(
  d: ReadDoc,
  lines: ReadonlySet<string>,
  before: FolderBase,
  after: FolderBase,
): HeldMarks {
  const held = heldLines(d, lines);
  const now = marksOf(after);
  const known = new Map([...marksOf(before)].map(([a, mark]) => [mark, now.get(a)] as const));
  const drawn = new Set(now.values());
  const written = held.flatMap((h) => [...h.marks.keys()]);
  const top = new Map<string, number>();
  for (const [, e = "", n] of [...drawn, ...written].join("").matchAll(MARK))
    top.set(e, Math.max(top.get(e) ?? 0, Number(n)));
  const next = (e: string): string => {
    const n = (top.get(e) ?? 0) + 1;
    top.set(e, n);
    return `[^${e}${n}]`;
  };
  const fresh = new Map<string, string>();
  const reads = (mark: string, note: string): string => {
    const has = known.get(note) ?? fresh.get(note);
    if (has !== undefined) return has;
    const free = drawn.has(mark) ? next(mark.startsWith("[^e") ? "e" : "") : mark;
    fresh.set(note, free);
    return free;
  };
  const others = [...known].flatMap(([mark, to]) => (to === undefined ? [] : [[mark, to] as const]));
  return new Map(
    held.map((h) => {
      const own = [...h.marks].map(([mark, note]) => [mark, reads(mark, note)] as const);
      return [h.key, new Map([...others, ...own].filter(([mark, to]) => mark !== to))] as const;
    }),
  );
}
