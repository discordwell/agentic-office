import { matchText } from "@agentic-office/contracts/marks";
import { factsOf, openedFile } from "./file.ts";
import type { Laid } from "./layout.ts";
import { linesOf } from "./session.ts";
import type { ReadOptions, Refused, WordLine, WordReading } from "./types.ts";

/** A line of the caller's own: what is held of the file stays as it is, whatever is done with it. */
const lineOf = ({ line, para, part, partName, at, text, numberNow, pending, comments, fields }: Laid): WordLine => ({
  line,
  para,
  part,
  partName,
  at,
  text,
  ...(numberNow === undefined ? {} : { numberNow }),
  pending: pending.map((p) => ({ ...p })),
  comments: comments.map((c) => ({ ...c, answers: c.answers.map((a) => ({ ...a })) })),
  fields: fields.map((f) => (f.choices === undefined ? { ...f } : { ...f, choices: [...f.choices] })),
});

/** A Word file's lines, in the order its folder has them, and its facts. */
export async function readWord(file: Uint8Array, { part, find }: ReadOptions = {}): Promise<WordReading | Refused> {
  const opened = openedFile(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const layout = await linesOf(opened.file);
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean =>
    sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = layout.lines.filter((l) => (part === undefined || l.part === part) && holds(l.text));
  return { ok: true, format: "word", lines: lines.map(lineOf), facts: factsOf(layout) };
}
