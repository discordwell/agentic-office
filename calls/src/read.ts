import { matchText } from "@agentic-office/contracts/marks";
import { factsOf, openedFile } from "./file.ts";
import { layoutOf, type Laid } from "./layout.ts";
import { isPdf } from "./pdf/open.ts";
import { readPdfFile } from "./pdf/read.ts";
import { openSession, READING } from "./session.ts";
import type { Reading, ReadOptions, Refused, WordLine } from "./types.ts";

const lineOf = ({ line, para, part, text, pending }: Laid): WordLine => ({ line, para, part, text, pending });

/** A file's lines, in the order its folder has them, and its facts. */
export async function read(file: Uint8Array, options: ReadOptions = {}): Promise<Reading | Refused> {
  if (isPdf(file)) return readPdfFile(file, options);
  const { part, find } = options;
  const opened = openedFile(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const s = await openSession(file, READING);
  const layout = layoutOf(s, opened.doc, await s.anchors());
  const sought = find?.toLowerCase();
  // Words sought may run over bold or a link, whose marks a line's text shows, or name what only its text shows.
  const holds = (text: string): boolean =>
    sought === undefined || [text, matchText(text)].some((t) => t.toLowerCase().includes(sought));
  const lines = layout.lines.filter((l) => (part === undefined || l.part === part) && holds(l.text));
  return { ok: true, format: "word", lines: lines.map(lineOf), facts: factsOf(layout) };
}
