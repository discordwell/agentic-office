// A pieces block's `- ` items and a table's rows typed at the left edge right under their block's line, on a slide the
// deck has. The line above them leaves no other reading, so each goes two spaces in before anything reads the file, as
// a new slide's lines do (ao/deck parse.ts underBlocks), and the receipt says so.
import type { Noted } from "./change.ts";

/** A new pieces block's line, or a placeholder's that names one: `content: pieces · row`. */
const PIECES = /^(?:[A-Za-z][\w ]*: )?pieces\b/u;
/** A new table's line, a placeholder's that names one, or a table of the slide: `{a1b2c3} table 3 × 2 · x …`. */
const TABLE = /^(?:[A-Za-z][\w ]*: )?table\b|^\{[a-z0-9]+\} (?:[^:]* · )?table \d+ × \d+\b/u;

interface Block {
  /** What starts a line of the block's own. */
  readonly mark: "- " | "|";
  readonly line: number;
}

const blockAt = (l: string, line: number): Block | null =>
  PIECES.test(l) ? { mark: "- ", line } : TABLE.test(l) ? { mark: "|", line } : null;

const SAID: Readonly<Record<Block["mark"], string>> = {
  "- ": "the `- ` items typed at the left edge under this pieces block are read as its items",
  "|": "the rows typed at the left edge under this table are read as its rows",
};

/** One slide's file with such lines two spaces in, and the blocks they are under. */
function under(text: string): { readonly text: string; readonly blocks: readonly Block[] } {
  const blocks = new Set<Block>();
  let block: Block | null = null;
  const lines = text.split("\n").map((l, i) => {
    if (l.trim() === "" || /^\s/u.test(l)) return l;
    if (block !== null && l.startsWith(block.mark)) {
      blocks.add(block);
      return `  ${l}`;
    }
    block = blockAt(l, i + 1);
    return l;
  });
  return { text: lines.join("\n"), blocks: [...blocks] };
}

/** The agent's files as they are read, with each such block noted; a new slide's file, whose head has no anchor, as it is. */
export function flushed(files: ReadonlyMap<string, string>): {
  readonly files: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
} {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || !/^\s*#\s*\{[a-z0-9]+\}/u.test(text)) continue;
    const read = under(text);
    if (read.blocks.length === 0) continue;
    out.set(file, read.text);
    for (const b of read.blocks) noted.push({ at: { file, line: b.line }, note: SAID[b.mark] });
  }
  return { files: out, noted };
}
