// Lines typed at the left edge right under the line of the block they belong to, on a slide the deck has: a pieces
// block's `- ` items, a table's rows, and the notes, which are every line after the notes line but one that is a piece's
// or a slide's own number, date or footer. The line above them leaves no other reading, so each goes two spaces in
// before anything reads the file, as a new slide's lines do (ao/deck new-lines.ts underBlocks), and the receipt says so.
import { startsBlock } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

/** A new pieces block's line, or a placeholder's that names one, facts on it or none: `content: pieces · row`. */
const PIECES = /^(?:[A-Za-z][\w ]*(?: · [^:]*)?: )?pieces\b/u;
/** A new table's line, a placeholder's that names one, or a table of the slide: `{a1b2c3} table 3 × 2 · x …`. */
const TABLE = /^(?:[A-Za-z][\w ]*(?: · [^:]*)?: )?table\b|^\{[a-z0-9]+\} (?:[^:]* · )?table \d+ × \d+\b/u;
const NOTES = /^notes(?: \{[a-z0-9]+\})?:/u;

interface Block {
  /** Which lines at the left edge are the block's own. */
  readonly holds: (l: string) => boolean;
  readonly line: number;
  /** What the receipt says of them. */
  readonly said: string;
}

const items = (l: string): boolean => l.startsWith("- ");
const rows = (l: string): boolean => l.startsWith("|");

function blockAt(l: string, line: number, note: (l: string) => boolean): Block | null {
  if (NOTES.test(l)) return { holds: note, line, said: "the lines typed at the left edge under this notes line are read as the notes" };
  if (PIECES.test(l))
    return { holds: items, line, said: "the `- ` items typed at the left edge under this pieces block are read as its items" };
  if (TABLE.test(l))
    return { holds: rows, line, said: "the rows typed at the left edge under this table are read as its rows" };
  return null;
}

/** A line led by a new piece's word that is a sentence, `table of all we saw`, not that piece's form. */
const SENTENCE = /^(?!(?:text box|table|picture|pieces|drawing|chart(?: [\w%-]+){0,2}) *(?:·|:|$))(?:text box|table|picture|pieces|drawing|chart)\b(?!.* · )/u;

/** Whether a line at the left edge after a slide's notes line is one of its notes. */
function noteLine(base: DeckBase): (l: string) => boolean {
  const { pieces } = knownOf(base);
  const places = new Set(Object.values(base.layouts).flat());
  return (l) => {
    const [, anchor, rest = ""] = /^\{([a-z0-9]+)\} (.*)$/u.exec(l) ?? [];
    // The notes' own paragraph; a piece's line has its box or its facts.
    if (anchor !== undefined) return !pieces.has(anchor) && !rest.includes(" · ");
    return !rows(l) && (SENTENCE.test(l) || !startsBlock(l, places));
  };
}

/** One slide's file with such lines two spaces in, and the blocks they are under. */
function under(text: string, note: (l: string) => boolean): { readonly text: string; readonly blocks: readonly Block[] } {
  const blocks = new Set<Block>();
  let block: Block | null = null;
  const lines = text.split("\n").map((l, i) => {
    if (l.trim() === "" || /^\s/u.test(l)) return l;
    if (block?.holds(l) === true) {
      blocks.add(block);
      return `  ${l}`;
    }
    block = blockAt(l, i + 1, note);
    return l;
  });
  return { text: lines.join("\n"), blocks: [...blocks] };
}

/** The agent's files as they are read, with each such block noted; a new slide's file, whose head has no anchor, as it is. */
export function flushed(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
): {
  readonly files: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
} {
  const out = new Map(files);
  const noted: Noted[] = [];
  const note = noteLine(base);
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || !/^\s*#\s*\{[a-z0-9]+\}/u.test(text)) continue;
    const read = under(text, note);
    if (read.blocks.length === 0) continue;
    out.set(file, read.text);
    for (const b of read.blocks) noted.push({ at: { file, line: b.line }, note: b.said });
  }
  return { files: out, noted };
}
