// Lines typed at the left edge right under the line of the block they belong to, on a slide the deck has: a pieces
// block's `- ` items, a table's rows, what a chart, a drawing or a picture is given, the `alt:` of any of these, the
// bullets and words of a box or a placeholder, and the notes, which are every line after the notes line but one that is a
// piece's or a slide's own number, date or footer. The line above them leaves no other reading, so each goes two spaces in
// before anything reads the file, as a new slide's lines do (ao/deck new-lines.ts underBlocks), and the receipt says so.
import { ownLines, startsBlock, type Holder } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";

const NOTES = /^notes(?: \{[a-z0-9]+\})?:/u;

interface Block {
  readonly line: number;
  /** What the receipt says of the lines at the left edge that are the block's own. */
  readonly said: string;
}

const THE_LIST = "the bullets typed at the left edge under this line are read as its lines";
const THE_WORDS = "the lines typed at the left edge under this line are read as its words";
const THE_NOTES = "the lines typed at the left edge under this notes line are read as the notes";
/** What the receipt says of a line at the left edge read as one of the piece's above it. */
function saidOf(kind: Holder, l: string): string {
  if (l.startsWith("|")) return "the rows typed at the left edge under this table are read as its rows";
  if (l.startsWith("- ")) return "the `- ` items typed at the left edge under this pieces block are read as its items";
  return `the lines typed at the left edge under this ${kind} are read as its own`;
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
    return !l.startsWith("|") && (SENTENCE.test(l) || !startsBlock(l, places));
  };
}

const ITEM = /^(?:[-•*]|\d+[.)]) \S/u;
/** A line that starts as a piece's or a key's does, `legend: none`, whose name no layout has. */
const NAMED = /^(?:[a-z][\w -]*(?::| · )|[+|⚑↳])/u;
/** A block's line that holds no list and no words of its own but on it: a title, what holds other lines, a slide's own number. */
const WORDLESS = /^(?:title|table|picture|chart|drawing|pieces|group|arrow|connector|line|slide number|date|footer|notes|alt|#)(?![\w-])/u;
const HOLDS = / · (?:table \d|chart\b|picture\b)/u;

/** Whether a line at the left edge is an item or words of the box or placeholder on the line `top`; `prev`: the line above it. */
function wordLine(base: DeckBase): (l: string, top: string, prev: string) => boolean {
  const places = new Set(Object.values(base.layouts).flat());
  return (l, top, prev) => {
    const own = top.replace(/^\{[a-z0-9]+\} /u, "");
    if ((own === top && !startsBlock(top, places)) || WORDLESS.test(own) || HOLDS.test(own.split(": ")[0] ?? "")) return false;
    if (ITEM.test(l)) return true;
    const words = prev === top ? /(?:^[^:]*|:)$/u.test(top.trimEnd()) : /^\s+(?![|⚑↳])/u.test(prev);
    return words && !startsBlock(l, places) && !NAMED.test(l);
  };
}

/** One slide's file with such lines two spaces in, and the blocks they are under. */
function under(
  text: string,
  note: (l: string) => boolean,
  word: (l: string, top: string, prev: string) => boolean,
): { readonly text: string; readonly blocks: readonly Block[] } {
  const blocks = new Map<string, Block>();
  const all = text.split("\n");
  const own = ownLines();
  let [line, notes, prev] = [0, false, ""];
  const read = (l: string, i: number): string => {
    const depth = /^\s/u.test(l) ? 1 : 0;
    const next = all.slice(i + 1).find((x) => x.trim() !== "")?.trim() ?? "";
    const kind = notes ? null : own({ n: i + 1, depth, s: l.trim() }, next);
    if (depth > 0) return l;
    const words = kind === null && !notes && line > 0 && word(l, all[line - 1] ?? "", prev);
    if (kind !== null || words || (notes && note(l))) {
      const said = kind !== null ? saidOf(kind, l) : words ? (ITEM.test(l) ? THE_LIST : THE_WORDS) : THE_NOTES;
      blocks.set(`${line} ${said}`, { line, said });
      return `  ${l}`;
    }
    // A line that ends the notes starts a block as any other does.
    if (notes) own({ n: i + 1, depth, s: l }, next);
    [line, notes] = [i + 1, NOTES.test(l)];
    return l;
  };
  const lines = all.map((l, i) => (l.trim() === "" ? l : (prev = read(l, i))));
  return { text: lines.join("\n"), blocks: [...blocks.values()] };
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
  const [note, word] = [noteLine(base), wordLine(base)];
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || !/^\s*#\s*\{[a-z0-9]+\}/u.test(text)) continue;
    const read = under(text, note, word);
    if (read.blocks.length === 0) continue;
    out.set(file, read.text);
    for (const b of read.blocks) noted.push({ at: { file, line: b.line }, note: b.said });
  }
  return { files: out, noted };
}
