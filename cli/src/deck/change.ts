// A change the save found in the folder: one op of a typed deck tool, in the tool's own wire form, with the folder
// line it came from and the words a receipt says of it. The save groups changes by tool into calls (send.ts).
import type { InchBox } from "@agentic-office/service/ao/deck";
import type { DeckTool } from "./engine.ts";
import type { Untaken } from "./untaken.ts";
import type { Stack } from "./stacking.ts";
import type { StandsAfter } from "./stands-after.ts";

export interface At {
  readonly file: string;
  readonly line: number | null;
  /** Every line of the block it came from, which a save keeps as written when it does not write it. */
  readonly lines?: readonly number[];
}

export interface Change {
  readonly at: At;
  /** The receipt's words for it when written: `{z7f1bp}: "Plan (slide 9)" → "Plan (slide 10)"`. */
  readonly what: string;
  /** What the receipt says, under a written change's words, to write for what the change left open. */
  readonly then?: string;
  readonly tool: DeckTool;
  /** One wire op: an edit, a target, an op, or a call's input for a tool whose input is one op. */
  readonly op: Readonly<Record<string, unknown>>;
  /** The anchors the op names, so a refusal that names an anchor names this change. */
  readonly anchors: readonly string[];
  /** The slide it changes, by anchor; null for the deck's own (its properties). */
  readonly slide: string | null;
  /**
   * What this change needs made first: a new slide's file, or the key of a new piece (new-piece.ts) another change's
   * add makes; null when it names only existing anchors.
   */
  readonly after: string | null;
  /** A new slide's add or a copy: the slide it goes after, once those above it are made (stands-after.ts). */
  readonly stands?: StandsAfter;
  /** The key of the new piece this add makes, which its follow-ups name as their `after`. */
  readonly makes?: string;
  /**
   * The piece this change copies whole, by anchor (whole-copy.ts): made of it as the base holds it, before the save's
   * other changes, and what its lines change is written by the save's next pass (whole-lines.ts).
   */
  readonly whole?: string;
  /** The slide's lines, in whose order its pieces are drawn once this save's are made (stacking.ts); the op is made then. */
  readonly stack?: Stack;
  /** A new slide's add: the placeholders its lines give facts of their own, each by its name, with the key the facts name. */
  readonly fills?: readonly { readonly name: string; readonly key: string }[];
  /** The look of a placeholder that the save finds empty and writes words into, which is set once they are in. */
  readonly ofNewWords?: true;
  /** Written as a step of another change (a section set again whose slides stay): the receipt does not list it. */
  readonly quiet?: boolean;
  /**
   * A deletion: the anchors of what it deletes that other lines take elsewhere (a paragraph or a row moved out), which
   * it waits for; a cell's colour, the cells of a row moving; a paragraph's move or level, the paragraph, whose words'
   * edit goes first. A line that takes one and is not written keeps what the deletion would take out (waits.ts).
   */
  readonly waits?: readonly string[];
  /** The anchors of the base's words this change takes to its line, which a change waits for. */
  readonly carries?: readonly string[];
  /** The change as the folder's diff made it, where the save put its tokens to the anchors its adds gave. */
  readonly from?: Change;
  /** A place of a group's member: the groups that hold it, which move first where the save moves them too. */
  readonly within?: readonly string[];
  /** Rows' first pieces, each with how many new ones were typed above it: made after it, their lines then go above it (cards-ahead.ts). */
  readonly ahead?: readonly { readonly first: string; readonly n: number }[];
  /** The members whose rows a new piece's change lays out again: each stands where the row then has it, not where a move of its own put it. */
  readonly lays?: readonly string[];
  /** A move's or size's box as the base had it, `x 5.50 y 4.50`, which a refusal asks written back. */
  readonly was?: string;
  /**
   * The words of a copied piece's paragraph, by its place, and what the copy holds there when they are not written,
   * which their refusal says; the paragraph's own line in the folder then asks for them (copy-lines.ts).
   */
  readonly copied?: { readonly paragraph: number; readonly holds: string };
}

/** A change remade with `now` as the save sends it: it keeps the diff's own, by which a pass is written again without it. */
export const sentAs = (c: Change, now: Partial<Change>): Change => ({ ...c, ...now, from: c.from ?? c });

/** A line no change came from: a form the save cannot write, with the whole reason and what to write instead. */
export interface Problem {
  readonly at: At;
  readonly why: string;
  /** The anchors of the base's words the line not written holds, which a deletion of them waits for. */
  readonly holds?: readonly string[];
  /** The piece that stays though its line is deleted, as this line was to replace it: `{a1b2c3} text box`. */
  readonly stays?: string;
  /** A line of deck.md, theme.md or master.md that no save reads: its file is back as ao writes it there. */
  readonly back?: true;
  /** No fault: colours the line leaves out, `why` names them, that the piece keeps (diff-colours.ts). */
  readonly kept?: true;
  /**
   * Said only where the save asks nothing else: a fact ao works out, typed otherwise, as on each line of a file written
   * again from an older layout (facts.ts).
   */
  readonly alone?: true;
  /**
   * No fault once the save's first pass made what it waits for, as its next pass writes it: a copy of a `piece`, on a
   * slide or beside a card that pass adds, a form or words in a place of the slide's new `layout`, and an `arrow` that
   * names by its words a piece a `pieces` line of the same save makes.
   */
  readonly later?: "piece" | "layout" | "arrow";
  /** The piece of another slide such a copy is of, where the slide it goes to is one the save adds. */
  readonly of?: string;
  /** The words of a new line that no such line takes: said with their likes, over the list of what one may be. */
  readonly untaken?: Untaken;
}

/** Lines the save read otherwise than typed, which the receipt says. */
export interface Noted {
  readonly at: At;
  readonly note: string;
  /** Its file is read as a new slide, whose anchor the receipt gives once it is added. */
  readonly adds?: true;
  /**
   * A part of the line is not written, which `note` says, and the rest of the line is: a link (links.ts), or the box of
   * a connector, which goes where the pieces it joins go (arrows-led.ts).
   */
  readonly left?: "link" | "arrow";
  /** The boxes typed for connectors beside moves of what they join, by anchor: said where the file holds others. */
  readonly boxes?: ReadonlyMap<string, InchBox>;
}

/** Each tool's array of ops in its wire input; null for a tool whose input is one op, with the others in `also`. */
export const OPS_KEY: Readonly<Record<DeckTool, string | null>> = {
  "doc.edit": "edits",
  "doc.insert": null,
  "doc.delete": "targets",
  "doc.format": "formats",
  "doc.revert": "ops",
  "deck.bullets": "ops",
  "deck.place": null,
  "deck.slides": "ops",
  "deck.table": "ops",
  "deck.shapes": "ops",
  "deck.picture": "targets",
  "deck.style": "ops",
  "deck.chart": "ops",
};

/**
 * A step of a save's order: a tool's changes, but a new text box, doc.insert's add, the look of words the save writes
 * into an empty placeholder, a table's height, a standing piece moved in its slide's order, a standing picture's image
 * drawn in its box and a slide's background are their own.
 */
export type Step = DeckTool | "new text box" | "look of new words" | "table height" | "order of pieces" | "image in its box" | "background";

/** A change of the height a table's rows share. */
export const isHeight = (c: Change): boolean => c.tool === "deck.table" && "height" in c.op;

/** Whether a change draws a standing picture's image in its box: another image, or its own cropped to fill it or whole. */
const drawsInBox = (c: Change): boolean =>
  c.tool === "deck.picture" && "anchor" in c.op && ["image", "from", "aspect"].some((k) => k in c.op);

export function stepOf(c: Change): Step {
  if (drawsInBox(c)) return "image in its box";
  if (c.tool === "deck.slides" && "background" in c.op) return "background";
  if (c.ofNewWords === true) return "look of new words";
  if (c.tool === "doc.insert" && c.makes !== undefined) return "new text box";
  if (c.tool === "deck.place" && "order" in c.op) return "order of pieces";
  return isHeight(c) ? "table height" : c.tool;
}

/** Changes of a placeholder the save writes its first words into: its look goes after them. */
export const afterWords = (changes: readonly Change[]): Change[] =>
  changes.map((c) => (c.tool === "deck.style" ? { ...c, ofNewWords: true } : c));

/**
 * The order a save sends its changes in: kept words' marks, then words, and slides and their new pieces last. Words
 * go into the pieces that hold them before any new piece, so a placeholder the save writes words into is not empty
 * when a new piece's box covers it. A new table goes before a new text box, as the empty content placeholder it
 * covers goes with it, and a text box is refused while a slide has one. The standing pieces whose lines moved go to
 * their places before any new piece, which is made among them or in front. A table's height is shared among the rows,
 * at the widths and text size, the save leaves it. A background goes before the new pieces, whose words, lines and
 * charts are drawn in what reads on it. An image is fitted to the box the save gives its picture.
 */
export const TOOL_ORDER: readonly Step[] = [
  "deck.style",
  "doc.format",
  "doc.edit",
  "doc.delete",
  "deck.bullets",
  "doc.insert",
  "look of new words",
  "order of pieces",
  "background",
  "deck.table",
  "table height",
  "new text box",
  "deck.chart",
  "deck.picture",
  "deck.place",
  "image in its box",
  "deck.slides",
  "deck.shapes",
];

/** A change that deletes what its anchor names: a piece or paragraph, a slide, a table's row or column. */
export const isDeletion = (c: Change): boolean =>
  c.tool === "doc.delete" ||
  (c.tool === "deck.slides" && "delete" in c.op) ||
  (c.tool === "deck.table" && ("deleteRow" in c.op || "deleteColumn" in c.op));

/** A quoted text for a receipt line, cut long. */
export function q(s: string): string {
  const one = s.replace(/\n/gu, "\\n");
  return `"${one.length > 80 ? `${one.slice(0, 77)}…` : one}"`;
}

/** What a new line headed by an anchor the deck lacks is told: a new slide or piece is given its anchor by its save. */
export const unanchored = (a: string): string => `delete \`{${a}} \` and the save gives it one`;

/** Words kept before a change in a long text's before-and-after, so both sides show where they differ. */
const LEAD = 24;

/** `"before" → "after"`, each side cut to the stretch that changed when the texts are long. */
export function beforeAfter(before: string, after: string): string {
  let head = 0;
  while (head < before.length && before[head] === after[head]) head++;
  const from = Math.max(0, head - LEAD);
  const cut = (s: string): string => (from === 0 ? q(s) : q(`…${s.slice(from)}`));
  return `${cut(before)} → ${cut(after)}`;
}

/** Two numbers of a box equal to the hundredth of an inch a line writes. */
export const sameInch = (a: number, b: number): boolean => Math.abs(a - b) < 0.006;

/** Two boxes equal to the hundredth of an inch a line writes. */
export const sameBox = (a: InchBox, b: InchBox): boolean =>
  sameInch(a.x, b.x) && sameInch(a.y, b.y) && sameInch(a.w, b.w) && sameInch(a.h, b.h);

export const change = (
  at: At,
  what: string,
  tool: DeckTool,
  op: Readonly<Record<string, unknown>>,
  anchors: readonly string[],
  slide: string | null,
  after: string | null = null,
): Change => ({ at, what, tool, op, anchors, slide, after });
