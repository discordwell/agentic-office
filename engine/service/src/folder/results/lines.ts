// The receipt's line for each change, from the base, the diff and v1's receipts: the words that changed with a word on
// each side when they are short, what the change landed as, and what its block kept.
import type {
  Applied,
  AskedChange,
  PendingChange,
  ProjectedBlock,
  RowBlock,
  TextBlock,
} from "@agentic-office/contracts";
import type {
  ChangeLine,
  FolderBase,
  FolderChange,
  Landed,
  LineAt,
  Where,
} from "@agentic-office/contracts/folder";
import { decisionLine, refitText } from "@agentic-office/contracts/results";
import type {
  AnchorId,
  CommentOp,
  DocOp,
  FormatOp,
  FormatRuns,
  InsertNote,
  NewBlock,
  NewStory,
  OpId,
  SetAlt,
  SetLink,
  SetParagraph,
  SetRef,
  SetSection,
} from "@agentic-office/types";
import { kindsSaid, setupSaid, startSaid } from "../docx/diff/section-words.ts";
import { propertiesWords } from "../docx/render/properties.ts";
import {
  lookAsSet,
  spacingWords,
  styledWords,
  tableLookWords,
  tablePendingWords,
  tableWords,
} from "./spacing.ts";
import { atomText, faceIn, ledElsewhere, sameFace, SCRIPTS, type Script } from "@agentic-office/contracts/marks";
import { cellLines } from "./cell-words.ts";
import { commentWords, isCommentOp } from "./comment-words.ts";
import { excerpts, withNoteMarks, type Excerpt } from "./excerpts.ts";
import { faceSaid, shortWords } from "./face-words.ts";
import { filledLooks } from "./filled.ts";
import { asItem, numberSaid } from "./item-words.ts";
import { formWords, isFormOp, notTracked } from "./form-words.ts";
import { ownLook } from "./new-look.ts";
import { refWords } from "./ref-words.ts";

/** Headers and footers a section took as its own, in a receipt's words, which send the agent to their lines. */
const ownWords = (own: SetSection["own"]): string[] =>
  own === undefined
    ? []
    : [
        `its own ${kindsSaid(own)}, a copy of the one it showed or a new empty one: header-footer.md shows its lines`,
      ];

/** A section's page setup changed, in a receipt's words; a turned page's margins turn with it. */
function sectionWords(op: SetSection): string {
  const { own, ...rest } = op;
  const turned = op.orientation !== undefined && op.margins === undefined;
  const setup = setupSaid(rest);
  const margins = turned ? ", the margins turned with the page" : "";
  const start =
    op.start === undefined
      ? []
      : [`${op.after === true && setup === "" ? "the lines after it start" : "its section starts"} on ${startSaid(op.start)}`];
  const page = setup === "" ? [] : [`page setup of its section: ${setup}${margins}`];
  const first =
    op.firstPage === true
      ? ["its first page's own header and footer start empty: header-footer.md shows their lines"]
      : [];
  return [...page, ...start, ...ownWords(own), ...first].join("; ");
}

/**
 * Each table a change of its section's text width took with it (core/ops/section-tables.ts), a line each at its
 * ⟦table⟧ line, or the line of the content control that holds it, in the save's count.
 */
export function refitLines(
  base: FolderBase,
  receipts: readonly Applied[],
  lineOf: (anchor: AnchorId) => LineAt | null,
): ChangeLine[] {
  return receipts.flatMap((r) =>
    r.notes.flatMap((n): ChangeLine[] => {
      const at = n.note === "table_refit" ? lineOf(n.anchor) : null;
      if (n.note !== "table_refit" || at === null) return [];
      const what = base.blocks.get(n.anchor)?.block.kind === "table" ? "the table" : "its table";
      const words = `${what} ${refitText(n)}`;
      return [{ k: "op", at, anchor: n.anchor, words, landed: null, unasked: true }];
    }),
  );
}

/**
 * A new section break in a receipt's words: what moved to another page, the setup of the section it ends, and the
 * headers and footers that section took as its own or as the one before's (`set`).
 */
function breakWords(
  s: NonNullable<NewBlock["section"]>,
  at: LineAt,
  set: SetSection | undefined,
): string {
  const setup = s.setup === undefined ? "" : setupSaid(s.setup);
  const linked = set?.linked === undefined ? "" : setupSaid({ linked: set.linked });
  const ended = [setup, linked, ...ownWords(set?.own)].filter((x) => x !== "").join("; ");
  const above = ended === "" ? "" : `; the section it ends: ${ended}`;
  return `section break added: from line ${at.line + 1} on, the lines start on ${startSaid(s.start)}${above}`;
}

/**
 * An atom as a receipt names it: a note reference as the folder writes it, a field by its name, any other by its
 * kind's words.
 */
export function atomName(token: string): string {
  const note = atomText(token);
  if (note !== token) return note;
  const field = /^⟦field [^\s:⟧]+/u.exec(token)?.[0];
  if (field !== undefined) return `${field}⟧`;
  const cut = token.search(/:| "|,/u);
  return cut < 0 ? token : `${token.slice(0, cut)}⟧`;
}

const byAuthor = (authors: readonly string[], one: string, many: string): string[] => {
  const n = new Map<string, number>();
  for (const a of authors)
    n.set(a === "" ? "no author" : a, (n.get(a === "" ? "no author" : a) ?? 0) + 1);
  return [...n].map(([who, k]) => `${k} ${k === 1 ? one : many} by ${who}`);
};

const atomsIn = (text: string): string[] => [...text.matchAll(/⟦[^⟦⟧]*⟧/gu)].map((m) => m[0]);
const isNote = (atom: string): boolean => /^⟦(?:fn|en) /u.test(atom);

/** An atom as one is told from another: a field by its code's name, since a save writes what it shows anew. */
const sameAs = (atom: string): string => (atom.startsWith("⟦field ") ? atomName(atom) : atom);

/** The objects a text lost, as a receipt names them: each atom `after` holds fewer times than `before`. */
function objectsDeleted(before: string, after: string): string[] {
  const left = atomsIn(after).map(sameAs);
  return atomsIn(before).flatMap((a) => {
    const k = left.indexOf(sameAs(a));
    if (k < 0) return [atomName(a)];
    left.splice(k, 1);
    return [];
  });
}

/**
 * What a text change deleted. The file's text after the save numbers its notes anew, so a note after a deleted one
 * has the number that one had; the change's own text keeps the numbers of the folder the agent read.
 */
const goneFrom = (c: { readonly before: string; readonly after: string }, saved: string): string[] => {
  const numbered = atomsIn(c.after).filter(isNote);
  const others = atomsIn(saved).filter((a) => !isNote(a));
  return objectsDeleted(c.before, [...numbered, ...others].join(""));
};

/** What a text change's block kept: its atoms in place, other authors' pending changes, comments. */
export function keptOf(block: TextBlock, after: string): string[] {
  const atoms = atomsIn(after).map((a) => `${atomName(a)} in place`);
  return [
    ...atoms,
    ...byAuthor(
      block.pending.filter((p) => !p.yours).map((p) => p.author),
      "pending change",
      "pending changes",
    ),
    ...byAuthor(
      block.comments.filter((c) => c.replyTo === null).map((c) => c.author),
      "comment",
      "comments",
    ),
  ];
}

/** The row a cell paragraph is in, and its place there. */
function rowOf(
  base: FolderBase,
  cell: AnchorId,
): { readonly row: RowBlock; readonly place: number } | null {
  for (const { block } of base.blocks.values()) {
    if (block.kind !== "row") continue;
    const place = block.cells.findIndex((c) => c.includes(cell));
    if (place >= 0) return { row: block, place };
  }
  return null;
}

const rowNumber = (base: FolderBase, row: RowBlock): number =>
  [...base.blocks.values()]
    .filter((b) => b.block.kind === "row" && b.block.table === row.table)
    .findIndex((b) => b.block.anchor === row.anchor) + 1;

/**
 * ", as the cells around it" for the font or size words typed into a cell that had none took from its row, its column
 * or its table (render/faces.ts): a look the line did not write, so the receipt says where it is from.
 */
function asCells(base: FolderBase, op: DocOp): string {
  if (op.op !== "format_runs" || [op.font, op.fonts, op.size].every((x) => x === undefined)) return "";
  const cell = base.blocks.get(op.anchor)?.block;
  if (cell === undefined || !("text" in cell) || cell.inCell === null || cell.text !== "") return "";
  const own = base.faces?.get(cell.anchor)?.own ?? {};
  const same = (a: number | null | undefined, b: number | undefined): boolean => a === undefined || a === b;
  const held = (font: string | null | undefined, scripts: readonly Script[]): boolean =>
    font === undefined || scripts.some((s) => sameFace(font, faceIn(own, s)));
  const fonts = held(op.font, SCRIPTS) && SCRIPTS.every((s) => held(op.fonts?.[s], [s]));
  return fonts && same(op.size, own.size) ? ", as the cells around it" : "";
}

/** Which of its line's pictures an alt text is written on. */
function pictureOf(base: FolderBase, op: SetAlt): string {
  const block = base.blocks.get(op.anchor)?.block;
  const shown = block !== undefined && "text" in block ? (block.text.match(/⟦picture\b/gu) ?? []).length : 1;
  return shown > 1 ? `picture ${op.picture} of ${shown}` : "picture";
}

type Worded = Exclude<FormatOp, SetParagraph> | SetLink;
const WORDED: ReadonlySet<DocOp["op"]> = new Set([
  "set_style",
  "set_list",
  "format_runs",
  "set_link",
]);

/** A format, link or review operation as its receipt line says it; any other by its kind. */
function opWords(
  f: LineFacts,
  op: DocOp,
  receipt: Applied | undefined,
  style?: string,
  id?: OpId,
): string {
  if (op.op === "review_revisions") {
    const mine = op.select.by === "keys" ? new Set<string>(op.select.keys) : null; // reviews share a batch
    // A move is decided by the key of its moved words, and told under its first, that of the place it left.
    const own = (receipt?.decisions ?? []).filter(
      (d) => mine === null || mine.has(d.key) || (d.kind === "move" && d.op === id),
    );
    // A line's change decides its parts too (PendingChange.parts): they are told as going with it.
    const head = op.select.by === "keys" ? op.select.keys[0] : undefined;
    const lead = own.find((d) => d.key === head);
    const told =
      lead === undefined
        ? own
        : [{ ...lead, with: own.flatMap((d) => (d === lead ? d.with : [d.key, ...d.with])) }];
    return told.map(decisionLine).join("; ") || `${op.choice}ed`;
  }
  if (op.op === "set_paragraph") return spacingWords(op, style);
  if (op.op === "set_table")
    return `${tableWords(op)}${tablePendingWords(op, receipt === undefined ? [] : [receipt])}`;
  if (op.op === "set_equation") return `equation ${op.equation} written: ${op.text}`;
  // Word tracks no link, no address, no bookmark and no alt text: rejecting the changes leaves it as written.
  const tracked = receipt?.mode === "tracked";
  if (op.op === "add_bookmark")
    return `bookmark "${op.name}" put on this heading for the links to it${tracked ? notTracked("a bookmark") : ""}`;
  if (op.op === "set_alt")
    return `alt text of its ${pictureOf(f.base, op)} ${op.text === "" ? "taken off" : `now "${op.text}"`}${tracked ? notTracked("an alt text") : ""}`;
  const led =
    op.op === "set_link" || (op.op === "set_box" && op.words.some((w) => ledElsewhere(w.was, w.text)));
  const left = led && tracked ? notTracked("a link") : "";
  if (op.op === "set_box")
    return `text box: ${op.words.map((w) => (w.text === "" ? `"${w.was}" taken out` : `"${w.was}" now "${w.text}"`)).join(" · ")}${left}`;
  if (op.op === "set_properties") return propertiesWords(op);
  if (op.op === "set_section") return sectionWords(op);
  if (op.op === "insert_note") return noteWords(op);
  return WORDED.has(op.op) ? `${wordsOf(f, op as Worded)}${left}` : op.op;
}

/** A new note as its receipt line says it: its kind, the words its mark follows, and its words. */
const noteWords = (op: InsertNote): string =>
  `${op.kind === "fn" ? "footnote" : "endnote"} added after "${shortWords(op.expect)}": "${op.blocks.map((b) => b.text ?? "").join(" ¶ ")}"`;

/** The lines a decision changed as they read after it; `own`, one review's blocks of several (docx/reviews.ts). */
export function decidedLines(
  receipt: Applied | undefined,
  after: (anchor: AnchorId) => string | null,
  own?: readonly AnchorId[],
): { readonly anchor: AnchorId; readonly now: string }[] {
  if (receipt?.asked.some((a) => a.kind === "review_revisions") !== true) return [];
  const several = receipt.asked.filter((a) => a.kind === "review_revisions").length > 1;
  return receipt.changed.flatMap((u) => {
    if (several && own !== undefined && !own.includes(u.anchor)) return [];
    const now = u.change === "text" ? after(u.anchor) : null;
    return now === null ? [] : [{ anchor: u.anchor, now }];
  });
}

/** Whether a decision left the words of a line: one listed the changes of the paragraph a deletion or a move took. */
const stood = (receipt: Applied | undefined, anchor: AnchorId): boolean =>
  receipt?.changed.some((u) => u.anchor === anchor && u.change === "text" && u.before === u.after) === true;

/** The look a format op gives its words: "made bold, Arial, 9 pt". */
function madeWords(op: DocOp): string {
  if (op.op !== "format_runs") return "";
  const set = (["bold", "italic", "underline", "strike"] as const).flatMap((m) =>
    op[m] === undefined ? [] : [`${op[m] ? "" : "not "}${m}`],
  );
  return `made ${[...set, ...(op.script === undefined ? [] : [op.script]), ...faceSaid(op)].join(", ")}`;
}

const LINK_ONLY: ReadonlySet<string> = new Set([
  "op",
  "anchor",
  "expect",
  "occurrence",
  "exact",
  "link",
]);
/** Whether a run format changes a look beside a link's own. */
const looksOf = (op: FormatRuns): boolean => Object.keys(op).some((k) => !LINK_ONLY.has(k));

/** The list item a line joined: by its anchor where a line of the folder starts with it, else, as in a cell, by its words. */
function itemSaid(f: LineFacts, item: AnchorId): string {
  const words = f.after(item) === null ? textWas(f.base, item) : "";
  return words === "" ? `{${item}}` : `"${shortWords(words)}"`;
}

function wordsOf(f: LineFacts, op: Worded): string {
  switch (op.op) {
    case "set_style":
      return `style set to ${op.style}${op.clear === true ? ", its hand-set paragraph formatting cleared" : ""}`;
    case "set_list":
      return op.remove === true
        ? "taken out of its list"
        : op.kind !== undefined
          ? `made the first item of a new ${op.kind === "number" ? "numbered" : "bulleted"} list`
          : op.like !== undefined
            ? `joined the list of ${itemSaid(f, op.like)}`
            : `list level set to ${(op.level ?? 0) + 1}`;
    case "format_runs": {
      if (op.clear === true && op.expect === undefined)
        return "hand-set fonts, sizes and colours cleared";
      // A face set on a line's words names them in part: a whole line's words would fill the receipt.
      const what = faceSaid(op).length === 0 ? op.expect : shortWords(op.expect);
      return `${what === undefined ? "the line" : `"${what}"`} ${madeWords(op)}`;
    }
    case "set_link":
      return op.target === null
        ? `link taken off "${op.expect}"`
        : `link on "${op.expect}" set to ${"url" in op.target ? op.target.url : `#${op.target.bookmark}`}`;
  }
}

function toldWords(
  f: LineFacts,
  op: DocOp,
  asked: ReturnType<LineFacts["asked"]>[number] | undefined,
  style: string | undefined,
): string {
  if (isCommentOp(op)) return commentWords(f.base, op);
  if (isFormOp(op)) return formWords(f.base, op, asked?.receipt.mode === "tracked");
  const item = op.op === "set_list" ? asItem(numberSaid(f.now(op.anchor))) : "";
  return `${numberWords(f.base, op) || opWords(f, op, asked?.receipt, style, asked?.asked.op)}${item}`;
}

export interface LineFacts {
  readonly base: FolderBase;
  /** Each change's ops' receipts entries and their batch's receipt, by the change's index. */
  readonly asked: (
    c: number,
  ) => readonly { readonly asked: AskedChange; readonly receipt: Applied }[];
  /** The line a block starts after the save, its anchor taken off; null when no line starts with it. */
  readonly after: (anchor: AnchorId) => string | null;
  /** The block as the save left it, a cell's paragraph too; undefined where the save wrote none. */
  readonly now: (anchor: AnchorId) => ProjectedBlock | undefined;
  /** The changes this save wrote under a line where it struck and typed a stretch whole (after.ts), else null. */
  readonly whole?: (anchor: AnchorId, spans: number) => readonly Excerpt[] | null;
}

const where = (block: ProjectedBlock | undefined): Where =>
  block === undefined || block.place.under === null ? null : { under: block.place.under };

/** A line's changes as the file holds them: a stretch struck and typed whole is one; else the folder diff's spans. */
function spansOf(f: LineFacts, c: Extract<FolderChange, { c: "text" }>): readonly Excerpt[] {
  const spans = excerpts(c.before, c.after);
  return f.whole?.(c.anchor, spans.length) ?? spans;
}

function textLine(f: LineFacts, c: Extract<FolderChange, { c: "text" }>, k: number): ChangeLine {
  const block = f.base.blocks.get(c.anchor)?.block;
  const cell =
    block !== undefined && "text" in block && block.inCell !== null
      ? rowOf(f.base, c.anchor)
      : null;
  const evidence = f.asked(k)[0]?.asked.evidence;
  const after = evidence?.after ?? c.after;

  // A line's [other formatting] is runs the text does not show: the new words copy the first run they replace, or
  // the run they are put in (revisions/write/paragraph.ts, newRuns), and the words left keep their own.
  const other =
    block !== undefined &&
    "text" in block &&
    (block.facts.includes("other_formatting") || block.facts.includes("mixed_formatting")) &&
    evidence !== undefined
      ? [
          `other formatting, which the new words took from the words ${evidence.landedAs.deletedWords > 0 ? "they replaced" : "beside them"}`,
        ]
      : [];
  return {
    k: "text",
    at: c.at,
    anchor: cell?.row.anchor ?? c.anchor,
    where:
      cell === null ? where(block) : { row: rowNumber(f.base, cell.row), column: cell.place + 1 },
    spans: cell === null ? spansOf(f, c) : excerpts(c.before, c.after),
    landed:
      evidence === undefined
        ? null
        : { deleted: evidence.landedAs.deletedWords, inserted: evidence.landedAs.insertedWords },
    kept: [...(block !== undefined && "text" in block ? keptOf(block, after) : []), ...other],
    objects: goneFrom(c, after),
  };
}

function placeWords(base: FolderBase, c: Extract<FolderChange, { c: "inserted" }>): string {
  if (c.after === null) return c.before === null ? "" : `before {${c.before}}`;
  const b = base.blocks.get(c.after)?.block;
  if (b?.kind === "table") return "after the table";
  return b !== undefined && "text" in b && b.inCell !== null
    ? "in the same cell"
    : `after {${c.after}}`;
}

/** What the receipts say a change's ops landed as, summed; null when they name no words. */
function landedOf(asked: ReturnType<LineFacts["asked"]>): Landed | null {
  if (asked.length === 0) return null;
  const sum = (key: "deletedWords" | "insertedWords"): number =>
    asked.reduce((n, a) => n + a.asked.evidence.landedAs[key], 0);
  return { deleted: sum("deletedWords"), inserted: sum("insertedWords") };
}

/** A header or footer a section was given (diff/made.ts), in a receipt's words: a line for each of its lines. */
function madeLines(
  f: LineFacts,
  c: Extract<FolderChange, { c: "inserted" }>,
  story: NewStory,
  k: number,
): ChangeLine[] {
  const asked = f.asked(k);
  const made = asked[0]?.asked.anchors[1] ?? null;
  const later = asked.find((a) => a.asked.kind === "insert_blocks")?.asked.anchors ?? [];
  const what = `${story.pages === "first" ? "first-page " : ""}${story.which}`;
  const style = story.which === "header" ? "Header" : "Footer";
  return c.blocks.map((b, i) => ({
    k: "op",
    at: c.at[i] ?? c.at[0] ?? { file: "", line: 1 },
    anchor: i === 0 ? made : (later[i - 1] ?? null),
    words:
      i === 0
        ? `new ${what} of its section, in the ${style} style: "${b.text ?? ""}"`
        : `new line of that ${what}: "${b.text ?? ""}"`,
    landed: null,
  }));
}

/** The operations that give a line its style, list, look or links. */
const LOOKS: ReadonlySet<DocOp["op"]> = new Set([
  "set_style",
  "set_list",
  "format_runs",
  "set_paragraph",
  "set_link",
]);
/** A link's look comes and goes with it, and its set_link says it. */
const linkLook = (op: DocOp): boolean =>
  op.op === "format_runs" && op.link !== undefined && !looksOf(op);

/** A line's mark takes the look its words take in the same save (diff/mark-look.ts), and their line says it. */
const followsWords = (ops: readonly DocOp[], op: DocOp): boolean =>
  op.op === "format_runs" &&
  op.mark === true &&
  ops.some((o) => o.op === "format_runs" && o.mark !== true);

/** The look given to the mark of a line with words, whose number alone shows it; "" for any other operation. */
function numberWords(base: FolderBase, op: DocOp): string {
  const block = op.op === "format_runs" && op.mark === true ? base.blocks.get(op.anchor)?.block : undefined;
  return block !== undefined && "text" in block && block.text !== "" ? `its number ${madeWords(op)}` : "";
}

function insertedLines(
  f: LineFacts,
  c: Extract<FolderChange, { c: "inserted" }>,
  k: number,
): ChangeLine[] {
  if (c.into !== undefined) return madeLines(f, c, c.into.story, k);
  const minted = f.asked(k).flatMap((a) => a.asked.anchors);
  const at = (i: number): LineAt => c.at[i] ?? c.at[0] ?? ({ file: "", line: 1 } satisfies LineAt);
  // A new section break says what moved to another page, and the headers and footers its section took.
  const set = (i: number): SetSection | undefined =>
    (c.formats ?? []).find(
      (op): op is SetSection => op.op === "set_section" && op.anchor === `@${i}`,
    );
  // A new line's notes are told under it, each on a line of its own, and so is the look given to a paragraph moved
  // here, which its line says beside its words.
  const mode = f.asked(k)[0]?.receipt;
  const told = (i: number, op: DocOp): boolean =>
    op.op === "insert_note" || (c.blocks[i]?.moved === true && LOOKS.has(op.op) && !linkLook(op));
  const noted = (i: number): ChangeLine[] =>
    (c.formats ?? []).flatMap((op): ChangeLine[] => {
      if (c.blocks[i]?.rows !== undefined) return cellLine(f, op, k, at(i), minted[i] ?? null);
      if (!("anchor" in op) || op.anchor !== `@${i}`) return [];
      if (op.op === "set_ref") return refLine(f, op, k, at(i), minted[i] ?? null);
      return told(i, op)
        ? [{ k: "op", at: at(i), anchor: minted[i] ?? null, words: opWords(f, op, mode), landed: null }]
        : [];
    });
  const each = c.blocks.map((b, i): ChangeLine[] =>
    b.section === undefined
      ? [newLineOf(f, c, k, i, minted), ...noted(i)]
      : [
          {
            k: "op",
            at: at(i),
            anchor: minted[i] ?? null,
            words: breakWords(b.section, at(i), set(i)),
            landed: null,
          },
        ],
  );
  const lines = each.flat();
  // The end line's set_section, on the last section's first new block, is told on the end line, right after the break
  // that starts that section, so the receipt's count of a long insert's lines does not hide it.
  const ends = c.ends;
  const end = c.blocks.flatMap((b, i): ChangeLine[] => {
    const op = set(i);
    return ends === undefined || b.section !== undefined || op === undefined
      ? []
      : [{ k: "op", at: ends, anchor: minted[i] ?? null, words: sectionWords(op), landed: null }];
  });
  const last = c.blocks.map((b) => b.section !== undefined).lastIndexOf(true);
  const cut = last < 0 ? lines.length : each.slice(0, last + 1).flat().length;
  return [...lines.slice(0, cut), ...end, ...lines.slice(cut)];
}

/** The line of a cross-reference a change led elsewhere; none where it shows the typed number of itself. */
function refLine(f: LineFacts, op: SetRef, k: number, at: LineAt, anchor: AnchorId | null): ChangeLine[] {
  const words = refWords(f.base, op, f.asked(k).map((a) => a.receipt));
  return words === "" ? [] : [{ k: "op", at, anchor, words, landed: null }];
}

/** The line of a link or a new note in a new row's cell, "@r1c0", on that row's line; `first`, its table's first row. */
function cellLine(f: LineFacts, op: DocOp, k: number, first: LineAt, anchor: AnchorId | null): ChangeLine[] {
  const row = "anchor" in op ? /^@r(\d+)c/u.exec(op.anchor ?? "")?.[1] : undefined;
  if (row === undefined) return [];
  const at = { ...first, line: first.line + Number(row) };
  if (op.op === "insert_note") return [{ k: "op", at, anchor, words: noteWords(op), landed: null }];
  return op.op === "set_ref" ? refLine(f, op, k, at, anchor) : [];
}

/** A new line of an insert, in a receipt's words: its text, its style and the look it took. */
function newLineOf(
  f: LineFacts,
  c: Extract<FolderChange, { c: "inserted" }>,
  k: number,
  i: number,
  minted: readonly AnchorId[],
): ChangeLine {
  const notes = f.asked(k).flatMap((a) => a.receipt.notes);
  const b: NewBlock = c.blocks[i] ?? {};
  const like = b.like ?? null;
  const model = like === null ? undefined : f.base.blocks.get(like)?.block;
  const took = notes.find(
    (n) => (n.note === "style_inherited" || n.note === "next_style") && n.from === like,
  );
  // A style the save then gives the new block is its style, not its like's, or a [Title] line would read "(Normal)";
  // so is the one a new list gives it, List Number for a line typed "- a) …" beside List Number items.
  const set = c.formats?.find((o) => o.op === "set_style" && o.anchor === `@${i}`);
  const listed = f
    .asked(k)
    .flatMap((a) => a.receipt.changed)
    .findLast((u) => u.change === "format" && u.anchor === minted[i]);
  const para = c.formats?.findLast((o) => o.op === "set_paragraph" && o.anchor === `@${i}`);
  // The language its line's [lang …] marks the whole new line with.
  const lang = c.formats?.find(
    (o) =>
      o.op === "format_runs" &&
      o.anchor === `@${i}` &&
      (o.expect === undefined || o.expect === b.text) &&
      typeof o.language === "string",
  );
  // A paragraph of a table's cell is on no line of its own: the look it copies, with the space the save sets, says it.
  const own = ownLook(c, i, minted[i] === undefined ? null : f.after(minted[i]));
  const item = minted[i] === undefined ? null : numberSaid(f.now(minted[i]));
  return {
    k: "inserted",
    at: c.at[i] ?? c.at[0] ?? ({ file: "", line: 1 } satisfies LineAt),
    anchors: minted[i] === undefined ? [] : [minted[i]],
    place: placeWords(f.base, c),
    text: withNoteMarks(b.text ?? (b.rows ?? []).map((r) => r.join(" | ")).join(" ¶ ")),
    style:
      set?.op === "set_style"
        ? set.style
        : listed?.change === "format"
          ? listed.after.style
          : model !== undefined && "style" in model
            ? model.style
            : null,
    like,
    ...(b.moved === true ? { moved: true as const } : {}),
    ...(item === null ? {} : { item }),
    look:
      set === undefined && took !== undefined && "look" in took
        ? lookAsSet(took.look ?? [], para)
        : [],
    ...(own === null ? {} : { own }),
    ...(lang?.op === "format_runs" && typeof lang.language === "string"
      ? { language: lang.language }
      : {}),
    landed: i === c.blocks.length - 1 ? landedOf(f.asked(k)) : null,
  };
}

/** The words the block had before the save, as its lines quote it. */
export function textWas(base: FolderBase, a: AnchorId): string {
  const b = base.blocks.get(a)?.block;
  if (b === undefined) return "";
  if ("text" in b) return b.text;
  if (b.kind === "table") return "the table";
  // A table in a cell, which goes with its row, is left out: the row is quoted by its cells' own paragraphs.
  if (b.kind === "row")
    return b.cells
      .flat()
      .flatMap((x) => {
        const t = base.blocks.get(x)?.block;
        if (t?.kind === "table") return [];
        return [t !== undefined && "text" in t ? t.text : ""];
      })
      .join(" | ");
  if (b.kind === "section_mark") return `the section break (${b.facts})`;
  return b.kind === "opaque" ? `the ${b.description}` : "";
}

/**
 * The receipt's lines of the changes `done`, in order. The look of the words typed into an empty cell stands on the
 * line that says them (filled.ts).
 */
export function changesLines(
  f: LineFacts,
  changes: readonly FolderChange[],
  done: (k: number) => boolean = () => true,
): ChangeLine[] {
  const looks = filledLooks(f.base, changes, done);
  const made = (cell: AnchorId): string =>
    [...looks]
      .filter(([, a]) => a === cell)
      .flatMap(([k]) => {
        const c = changes[k];
        return c?.c === "format" ? c.ops.map((op) => `${madeWords(op)}${asCells(f.base, op)}`) : [];
      })
      .join(", ");
  return changes.flatMap((c, k) => {
    if (!done(k) || looks.has(k)) return [];
    const look = c.c === "text" ? made(c.anchor) : "";
    return changeLines(f, c, k).map((l) => (l.k === "text" && look !== "" ? { ...l, made: look } : l));
  });
}

/** A style's new typeface or size is told by its note alone, with what follows it and what does not. */
const faceNoted = (styled: string, receipt: Applied | undefined): { readonly noted?: true } =>
  receipt?.notes.some((n) => n.note === "style_changed" && n.face !== undefined && styled.startsWith(`the ${n.style} style `)) === true
    ? { noted: true }
    : {};

/** A pending deletion that went with its line, as the receipt names it. */
const struckText = (p: PendingChange): string =>
  `${p.yours ? "your" : p.author === "" ? "a" : `${p.author}'s`} pending deletion of "${p.text}"`;

/** Whether block `anchor`, a paragraph, row or table, holds the pending change `p`. */
function holds(base: FolderBase, anchor: AnchorId, p: PendingChange): boolean {
  const b = base.blocks.get(anchor);
  if (b === undefined) return false;
  if ("text" in b.block) return b.block.pending.includes(p);
  const inTable = [...base.blocks.values()].filter((r) => r.block.kind === "row" && r.block.table === anchor);
  const rows = b.block.kind === "table" ? inTable : [b];
  return rows.some((r) => (r.cells ?? []).flat().some((a) => holds(base, a, p)));
}

/** The receipt's lines of one change. */
function changeLines(f: LineFacts, c: FolderChange, k: number): ChangeLine[] {
  switch (c.c) {
    case "text":
      return c.before === c.after ? [] : [textLine(f, c, k)];
    case "inserted":
      return insertedLines(f, c, k);
    case "deleted": {
      const emptied = new Set(
        f
          .asked(k)
          .flatMap((a) =>
            a.receipt.notes.flatMap((n) => (n.note === "paragraph_emptied" ? [n.anchor] : [])),
          ),
      );
      return c.anchors.map((anchor, i) => {
        const text = textWas(f.base, anchor);
        const at = c.was[i] ?? c.was[0] ?? { file: "", line: 1 };
        const block = f.base.blocks.get(anchor)?.block;
        const struck = (c.struck ?? []).filter((p) => holds(f.base, anchor, p));
        const kept = {
          ...(struck.length === 0 ? {} : { struck: struck.map(struckText) }),
          ...(emptied.has(anchor) ? { emptied: true as const } : {}),
          ...(emptied.has(anchor) && block?.kind === "list_item" ? { unlisted: true as const } : {}),
        };
        return { k: "deleted", at, anchor, text: withNoteMarks(text), objects: objectsDeleted(text, ""), ...kept };
      });
    }
    case "rows": {
      const minted = f.asked(k).flatMap((a) => a.asked.anchors)[0] ?? null;
      return [
        {
          k: "op",
          at: c.at,
          anchor: minted,
          // A moved row (its change's `like`) is written as this new row and its old one deleted.
          words: `${c.like === undefined ? "new row of the table" : c.remade === true ? "row written again, its cells merged" : "row moved here, a new row like it"}: "${c.cells.map((x, i) => (c.covered?.[i] === true ? "⟨merged⟩" : c.merges?.[i] === "continue" ? "⟨merged above⟩" : x)).join(" | ")}"`,
          landed: null,
        },
        ...(c.formats ?? []).flatMap((op) => cellLine(f, op, k, c.at, minted)),
      ];
    }
    case "column":
      return [
        {
          k: "op",
          at: c.at,
          anchor: c.table,
          words: `column ${c.index + 1} ${c.change === "added" ? "added to" : "deleted from"} the table`,
          landed: null,
        },
      ];
    case "format": {
      const cells = cellLines(f.base, c);
      if (cells !== null) return cells;
      const table = tableLookWords(f.base, c, f.asked(k).map((a) => a.receipt));
      if (table !== null)
        return [{ k: "op", at: c.at, anchor: c.anchor, words: table, landed: null }];
      return c.ops.flatMap((op, i): ChangeLine[] => {
        if (linkLook(op) || followsWords(c.ops, op)) return [];
        if (op.op === "set_ref") return refLine(f, op, k, c.at, op.anchor);
        const asked = f.asked(k)[i];
        const now = decidedLines(asked?.receipt, f.after, asked?.asked.anchors).flatMap((l) =>
          l.anchor === c.anchor
            ? [l.now]
            : stood(asked?.receipt, l.anchor)
              ? []
              : [`{${l.anchor}} ${l.now}`],
        );
        // A decision says the words it took or brought back, as the typed review does; a format says none.
        const landed =
          op.op === "review_revisions" && asked !== undefined ? landedOf([asked]) : null;
        const styled = styledWords(f.base, c, op);
        if (styled !== null)
          return [{ k: "op", at: c.at, anchor: null, words: styled, landed: null, ...faceNoted(styled, asked?.receipt) }];
        return [
          {
            k: "op",
            at: c.at,
            anchor: "anchor" in op ? op.anchor : c.anchor,
            words: `${toldWords(f, op, asked, c.style)}${asCells(f.base, op)}${now.map((l) => ` · now: ${l}`).join("")}`,
            landed: landed !== null && landed.deleted + landed.inserted > 0 ? landed : null,
          },
        ];
      });
    }
    case "moved": {
      const own = f.base.blocks.get(c.anchor)?.block;
      const what = own !== undefined && "text" in own ? `"${shortWords(withNoteMarks(own.text)) ?? ""}"` : "the table";
      return [
        {
          k: "op",
          at: c.at,
          anchor: c.anchor,
          words: `moved ${what} here from line ${c.from.line}${c.copied === true ? ", an insertion here and a deletion there" : ""}`,
          landed: null,
        },
      ];
    }
  }
}
