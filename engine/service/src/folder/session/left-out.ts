// The lines a save's read-back leaves out (saved.ts), which no line of the agent's writes as the rendering draws them:
// the blocks a section's change made, a replaced table, an empty paragraph the save kept, a new note's notes.md lines.
import type { FolderBase, FolderLine } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { partsOf } from "../../core/kept.ts";
import { blocksIn } from "../docx/diff/base.ts";
import { isBody, readFolderFile } from "../docx/diff/index.ts";
import { HEADER_FOOTER_FILE, NOTES_FILE } from "../docx/parse/file.ts";
import type { AppliedDoc } from "./apply.ts";
import type { ReadDoc } from "./read.ts";

/**
 * The blocks a section's change made or took out, which no line of the agent's writes: a header or footer it took
 * as its own is a copy, and one it linked leaves the view (core/ops/section.ts). The first anchor is the op's own.
 */
export const sectionBlocks = (receipts: AppliedDoc["receipts"]): AnchorId[] =>
  receipts.flatMap((r) =>
    r.asked.flatMap((x) => (x.kind === "set_section" ? x.anchors.slice(1) : [])),
  );

type Line = Exclude<FolderLine, { kind: "attach" }>;
const linesIn = (lines: readonly FolderLine[]): Line[] =>
  lines.filter((l): l is Line => l.kind !== "attach");
const wordsOf = (l: Line): string =>
  tokensMatchText(l.kind === "block" ? l.text : l.kind === "row" ? l.cells.flat(2) : []);

/**
 * The agent's lines of a first page's header or footer that the rendering draws under a copy's anchor, with the words
 * the agent has: the copy is a break's, and the line's own went back to the section after it, whose pages do not show
 * it (core/ops/section-handed.ts). `made`: the copies' anchors.
 */
export function drawnAsCopies(
  read: ReadDoc,
  rendered: FolderBase,
  made: readonly AnchorId[],
): string[] {
  const file = rendered.files.find((f) => f.path === HEADER_FOOTER_FILE);
  const drawn = file === undefined ? [] : linesIn(readFolderFile(file, file.text).lines);
  const held = new Set<string>(drawn.map((l) => l.anchor));
  const copied = new Set(
    drawn.filter((l) => made.some((a) => a === l.anchor)).map((l) => wordsOf(l)),
  );
  return linesIn(read.lines.get(HEADER_FOOTER_FILE) ?? [])
    .filter((l) => l.anchor !== "new" && !held.has(l.anchor) && copied.has(wordsOf(l)))
    .map((l) => l.anchor);
}

/** Table `t` of the base and the tables in its cells. */
function withInner(base: FolderBase, t: AnchorId): AnchorId[] {
  const rows = [...base.blocks.values()].flatMap(({ block: b }) =>
    b.kind === "row" && b.table === t ? [b] : [],
  );
  const inner = rows
    .flatMap((r) => r.cells.flat())
    .filter((a) => base.blocks.get(a)?.block.kind === "table");
  return [t, ...inner.flatMap((a) => withInner(base, a))];
}

/** The tables the save deleted, a replaced or copied one's line the agent kept: its new table is drawn instead. */
export const replacedTables = (read: ReadDoc): AnchorId[] =>
  read.changes.flatMap((c) => {
    const isTable = (a: AnchorId): boolean => read.doc.base.blocks.get(a)?.block.kind === "table";
    if (c.c === "moved") return c.copied === true && isTable(c.anchor) ? withInner(read.doc.base, c.anchor) : [];
    return c.c === "deleted" ? c.anchors.filter(isTable) : [];
  });

/**
 * The body's empty last paragraph, the empty one between two tables, and a table's own line, that the agent left out and
 * the save kept (last_kept, apart_kept, table_line_back), whose lines the agent lacks.
 */
export const keptLast = (read: ReadDoc): string[] =>
  read.notes.flatMap((n) =>
    n.note !== "last_kept" && n.note !== "apart_kept" && n.note !== "table_line_back"
      ? []
      : [...read.doc.base.blocks.values()].flatMap((b) =>
          b.at.file === n.at.file && b.at.line === n.at.line ? [b.block.anchor] : [],
        ),
  );

/** The rendering's notes.md lines of the notes this save added, whose agent's lines restored() leaves out. */
export const newNoteLines = (read: ReadDoc, rendered: FolderBase): AnchorId[] =>
  // The blocks of no body file stand in a part of their own.
  partsOf(rendered.blocks).filter((part) => !isBody([...part.values().take(1)][0]?.at.file ?? "")).flatMap((part) => [...part]).flatMap(([a, b]) =>
    b.at.file === NOTES_FILE && !read.doc.base.blocks.has(a) ? [a] : [],
  );

/**
 * The section breaks nobody wrote on, in a save with decisions: a break's line says how the section after it starts,
 * which a decision of that section's page changes, or of another break after it.
 */
export const breaksBeside = (read: ReadDoc, receipts: AppliedDoc["receipts"]): readonly AnchorId[] =>
  receipts.some((r) => r.asked.some((x) => x.kind === "review_revisions"))
    ? blocksIn(read.doc.base).flat().flatMap((b) => (b.kind === "section_mark" && read.untouched.has(b.anchor) ? [b.anchor] : []))
    : [];
