// The lines a save's read-back leaves out (saved.ts), which no line of the agent's writes as the rendering draws them:
// the blocks a section's change made, a replaced table, an empty paragraph the save kept, a new note's notes.md lines.
import type { FolderBase } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { NOTES_FILE } from "../docx/parse/file.ts";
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

/** The tables the save deleted, a replaced one's line the agent kept: its new table is drawn instead. */
export const replacedTables = (read: ReadDoc): AnchorId[] =>
  read.changes.flatMap((c) =>
    c.c === "deleted"
      ? c.anchors.filter((a) => read.doc.base.blocks.get(a)?.block.kind === "table")
      : [],
  );

/**
 * The body's empty last paragraph, and the empty one between two tables, that the agent deleted and the save kept
 * (last_kept, apart_kept), whose lines the agent lacks.
 */
export const keptLast = (read: ReadDoc): string[] =>
  read.notes.flatMap((n) =>
    n.note !== "last_kept" && n.note !== "apart_kept"
      ? []
      : [...read.doc.base.blocks.values()].flatMap((b) =>
          b.at.file === n.at.file && b.at.line === n.at.line ? [b.block.anchor] : [],
        ),
  );

/** The rendering's notes.md lines of the notes this save added, whose agent's lines restored() leaves out. */
export const newNoteLines = (read: ReadDoc, rendered: FolderBase): AnchorId[] =>
  [...rendered.blocks].flatMap(([a, b]) =>
    b.at.file === NOTES_FILE && !read.doc.base.blocks.has(a) ? [a] : [],
  );
