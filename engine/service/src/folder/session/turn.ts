// What a document's folder keeps across the turn's saves: which line each block was shown on, what the receipts
// changed, the lines the saves inserted and moved, and each block's start text and operations, so a saved line put
// back is a revert_ops over them.
import type { Applied } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderLine,
  FolderNote,
} from "@agentic-office/contracts/folder";
import { COMMENT_OPS, type AnchorId, type OpId } from "@agentic-office/types";
import { keptWith, partsOf } from "../../core/kept.ts";
import { isBody, STYLES_FILE } from "../docx/diff/index.ts";
import { anchorAt } from "./groups.ts";
import type { Rendered } from "./render.ts";
import type { DocFolder } from "./types.ts";

/** A rendering becomes the folder's base, and each of its blocks is held by the line it shows on. */
export function renderedAs(d: DocFolder, r: Rendered): void {
  d.base = r.base;
  d.header = r.header;
  const beside = r.files.filter((f) => !isBody(f.path));
  for (const part of partsOf(r.base.blocks)) {
    const [first] = part.values();
    const files = r.files.filter((f) => f.path === first?.at.file && isBody(f.path));
    for (const [a, owner] of ownersBy(part, files.length > 0 ? files : beside, () => ownersIn(part, r.files))) d.heldBy.set(a, owner);
  }
  // A table this turn inserted is claimed by its first row's line, which the agent wrote.
  for (const [a, line] of d.tables) if (r.base.blocks.has(a)) d.heldBy.set(a, line);
}

const ownersBy = keptWith<readonly (readonly [AnchorId, AnchorId])[]>();
/** Each block with the anchor its line starts with, and each cell with its row's. */
const ownersIn = (blocks: FolderBase["blocks"], files: Rendered["files"]): (readonly [AnchorId, AnchorId])[] =>
  [...blocks].flatMap(([a, b]) => {
    const owner = anchorAt(files, b.at);
    if (owner === null) return [];
    // A cell's own anchor is in no window, only in its row's grid; the claim check names it all the same.
    const cells = b.block.kind === "row" ? b.block.grid.map((g) => [g.anchor, owner] as const) : [];
    return [[a, owner] as const, ...cells];
  });

/** Each block a receipt changed, with its text when the turn first changed it and now. */
export function receipted(d: DocFolder, receipts: readonly Applied[]): void {
  for (const u of receipts.flatMap((r) => r.changed)) {
    if (u.change !== "text" && u.change !== "inserted" && u.change !== "deleted") continue;
    const was = u.change === "inserted" ? null : u.before;
    const now = u.change === "deleted" ? null : u.after;
    const n = d.net.get(u.anchor);
    if (n === undefined) d.net.set(u.anchor, { first: was, last: now });
    else n.last = now;
  }
}

/** The operations of each change, as the receipts name them. */
export function opsByChange(
  byChange: readonly (readonly number[])[],
  receipts: readonly Applied[],
): Applied["asked"][number][][] {
  const asked = receipts.flatMap((r) => r.asked);
  return byChange.map((ks) => ks.flatMap((k) => (asked[k] === undefined ? [] : [asked[k]])));
}

/**
 * The anchors the save's inserts minted that start a line the agent wrote, in the order the lines were written: a new
 * table's head line is the core's, not the agent's, and so is the empty paragraph a new table's insert puts beside it
 * where it would touch another table (core/ops/table-write.ts). A header or footer the save made
 * (FolderChange.into) starts with the paragraph its set_section made, the first after its anchor.
 */
export function mintedLines(
  changes: readonly FolderChange[],
  asked: readonly Applied["asked"][number][][],
  r: Rendered,
): AnchorId[] {
  return changes.flatMap((c, k) =>
    (asked[k] ?? []).flatMap((x) => {
      // What went to its place as it stands kept its anchor.
      if (c.c === "moved" && c.copied !== true) return [];
      if (x.kind === "set_section")
        return c.c === "inserted" && c.into !== undefined ? x.anchors.slice(1, 2) : [];
      if (x.kind !== "insert_blocks") return [];
      const made = x.anchors.map((a) => r.base.blocks.get(a));
      const table = made.some((m) => m?.block.kind === "table");
      return x.anchors.filter((a, i) => {
        const m = made[i];
        if (m === undefined || m.block.kind === "table") return false;
        const b = m.block;
        const gap = table && "text" in b && b.inCell === null && b.text === "";
        return !gap && anchorAt(r.files, m.at) === a;
      });
    }),
  );
}

/** The lines this save inserted, and each moved line's old anchor with the anchor minted for it. */
export function insertedAs(
  d: DocFolder,
  changes: readonly FolderChange[],
  notes: readonly FolderNote[],
  agent: ReadonlyMap<string, readonly FolderLine[]>,
  asked: readonly Applied["asked"][number][][],
  r: Rendered,
): void {
  changes.forEach((c, k) => {
    const copy = c.c === "moved" && c.copied === true ? asked[k]?.find((x) => x.kind === "insert_blocks")?.anchors[0] : undefined;
    if (c.c === "moved" && copy !== undefined) d.moved.set(c.anchor, copy);
    if (c.c !== "inserted" && !(c.c === "rows" && c.change === "added")) return;
    const lines = mintedLines([c], [asked[k] ?? []], r);
    for (const a of lines) if (!d.inserted.includes(a)) d.inserted.push(a);
    const table = (asked[k] ?? [])
      .flatMap((x) => (x.kind === "insert_blocks" ? x.anchors : []))
      .find((a) => r.base.blocks.get(a)?.block.kind === "table");
    if (table !== undefined && lines[0] !== undefined) {
      d.tables.set(table, lines[0]);
      d.heldBy.set(table, lines[0]);
    }
    const at = c.c === "inserted" ? c.at : [c.at];
    for (const [i, l] of at.entries()) {
      // A moved line, or a line made a row, stands for the block it left.
      const took = (n: FolderNote): boolean =>
        (n.note === "moved_as_delete_insert" || n.note === "row_from_line") &&
        n.at.file === l.file &&
        n.at.line === l.line;
      if (!notes.some(took)) continue;
      const was = agent.get(l.file)?.find((x) => x.at.line === l.line);
      const minted = lines[i];
      if (
        was !== undefined &&
        was.kind !== "attach" &&
        was.anchor !== "new" &&
        minted !== undefined
      )
        d.moved.set(was.anchor, minted);
    }
  });
}

/** The operations a ↳ line writes (diff/attach.ts). */
const THREAD_OPS: ReadonlySet<string> = new Set(["review_revisions", ...COMMENT_OPS]);

/** The ↳ lines this save wrote or turned, as the agent typed them, by the line's anchor: a cell's comment is its row's. */
export function threadsWritten(
  d: DocFolder,
  changes: readonly FolderChange[],
  agent: ReadonlyMap<string, readonly FolderLine[]>,
): void {
  for (const c of changes) {
    if (c.c !== "format" || !c.ops.some((o) => THREAD_OPS.has(o.op))) continue;
    if (c.ops.some((o) => o.op !== "review_revisions")) d.commented.add(c.anchor);
    const line = d.heldBy.get(c.anchor) ?? c.anchor;
    const typed = agent.get(c.at.file)?.find((l) => l.kind === "attach" && l.at.line === c.at.line);
    const raw = typed?.kind === "attach" ? [typed.raw] : [];
    d.threads.set(line, [...(d.threads.get(line) ?? []), ...raw]);
  }
}

/** Each style a styles.md line of this save spaced, by name, with the paragraph its op named (a claim may name it). */
export function stylesSpaced(
  d: DocFolder,
  changes: readonly FolderChange[],
  base: FolderBase,
): void {
  for (const c of changes) {
    if (c.c !== "format" || c.at.file !== STYLES_FILE) continue;
    if (c.ops.every((o) => o.op === "set_properties")) continue;
    const b = base.blocks.get(c.anchor)?.block;
    if (b !== undefined && "style" in b) d.styled.set(b.style.toLowerCase(), c.anchor);
  }
}

/** Each text change's block: its text when the turn opened, and this turn's operations on it; a revert clears them. */
export function savedOps(
  d: DocFolder,
  changes: readonly FolderChange[],
  asked: readonly Applied["asked"][number][][],
): void {
  changes.forEach((c, k) => {
    if (c.c !== "text") return;
    const mine = asked[k] ?? [];
    if (mine.some((x) => x.kind === "revert_ops")) {
      d.ops.delete(c.anchor);
      return;
    }
    if (!d.start.has(c.anchor)) d.start.set(c.anchor, c.before);
    const ops: OpId[] = [...(d.ops.get(c.anchor) ?? []), ...mine.map((x) => x.op)];
    d.ops.set(c.anchor, ops);
  });
}
