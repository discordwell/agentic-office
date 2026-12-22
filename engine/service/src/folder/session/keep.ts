// The folder after a partial save: the new draft's rendering, with each line the save did not write put back as
// the agent wrote it, so the next save needs only the fixes. A line not saved goes before the next line of its file
// that the save wrote, kept in place or made new, or at the file's end, which in body.md is above its last line,
// ⟦end of the document⟧; a block whose line the agent changed and the save did not write leaves the rendering, since
// the agent's line stands for it. The save numbers the comments anew, so a ↳ line put back names its thread by the
// number the rendering gives it.
import type { Applied, ProjectedComment } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderBaseBlock,
  FolderChange,
  FolderFile,
} from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { END_LINE, readContent } from "../docx/parse/line.ts";
import { remarked } from "../docx/note-marks.ts";
import { withText } from "./file.ts";
import { fileText, groupsOf, type Group } from "./groups.ts";
import type { HeldMarks } from "./held-notes.ts";

interface Placed {
  readonly group: Group;
  /** The next line of its file that the save kept, by anchor; null: the file's end. */
  readonly before: AnchorId | null;
}

/**
 * The block each agent line of a saved insert made, by "file:line", from the receipts' new anchors (plan/pending.ts):
 * a new table's lines all name the table.
 */
export function madeBlocks(
  changes: readonly FolderChange[],
  byChange: readonly (readonly number[])[],
  receipts: readonly Applied[],
): Map<string, AnchorId> {
  const asked = receipts.flatMap((r) => r.asked);
  const out = new Map<string, AnchorId>();
  changes.forEach((c, k) => {
    if (c.c !== "inserted") return;
    const made = (byChange[k] ?? []).flatMap((i) => {
      const x = asked[i];
      return x?.kind === "insert_blocks" ? x.anchors : [];
    });
    c.at.forEach((at, j) => {
      const a = made[c.blocks.length === 1 ? 0 : j];
      if (a !== undefined) out.set(`${at.file}:${at.line}`, a);
    });
  });
  return out;
}

/** A block's threads, each by its first comment, in order. */
const threads = (b: FolderBaseBlock | undefined): ProjectedComment[] =>
  b !== undefined && "comments" in b.block
    ? b.block.comments.filter((c) => c.replyTo === null)
    : [];

const numberOf = (key: string): string => key.replace(/^cmt:/u, "");

/**
 * Each thread's number before a save by its number after, for the threads the save kept: those of the same block
 * with the same author, quote and words, in order.
 */
export function renumbered(before: FolderBase, after: FolderBase): Map<string, string> {
  const out = new Map<string, string>();
  for (const [anchor, was] of before.blocks) {
    const left = threads(after.blocks.get(anchor));
    for (const c of threads(was)) {
      const k = left.findIndex(
        (x) => x.author === c.author && x.quote === c.quote && x.text === c.text,
      );
      const [now] = k < 0 ? [] : left.splice(k, 1);
      if (now !== undefined) out.set(numberOf(c.key), numberOf(now.key));
    }
  }
  return out;
}

/** A group's ↳ lines with each thread number in `numbers` given its new number, its own lines each note mark in `marks`. */
const renamed = (
  g: Group,
  numbers: ReadonlyMap<string, string>,
  marks: ReadonlyMap<string, string> = new Map(),
): Group => ({
  ...g,
  lines: g.lines.map((l) => remarked(l, marks)),
  attach: g.attach.map((l) =>
    l.replace(/^(\s*↳ [a-z]+ #)(\d+)(?= |:)/u, (all, head: string, n: string) => {
      const now = numbers.get(n);
      return now === undefined ? all : `${head}${now}`;
    }),
  ),
});

/**
 * The agent's groups the save did not write, each with the line it goes before: the next one the rendering draws,
 * by its anchor or by the block a saved line stands for (`made`, by "file:line"): one a new line made, or one a line
 * written with no anchor was paired with.
 */
function unsavedOf(
  text: string,
  file: string,
  lines: ReadonlySet<string>,
  held: ReadonlySet<AnchorId>,
  drawn: ReadonlySet<AnchorId>,
  made: ReadonlyMap<string, AnchorId>,
): Placed[] {
  const out: { group: Group; before: AnchorId | null }[] = [];
  const pending: { group: Group; before: AnchorId | null }[] = [];
  for (const g of groupsOf(text)) {
    if (lines.has(`${file}:${g.line}`)) {
      const p: { group: Group; before: AnchorId | null } = { group: g, before: null };
      pending.push(p);
      out.push(p);
    } else {
      const own = g.anchor !== null && drawn.has(g.anchor) && !held.has(g.anchor) ? g.anchor : null;
      const here = own ?? made.get(`${file}:${g.line}`) ?? null;
      if (here !== null && drawn.has(here)) for (const p of pending.splice(0)) p.before = here;
    }
  }
  return out;
}

/** The body's last line, which holds the last section's page setup and stays last. */
function isEnd(g: Group): boolean {
  const c = g.anchor === null ? readContent(g.lines[0] ?? "", false).content : null;
  return c?.k === "fixed" && c.raw === END_LINE;
}

/** The folder a partial save leaves, and where each agent line stands now, kept as written or drawn again. */
export interface Kept {
  readonly files: FolderFile[];
  /** Each line's number now, by "file:line" in the agent's file: a refusal's words name lines the save wrote too. */
  readonly at: ReadonlyMap<string, number>;
}

/**
 * Each line of the agent's file, by "file:line" there, at its number in `out`: those of its groups in `mine` as they
 * are, and the first of a group the save wrote (`wrote`) where the block it stands for (`made`) is drawn.
 */
function keptAt(
  file: string,
  out: readonly Group[],
  mine: ReadonlySet<Group>,
  wrote: readonly Group[],
  made: ReadonlyMap<string, AnchorId>,
): Map<string, number> {
  const at = new Map<string, number>();
  const drawn = new Map<AnchorId, number>();
  let now = 1;
  for (const g of out) {
    const lines = [...g.lines, ...g.attach];
    if (mine.has(g)) lines.forEach((_, k) => at.set(`${file}:${g.line + k}`, now + k));
    else if (g.anchor !== null) drawn.set(g.anchor, now);
    now += lines.length;
  }
  for (const g of wrote) {
    const key = `${file}:${g.line}`;
    const line = drawn.get(g.anchor ?? made.get(key) ?? ("" as AnchorId));
    if (line !== undefined && !at.has(key)) at.set(key, line);
  }
  return at;
}

/**
 * `rendered`: the draft's folder after the save. `agent`: each file as the agent left it. `lines`: the agent's lines
 * the save did not write, as "file:line". `held`: the blocks those lines stand for, which leave the rendering.
 * `made`: the block each saved line with no anchor stands for (madeBlocks, and the diff's pairings). `numbers`: each
 * thread's new number (renumbered). `marks`: the note marks that read otherwise now (held-notes.ts).
 */
export function keepUnsaved(
  rendered: readonly FolderFile[],
  agent: ReadonlyMap<string, string>,
  lines: ReadonlySet<string>,
  held: ReadonlySet<AnchorId>,
  made: ReadonlyMap<string, AnchorId> = new Map(),
  numbers: ReadonlyMap<string, string> = new Map(),
  marks: HeldMarks = new Map(),
): Kept {
  const at = new Map<string, number>();
  const files = rendered.map((f) => {
    const mine = agent.get(f.path);
    if (!f.editable || mine === undefined) return f;
    const groups = groupsOf(f.text);
    const drawn = new Set(groups.flatMap((g) => (g.anchor === null ? [] : [g.anchor])));
    const unsaved = unsavedOf(mine, f.path, lines, held, drawn, made).map((p) => ({
      ...p,
      group: renamed(p.group, numbers, marks.get(`${f.path}:${p.group.line}`)),
    }));
    if (unsaved.length === 0 && !groups.some((g) => g.anchor !== null && held.has(g.anchor)))
      return f;
    const out: Group[] = [];
    const atEnd = unsaved.filter((p) => p.before === null).map((p) => p.group);
    // The agent's own last line, not written, stands for the one drawn.
    const ended = atEnd.some(isEnd);
    for (const g of groups) {
      if (isEnd(g)) out.push(...atEnd.splice(0));
      if (g.anchor !== null)
        out.push(...unsaved.filter((p) => p.before === g.anchor).map((p) => p.group));
      if (g.anchor === null ? !(ended && isEnd(g)) : !held.has(g.anchor)) out.push(g);
    }
    out.push(...atEnd);
    const kept = new Set(unsaved.map((p) => p.group));
    for (const [k, n] of keptAt(f.path, out, kept, groupsOf(mine), made)) at.set(k, n);
    return withText(f, fileText(out));
  });
  return { files, at };
}
