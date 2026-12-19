// The ↳ lines under a line: other authors' pending changes as v1 words them, and comments with their number, so that
// "comment" turned to "resolved", or a new "reply #3:" line, can name the thread. A row lists its own and its cells'
// changes, then its cells' paragraphs' lines, as v1's grid read does.
import type {
  PendingChange,
  ProjectedBlock,
  ProjectedComment,
  RowBlock,
  TextBlock,
} from "@agentic-office/contracts";
import type { FolderBase } from "@agentic-office/contracts/folder";
import { pendingLine, struckSaid } from "@agentic-office/contracts/view";
import type { CommentKey, RevisionKey } from "@agentic-office/types";
import { readAside } from "../../../core/bring/aside.ts";

const ATTACH = "  ";
const number = (key: string): string => key.replace(/^cmt:/u, "");

/** For a comment that says a set-aside change, the one edit of its line that makes it that change again. */
function takenBy(c: ProjectedComment): string | null {
  const read = c.resolved ? null : readAside(c.text);
  return read === null
    ? null
    : `turn "comment" into "pending" to make it ${read.reviewer ?? c.author}'s change`;
}

export function commentWords(c: ProjectedComment): string {
  if (c.replyTo !== null) return `↳ reply #${number(c.replyTo)} by ${c.author}: ${c.text}`;
  const on = c.quote === "" ? "" : ` on "${c.quote}"`;
  // One note in brackets after the quote, as the ↳ line's reader passes over one (cli/src/take.ts).
  const struck = struckSaid(c);
  const take = takenBy(c);
  const note =
    take === null ? struck : struck === "" ? ` (${take})` : `${struck.slice(0, -1)}; ${take})`;
  return `↳ ${c.resolved ? "resolved" : "comment"} #${number(c.key)} by ${c.author}${on}${note}: ${c.text}`;
}

/** The comment a reply's thread starts with: the reply itself when its chain leaves the document. */
function rootOf(
  c: ProjectedComment,
  byKey: ReadonlyMap<string, ProjectedComment>,
): ProjectedComment {
  let at = c;
  for (const seen = new Set<string>(); at.replyTo !== null && !seen.has(at.key);) {
    seen.add(at.key);
    const up = byKey.get(at.replyTo);
    if (up === undefined) break;
    at = up;
  }
  return at;
}

/**
 * ao's ↳ lines number the comments from 1 in reading order, the numbers its lines print and a reply or resolve names;
 * a comment's own id can be #122 in a file of a handful. A reply names its thread's first comment, and takes a key
 * past theirs, since no line prints it.
 */
export function numberedComments(blocks: readonly ProjectedBlock[]): ProjectedBlock[] {
  const all = blocks.flatMap((b) => ("comments" in b ? b.comments : []));
  const tops = all.filter((c) => c.replyTo === null);
  const replies = all.filter((c) => c.replyTo !== null);
  const n = new Map<string, CommentKey>(
    [...tops, ...replies].map((c, i) => [c.key, `cmt:${i + 1}` as CommentKey]),
  );
  const byKey = new Map(all.map((c) => [c.key, c] as const));
  const renumbered = (c: ProjectedComment): ProjectedComment => ({
    ...c,
    key: n.get(c.key) ?? c.key,
    replyTo: c.replyTo === null ? null : (n.get(rootOf(c, byKey).key) ?? c.replyTo),
  });
  return blocks.map((b) =>
    "comments" in b && b.comments.length > 0 ? { ...b, comments: b.comments.map(renumbered) } : b,
  );
}

/** A row's own changes and its cells': what v1's grid lists under the row, and no text block lists again. */
export function gridChanges(row: RowBlock): PendingChange[] {
  const own = row.pending.filter((p) => p.kind === "row_insertion" || p.kind === "row_format");
  return [...own, ...row.grid.flatMap((c) => (c.pending === null ? [] : [c.pending]))];
}

/** Every change a row lists, so the text blocks the flattener carried them to leave them out. */
export function rowKeys(blocks: readonly ProjectedBlock[]): Set<RevisionKey> {
  return new Set(blocks.flatMap((b) => (b.kind === "row" ? gridChanges(b).map((p) => p.key) : [])));
}

/** One ↳ line's source: a pending change or a comment. */
type Under = PendingChange | ProjectedComment;
const isPending = (u: Under): u is PendingChange => "kind" in u;
const attachLine = (u: Under): string => ATTACH + (isPending(u) ? pendingLine(u) : commentWords(u));

/** A text block's ↳ lines' sources: its pending changes but those a row lists, then its comments. */
const textUnder = (b: TextBlock, listed: ReadonlySet<RevisionKey>): Under[] => [
  ...b.pending.filter((p) => !listed.has(p.key)),
  ...b.comments,
];

/** A row's: rows left out before it, its own and its cells' changes, its paragraphs', rows left out after it. */
function rowUnder(
  row: RowBlock,
  byAnchor: ReadonlyMap<string, ProjectedBlock>,
  listed: ReadonlySet<RevisionKey>,
): Under[] {
  const own = new Set(gridChanges(row).map((p) => p.key));
  const paras = row.cells
    .flat()
    .map((a) => byAnchor.get(a))
    .flatMap((b) => (b !== undefined && "text" in b ? textUnder(b, listed) : []));
  return [
    ...row.pending.filter((p) => !own.has(p.key)),
    ...gridChanges(row),
    ...paras,
    ...(row.after ?? []),
  ];
}

/** The ↳ lines of a text block: its pending changes but those a row lists, then its comments. */
export function textAttach(b: TextBlock, listed: ReadonlySet<RevisionKey>): string[] {
  return textUnder(b, listed).map(attachLine);
}

/** The ↳ lines of a row: rows left out before it, its own and its cells' changes, its paragraphs' lines, rows left out after it. */
export function rowAttach(
  row: RowBlock,
  byAnchor: ReadonlyMap<string, ProjectedBlock>,
  listed: ReadonlySet<RevisionKey>,
): string[] {
  return rowUnder(row, byAnchor, listed).map(attachLine);
}

const listings = new WeakMap<FolderBase, (b: ProjectedBlock) => PendingChange[]>();

/**
 * The pending changes each block's line lists, in the order of its ↳ lines, for the base a folder was written from. A
 * turned line names the change at its place here (diff/attach.ts): two lines can read alike, as two new cells'
 * paragraph marks do.
 */
export function listedUnder(base: FolderBase): (b: ProjectedBlock) => PendingChange[] {
  const hit = listings.get(base);
  if (hit !== undefined) return hit;
  const blocks = [...base.blocks.values()].map((b) => b.block);
  const byAnchor = new Map(blocks.map((b) => [b.anchor as string, b] as const));
  const listed = rowKeys(blocks);
  const of = (b: ProjectedBlock): PendingChange[] =>
    ("text" in b
      ? textUnder(b, listed)
      : b.kind === "row"
        ? rowUnder(b, byAnchor, listed)
        : []
    ).filter(isPending);
  listings.set(base, of);
  return of;
}
