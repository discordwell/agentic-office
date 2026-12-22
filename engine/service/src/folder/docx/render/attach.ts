// The ↳ lines under a line: other authors' pending changes as v1 words them, and comments with their number, so that
// "comment" turned to "resolved", or a new "reply #3:" line, can name the thread. A row lists its own and its cells'
// changes, then its cells' paragraphs' lines, as v1's grid read does.
import type {
  OpaqueBlock,
  PendingChange,
  ProjectedBlock,
  ProjectedComment,
  RowBlock,
  SectionMark,
  TableBlock,
  TextBlock,
} from "@agentic-office/contracts";
import type { FolderBase } from "@agentic-office/contracts/folder";
import { everyPendingLine, NOT_SHOWN, pendingLine, struckSaid, type AuthorChanges } from "@agentic-office/contracts/view";
import type { CommentKey, RevisionKey } from "@agentic-office/types";
import { readAside, readAsides } from "../../../core/bring/aside.ts";

const ATTACH = "  ";
const number = (key: string): string => key.replace(/^cmt:/u, "");
type Struck = ProjectedComment["struck"];
type Said = ReturnType<typeof readAside>;

/** How the edit of a set-aside change's line that makes it that change again starts. */
const TURN = 'turn "comment" into "pending" to make it ';

/**
 * The note in brackets after a comment's quote: what it says of struck words, then, for a comment ao set aside a change
 * in whose words still say it (`said`, null for any other and a resolved one), the one edit of its line that makes it
 * that change again.
 */
function noteOf(c: ProjectedComment, said: Said): string {
  const struck = struckSaid(c);
  if (said === null) return struck;
  const take = `${TURN}${said.reviewer}'s change`;
  return struck === "" ? ` (${take})` : `${struck.slice(0, -1)}; ${take})`;
}

export function commentWords(c: ProjectedComment): string {
  if (c.replyTo !== null) return `↳ reply #${number(c.replyTo)} by ${c.author}: ${c.text}`;
  const on = c.quote === "" ? "" : ` on "${c.quote}"`;
  // One note in brackets after the quote; readCommentWords reads the line back whatever the name in it holds.
  const note = noteOf(c, c.aside === true && !c.resolved ? readAside(c.text, c.reviewer ?? null) : null);
  return `↳ ${c.resolved ? "resolved" : "comment"} #${number(c.key)} by ${c.author}${on}${note}: ${c.text}`;
}

/**
 * A comment's ↳ line read back: its number as printed, its author, the words it is on ("" for none) and its words;
 * `aside` where its note names the edit that makes it the change ao set aside in it.
 */
export interface CommentRead {
  readonly n: string;
  readonly author: string;
  readonly quote: string;
  readonly text: string;
  readonly aside?: true;
}

const COMMENT_HEAD = /^(comment|resolved) #(\S+) by /u;
const KEPT = /^ \(its range takes in "([\s\S]*?)" so that Word shows it/u;
/** How a note can start, as struckSaid and noteOf print one. */
const OPENINGS = [` (${NOT_SHOWN}`, ' (its range takes in "', ` (${TURN}`];
/** Each index at which `part` starts in `s`. */
function starts(s: string, part: string): number[] {
  const at: number[] = [];
  for (let k = s.indexOf(part); k >= 0; k = s.indexOf(part, k + 1)) at.push(k);
  return at;
}

/** What a note says of struck words, as struckSaid prints it, for printing a reading again. */
function strucksOf(note: string): Struck[] {
  if (note.startsWith(` (${NOT_SHOWN}`)) return [{ kept: null }];
  const kept = KEPT.exec(note)?.[1];
  return kept === undefined ? [undefined] : [{ kept }, { kept, stays: true }];
}

/** Each change the words after the ": " at `k` of a line can say (readAsides); none unless a quote ends them. */
function saidAt(rest: string, k: number): NonNullable<Said>[] {
  const text = rest.slice(k + 2);
  return text.endsWith('"') ? readAsides(text) : [];
}

/**
 * The author, and the words it is on, that can come before a note that starts at `j` of a line's words: the author
 * alone, and where a quote ends just before `j`, the author before each ` on "` (at `ons`), first to last, since a name
 * can hold one as the quote can.
 */
function before(rest: string, j: number, ons: readonly number[]): (readonly [string, string])[] {
  const out: (readonly [string, string])[] = [[rest.slice(0, j), ""]];
  if (rest[j - 1] !== '"') return out;
  for (const on of ons) if (j - 1 > on + 5) out.push([rest.slice(0, on), rest.slice(on + 5, j - 1)]);
  return out;
}

/**
 * The splits of a line's words before the ": " at `k` that can print as them: each note commentWords can print, from
 * where one can start (`notes`) to `k`, with the struck words it says, and the authors and quotes before it.
 */
function* splitsAt(
  rest: string,
  k: number,
  notes: readonly number[],
  ons: readonly number[],
): Generator<{ author: string; quote: string; note: string; struck: Struck }> {
  for (const j of [...notes.filter((j) => j < k), k]) {
    const note = rest.slice(j, k);
    for (const struck of strucksOf(note))
      for (const [author, quote] of before(rest, j, ons)) yield { author, quote, note, struck };
  }
}

/** The words after "↳ " of a comment's line, read back as commentWords prints them (readCommentLine). */
export const readCommentWords = (raw: string): CommentRead | null => readCommentLine(raw)?.read ?? null;

/** A comment's line read back, the set-aside change its note names (null for none), and every author it can name. */
export interface CommentLine {
  readonly read: CommentRead;
  readonly take: Said;
  /**
   * Every author a reading of the line with its words and note gives, `read.author` first: a name can hold ` on "`, as
   * the quote after it can, so the line alone does not tell which ends the name.
   */
  readonly authors: readonly string[];
}

/**
 * The words after "↳ " of a comment's line, read back as commentWords prints them, with the set-aside change its note
 * names. Any of its parts can hold a colon, brackets or quote marks, a name too, so the line is split at each ": " it
 * holds, and a split is a reading when commentWords prints its note as the line has it, for a comment ao set aside a
 * change in or for any other. Of two readings, the first of: one whose note names the take its words say, one with a
 * quote, the one read first, whose author ends at the first ": " or ` on "` it can, so the shorter. null for a line ao
 * does not print so.
 */
export function readCommentLine(raw: string): CommentLine | null {
  const head = COMMENT_HEAD.exec(raw);
  if (head === null) return null;
  const [n, resolved] = [head[2] ?? "", head[1] === "resolved"];
  const rest = raw.slice(head[0].length);
  const notes = OPENINGS.flatMap((o) => starts(rest, o)).sort((a, b) => a - b);
  const ons = starts(rest, ' on "');
  const readings: { readonly read: CommentRead; readonly take: Said; readonly rank: number }[] = [];
  for (const k of starts(rest, ": ")) {
    const text = rest.slice(k + 2);
    const saids = resolved ? [] : saidAt(rest, k);
    const noteBy = (struck: Struck, take: Said): string => {
      const c: ProjectedComment = { key: `cmt:${n}` as CommentKey, author: "", quote: "", text, replyTo: null, resolved };
      return noteOf(struck === undefined ? c : { ...c, struck }, take);
    };
    for (const { author, quote, note, struck } of splitsAt(rest, k, notes, ons))
      for (const take of [...saids, null])
        if (noteBy(struck, take) === note)
          readings.push({
            read: { n, author, quote, text, ...(take === null ? {} : { aside: true as const }) },
            take,
            rank: (take === null ? 2 : 0) + (quote === "" ? 1 : 0),
          });
  }
  const ranked = readings.sort((a, b) => a.rank - b.rank);
  const best = ranked[0];
  if (best === undefined) return null;
  const alike = ranked.filter((r) => r.read.text === best.read.text && r.take === best.take);
  return { read: best.read, take: best.take, authors: [...new Set(alike.map((r) => r.read.author))] };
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

/** A table's own, a section break's or an object's: the changes the folder's source put on it (changes.ts). */
const fixedUnder = (b: TableBlock | SectionMark | OpaqueBlock): readonly PendingChange[] => b.pending ?? [];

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
    .flatMap((b): readonly Under[] =>
      b === undefined ? [] : "text" in b ? textUnder(b, listed) : b.kind === "opaque" ? fixedUnder(b) : [],
    );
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

/** The ↳ lines of a table's line, a section break's or an object's. */
export const fixedAttach = (b: TableBlock | SectionMark | OpaqueBlock): string[] =>
  fixedUnder(b).map(attachLine);

/** The ↳ lines of the body's end: the last section's changes, then one line for all of each author's `many`. */
export const endAttach = (end: readonly PendingChange[], many: readonly AuthorChanges[]): string[] => [
  ...end.map(attachLine),
  ...many.map((a) => ATTACH + everyPendingLine(a)),
];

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
        : b.kind === "cell"
          ? []
          : [...fixedUnder(b)]
    ).filter(isPending);
  listings.set(base, of);
  return of;
}
