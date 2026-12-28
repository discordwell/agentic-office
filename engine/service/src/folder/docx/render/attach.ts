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
import type { AnchorId, CommentKey, RevisionKey } from "@agentic-office/types";
import { keptWith, partsOf } from "../../../core/kept.ts";
import type { Stretch } from "./stretch.ts";

const ATTACH = "  ";
const number = (key: string): string => key.replace(/^cmt:/u, "");
type Struck = ProjectedComment["struck"];

export function commentWords(c: ProjectedComment): string {
  if (c.replyTo !== null) return `↳ reply #${number(c.replyTo)} by ${c.author}: ${c.text}`;
  const on = c.quote === "" ? "" : ` on "${c.quote}"`;
  // The one note after the quote is what it says of struck words. Nothing says there that ao set aside a change in the
  // comment: a reader takes it for the comment's own words, so the guide says it (readme-ao.ts ASIDE_AO).
  return `↳ ${c.resolved ? "resolved" : "comment"} #${number(c.key)} by ${c.author}${on}${struckSaid(c)}: ${c.text}`;
}

/** A comment's ↳ line read back: its number as printed, its author, the words it is on ("" for none) and its words. */
export interface CommentRead {
  readonly n: string;
  readonly author: string;
  readonly quote: string;
  readonly text: string;
}

const COMMENT_HEAD = /^(comment|resolved) #(\S+) by /u;
const KEPT = /^ \(its range takes in "([\s\S]*?)" so that Word shows it/u;
/** How a note can start, as struckSaid prints one. */
const OPENINGS = [` (${NOT_SHOWN}`, ' (its range takes in "'];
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

/** A comment's line read back, and every author it can name. */
export interface CommentLine {
  readonly read: CommentRead;
  /**
   * Every author a reading of the line with its words gives, `read.author` first: a name can hold ` on "`, as the
   * quote after it can, so the line alone does not tell which ends the name.
   */
  readonly authors: readonly string[];
}

/**
 * The words after "↳ " of a comment's line, read back as commentWords prints them. Any of its parts can hold a colon,
 * brackets or quote marks, a name too, so the line is split at each ": " it holds, and a split is a reading when
 * struckSaid prints its note as the line has it. Of two readings, the first with a quote, else the one read first,
 * whose author ends at the first ": " or ` on "` it can, so the shorter. null for a line ao does not print so.
 */
export function readCommentLine(raw: string): CommentLine | null {
  const head = COMMENT_HEAD.exec(raw);
  if (head === null) return null;
  const [n, resolved] = [head[2] ?? "", head[1] === "resolved"];
  const rest = raw.slice(head[0].length);
  const notes = OPENINGS.flatMap((o) => starts(rest, o)).sort((a, b) => a - b);
  const ons = starts(rest, ' on "');
  const readings: CommentRead[] = [];
  for (const k of starts(rest, ": ")) {
    const text = rest.slice(k + 2);
    const noteOf = (struck: Struck): string => {
      const c: ProjectedComment = { key: `cmt:${n}` as CommentKey, author: "", quote: "", text, replyTo: null, resolved };
      return struckSaid(struck === undefined ? c : { ...c, struck });
    };
    for (const { author, quote, note, struck } of splitsAt(rest, k, notes, ons))
      if (noteOf(struck) === note) readings.push({ n, author, quote, text });
  }
  const ranked = [...readings.filter((r) => r.quote !== ""), ...readings.filter((r) => r.quote === "")];
  const best = ranked[0];
  if (best === undefined) return null;
  const authors = ranked.filter((r) => r.text === best.text).map((r) => r.author);
  return { read: best, authors: [...new Set(authors)] };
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
export function numberedComments(stretches: readonly Stretch[]): Stretch[] {
  const each = stretches.map((s) => commentsBy(s, [], () => s.blocks.flatMap((b) => ("comments" in b ? b.comments : []))));
  const all = each.flat();
  const tops = all.filter((c) => c.replyTo === null);
  const replies = all.filter((c) => c.replyTo !== null);
  const n = new Map<string, CommentKey>(
    [...tops, ...replies].map((c, i) => [c.key, `cmt:${i + 1}` as CommentKey]),
  );
  const byKey = new Map(all.map((c) => [c.key, c] as const));
  const renumbered = (c: ProjectedComment): ProjectedComment => ({
    ...c,
    key: n.get(c.key) ?? c.key,
    own: c.key,
    replyTo: c.replyTo === null ? null : (n.get(rootOf(c, byKey).key) ?? c.replyTo),
  });
  return stretches.map((s, k) => {
    const own = each[k] ?? [];
    if (own.length === 0) return s;
    const shown = own.map(renumbered);
    return numberedBy(s, shown.flatMap((c) => [c.key, c.replyTo]), () => ({
      ...s,
      blocks: s.blocks.map((b) => ("comments" in b && b.comments.length > 0 ? { ...b, comments: b.comments.map(renumbered) } : b)),
    }));
  });
}
const commentsBy = keptWith<readonly ProjectedComment[]>();
const numberedBy = keptWith<Stretch>();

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

/** A table's own, a section break's or an object's: the changes the folder's source put on it (changes.ts), its comments. */
const fixedUnder = (b: TableBlock | SectionMark | OpaqueBlock): readonly Under[] => [
  ...(b.pending ?? []),
  ...("comments" in b ? (b.comments ?? []) : []),
];

/** A row's: rows left out before it, its own and its cells' changes, its paragraphs', rows left out after it. */
function rowUnder(
  row: RowBlock,
  byAnchor: Pick<ReadonlyMap<AnchorId, ProjectedBlock>, "get">,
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
  byAnchor: Pick<ReadonlyMap<AnchorId, ProjectedBlock>, "get">,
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

const listedBy = keptWith<readonly RevisionKey[]>();
const listings = new WeakMap<FolderBase, (b: ProjectedBlock) => PendingChange[]>();

/**
 * The pending changes each block's line lists, in the order of its ↳ lines, for the base a folder was written from. A
 * turned line names the change at its place here (diff/attach.ts): two lines can read alike, as two new cells'
 * paragraph marks do.
 */
export function listedUnder(base: FolderBase): (b: ProjectedBlock) => PendingChange[] {
  const hit = listings.get(base);
  if (hit !== undefined) return hit;
  const byAnchor = { get: (a: AnchorId) => base.blocks.get(a)?.block };
  const listed = new Set(partsOf(base.blocks).flatMap((part) => listedBy(part, [], () => [...rowKeys([...part.values()].map((b) => b.block))])));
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
