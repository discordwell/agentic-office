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
import { NOT_SHOWN, pendingLine, struckSaid } from "@agentic-office/contracts/view";
import type { CommentKey, RevisionKey } from "@agentic-office/types";
import { readAside } from "../../../core/bring/aside.ts";

const ATTACH = "  ";
const number = (key: string): string => key.replace(/^cmt:/u, "");
type Struck = ProjectedComment["struck"];
type Said = ReturnType<typeof readAside>;

/** How the edit of a set-aside change's line that makes it that change again starts. */
const TURN = 'turn "comment" into "pending" to make it ';

/**
 * The note in brackets after a comment's quote: what it says of struck words, then, for a comment whose words say a
 * set-aside change (`said`, null for a resolved one), the one edit of its line that makes it that change again.
 */
function noteOf(c: ProjectedComment, said: Said): string {
  const struck = struckSaid(c);
  if (said === null) return struck;
  const take = `${TURN}${said.reviewer ?? c.author}'s change`;
  return struck === "" ? ` (${take})` : `${struck.slice(0, -1)}; ${take})`;
}

export function commentWords(c: ProjectedComment): string {
  if (c.replyTo !== null) return `↳ reply #${number(c.replyTo)} by ${c.author}: ${c.text}`;
  const on = c.quote === "" ? "" : ` on "${c.quote}"`;
  // One note in brackets after the quote; readCommentWords reads the line back whatever the name in it holds.
  const note = noteOf(c, c.resolved ? null : readAside(c.text));
  return `↳ ${c.resolved ? "resolved" : "comment"} #${number(c.key)} by ${c.author}${on}${note}: ${c.text}`;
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
/** How a note can start, as struckSaid and noteOf print one. */
const OPENINGS = [` (${NOT_SHOWN}`, ' (its range takes in "', ` (${TURN}`];
/** How words that say a set-aside change start, in the older form, and after the reviewer they name (readAside). */
const VERB_FIRST = /^(?:Replace|Insert|Delete) "/u;
const NAMED = " suggested: ";
const NAMED_VERB = /^(?:replace|insert|delete) "/u;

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
 * The change a line's words after the ": " at `k` say, as readAside reads them; read only where they can say one: they
 * end in a quote mark and start with its verb, or the verb follows the first " suggested: " in them. `named`: where
 * " suggested: " starts in the line's words.
 */
function saidAt(rest: string, k: number, named: readonly number[]): Said {
  const text = rest.slice(k + 2);
  const s = named.find((s) => s > k + 2);
  const verb = VERB_FIRST.test(text) || (s !== undefined && NAMED_VERB.test(rest.slice(s + NAMED.length)));
  return text.endsWith('"') && verb ? readAside(text) : null;
}

/**
 * The author, and the words it is on, that can come before a note that starts at `j` of a line's words: the author
 * alone, and where a quote ends just before `j`, the author before a ` on "` at one of `at`.
 */
function before(rest: string, j: number, at: readonly number[]): (readonly [string, string])[] {
  const out: (readonly [string, string])[] = [[rest.slice(0, j), ""]];
  if (rest[j - 1] !== '"') return out;
  for (const p of new Set(at))
    if (p >= 0 && j - 1 > p + 5 && rest.startsWith(' on "', p))
      out.push([rest.slice(0, p), rest.slice(p + 5, j - 1)]);
  return out;
}

/**
 * The splits of a line's words before the ": " at `k` that can print as them: each note commentWords can print, from
 * where one can start (`notes`) to `k`, with the struck words it says, and the author and quote before it. A quote's
 * ` on "` is the first one (`on`), whose author is the shortest, or, where the note's edit names the comment's own
 * author, the one just after that name, as long as the note is longer than it prints with no author.
 */
function* splitsAt(
  rest: string,
  k: number,
  notes: readonly number[],
  on: number,
  noteBy: (author: string, struck: Struck) => string,
): Generator<{ author: string; quote: string; note: string; struck: Struck }> {
  for (const j of [...notes.filter((j) => j < k), k]) {
    const note = rest.slice(j, k);
    for (const struck of strucksOf(note))
      for (const [author, quote] of before(rest, j, [on, note.length - noteBy("", struck).length]))
        yield { author, quote, note, struck };
  }
}

/**
 * The words after "↳ " of a comment's line, read back as commentWords prints them. Any of its parts can hold a colon,
 * brackets or quote marks, a name too, so the line is split at each ": " it holds, and a split is a reading when
 * commentWords prints its note as the line has it. Of two readings, the first of: one whose words say a change (its
 * note names whose, as the words do), one with a quote, the shorter author. null for a line ao does not print so.
 */
export function readCommentWords(raw: string): CommentRead | null {
  const head = COMMENT_HEAD.exec(raw);
  if (head === null) return null;
  const [n, resolved] = [head[2] ?? "", head[1] === "resolved"];
  const rest = raw.slice(head[0].length);
  const notes = OPENINGS.flatMap((o) => starts(rest, o)).sort((a, b) => a - b);
  const [on, named] = [rest.indexOf(' on "'), starts(rest, NAMED)];
  let best: { readonly read: CommentRead; readonly rank: number } | null = null;
  for (const k of starts(rest, ": ")) {
    const text = rest.slice(k + 2);
    const said = saidAt(rest, k, named);
    const noteBy = (author: string, struck: Struck): string => {
      const c: ProjectedComment = { key: `cmt:${n}` as CommentKey, author, quote: "", text, replyTo: null, resolved };
      return noteOf(struck === undefined ? c : { ...c, struck }, resolved ? null : said);
    };
    for (const { author, quote, note, struck } of splitsAt(rest, k, notes, on, noteBy)) {
      const rank = (said === null ? 2 : 0) + (quote === "" ? 1 : 0);
      const ahead =
        best === null || rank < best.rank || (rank === best.rank && author.length < best.read.author.length);
      if (ahead && noteBy(author, struck) === note) best = { read: { n, author, quote, text }, rank };
    }
  }
  return best?.read ?? null;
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
