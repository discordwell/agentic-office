// A piece's departures put back where its ⚑ lines that offer it were deleted (backs.ts), not with their paragraph. A
// table whose text is at one size of its own carries that departure as one ⚑ on its line, and goes back as its text
// size, the size its class has: every run, end mark and row together (deck.table), its columns' alignment left alone.
// Any other goes back as deck.style's match of the piece. A table whose line also sets a new size in the same save
// takes that size, not its class's; one whose size fact went with the ⚑ line sets none, and goes back. A ⚑ line moved
// under another line of the piece puts nothing back, and one written by hand sets nothing: each is named as not read.
import { PUT_BACK, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, type At, type Change, type Problem } from "./change.ts";
import { TEXT_SIZE } from "./departs.ts";

/** A ⚑ line that deleting puts its piece back: a departure a save made (backs.ts), or a shrink. */
const isUndoable = (flag: string): boolean =>
  flag.endsWith(PUT_BACK) || /^⚑ shrunk to \d+%/u.test(flag);

/** A table's own size departing from its class: `⚑ 14 pt; class table.body is 18 pt (…)`. */
const TABLE_SIZE =
  /^⚑ (\d+(?:\.\d+)?) pt; class table\.(?:header|body)\S* is (\d+(?:\.\d+)?) pt \(delete this line to put it back\)$/u;

interface Target {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
}

const sizeOf = (p: PieceNode): string | undefined =>
  p.facts.map((f) => TEXT_SIZE.exec(f)?.[1]).find((x) => x !== undefined);

/** The class size a deleted ⚑ puts a table of one size back to, or null for any other ⚑. */
function tableSizeBack(base: PieceNode, flag: string): number | null {
  const m = TABLE_SIZE.exec(flag);
  return base.rows.length > 0 && m !== null && m[1] === sizeOf(base) ? Number(m[2]) : null;
}

type Flag = PieceNode["flags"][number];

/** A flag's words without the offer to put it back: a copied slide's lines may show one its layout offers. */
const wordsOf = (f: Flag): string =>
  f.text.endsWith(` ${PUT_BACK}`) ? f.text.slice(0, -PUT_BACK.length - 1) : f.text;

/**
 * The piece's ⚑ lines in `base` and `now` paired: under the same paragraph first, as three paragraphs may carry the same
 * words, then by their words alone, a ⚑ line moved under another line. What is left of `base` was deleted; what is
 * left of `now` no save wrote.
 */
function paired(
  base: PieceNode,
  now: PieceNode,
): {
  readonly moved: readonly { readonly from: Flag; readonly to: Flag }[];
  readonly deleted: readonly Flag[];
  readonly written: readonly Flag[];
} {
  const left = [...now.flags];
  const take = (f: Flag, same: (g: Flag) => boolean): Flag | null => {
    const k = left.findIndex((g) => wordsOf(g) === wordsOf(f) && same(g));
    return k < 0 ? null : (left.splice(k, 1)[0] ?? null);
  };
  const unpaired = base.flags.filter((f) => take(f, (g) => g.paragraph === f.paragraph) === null);
  const moved: { from: Flag; to: Flag }[] = [];
  const deleted: Flag[] = [];
  for (const f of unpaired) {
    const to = take(f, () => true);
    if (to === null) deleted.push(f);
    else moved.push({ from: f, to });
  }
  return { moved, deleted, written: left };
}

/** The ⚑ lines of `base` that offer a put back and that `now` deleted, not with their paragraph. */
function undoneOf(base: PieceNode, now: PieceNode): PieceNode["flags"] {
  // A ⚑ line deleted with its paragraph, or moved off with it, asks for nothing.
  const paras = new Set(now.paras.map((x) => x.anchor));
  return paired(base, now).deleted.filter(
    (f) => isUndoable(f.text) && (f.paragraph === null || paras.has(f.paragraph)),
  );
}

/** A departure's own size, `⚑ 16 pt; class body.1 is 24 pt`: the size a piece's line sets. */
const OWN_SIZE = /^⚑ (\d+(?:\.\d+)?) pt; class /u;

/**
 * Why a ⚑ line a save does not read is not read: one that puts its piece back moved under another line still stands
 * where a save wrote it, which the layout after the save shows again, so its line is not kept (one that puts nothing
 * back says what the save shows again, and is not named); one written by hand under a paragraph of the piece's own
 * says nothing a save takes, with the line that does where it names a size, and stays as written. A ⚑ line left by
 * its deleted paragraph goes with it, and one under the piece's line or a paragraph another piece's line held came
 * with the lines moved there: none of these is named.
 */
function unread(at: At, a: string, base: PieceNode, now: PieceNode): Problem[] {
  const { moved, written } = paired(base, now);
  const own = new Set(base.paras.map((x) => x.anchor));
  const kept = new Set(now.paras.map((x) => x.anchor));
  const line = (f: Flag): At => ({ file: at.file, line: f.line });
  return [
    ...moved
      .filter(({ from }) => isUndoable(from.text) && (from.paragraph === null || kept.has(from.paragraph)))
      .map(({ from, to }) => ({
      at: { file: at.file, line: null },
      why: `the ⚑ line at line ${to.line} is not read under another line: it stays {${from.paragraph ?? a}}'s, under which this save shows it again, and puts nothing back; to put {${a}} back, delete it there`,
    })),
    ...written
      .filter((f) => f.paragraph !== null && own.has(f.paragraph))
      .map((f) => {
        const pt = OWN_SIZE.exec(wordsOf(f))?.[1];
        const instead =
          pt === undefined ? "delete it" : `write \`text ${pt} pt\` on {${a}}'s line to set that size`;
        return { at: line(f), why: `a ⚑ line is what a save writes, and one written by hand is not read: ${instead}` };
      }),
  ];
}

/** Whether `now` deletes a ⚑ line of the piece's own that puts it back, which a size fact deleted with it goes with. */
export const putsBack = (base: PieceNode, now: PieceNode): boolean =>
  undoneOf(base, now).some((f) => f.paragraph === null);

/**
 * The changes that put back the departures whose ⚑ lines `now` deleted from `base`; each ⚑ line `now` moved or wrote
 * goes to `problems` as not read.
 */
export function putBacks(
  at: At,
  t: Target,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Change[] {
  problems.push(...unread(at, t.anchor, base, now));
  const undone = undoneOf(base, now);
  const a = t.anchor;
  const back = (f: (typeof undone)[number]): number | null =>
    f.paragraph === null ? tableSizeBack(base, f.text) : null;
  const sized = undone.find((f) => back(f) !== null);
  const rest = undone.filter((f) => back(f) === null);
  const out: Change[] = [];
  const pt = sized === undefined ? null : back(sized);
  if (pt !== null && (sizeOf(now) === sizeOf(base) || sizeOf(now) === undefined))
    out.push(
      change(
        { file: at.file, line: sized?.line ?? null },
        `{${a}} text put back to ${pt} pt, its class's size (a ⚑ line deleted)`,
        "deck.table",
        { table: a, expect: t.expect, size: pt },
        [a],
        t.slide,
      ),
    );
  if (rest.length > 0)
    out.push(
      change(
        { file: at.file, line: rest[0]?.line ?? null },
        `{${a}} put back to its look and place (${rest.length === 1 ? "a ⚑ line" : `${rest.length} ⚑ lines`} deleted)`,
        "deck.style",
        { match: [a] },
        [a],
        t.slide,
      ),
    );
  return out;
}
