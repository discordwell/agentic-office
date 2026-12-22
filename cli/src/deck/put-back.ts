// A piece's departures put back where its ⚑ lines that offer it were deleted (backs.ts), not with their paragraph. A
// table whose text is at one size of its own carries that departure as one ⚑ on its line, and goes back as its text
// size, the size its class has: every run, end mark and row together (deck.table), its columns' alignment left alone.
// Any other goes back as deck.style's match of the piece. A table whose line also sets a new size in the same save
// takes that size, not its class's; one whose size fact went with the ⚑ line sets none, and goes back. A ⚑ line moved,
// copied or written by hand puts nothing back and is not named, but one that asks for a size (sizeAsked).
import { allPieces, PUT_BACK, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { change, type At, type Change, type Problem } from "./change.ts";
import { flagWords } from "./line-says.ts";
import { TEXT_SIZE } from "./text-size.ts";

/** A ⚑ line that deleting puts its piece back: a departure a save made (backs.ts), or a shrink. */
const isUndoable = (flag: string): boolean =>
  flag.endsWith(PUT_BACK) || /^⚑ shrunk to \d+%/u.test(flag);

/** A table's own size unlike the deck's others: `⚑ 14 pt where the deck's other tables are 18 pt (…)`. */
const TABLE_SIZE =
  /^⚑ (\d+(?:\.\d+)?) pt where the deck's other table(?:s| header rows)(?: on ".*")? are (\d+(?:\.\d+)?) pt \(delete this line to put it back\)$/u;

interface Target {
  readonly anchor: string;
  readonly expect: string;
  readonly slide: string;
  /** Every ⚑ line the folder showed, by its words. */
  readonly flags: ReadonlySet<string>;
}

const sizeOf = (p: PieceNode): string | undefined =>
  p.facts.map((f) => TEXT_SIZE.exec(f)?.[1]).find((x) => x !== undefined);

/** The class size a deleted ⚑ puts a table of one size back to, or null for any other ⚑. */
function tableSizeBack(base: PieceNode, flag: string): number | null {
  const m = TABLE_SIZE.exec(flag);
  return base.rows.length > 0 && m !== null && m[1] === sizeOf(base) ? Number(m[2]) : null;
}

type Flag = PieceNode["flags"][number];

const wordsOf = (f: Flag): string => flagWords(f.text);

/**
 * The piece's ⚑ lines in `base` and `now` paired: under the same paragraph first, as three paragraphs may carry the same
 * words, then by their words alone, a ⚑ line moved under another line. What is left of `base` was deleted; what is
 * left of `now` was typed, or came with lines of another piece.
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
  const { deleted, written } = paired(base, now);
  // A ⚑ line deleted with its paragraph, or moved off with it, asks for nothing; nor does one with other words typed
  // in it, which is named as not read.
  const paras = new Set(now.paras.map((x) => x.anchor));
  const typed = new Set(written.map((f) => f.paragraph));
  return deleted.filter(
    (f) => isUndoable(f.text) && !typed.has(f.paragraph) && (f.paragraph === null || paras.has(f.paragraph)),
  );
}

/**
 * `now` with each ⚑ line of `was` that offers a put back and stands under another piece's line, as one a new line typed
 * above it leaves there, back under the piece it is of: only a deleted one asks for anything.
 */
export function flagsHome(was: SlideDoc, now: SlideDoc): SlideDoc {
  const pieces = allPieces(now.pieces);
  const at = new Map(pieces.flatMap((p) => (p.anchor === null ? [] : [[p.anchor, p] as const])));
  const had = allPieces(was.pieces).flatMap((p) => {
    const is = at.get(p.anchor ?? "");
    return is === undefined ? [] : [{ is, ...paired(p, is) }];
  });
  const known = new Set(had.map((x) => x.is));
  const astray = [...now.flags, ...pieces.filter((p) => !known.has(p)).flatMap((p) => p.flags), ...had.flatMap((x) => x.written)];
  const home = new Map<string, Flag[]>();
  for (const { is, deleted } of had)
    for (const f of deleted.filter((x) => isUndoable(x.text))) {
      const k = astray.findIndex((g) => wordsOf(g) === wordsOf(f));
      if (k < 0) continue;
      const line = astray.splice(k, 1)[0]?.line ?? f.line;
      home.set(is.anchor ?? "", [...(home.get(is.anchor ?? "") ?? []), { ...f, line }]);
    }
  const under = (p: PieceNode): PieceNode => ({ ...p, flags: [...p.flags, ...(home.get(p.anchor ?? "") ?? [])], members: p.members.map(under) });
  return home.size === 0 ? now : { ...now, pieces: now.pieces.map(under) };
}

/** A departure's own size, `⚑ 16 pt where the deck's body text is 24 pt`: the size a piece's line sets. */
const OWN_SIZE = /^⚑ (\d+(?:\.\d+)?) pt where the deck's /u;

/**
 * A ⚑ line is ao's own, and one typed, copied, reworded or left under another line costs nothing: it is passed over,
 * and the layout after the save shows the piece's own again. The one that is named is a size no ⚑ line of the folder
 * (`shown`) says and the piece's line does not set, which asks for that size where a save does not read it.
 */
function sizeAsked(at: At, a: string, base: PieceNode, now: PieceNode, shown: ReadonlySet<string>): Problem[] {
  return paired(base, now).written.flatMap((f) => {
    const pt = OWN_SIZE.exec(wordsOf(f))?.[1];
    if (pt === undefined || shown.has(wordsOf(f)) || pt === sizeOf(now)) return [];
    const why = `a ⚑ line is what a save writes, and one written by hand is not read: write \`text ${pt} pt\` on {${a}}'s line to set that size`;
    return [{ at: { file: at.file, line: f.line }, why }];
  });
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
  problems.push(...sizeAsked(at, t.anchor, base, now, t.flags));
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
