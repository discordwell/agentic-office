// A piece's departures put back where its ⚑ lines that offer it were deleted (backs.ts), not with their paragraph. A
// table whose text is at one size of its own carries that departure as one ⚑ on its line, and goes back as its text
// size, the size its class has: every run, end mark and row together (deck.table), its columns' alignment left alone.
// Any other goes back as deck.style's match of the piece. A table whose line also sets a new size in the same save
// takes that size, not its class's; one whose size fact went with the ⚑ line sets none, and goes back.
import { PUT_BACK, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, type At, type Change } from "./change.ts";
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

/** The ⚑ lines of `base` that offer a put back and that `now` deleted, not with their paragraph. */
function undoneOf(base: PieceNode, now: PieceNode): PieceNode["flags"] {
  // A flag is its paragraph and its words, with or without the offer: three paragraphs may carry the same words, and a
  // copied slide's lines may show a departure the copy's layout offers to put back.
  const offer = ` ${PUT_BACK}`;
  const key = (f: { readonly paragraph: string | null; readonly text: string }): string =>
    `${f.paragraph ?? ""}|${f.text.endsWith(offer) ? f.text.slice(0, -offer.length) : f.text}`;
  const kept = new Set(now.flags.map(key));
  // A ⚑ line deleted with its paragraph, or moved off with it, asks for nothing.
  const paras = new Set(now.paras.map((x) => x.anchor));
  return base.flags.filter(
    (f) =>
      isUndoable(f.text) && !kept.has(key(f)) && (f.paragraph === null || paras.has(f.paragraph)),
  );
}

/** Whether `now` deletes a ⚑ line of the piece's own that puts it back, which a size fact deleted with it goes with. */
export const putsBack = (base: PieceNode, now: PieceNode): boolean =>
  undoneOf(base, now).some((f) => f.paragraph === null);

/** The changes that put back the departures whose ⚑ lines `now` deleted from `base`. */
export function putBacks(at: At, t: Target, base: PieceNode, now: PieceNode): Change[] {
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
