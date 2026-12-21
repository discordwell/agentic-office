// Where book.md gives one sheet's name to another. A line that gives a sheet, by its number, the name of a sheet the
// book still has is refused, as reading it as that other sheet's line would delete the first (clashesOf). A sheet given
// a new name whose old name stands on another line is renamed before the save reads the rest (namesHandedOn): the old
// name is then a new sheet's, or the next sheet's in a run of renames, and the sheet keeps all it holds. A line alone
// cannot say which sheet it means, as people renumber the lines under one they add, so the files under sheets/ do.
import { from, linesOf, type Line } from "./book-lines.ts";
import { bookLine, type SheetLine } from "./book.ts";
import type { SheetEdit } from "./edits.ts";

/** What the files under sheets/ say of the sheet laid out as `was` and the name `to` that a line gives. */
export interface SheetFiles {
  /**
   * "moved": sheets/<to>.md holds the lines of `was`, or there is none and sheets/<was>.md is written anew; "apart":
   * sheets/<to>.md is a sheet of its own; "nothing" else.
   */
  says(was: string, to: string): "moved" | "apart" | "nothing";
  /** Whether sheets/<to>.md, the file of another sheet, now holds the lines of `was`. */
  over(was: string, to: string): boolean;
}

/** A line that gives sheet `was` the name of `has`, which the book still has. */
export interface Clash {
  readonly line: Line;
  readonly was: SheetLine;
  readonly has: SheetLine;
}

const fold = (name: string): string => name.toLowerCase();

/** The lines that give a sheet no line names the name of another, which has a line too or whose file it was moved over. */
export function clashesOf(
  base: readonly SheetLine[],
  read: readonly Line[],
  files: SheetFiles,
): Clash[] {
  return read.flatMap((line) => {
    const was = base.find((b) => b.n === line.n);
    const has = base.find((b) => fold(b.name) === fold(line.name));
    if (was === undefined || has === undefined || was === has) return [];
    if (read.some((l) => l.name === was.name)) return [];
    const kept = read.some((l) => l !== line && l.name === has.name && l.n !== was.n);
    return kept || files.over(was.name, has.name) ? [{ line, was, has }] : [];
  });
}

export const clashWhy = (c: Clash): string =>
  `gives ${c.was.name} the name ${c.has.name}, which another sheet has, and both are left as they are: write a name no sheet has; or, if the other ${c.has.name} should go, write this line back as \`${bookLine(c.was)}\`, take the line of ${c.has.name} out, save, and then rename ${c.was.name}`;

/**
 * Whether the line `on` with the name of `b`, whose number line `l` gives a new name, is another sheet's: the files
 * say `b` moved, or they say nothing and `on` carries no number, as a new sheet's line, or the number of a sheet that
 * no line names, which is renamed to it in its turn.
 */
function handedOn(
  b: SheetLine,
  l: Line,
  on: Line,
  read: readonly Line[],
  base: readonly SheetLine[],
  files: SheetFiles,
): boolean {
  const says = files.says(b.name, l.name);
  if (says !== "nothing") return says === "moved";
  if (on.n === null) return true;
  const next = base.find((x) => x.n === on.n);
  return next !== undefined && next !== b && !read.some((x) => x.name === next.name);
}

/** The renames to make before the rest of a save is read: each sheet with a new name whose old name another line has. */
export function namesHandedOn(
  base: readonly SheetLine[],
  text: string,
  files: SheetFiles,
): SheetEdit[] {
  const read = linesOf(text, [], []);
  return base.flatMap((b): SheetEdit[] => {
    const on = read.find((l) => l.name === b.name);
    const given = read.filter((l) => l.n === b.n && !base.some((x) => fold(x.name) === fold(l.name)));
    const [l] = given;
    if (on === undefined || on.n === b.n || l === undefined || given.length > 1) return [];
    if (!handedOn(b, l, on, read, base, files)) return [];
    return [{ kind: "tab", item: { rename: b.name, to: l.name }, from: from(l, b) }];
  });
}
