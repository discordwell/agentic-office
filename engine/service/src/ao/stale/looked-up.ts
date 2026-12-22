// What a workbook's formulas look for and do not find, though the file shows what was meant. After a save: a list that
// calls a thing by another word now ("Timber" to "Wood"), where a label or a formula still looks for the old one, or a
// label written anew over a list that was not; a SUMIF then gives 0 and an IFERROR nothing, which no error tells of.
// And in a file as it came: a value held with a blank too many, or a number held as text.
//
// A count of the cells that say "Open" comes to 0 when the last is done, so of a criterion only a word that every cell
// of it left for one that was not in the list, and that no other formula looks for, is another name; a column of states
// is never one. A lookup that found its word and does not is named wherever the word went.
import { shownText, valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { laneOf, lineKey, Lines, ofStates, plain, renamedIn, wordOf } from "./held.ts";
import { rulesUntrue, type NewName } from "./rules.ts";
import type { Untrue } from "./say.ts";
import type { Sought } from "./sought.ts";

/** Things one line of an open names. */
const OPENED = 3;

const cellKey = ({ at }: CellModel): string => `${at.sheet} ${at.row} ${at.col}`;
const isError = (c: CellModel): boolean => valueOf(c)?.kind === "error";
const once = (cells: readonly CellModel[]): CellModel[] => [...new Map(cells.map((c) => [cellKey(c), c])).values()];

/** "Pay!B2", "Pay!B2 and Pay!C2", "Pay!B2 and 6 more formulas". */
function named(lines: Lines, cells: readonly CellModel[], more: string): string {
  const [first, second, ...others] = cells.map((c) => lines.a1(c.at));
  if (first === undefined || second === undefined) return first ?? "";
  return others.length === 0 ? `${first} and ${second}` : `${first} and ${others.length + 1} more ${more}`;
}

/** What the formulas show: " and show 0"; nothing where they differ. */
function showing(model: WorkbookModel, cells: readonly CellModel[]): string {
  const shown = new Set(cells.map((c) => shownText(c, model).shown.trim()));
  const [one = ""] = shown;
  const verb = cells.length === 1 ? "shows" : "show";
  return shown.size > 1 ? "" : one === "" ? ` and ${verb} an empty cell` : ` and ${verb} ${one}`;
}

/** What several formulas look for and no longer find, in one line of cells. */
interface Lost {
  readonly first: Sought;
  readonly of: readonly Sought[];
  /** What the line calls it, and whether the save wrote that there or the label. */
  readonly word: string;
  readonly by: "line" | "label";
}

/** Why a formula that found what it looked for finds nothing since; null where the file does not show it. */
function lostBy(was: Lines, now: Lines, from: Sought, s: Sought, known: ReadonlySet<string>): Pick<Lost, "word" | "by"> | null {
  const [old, own] = [wordOf(from.value), wordOf(s.value)];
  // A formula that asks for another word than it did asks another thing.
  if (old !== own && s.key === null && !s.strict) return null;
  if (old !== own && (now.having(s.line, from.value, s.strict) ?? []).length > 0) return { word: old, by: "label" };
  const renamed = renamedIn(was, now, from, s);
  if (renamed === null) return null;
  // A criterion's 0 can be right: see above.
  const another = !known.has(`${laneOf(s.line)} ${renamed.word.toLowerCase()}`) && !ofStates(was, from, renamed.word);
  return s.strict || (renamed.all && another) ? { word: renamed.word, by: "line" } : null;
}

/** What the work's changes left formulas looking for in vain. */
function lostIn(was: Lines, now: Lines): Lost[] {
  const vain = now.sought.filter((s) => !isError(s.cell) && s.key?.formula == null && !now.finds(s));
  if (vain.length === 0) return [];
  // Known before the work: a label it wrote anew already looks for the new word, and makes no old one right.
  const known = new Set(was.sought.map((s) => `${laneOf(s.line)} ${wordOf(s.value).toLowerCase()}`));
  const had = was.sought.filter((s) => was.finds(s));
  const at = Map.groupBy(had, (s) => cellKey(s.cell));
  const by = new Map(had.map((s) => [`${s.line.sheet} ${s.line.left} ${wordOf(s.value)}`, s]));
  const lost = new Map<string, Lost>();
  for (const s of vain) {
    const same = at.get(cellKey(s.cell))?.find((x) => x.line.sheet === s.line.sheet && x.line.left === s.line.left && x.cell.formula?.relative === s.cell.formula?.relative);
    const from = same ?? by.get(`${s.line.sheet} ${s.line.left} ${wordOf(s.value)}`);
    const why = from === undefined ? null : lostBy(was, now, from, s, known);
    if (why === null) continue;
    const key = [lineKey(s.line), s.key === null, wordOf(s.value), why.word].join(" ");
    lost.set(key, { first: s, ...lost.get(key), ...why, of: [...(lost.get(key)?.of ?? []), s] });
  }
  return [...lost.values()];
}

function lostUntrue(now: Lines, { first, of, word, by }: Lost): Untrue {
  const [cells, own] = [once(of.map((s) => s.cell)), wordOf(first.value)];
  const keys = once(of.flatMap((s) => (s.key === null ? [] : [s.key])));
  const line = now.area(first.line);
  const one = cells.length === 1;
  const says = by === "line" ? `says "${word}" since this work` : `still says "${word}"`;
  const vain = `${one ? "it finds" : "they find"} nothing${showing(now.model, cells)}`;
  const formulas = named(now, cells, "formulas");
  const at = keys.length === 0 ? formulas : `${named(now, keys, "cells")} ("${own}")`;
  const seen =
    keys.length === 0
      ? `${one ? "its formula looks" : "they look"} for "${own}" in ${line}, which ${says}, so ${vain}`
      : `${formulas} ${one ? "looks" : "look"} for it in ${line}, which ${says}, so ${vain}`;
  const fix = by === "label" ? "Write one word in both" : `Write "${word}" ${keys.length === 0 ? `in the formula${one ? "" : "s"}` : "there"}, unless it means something else`;
  return { key: `sought ${at} ${word}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}

/** A value that is there and is not found for how it is written: the cell to put right, and the formulas that miss it. */
interface Stray {
  readonly cell: CellModel;
  readonly why: string;
  readonly of: readonly Sought[];
}

const AS_TEXT = "is a number held as text";
/** One in a table's header row, where a number is no heading. */
const HEADING = "heads a column of a table and so is text";

/** What puts right a value a formula misses, by what is wrong with it. */
const FIX: Readonly<Record<string, string>> = {
  [AS_TEXT]: "Write it there as a number",
  [HEADING]: 'Look for the text in the formula, the word in quotes or its cell with &"" behind it',
};
const heads = (model: WorkbookModel, { at }: CellModel): boolean =>
  model.sheets.some(
    (s) => s.key === at.sheet && s.tables.some((t) => t.header && t.range.top === at.row && t.range.left <= at.col && at.col <= t.range.right),
  );

/** What is wrong with a text beside the one it was meant to be; null where nothing is. */
function strayIn(text: string): string | null {
  if (/^[\s\u00a0]/u.test(text)) return "starts with a blank";
  if (/[\s\u00a0]$/u.test(text)) return "ends in a blank";
  if (text.includes("\u00a0")) return "holds a no-break space";
  return /\s{2}/u.test(text) ? "holds two blanks in a row" : null;
}

/** The cell that keeps a formula from finding what is there, and how; null where the value is nowhere. */
function strayOf(lines: Lines, s: Sought): Omit<Stray, "of"> | null {
  const [near] = lines.near(s.line, s.value);
  const held = near === undefined ? null : valueOf(near);
  if (near === undefined || (held?.kind !== "text" && held?.kind !== "number")) return null;
  const typed = (c: CellModel | null): c is CellModel => c !== null && c.formula === null;
  if (held.kind !== s.value.kind) {
    const cell = held.kind === "text" ? near : s.key;
    return s.strict && typed(cell) ? { cell, why: heads(lines.model, cell) ? HEADING : AS_TEXT } : null;
  }
  const cell = [near, s.key].find((c) => typed(c) && strayIn(wordOf(c === near ? held : s.value)) !== null);
  return cell == null ? null : { cell, why: strayIn(wordOf(cell === near ? held : s.value)) ?? "" };
}

function strays(lines: Lines): Stray[] {
  const by = new Map<string, Stray>();
  for (const s of lines.sought.filter((x) => !lines.finds(x))) {
    const found = strayOf(lines, s);
    if (found !== null) by.set(cellKey(found.cell), { ...found, of: [...(by.get(cellKey(found.cell))?.of ?? []), s] });
  }
  return [...by.values()];
}

/** What the formulas that miss it look for: "Pick!B4 looks for "Mar"". */
function missing(lines: Lines, { cell, why, of }: Stray): string {
  const cells = once(of.map((s) => s.cell));
  const [first] = of;
  const word = first === undefined ? "" : plain(wordOf(first.value));
  const sought = first?.key === cell ? "among the numbers" : why === AS_TEXT || why === HEADING ? "for the number" : `for "${word}"`;
  return `${named(lines, cells, "formulas")} ${cells.length === 1 ? "looks" : "look"} ${sought}`;
}
function strayAt(lines: Lines, { cell }: Stray): string {
  const v = valueOf(cell);
  return `${lines.a1(cell.at)} ("${v?.kind === "text" ? v.s : ""}")`;
}

function strayUntrue(lines: Lines, s: Stray): Untrue {
  const cells = once(s.of.map((x) => x.cell));
  const at = strayAt(lines, s);
  const seen = `it ${s.why}, and ${missing(lines, s)}, so ${cells.length === 1 ? "it finds" : "they find"} nothing${showing(lines.model, cells)}`;
  const fix = FIX[s.why] ?? "Write it there without that";
  return { key: `stray ${at}`, at, seen, fix, rank: 1, line: `${at}: ${seen}. ${fix}.` };
}

/** An open's line on the values a workbook's formulas miss for how they are written; null for none. */
export function strayLine(model: WorkbookModel): string | null {
  const lines = new Lines(model);
  const all = strays(lines).map((s) => `${strayAt(lines, s)} ${s.why}, and ${missing(lines, s)}`);
  if (all.length === 0) return null;
  const more = all.length - OPENED;
  const said = [...all.slice(0, OPENED), ...(more > 0 ? [`${more} more`] : [])].join("; ");
  return `Formulas that find nothing though the value is there: ${said}. Put right what the request covers; name the rest in your reply.`;
}

/** The findings, and the cells whose word they name, as "Pay!B2". */
export interface SoughtUntrue {
  readonly untrue: readonly Untrue[];
  readonly told: ReadonlySet<string>;
  /** The new names a drop-down does not offer yet, each with its column. */
  readonly names: readonly NewName[];
}

/** What the work left formulas looking for in vain, and what those it wrote miss, from the workbook as found and as it is. */
export function soughtUntrue(before: WorkbookModel, after: WorkbookModel): SoughtUntrue {
  const [was, now] = [new Lines(before), new Lines(after)];
  const stood = new Set(strays(was).map((s) => strayAt(was, s)));
  const missed = strays(now).filter((s) => !stood.has(strayAt(now, s)));
  const lost = lostIn(was, now);
  const rules = rulesUntrue(was, now);
  return {
    names: rules.names,
    untrue: [...lost.map((l) => lostUntrue(now, l)), ...rules.untrue, ...missed.map((s) => strayUntrue(now, s))],
    told: new Set(lost.flatMap((l) => l.of.map((s) => now.a1((s.key ?? s.cell).at)))),
  };
}
