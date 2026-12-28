// What a sheet the save made as a copy still says of the first, as the saved file holds it: its texts, page header,
// footer and chart titles that name the first sheet or its month, its typed dates and notes that are the first
// sheet's still, and that it lacks what the save wrote on the first.
import { marksOf, marksText } from "@agentic-office/service/core/sheet-write";
import { figuresOf, rangesOf } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { isCopy, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { formatA1 } from "@agentic-office/types";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

const MONTHS = "January February March April May June July August September October November December".split(" ");
const escaped = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const word = (s: string, flags: string): RegExp =>
  new RegExp(String.raw`(?<![\p{L}\p{N}])(?:${s})(?![\p{L}\p{N}])`, flags);

/** Whether a text names the sheet, or the month its name holds, written whole or by its first three letters. */
function namesSheet(name: string): (text: string) => boolean {
  const month = MONTHS.find((m) => word(`${m}|${m.slice(0, 3)}`, "u").test(name));
  const tests = [
    word(`${escaped(name)}|${escaped(name.toUpperCase())}`, "u"),
    ...(month === undefined ? [] : [word(`${month}|${month.slice(0, 3)}`, "u")]),
  ];
  return (text) => tests.some((t) => t.test(text));
}

const textOf = (c: CellModel): string | null =>
  c.formula !== null
    ? [...c.formula.stored?.matchAll(/"[^"]*"/gu) ?? []].map((m) => m[0]).join(" ")
    : c.input.kind === "text"
      ? c.input.s
      : null;

const SHOWN = 40;
const LISTED = 8;
const short = (s: string): string => (s.length > SHOWN ? `${s.slice(0, SHOWN - 1)}…` : s);
const listed = (xs: readonly string[]): string =>
  xs.length > LISTED ? `${xs.slice(0, LISTED).join(", ")} and ${xs.length - LISTED} more` : xs.join(", ");

const cellsIn = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]);

/** `wrote`: the cells of the copy the save's own lines wrote, whose words are the agent's. */
function sayingLines(
  after: WorkbookLayout,
  copy: SheetModel,
  first: string,
  wrote: ReadonlySet<string>,
): string[] {
  const names = namesSheet(first);
  const cells = cellsIn(copy).flatMap((c) => {
    const text = textOf(c);
    const at = formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, null);
    if (text === null || !names(text) || wrote.has(at)) return [];
    return [`${at} ${c.formula === null ? `"${short(text)}"` : `=${short(c.formula.stored ?? "")}`}`];
  });
  const marks = marksText(marksOf(after.doc, copy) ?? "");
  const titles = copy.charts.flatMap((c) =>
    c.title !== null && names(c.title) ? [`chart ${c.n}'s title "${short(c.title)}"`] : [],
  );
  const all = [...cells, ...(names(marks) ? [`its page header or footer "${short(marks)}"`] : []), ...titles];
  return all.length === 0 ? [] : [`${copy.name} still says ${first} in ${listed(all)}`];
}

function dateLines(after: WorkbookLayout, copy: SheetModel, first: SheetModel): string[] {
  const same = figuresOf(copy, after.model).dates.filter((at) => {
    const [a, b] = [copy, first].map((s) => s.cells.get(at.row, at.col)?.input);
    return a?.kind === "number" && b?.kind === "number" && a.n === b.n;
  });
  return same.length === 0
    ? []
    : [`${copy.name}'s typed dates are still ${first.name}'s: ${listed(rangesOf(same))}`];
}

/** The notes the copy took over that say what they said on the first sheet. */
function noteLines(copy: SheetModel, first: SheetModel): string[] {
  const same = copy.notes.filter((n) =>
    first.notes.some((x) => x.at.row === n.at.row && x.at.col === n.at.col && x.text === n.text),
  );
  const said = same.map((n) => `${rangesOf([n.at]).join("")} "${short(n.text)}"`);
  return same.length === 0 ? [] : [`${copy.name}'s notes are still ${first.name}'s: ${listed(said)}`];
}

/** `named` gives the name a sheet has now, which a rename in the same save changed. */
export function copiesSaid(
  after: WorkbookLayout,
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  const sheet = (name: string): SheetModel | undefined =>
    after.model.sheets.find((s) => s.name === named(name));
  const copies = written.filter(isCopy);
  /** The sheet a copy was made of, and the one that was itself made of in this save. */
  const firsts = (name: string): string[] => {
    const of = copies.find((e) => e.item.add === name)?.like.of;
    return of === undefined ? [] : [of, ...firsts(of)];
  };
  return copies.flatMap((e) => {
    const [copy, first] = [sheet(e.item.add ?? ""), sheet(e.like.of)];
    if (copy === undefined || first === undefined) return [];
    const own = new Set(written.flatMap((x) => (x.kind === "set" && x.sheet === e.item.add ? [x.at] : [])));
    const said = firsts(e.item.add ?? "").flatMap((of) => sayingLines(after, copy, named(of), own));
    const wrote = written.some((x) => "sheet" in x && x.sheet === e.like.of);
    return [
      ...(wrote
        ? [`${copy.name} holds ${first.name} as it was before this save: the lines written on ${first.name} are not on ${copy.name}`]
        : []),
      ...said,
      ...dateLines(after, copy, first),
      ...noteLines(copy, first),
    ];
  });
}
