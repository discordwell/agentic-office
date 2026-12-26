// A sheet put into a workbook from another one whose figures show in other number formats than there: shares as whole
// numbers, days as sums of money. A look is named by its number in its own workbook, so a script that copies the number
// (openpyxl's `_style`) gives the cell whatever look bears that number here; and one that copies the values alone leaves
// a share as 0.125. Told where a day, a time or a percentage is shown as something else, or something else as one of
// them; other kinds of format that changed, as a number into a price, are named beside those.
import { formatA1 } from "@agentic-office/types";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { heldAt, heldIn, sheetsNow, type BookRead } from "./book-things.ts";
import { cut, listed, some, type Finding } from "./things.ts";

/** The cells two sheets hold alike, and the share of the first's that they are, from which on the second is the first. */
const LEAST = 8;
const MOST = 0.8;
/** Cells whose kind of figure changed, from which on it is told, and the formats and ranges that are named. */
const CHANGED = 2;
const FORMATS = 3;

const filled = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => heldIn(c) !== ""));
const codeOf = (m: WorkbookModel, c: CellModel): string => m.styles.xf(c.xf)?.code ?? "General";
/** Whether a cell's words are a figure: a number, or a formula, whose value a script leaves out. */
const isFigure = (c: CellModel): boolean => c.formula !== null || c.input.kind === "number";

const OWN: ReadonlySet<string> = new Set(["date", "time", "percent"]);
/** Whether a figure shown by the first code is another kind of thing by the second; a share may be given its % sign. */
function turns(was: string, now: string): boolean {
  const [a, b] = [formatKind(was), formatKind(now)];
  if (a === b || a === "text" || b === "text") return false;
  return OWN.has(a) || (OWN.has(b) && b !== "percent") || b === "other";
}

const inAreas = (cells: readonly CellModel[]): string => some(areasOf(cells.map((c) => c.at)).map((a) => formatA1(a, null)));

/** `from`: a workbook that lay there, called `name`; `others`: those that `now` was made from but for it, whose sheets are theirs. */
export function borrowedLooks(from: BookRead, now: BookRead, others: readonly BookRead[], name: string): Finding[] {
  const mine = new Set(others.flatMap((o) => [...sheetsNow(o.model, now.model).values()].map((s) => s.name)));
  return [...sheetsNow(from.model, now.model)].flatMap(([s, to]): Finding[] => {
    if (mine.has(to.name)) return [];
    const cells = filled(s);
    const same = cells.filter((c) => heldAt(to, c) === heldIn(c));
    if (same.length < LEAST || same.length < MOST * cells.length) return [];
    const changed = same.flatMap((c) => {
      const here = to.cells.get(c.at.row, c.at.col);
      if (here === undefined || !isFigure(c)) return [];
      const [was, is] = [codeOf(from.model, c), codeOf(now.model, here)];
      return was === is ? [] : [{ here, was, is }];
    });
    const turned = changed.filter((o) => turns(o.was, o.is));
    const others = changed.filter((o) => formatKind(o.was) !== formatKind(o.is));
    if (turned.length < CHANGED) return [];
    const by = [...Map.groupBy([...turned, ...others], (o) => `${o.is} ${o.was}`).values()].map((all) => [...new Set(all)]);
    const said = by.slice(0, FORMATS).flatMap((all) => all.slice(0, 1).map(({ was, is }) => `${inAreas(all.map((o) => o.here))} in \`${is}\` for \`${was}\``));
    const more = by.length - said.length;
    return [
      {
        key: `borrowed looks ${to.name}`,
        at: `sheet "${cut(to.name)}"`,
        seen: `figures that came from "${name}" show in other number formats than there: ${listed([...said, ...(more > 0 ? [`${more} more`] : [])])}`,
        fix: "Give each cell the format it has there (openpyxl: copy number_format, font, fill, border and alignment one by one, as a `_style` names a look by its number in its own workbook)",
        rank: turned.some((o) => formatKind(o.is) !== "general") ? 0 : 1,
      },
    ];
  });
}
