// What the words about a cell say of the figures it is worked out from, for finders that weigh a range against its list:
// "First ten", "May to August" and "2031" are called what they are on purpose.
import type { CellAt } from "@agentic-office/types";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";

/** Rows from a cell up to the heading over it, at most. */
const UP = 200;
const wordsIn = (c: CellModel | undefined): string => (c?.input.kind === "text" && c.formula === null ? c.input.s.trim() : "");
/** The nearest words left of a cell in its row, or "". */
export const wordsBeside = (s: SheetModel, { row, col }: Pick<CellAt, "row" | "col">): string =>
  s.cells.row(row).filter((c) => c.at.col < col).map(wordsIn).findLast((t) => t !== "") ?? "";
/** The nearest words over a cell in its column, or "". */
export function wordsOver(s: SheetModel, { row, col }: Pick<CellAt, "row" | "col">): string {
  for (let r = row - 1; r > Math.max(0, row - UP); r--) if (wordsIn(s.cells.get(r, col)) !== "") return wordsIn(s.cells.get(r, col));
  return "";
}

const PART = /(?<!\p{L})(?:first|last|top|best|half|quarter|erste[nr]?|letzte[nr]?|quartal|halbjahr|premi[eè]re?s?|derni[eè]re?s?)(?!\p{L})|\p{L} (?:to|bis|à) \p{L}/iu;
/** Whether a label is of some of a list's rows or months alone: "First ten", "Last half", "May to August". */
export const saysPart = (label: string): boolean => PART.test(label);

const ENDS = /(?<!\p{L})(?:opening|closing|start|end|first|last|and|anfang|ende|und|début|fin|et)(?!\p{L})/iu;
/** Whether a label is of two figures: "Average of opening and closing stock", "Mean of January and December". */
export const saysEnds = (label: string): boolean => ENDS.test(label);

const YEAR = /(?<!\d)(?:19|20)\d\d(?!\d)/gu;
/** The years that words name: "Takings 2031", "2030/2031". */
export const yearsSaid = (label: string): number[] => [...label.matchAll(YEAR)].map(([y]) => Number(y));
const [DAY, EPOCH] = [86_400_000, Date.UTC(1899, 11, 30)];
/** The years that a row's days lie in and its words name. */
export const yearsOf = (model: WorkbookModel, s: SheetModel, row: number): number[] =>
  s.cells.row(row).flatMap((c) => {
    if (c.input.kind !== "number" || c.formula !== null) return yearsSaid(wordsIn(c));
    return model.date1904 || formatKind(model.styles.xf(c.xf)?.code ?? "General") !== "date" ? [] : [new Date(EPOCH + c.input.n * DAY).getUTCFullYear()];
  });
