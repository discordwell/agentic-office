// The cells of a workbook that may be a key to the colours of a list's states (contracts/states/keys.ts): runs of
// coloured cells along a row or down a column, on the list's sheet or on another. A state is a cell's own words ("Late:
// act today"), what it says of them ("Red: late") or the words in the plain cell after it. The rows of a long list are
// none. Read once for a workbook.
import { keysAmong, keyMeaning, keyText, wordOf, type KeyCell } from "@agentic-office/contracts/states";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { Block } from "./blocks.ts";
import type { SheetLayout } from "./sheet.ts";
import { dressOf, type Dress } from "./state-dress.ts";
import { shownText } from "./text.ts";

/** A block of more rows is a list, no key; a sheet of more cells than this is not read for loose ones. */
const [ROWS, CELLS] = [200, 100_000];

export interface KeyAt {
  readonly sheet: SheetModel;
  readonly row: number;
  readonly col: number;
  readonly words: string;
  readonly dress: Dress;
}
type Key = KeyCell<KeyAt>;

const READ = new WeakMap<WorkbookModel, readonly (readonly Key[])[]>();

const within = (b: Block, row: number, col: number): boolean =>
  row >= b.top && row <= b.bottom && col >= b.left && col <= b.right;
const long = (b: Block): boolean => b.data.last - b.data.first >= ROWS;

type Read = (model: WorkbookModel, sheet: SheetModel, c: CellModel) => string;
/** The ways a coloured cell of a key names its state. */
const READS: readonly Read[] = [
  (model, _, c) => keyText(shownText(c, model)),
  (model, _, c) => keyMeaning(shownText(c, model)),
  (model, sheet, { at: { row, col } }) => {
    const next = sheet.cells.get(row, col + 1);
    return next === undefined || dressOf(model, sheet, row, col + 1).fill !== null ? "" : keyText(shownText(next, model));
  },
];

function keyAt(model: WorkbookModel, sheet: SheetModel, c: CellModel, dress: Dress, read: Read): Key[] {
  const { row, col } = c.at;
  const words = read(model, sheet, c).trim();
  if (words === "") return [];
  const cell = { word: wordOf(words), fill: dress.fill ?? "", ink: dress.color ?? "", words: "" };
  return [{ cell, at: { sheet, row, col, words, dress } }];
}

/** Runs of the keys that stand one after another along rows (`down` false) or down columns. */
function runs(keys: readonly Key[], down: boolean): Key[][] {
  const [line, place] = down ? (["col", "row"] as const) : (["row", "col"] as const);
  const out: Key[][] = [];
  for (const k of keys.toSorted((a, b) => a.at[line] - b.at[line] || a.at[place] - b.at[place])) {
    const last = out.at(-1);
    const before = last?.at(-1);
    if (before?.at[line] === k.at[line] && before.at[place] === k.at[place] - 1) last?.push(k);
    else out.push([k]);
  }
  return out;
}

function sheetKeys(model: WorkbookModel, sheet: SheetModel, base: SheetLayout): Key[][] {
  if (sheet.cells.count > CELLS) return [];
  const lists = base.blocks.filter(long);
  const cells = sheet.cells
    .rowNumbers()
    .flatMap((row) => sheet.cells.row(row).filter((c) => !lists.some((b) => within(b, row, c.at.col))))
    .map((c) => [c, dressOf(model, sheet, c.at.row, c.at.col)] as const)
    .filter(([, { fill, color }]) => fill !== null || color !== null);
  return READS.flatMap((read) => {
    const keys = cells.flatMap(([c, dress]) => keyAt(model, sheet, c, dress, read));
    return [...runs(keys, true), ...runs(keys, false)];
  });
}

function keysOf(model: WorkbookModel, layouts: readonly SheetLayout[]): readonly (readonly Key[])[] {
  const known = READ.get(model);
  if (known !== undefined) return known;
  const keys = keysAmong(
    layouts.flatMap((base) => {
      const sheet = model.sheets.find((s) => s.name === base.name);
      return sheet === undefined ? [] : sheetKeys(model, sheet, base);
    }),
  );
  READ.set(model, keys);
  return keys;
}

/** The keys that no cell of columns `cols` of `block`, on `sheet`, is of. */
export const keysBeside = (
  model: WorkbookModel,
  layouts: readonly SheetLayout[],
  sheet: SheetModel,
  block: Block,
  cols: ReadonlySet<number>,
): (readonly Key[])[] =>
  keysOf(model, layouts).filter(
    (g) => !g.some(({ at }) => at.sheet === sheet && within(block, at.row, at.col) && cols.has(at.col - block.left)),
  );
