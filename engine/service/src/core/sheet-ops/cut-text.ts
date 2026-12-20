// Text Excel cuts off: a cell the batch wrote or recalculated whose text does not wrap and is wider than the cells it
// shows in. A merged block clips its text at its edge; a lone cell's text stops at a neighbour that holds something,
// after the layout widened its column as far as it widens one. The receipt says about how many of the characters
// show, so the model can wrap it or shorten it; the write stands.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { valueOf } from "../regions/grid.ts";
import { shownText } from "../regions/shown.ts";
import {
  cellNeed,
  columnWidth,
  cutOf,
  fontScale,
  PADDING,
  textWidth,
} from "../regions/widths.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { addressAt } from "./context.ts";

/** The most cut texts a receipt names one by one. */
const MOST = 3;

type Cut = Extract<SheetReceiptNote, { note: "text_cut" }>;

function cutAt(model: WorkbookModel, sheet: SheetModel, at: CellAt): Cut | null {
  const c = sheet.cells.get(at.row, at.col);
  const cls = c === undefined ? undefined : model.styles.classOf(c.xf);
  if (c === undefined || valueOf(c)?.kind !== "text" || cls?.align.wrap === true) return null;
  if (sheet.rows.get(at.row)?.hidden === true) return null;
  const m = sheet.merges.find((x) => x.top === at.row && x.left === at.col && x.right > x.left);
  const cut = m === undefined ? cutOf(model, sheet, c) : null;
  if (m === undefined && cut === null) return null;
  const right = m?.right ?? at.col;
  // A lone cell's text shows over the empty cells it runs into as well as its own.
  let width = cut === null ? 0 : (cellNeed(model, sheet, c)?.need ?? cut.need) - cut.need;
  for (let col = at.col; col <= right; col++) width += columnWidth(sheet, col);
  const text = shownText(c, model).shown;
  const need = textWidth(text) * fontScale(model, c.xf) + PADDING;
  if (need <= width) return null;
  const within = { top: at.row, left: at.col, bottom: m?.bottom ?? at.row, right };
  return {
    note: "text_cut",
    at: addressAt(model, at),
    within: formatA1(within, null),
    shows: Math.floor((text.length * Math.max(0, width - PADDING)) / (need - PADDING)),
    of: text.length,
  };
}

/** A note for each shown cell whose text Excel cuts off, the first MOST of them. */
export function cutTexts(model: WorkbookModel, shown: readonly CellAt[]): SheetReceiptNote[] {
  const out: Cut[] = [];
  for (const at of shown) {
    const sheet = model.sheets.find((s) => s.key === at.sheet);
    const note = sheet === undefined ? null : cutAt(model, sheet, at);
    if (note !== null && !out.some((n) => n.at === note.at)) out.push(note);
    if (out.length === MOST) break;
  }
  return out;
}
