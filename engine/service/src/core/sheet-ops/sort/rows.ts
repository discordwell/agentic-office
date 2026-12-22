// The sorted rows' XML: each <row> of the box written anew with the cells its new content brings, every cell's own
// element carried over with its address, its look and its formula changed and all else in it kept. Cells beside the box
// stay in their rows. A row's height and its own look go with it where nothing stands beside the box.
import { columnLetters, type XfIndex } from "@agentic-office/types";
import type { CellModel } from "../../sml/index.ts";
import { newCell } from "../../sheet-write/index.ts";
import {
  attrAt,
  attrSplice,
  rowsOf,
  sheetDataOf,
  textOf,
  textSplice,
  type CellEl,
  type RowEl,
} from "../../refs/sheet-xml.ts";
import { elementRange, spliceXml, tagName, type XmlSplice, type XmlTokens } from "../../xml/index.ts";
import type { Box } from "./box.ts";

export interface Moves {
  /** The row whose cells come to `row`. */
  readonly from: (row: number) => number;
  readonly stays: (col: number) => boolean;
  /** The look of the cell that comes to `row` in a column. */
  readonly look: (row: number, col: number) => XfIndex;
  readonly formula: (c: CellModel) => string;
  /** Whether the rows' heights go with them. */
  readonly heights: boolean;
}

const HEAD = /^<((?:[\w.-]+:)?)row\b([^>]*?)\/?>/u;
const ATTR = /\s+([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')/gu;

/** The cell's element at its new place, with the look and, where it moves, the formula it has there. */
function placed(t: XmlTokens, el: CellEl, at: { row: number; col: number }, xf: XfIndex, formula: string | null): string {
  const { from, to } = elementRange(t, el.el);
  const address = `${columnLetters(at.col)}${at.row}`;
  const splices: XmlSplice[] = [attrSplice(t, el.el, "r", address)];
  const s = attrAt(t, el.el, "s");
  if (String(xf) !== (s?.value ?? "0")) splices.push(attrSplice(t, el.el, "s", String(xf)));
  if (formula !== null && el.f !== undefined) {
    const text = textOf(t, el.f);
    if (text !== null && text.text !== formula) splices.push(textSplice(text, formula));
    if (attrAt(t, el.f, "ref") !== null) splices.push(attrSplice(t, el.f, "ref", address));
  }
  return spliceXml(
    t.source.slice(from, to),
    splices.map((x) => ({ ...x, from: x.from - from, to: x.to - from })),
  );
}

/** The row's start tag for `row`, with the height and the look of the row `own`. */
function startTag(t: XmlTokens, own: RowEl | undefined, row: number, prefix: string): { text: string; bare: boolean } {
  const head = own === undefined ? null : HEAD.exec(t.source.slice(elementRange(t, own.el).from, elementRange(t, own.el).to));
  const attrs = [...(head?.[2] ?? "").matchAll(ATTR)].filter(([, name]) => name !== "r" && name !== "spans");
  return { text: `<${prefix}row r="${row}"${attrs.map(([a]) => a).join("")}`, bare: attrs.length === 0 };
}

/** The splice that puts the box's rows in their new order. */
export function sortedRowsSplice(t: XmlTokens, box: Box, moves: Moves): XmlSplice {
  const inBox = rowsOf(t, sheetDataOf(t)).filter((r) => r.row >= box.top && r.row <= box.bottom);
  const [first, last] = [inBox[0], inBox.at(-1)];
  if (first === undefined || last === undefined) throw new RangeError("the rows to sort hold no cell");
  const tag = tagName(t, first.el);
  const prefix = tag.slice(0, tag.length - "row".length);
  const byRow = new Map(inBox.map((r) => [r.row, r]));
  const within = (col: number): boolean => col >= box.left && col <= box.right;
  const slot = (): never => {
    throw new RangeError("a moved cell keeps its text");
  };
  const out: string[] = [];
  for (const row of box.rows) {
    const [here, source] = [byRow.get(row), byRow.get(moves.from(row))];
    const cells: { col: number; text: string }[] = [];
    for (const c of here?.cells ?? [])
      if (!within(c.col)) cells.push({ col: c.col, text: t.source.slice(...bounds(t, c.el)) });
      else if (moves.stays(c.col)) cells.push({ col: c.col, text: placed(t, c, { row, col: c.col }, moves.look(row, c.col), null) });
    for (const c of source?.cells ?? []) {
      if (!within(c.col)) continue;
      const look = moves.look(row, c.col);
      const model = box.sheet.cells.get(c.row, c.col);
      if (!moves.stays(c.col))
        cells.push({ col: c.col, text: placed(t, c, { row, col: c.col }, look, model?.formula == null ? null : moves.formula(model)) });
      else if (here?.cells.some((x) => x.col === c.col) !== true)
        cells.push({ col: c.col, text: newCell({ sheet: box.sheet.key, row, col: c.col }, look, { kind: "empty" }, prefix, slot) });
    }
    const start = startTag(t, moves.heights ? source : here, row, prefix);
    const inner = cells.toSorted((a, b) => a.col - b.col).map((c) => c.text).join("");
    if (inner !== "") out.push(`${start.text}>${inner}</${prefix}row>`);
    else if (!start.bare) out.push(`${start.text}/>`);
  }
  return { from: elementRange(t, first.el).from, to: elementRange(t, last.el).to, text: out.join("") };
}

const bounds = (t: XmlTokens, el: number): [number, number] => {
  const r = elementRange(t, el);
  return [r.from, r.to];
};
