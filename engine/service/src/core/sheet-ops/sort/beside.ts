// What a sheet keeps beside its cells for one of the rows a sort moves: a note, its box and its thread, a link, and the
// order a filter's arrow shows. Notes and links go with their row; the arrow shows the new order.
import { columnLetters, type PartName, type SortRows } from "@agentic-office/types";
import { areaOfText, areaText, attrAt, attrRemoval, attrSplice, tokensOf } from "../../refs/sheet-xml.ts";
import { descendantsNamed, keptOn, partSource } from "../../refs/parts/xml.ts";
import { boxField, noteShapes } from "../../refs/parts/note-shapes.ts";
import type { PartEdit } from "../../opc/index.ts";
import { elementRange, spliceXml, tagName, type XmlSplice, type XmlTokens } from "../../xml/index.ts";
import type { SheetDraft } from "../types.ts";
import type { Box } from "./box.ts";

type To = (row: number) => number;

const inBox = (box: Box, row: number, col: number): boolean =>
  row >= box.top && row <= box.bottom && col >= box.left && col <= box.right;

/** Each note's and each thread's cell, moved with its row. */
function refSplices(t: XmlTokens, tag: string, box: Box, to: To): XmlSplice[] {
  return descendantsNamed(t, tag).flatMap((el) => {
    const at = areaOfText(attrAt(t, el, "ref")?.value ?? "");
    if (at === null || !inBox(box, at.top, at.left)) return [];
    const row = to(at.top);
    return row === at.top ? [] : [attrSplice(t, el, "ref", areaText({ ...at, top: row, bottom: row }))];
  });
}

/** Each note's box, moved by as many rows as its cell; VML counts rows and columns from 0. */
function shapeSplices(text: string, box: Box, to: To): XmlSplice[] {
  return noteShapes(text).flatMap((shape) => {
    const [row, col] = [boxField(shape, "Row"), boxField(shape, "Column")];
    const [r, c] = [Number(row?.value.trim()), Number(col?.value.trim())];
    if (row === null || !Number.isInteger(r) || !Number.isInteger(c) || !inBox(box, r + 1, c + 1)) return [];
    const by = to(r + 1) - (r + 1);
    if (by === 0) return [];
    const out: XmlSplice[] = [{ from: row.from, to: row.to, text: String(r + by) }];
    const anchor = boxField(shape, "Anchor");
    const v = anchor?.value.split(",").map((s) => Number(s.trim())) ?? [];
    if (anchor !== null && v.length === 8 && v.every(Number.isInteger)) {
      const [top, bottom] = [Math.max(0, (v[2] ?? 0) + by), Math.max(1, (v[6] ?? 0) + by)];
      const moved = v.map((n, k) => (k === 2 ? top : k === 6 ? bottom : n));
      out.push({ from: anchor.from, to: anchor.to, text: moved.join(", ") });
    }
    return out;
  });
}

/** Each link of one row moved with it; one over some of the rows, as one for each. */
function linkSplices(t: XmlTokens, box: Box, to: To): XmlSplice[] {
  return descendantsNamed(t, "hyperlink").flatMap((el) => {
    const at = areaOfText(attrAt(t, el, "ref")?.value ?? "");
    if (at === null || at.left > box.right || at.right < box.left) return [];
    if (at.bottom < box.top || at.top > box.bottom || (at.top <= box.top && at.bottom >= box.bottom)) return [];
    const { from, to: end } = elementRange(t, el);
    const uid = attrRemoval(t, el, "xr:uid");
    const rows = Array.from({ length: at.bottom - at.top + 1 }, (_, k) => at.top + k);
    const text = rows.map((r, k) => {
      const row = r < box.top || r > box.bottom ? r : to(r);
      const ref = attrSplice(t, el, "ref", areaText({ ...at, top: row, bottom: row }));
      return spliceXml(
        t.source.slice(from, end),
        [ref, ...(k > 0 && uid !== null ? [uid] : [])].map((s) => ({ ...s, from: s.from - from, to: s.to - from })),
      );
    });
    return [{ from, to: end, text: text.join("") }];
  });
}

/** The order the sheet or a table says its rows are in, over the sorted ones, set to the new one. */
function orderSplices(t: XmlTokens, op: SortRows, box: Box): XmlSplice[] {
  return descendantsNamed(t, "sortState").flatMap((el) => {
    const at = areaOfText(attrAt(t, el, "ref")?.value ?? "");
    if (at === null || at.top > box.bottom || at.bottom < box.top || at.left > box.right || at.right < box.left) return [];
    // Rows in an order of nobody's columns: the arrow would show one they are not in.
    if (op.by.length === 0) return [{ ...elementRange(t, el), text: "" }];
    const p = tagName(t, el).slice(0, -"sortState".length);
    const area = areaText({ top: box.top, bottom: box.bottom, left: box.left, right: box.right });
    const by = op.by.map((k) => {
      const col = columnLetters(k.col);
      return `<${p}sortCondition${k.descending ? ` descending="1"` : ""} ref="${col}${box.top}:${col}${box.bottom}"/>`;
    });
    const { from, to } = elementRange(t, el);
    return [{ from, to, text: `<${p}sortState ref="${area}">${by.join("")}</${p}sortState>` }];
  });
}

/** The splices of the sheet's own part, beside its rows. */
export const sheetSplices = (t: XmlTokens, op: SortRows, box: Box, to: To): XmlSplice[] => [
  ...linkSplices(t, box, to),
  ...orderSplices(t, op, box),
];

/** The comments and links of the cells in a box, each on the row that its own goes to: the parts that change by it. */
export function carriedBeside(book: SheetDraft, box: Box, to: To): PartEdit[] {
  const { sheet, top, bottom, left, right } = box;
  if (sheet.part === null) return [];
  const op: SortRows = { op: "sort_rows", sheet: sheet.key, rows: [top, bottom], cols: [left, right], by: [] };
  const t = tokensOf(book.doc, sheet.part);
  const own = sheetSplices(t, op, box, to);
  return [...(own.length === 0 ? [] : [{ part: sheet.part, text: spliceXml(t.source, own) }]), ...besideEdits(book, op, box, to)];
}

/** The parts beside the sheet's that follow: its notes, their boxes and threads, and its tables' order. */
export function besideEdits(book: SheetDraft, op: SortRows, box: Box, to: To): PartEdit[] {
  const out: PartEdit[] = [];
  const add = (part: PartName, text: string, splices: readonly XmlSplice[]): void => {
    if (splices.length > 0) out.push({ part, text: spliceXml(text, splices) });
  };
  for (const [kind, tag] of [["comments", "comment"], ["threaded_comments", "threadedComment"]] as const)
    for (const p of keptOn(book.model, box.sheet.key, [kind])) {
      const t = tokensOf(book.doc, p.part);
      add(p.part, t.source, refSplices(t, tag, box, to));
    }
  for (const p of keptOn(book.model, box.sheet.key, ["vml"])) {
    const text = partSource(book.doc, p.part);
    add(p.part, text, shapeSplices(text, box, to));
  }
  for (const { part } of box.sheet.tables) {
    const t = tokensOf(book.doc, part);
    add(part, t.source, orderSplices(t, op, box));
  }
  return out;
}
