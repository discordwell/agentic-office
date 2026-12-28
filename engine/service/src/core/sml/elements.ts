// A cell's <c> element as its sheet's part has it, and the part with other elements in place of some: only the pieces of
// its rows that hold them are written anew.
import type { OpenDocument } from "@agentic-office/contracts";
import { packagePart, type LazyXml, type PartEdit } from "../opc/index.ts";
import { childElements, tagName, tokenAt } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { boundRound, TextPiece, type Pieced } from "../xml/pieces.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import type { CellAt, PartName } from "@agentic-office/types";
import type { SheetModel } from "./model.ts";

/** The part of a sheet that was read of the document, which has its rows in pieces, those of `sheet.cells`. */
export function sheetXml(doc: OpenDocument, sheet: Pick<SheetModel, "name" | "part">): { readonly part: PartName; readonly xml: LazyXml; readonly pieced: Pieced } {
  const xml = sheet.part === null ? undefined : (packagePart(doc, sheet.part)?.xml as LazyXml | null | undefined);
  const pieced = xml?.pieced;
  if (sheet.part === null || xml == null || pieced == null) throw new RangeError(`the part of ${sheet.name} has no <sheetData>`);
  return { part: sheet.part, xml, pieced };
}

/** The cell's element; undefined for one the part does not hold. */
export function elementOf(doc: OpenDocument, sheet: SheetModel, at: Pick<CellAt, "row" | "col">): string | undefined {
  const where = sheet.cells.where(at.row, at.col);
  if (where === undefined) return undefined;
  const p = sheetXml(doc, sheet).pieced.pieces[where.piece];
  return p?.source.slice(p.from + where.from, p.from + where.to);
}

/** The cell's element as in a part of its own, where the prefixes are bound as round it; undefined for one the part does not hold. */
export function elementAlone(doc: OpenDocument, sheet: SheetModel, at: Pick<CellAt, "row" | "col">): { readonly t: XmlTokens; readonly el: number } | undefined {
  const text = elementOf(doc, sheet, at);
  if (text === undefined) return undefined;
  const { xml, pieced } = sheetXml(doc, sheet);
  const round = xml.round.tokens;
  const name = tagName(round, round.root);
  const bound = [...boundRound(round, tokenAt(round, pieced.head.length - 1))].map(([p, uri]) => ` ${p === "" ? "xmlns" : `xmlns:${p}`}="${escapeAttribute(uri, '"')}"`);
  const read = tokenizeXml(`<${name}${bound.join("")}>${text}</${name}>`);
  const el = read.ok ? childElements(read.tokens, read.tokens.root)[0] : undefined;
  return read.ok && el !== undefined ? { t: read.tokens, el } : undefined;
}

/** The pieces with these splices made in them, by the piece's place: whole elements in place of others or between them, or an attribute's value. */
export const splicedPieces = (pieces: readonly TextPiece[], by: ReadonlyMap<number, readonly XmlSplice[]>): TextPiece[] =>
  pieces.map((p, k) => {
    const own = by.get(k);
    if (own === undefined) return p;
    const text = spliceXml(p.text, own);
    return new TextPiece(text, 0, text.length, p, own.map((s) => s.text));
  });

/** Splices filed by the piece they are in. */
export class PieceSplices {
  readonly by: Map<number, XmlSplice[]> = new Map();

  add(piece: number, splices: readonly XmlSplice[]): void {
    const had = this.by.get(piece);
    if (had === undefined) this.by.set(piece, [...splices]);
    else for (const s of splices) had.push(s);
  }
}

/** The sheet's part with a new text for the element of each of these cells; null for none. */
export function withElements(
  doc: OpenDocument,
  sheet: SheetModel,
  cells: Iterable<{ readonly at: Pick<CellAt, "row" | "col">; readonly text: (element: string) => string }>,
): PartEdit | null {
  const splices = new PieceSplices();
  for (const { at, text } of cells) {
    const where = sheet.cells.where(at.row, at.col);
    const element = elementOf(doc, sheet, at);
    if (where === undefined || element === undefined) continue;
    splices.add(where.piece, [{ from: where.from, to: where.to, text: text(element) }]);
  }
  if (splices.by.size === 0) return null;
  const { part, pieced } = sheetXml(doc, sheet);
  return { part, pieced: { ...pieced, pieces: splicedPieces(pieced.pieces, splices.by) } };
}
