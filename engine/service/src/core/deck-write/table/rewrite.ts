// A table's grid written back into its frame: the a:tbl's grid and rows as the batch left them, its own a:tblPr and
// extensions kept as written, and the frame's p:xfrm extent set to the sum of the columns and rows, and its offset
// to a new left edge when one is given, as one replacement of the whole p:graphicFrame.
import type { PieceModel } from "../../pml/index.ts";
import { A, descendants, kid, P } from "../../pml/xml.ts";
import { elementRange, tokenText } from "../../xml/access.ts";
import { spliceXml } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { Grid } from "./grid.ts";

/** A table piece of the draft and the grid a batch made of it, with the slide's tokens and DrawingML prefix. */
export interface Grown {
  readonly t: XmlTokens;
  readonly a: string;
  readonly piece: PieceModel;
  readonly grid: Grid;
  /** Its first row marked as the header row, or unmarked; null or absent: a:tblPr as written. */
  readonly header?: boolean | null;
}

/** a:tblPr with its firstRow flag set or dropped, its other flags and children kept. */
function withHeader(tblPr: string, a: string, header: boolean): string {
  const pr = tblPr === "" ? `<${a}tblPr/>` : tblPr;
  return pr.replace(
    /^<([^\s/>]+)([^>]*?)(\/?)>/u,
    (_m, name: string, attrs: string, end: string) => {
      const rest = attrs.replace(/\s+firstRow="[^"]*"/u, "");
      return `<${name}${header ? ' firstRow="1"' : ""}${rest}${end}>`;
    },
  );
}

/** The frame with the grid written into it: its a:tbl's grid and rows, and its p:xfrm's extent. */
export function frameOf(
  h: Grown,
  heights: readonly number[],
  x: number | null = null,
): { readonly xml: string; readonly from: number; readonly to: number } {
  const { t, a } = h;
  const frame = h.piece.src.token;
  const span = elementRange(t, frame);
  const tbl = descendants(t, frame, "tbl", A)[0] ?? frame;
  const tblPr = kid(t, tbl, "tblPr", A);
  const extLst = kid(t, tbl, "extLst", A);
  const raw = (i: number | undefined): string => {
    if (i === undefined) return "";
    const g = elementRange(t, i);
    return t.source.slice(g.from, g.to);
  };
  const w = h.grid.widths.map((x) => Math.round(x));
  const rows = h.grid.rows
    .map(
      (row, r) =>
        `${row.open} h="${Math.round(heights[r] ?? row.h)}">${row.cells.map((c) => c.xml).join("")}${row.tail}</${a}tr>`,
    )
    .join("");
  const pr = h.header == null ? raw(tblPr) : withHeader(raw(tblPr), a, h.header);
  const body = `${tokenText(t, tbl)}${pr}<${a}tblGrid>${w.map((x) => `<${a}gridCol w="${x}"/>`).join("")}</${a}tblGrid>${rows}${raw(extLst)}</${a}tbl>`;
  const xfrm = kid(t, frame, "xfrm", P);
  const ext = xfrm === undefined ? undefined : kid(t, xfrm, "ext", A);
  const splices = [{ ...shifted(elementRange(t, tbl), span.from), text: body }];
  const off = xfrm === undefined ? undefined : kid(t, xfrm, "off", A);
  if (x !== null && off !== undefined)
    splices.push({
      ...shifted(elementRange(t, off), span.from),
      text: `<${a}off x="${Math.round(x)}" y="${h.piece.xfrm?.y ?? h.piece.box.y}"/>`,
    });
  if (ext !== undefined) {
    const cy = h.grid.rows.reduce((s, row, r) => s + Math.round(heights[r] ?? row.h), 0);
    const cx = w.reduce((s, x) => s + x, 0);
    splices.push({
      ...shifted(elementRange(t, ext), span.from),
      text: `<${a}ext cx="${cx}" cy="${cy}"/>`,
    });
  }
  return {
    xml: spliceXml(t.source.slice(span.from, span.to), splices),
    from: span.from,
    to: span.to,
  };
}

const shifted = (g: { from: number; to: number }, by: number): { from: number; to: number } => ({
  from: g.from - by,
  to: g.to - by,
});
