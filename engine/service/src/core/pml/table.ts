// A table piece's a:tbl (ECMA-376 Part 1) and ppt/tableStyles.xml's styles: the grid, the rows and their cells with
// spans, merges, fills, insets and anchor, the band flags, and each style's text look and fill by band.
import type { Emu, PartName } from "@agentic-office/types";
import { childElements, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { fillIn, firstColor } from "./color.ts";
import type {
  Fill,
  PieceModel,
  TableBand,
  TableCell,
  TableFlags,
  TableRow,
  TableStyleModel,
  TableTextStyle,
} from "./model.ts";
import { bodyProps, textBody } from "./text.ts";
import { A, attr, bool, int, kid, kids, spanOf } from "./xml.ts";

const BANDS: ReadonlySet<string> = new Set([
  "wholeTbl",
  "band1H",
  "band2H",
  "band1V",
  "band2V",
  "lastCol",
  "firstCol",
  "lastRow",
  "firstRow",
  "seCell",
  "swCell",
  "neCell",
  "nwCell",
]);
const ANCHORS: ReadonlySet<string> = new Set(["t", "ctr", "b"]);

function cell(t: XmlTokens, part: PartName, tc: number): TableCell {
  const body = kid(t, tc, "txBody", A);
  const pr = kid(t, tc, "tcPr", A);
  const ins = (name: string): Emu | null =>
    pr === undefined ? null : (int(attr(t, pr, name)) as Emu | null);
  const anchor = pr === undefined ? undefined : attr(t, pr, "anchor");
  const src = spanOf(t, part, tc);
  return {
    text:
      body === undefined
        ? { bodyPr: bodyProps(t, undefined), lstStyle: null, paragraphs: [], src }
        : textBody(t, part, body),
    fill: fillIn(t, pr),
    gridSpan: int(attr(t, tc, "gridSpan")) ?? 1,
    rowSpan: int(attr(t, tc, "rowSpan")) ?? 1,
    hMerge: bool(attr(t, tc, "hMerge"), false),
    vMerge: bool(attr(t, tc, "vMerge"), false),
    insets: { l: ins("marL"), r: ins("marR"), t: ins("marT"), b: ins("marB") },
    anchor: anchor !== undefined && ANCHORS.has(anchor) ? (anchor as TableCell["anchor"]) : null,
    vert: (pr === undefined ? undefined : attr(t, pr, "vert")) ?? null,
    src,
  };
}

/** The column widths a table states, by its a:gridCol. */
export function statedWidths(t: XmlTokens, tbl: number): number[] {
  const grid = kid(t, tbl, "tblGrid", A);
  return grid === undefined ? [] : kids(t, grid, "gridCol", A).map((c) => int(attr(t, c, "w")) ?? 0);
}

/** `stated`, and past them an even share of the rest of the frame for each cell of the longest row, or their mean. */
function columnWidths(stated: readonly number[], cells: number, wide: number): Emu[] {
  const missing = cells - stated.length;
  if (missing <= 0) return stated as Emu[];
  const taken = stated.reduce((s, x) => s + x, 0);
  const share = wide > taken ? (wide - taken) / missing : taken / Math.max(1, stated.length);
  return [...stated, ...Array.from({ length: missing }, () => Math.round(share))] as Emu[];
}

/** `wide`: the width of the table's frame, which its columns share where it states none. */
export function readTable(
  t: XmlTokens,
  part: PartName,
  tbl: number,
  wide: number,
): NonNullable<PieceModel["table"]> {
  const pr = kid(t, tbl, "tblPr", A);
  const flag = (name: string): boolean => pr !== undefined && bool(attr(t, pr, name), false);
  const flags: TableFlags = {
    firstRow: flag("firstRow"),
    firstCol: flag("firstCol"),
    lastRow: flag("lastRow"),
    lastCol: flag("lastCol"),
    bandRow: flag("bandRow"),
    bandCol: flag("bandCol"),
  };
  const styleId = pr === undefined ? undefined : kid(t, pr, "tableStyleId", A);
  const rows: TableRow[] = kids(t, tbl, "tr", A).map((tr) => ({
    h: (int(attr(t, tr, "h")) ?? 0) as Emu,
    cells: kids(t, tr, "tc", A).map((tc) => cell(t, part, tc)),
  }));
  return {
    cols: columnWidths(statedWidths(t, tbl), Math.max(0, ...rows.map((r) => r.cells.length)), wide),
    rows,
    style: styleId === undefined ? null : textContent(t, styleId).trim() || null,
    flags,
    fill: fillIn(t, pr),
  };
}

function textStyle(t: XmlTokens, el: number): TableTextStyle {
  const onOff = (v: string | undefined): boolean | null =>
    v === "on" ? true : v === "off" ? false : null;
  const fontRef = kid(t, el, "fontRef", A);
  const font = kid(t, el, "font", A);
  const latin = font === undefined ? undefined : kid(t, font, "latin", A);
  const idx = fontRef === undefined ? undefined : attr(t, fontRef, "idx");
  const face = latin === undefined ? undefined : attr(t, latin, "typeface");
  return {
    bold: onOff(attr(t, el, "b")),
    italic: onOff(attr(t, el, "i")),
    font:
      idx === "major" || idx === "minor"
        ? { theme: idx }
        : face === undefined || face === ""
          ? null
          : { name: face },
    color: firstColor(t, el) ?? (fontRef === undefined ? null : firstColor(t, fontRef)),
  };
}

/**
 * The fill of a band's a:tcStyle or a style's a:tblBg. A reference to the theme's first fill style draws its colour
 * plain; one to a later style is read as a gradient, which those of nearly every theme are.
 */
function styleFill(t: XmlTokens, el: number): Fill {
  const fill = kid(t, el, "fill", A);
  const ref = kid(t, el, "fillRef", A);
  if (fill !== undefined || ref === undefined) return fillIn(t, fill);
  const idx = int(attr(t, ref, "idx")) ?? 0;
  return idx === 0 ? "none" : idx === 1 ? (firstColor(t, ref) ?? "inherited") : "gradient";
}

/** The styles of ppt/tableStyles.xml by id, and its default style id. */
export function readTableStyles(t: XmlTokens | null): {
  readonly styles: ReadonlyMap<string, TableStyleModel>;
  readonly def: string | null;
} {
  const styles = new Map<string, TableStyleModel>();
  if (t === null) return { styles, def: null };
  for (const s of kids(t, t.root, "tblStyle", A)) {
    const id = attr(t, s, "styleId") ?? "";
    const bands = new Map<TableBand, TableTextStyle>();
    const fills = new Map<TableBand, Fill>();
    for (const b of childElements(t, s)) {
      const name = localName(tagName(t, b));
      if (!BANDS.has(name)) continue;
      const [tx, tc] = [kid(t, b, "tcTxStyle", A), kid(t, b, "tcStyle", A)];
      if (tx !== undefined) bands.set(name as TableBand, textStyle(t, tx));
      const fill = tc === undefined ? "inherited" : styleFill(t, tc);
      if (fill !== "inherited") fills.set(name as TableBand, fill);
    }
    const bg = kid(t, s, "tblBg", A);
    const back = bg === undefined ? "inherited" : styleFill(t, bg);
    styles.set(id.toUpperCase(), { id, name: attr(t, s, "styleName") ?? "", bands, fills, back });
  }
  return { styles, def: attr(t, t.root, "def") ?? null };
}
