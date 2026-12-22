// Where a sheet's header or footer stands over its own cells in print: programs give it the room between the page's edge
// and the margin and no more, so its lines past that run into the rows. Reckoned low, so that what is named is so in
// every program: lines set close, texts as narrow as their faces make them, on the first page alone, and for a footer
// where that page is full.
import type { XfIndex } from "@agentic-office/types";
import { emsOf, nearFace } from "../fit/near.ts";
import { shownText } from "../regions/shown.ts";
import { NORMAL_EDGE, type CellModel, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { printEstimate } from "./estimate.ts";
import { decodeXstring } from "../sml/strings.ts";
import { columnPoints, holds, textPoints } from "./measure.ts";
import { paperNamed } from "./papers.ts";

/** A line's pitch and its letters' foot below its top, in type sizes; and a pitch that every face keeps to. */
const PITCH = 1.15;
const FOOT = 0.9;
const ROOMY = 1.3;
const CAPS = 0.7;
const ROW_PT = 15;
/** The share of a row's height at which its letters begin, as cells stand at their row's foot. */
const INTO = 0.4;
/** Points by which a header's words and a cell's pass each other's ends where they stand one over the other. */
const OVER = 6;

interface Line {
  readonly size: number;
  readonly width: number;
}
type Side = "L" | "C" | "R";

/** The lines of each third of a header, with their sizes and widths in points; Excel and openpyxl write a line's end in
 *  one as _x000D_ or _x000a_. */
function linesOf(text: string, font: { readonly name: string; readonly size: number }): ReadonlyMap<Side, readonly Line[]> {
  const out = new Map<Side, Line[]>();
  let side: Side = "C";
  let [size, face] = [font.size, font.name];
  let line = { size: 0, width: 0 };
  const end = (): void => {
    out.set(side, [...(out.get(side) ?? []), { ...line, size: line.size === 0 ? size : line.size }]);
    line = { size: 0, width: 0 };
  };
  const put = (words: string): void => {
    line = { size: Math.max(line.size, size), width: line.width + emsOf(words, nearFace(face, false, false)) * size };
  };
  let open = false;
  for (const m of decodeXstring(text).replaceAll(/\r\n?/gu, "\n").matchAll(/&([LCR])|\n|&"([^",]*)[^"]*"|&K(?:[0-9A-F]{6}|\d{2}[+-]\d{3})|&(\d{1,3})|&(&)|&([PNDTFA])|&.|[^&\n]+/gu)) {
    if (m[1] !== undefined) {
      if (open) end();
      [side, size, face] = [m[1] as Side, font.size, font.name];
    } else if (m[0] === "\n") end();
    else if (m[2] !== undefined) face = m[2] === "-" ? font.name : m[2];
    else if (m[3] !== undefined) size = Number(m[3]);
    else if (m[4] !== undefined || m[5] !== undefined) put(m[4] ?? "1");
    else if (!m[0].startsWith("&")) put(m[0]);
    open = true;
  }
  if (open) end();
  // Lines without words at the end show nothing.
  for (const [k, lines] of out) out.set(k, lines.slice(0, lines.findLastIndex((l) => l.width > 0) + 1));
  return out;
}

export interface EdgeText {
  readonly which: "header" | "footer";
  /** Its lines where it is highest. */
  readonly lines: number;
  /** The cells it stands over. */
  readonly over: readonly CellModel[];
  /** The margin that keeps its lines clear of the cells, in inches. */
  readonly margin: number;
}

interface Placed {
  readonly cell: CellModel;
  readonly from: number;
  readonly to: number;
}

/** The words of the cells of a row on the first page, by where they stand across the paper. */
function placedIn(model: WorkbookModel, sheet: SheetModel, row: number, x: (col: number) => number, last: number, share: number): Placed[] {
  return sheet.cells.row(row).flatMap((cell): Placed[] => {
    const { col } = cell.at;
    const words = holds(cell) && col <= last ? shownText(cell, model).shown.trim() : "";
    if (words === "") return [];
    const merged = sheet.merges.find((m) => m.top === row && m.left === col);
    const [left, right] = [x(col), x(Math.min(merged?.right ?? col, last) + 1)];
    const wide = textPoints(model, cell, words) * share;
    const set = model.styles.classOf(cell.xf)?.align?.horizontal ?? null;
    const at = set === "center" || set === "centerContinuous" ? (left + right - wide) / 2 : set === "right" || (set === null && cell.input.kind !== "text") ? right - wide : left;
    return [{ cell, from: at, to: at + wide }];
  });
}

/** What of a sheet's header and footer runs into its cells on the first page. */
export function edgeTexts(model: WorkbookModel, sheet: SheetModel): EdgeText[] {
  const { page } = sheet.print;
  const texts = [["header", page.firstHeader ?? page.header], ["footer", page.firstFooter ?? page.footer]] as const;
  if (texts.every(([, t]) => t === null) || sheet.used === null || page.centred === "down" || page.centred === "both") return [];
  const e = printEstimate(model, sheet);
  const [columns, down] = [e.across[0], e.wholeDown[0]];
  if (columns === undefined || down === undefined) return [];
  const share = Math.min(1, e.scale / 100);
  const m = sheet.paper.margins;
  const paper = paperNamed(sheet.paper.size);
  const wide = sheet.print.landscape ? paper.h : paper.w;
  const width = (to: number): number => {
    let sum = 0;
    for (let c = columns.first; c < to; c++) sum += columnPoints(sheet, c) * share;
    return sum;
  };
  const start = page.centred === "across" ? (wide + (m.left - m.right) * 72 - width(columns.last + 1)) / 2 : m.left * 72;
  const heightOf = (r: number): number => {
    const row = sheet.rows.get(r);
    return row?.hidden === true ? 0 : (row?.size ?? ROW_PT) * share;
  };
  const font = model.styles.classOf(0 as XfIndex)?.font;
  return texts.flatMap(([which, text]): EdgeText[] => {
    if (text === null || (which === "footer" && e.wholeDown.length < 2)) return [];
    const [edge, margin] = [(page.edge ?? NORMAL_EDGE)[which] * 72, (which === "header" ? m.top : m.bottom) * 72];
    const over = new Set<CellModel>();
    let [lines, needs] = [0, 0];
    for (const [side, all] of linesOf(text, { name: font?.name ?? "Calibri", size: font?.size ?? 11 })) {
      // From the page's edge inwards.
      const inwards = which === "header" ? all : all.toReversed();
      const sizes = inwards.map((l) => l.size);
      needs = Math.max(needs, edge + sizes.reduce((n, s) => n + s * ROOMY, 0));
      // Each line that passes the margin, over the rows it reaches.
      for (const [k, l] of inwards.entries()) {
        const reach = edge + (sizes.slice(0, k).reduce((n, s) => n + s * PITCH, 0) + l.size * (which === "header" ? FOOT : CAPS)) * share - margin;
        const from = side === "L" ? m.left * 72 : side === "R" ? wide - m.right * 72 - l.width * share : (wide - l.width * share) / 2;
        const to = from + l.width * share;
        // A full page's last row ends within a row of the margin, by which program lays it.
        const rows = which === "header" ? [down.first, down.first + 1, down.first + 2, down.first + 3] : [down.last];
        let used = which === "header" ? 0 : heightOf(down.last + 1);
        for (const r of rows) {
          const h = heightOf(r);
          const under = h > 0 && l.width > 0 && reach - used >= h * INTO ? placedIn(model, sheet, r, (c) => start + width(c), columns.last, share) : [];
          for (const p of under.filter((u) => Math.min(to, u.to) - Math.max(from, u.from) > OVER)) {
            over.add(p.cell);
            lines = Math.max(lines, all.length);
          }
          used += h;
        }
      }
    }
    return over.size === 0 ? [] : [{ which, lines, over: [...over], margin: Math.ceil((needs + 6) / 3.6) / 20 }];
  });
}
