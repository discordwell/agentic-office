// The lines of a table's cells as PowerPoint's Borders button writes them: an a:lnL, a:lnR, a:lnT and a:lnB in each
// cell's a:tcPr (ECMA-376 Part 1, 21.1.3.17), so the two cells at a side state the same; a side with no line is one with
// a:noFill. Taken off, the four go, and the table's style draws its own.
import type { ColorRef, TableLines } from "@agentic-office/types";
import { A } from "../../pml/xml.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { colorXml } from "../class-look.ts";
import { TCPR_KIDS, withKid, type El, type ElKid } from "../el.ts";
import { onProps } from "./cell-colours.ts";
import type { Grid } from "./grid.ts";
import { cellEdited, declarationsAt } from "./text-size.ts";

type Side = "lnL" | "lnR" | "lnT" | "lnB";
const SIDES: readonly Side[] = ["lnL", "lnR", "lnT", "lnB"];
const POINT = 12_700;

const isHex = (color: string): boolean => /^[0-9A-Fa-f]{6}$/u.test(color);

function sideXml(a: string, side: Side, look: TableLines | null): ElKid {
  const tag = `${a}${side}`;
  if (look === null) return { ns: A, local: side, xml: `<${tag} w="${POINT}" cmpd="sng"><${a}noFill/></${tag}>` };
  const { color } = look;
  const paint = isHex(color) ? { rgb: color.toUpperCase(), mods: [] } : { slot: color as ColorRef, mods: [] };
  const w = Math.round(look.pt * POINT);
  const xml = `<${tag} w="${w}" cap="flat" cmpd="sng" algn="ctr">${colorXml(a, paint)}<${a}prstDash val="solid"/></${tag}>`;
  return { ns: A, local: side, xml };
}

/** What stands on one side of a cell of row `r` of `rows`: null for no line. */
function lineAt(lines: TableLines | "none", side: Side, r: number, rows: number): TableLines | null {
  if (lines === "none") return null;
  if (!lines.between) return lines;
  return (side === "lnT" && r > 0) || (side === "lnB" && r < rows - 1) ? lines : null;
}

/** Every cell of the grid with these lines; whether that changed any. */
export function ruled(
  grid: Grid,
  of: { readonly t: XmlTokens; readonly a: string; readonly piece: { readonly src: { readonly token: number } } },
  lines: TableLines | "none" | null,
): boolean {
  const declared = declarationsAt(of.t, of.piece.src.token);
  const rows = grid.rows.length;
  let changed = false;
  grid.rows = grid.rows.map((row, r) => ({
    ...row,
    cells: row.cells.map((c) => {
      const set = (el: El): El =>
        SIDES.reduce(
          (x, side) => withKid(x, [side], A, lines === null ? null : sideXml(of.a, side, lineAt(lines, side, r, rows)), TCPR_KIDS),
          el,
        );
      const xml = cellEdited(c.xml, declared, (t) => onProps(t, of.a, set));
      changed ||= xml !== c.xml;
      return { ...c, xml };
    }),
  }));
  return changed;
}
