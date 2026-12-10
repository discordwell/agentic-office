// What a table ao writes is finished with, as a reader of tables expects. Its columns of figures are right-aligned, the
// header cell too, so the digits line up. Where it has no table and no table style of the document's to follow, its
// header row is shaded light in the document's own colour, a neutral grey without one, and its cells have room above
// and below their text, where Word's default table has none.
import { headingLevel } from "../styles/index.ts";
import type { Piece, WBlock, WDoc } from "../wml/index.ts";
import type { wAt } from "../revisions/write/xml.ts";

type W = ReturnType<typeof wAt>;
type TextPiece = Extract<Piece, { readonly k: "text" }>;

/** A number or an amount: a sign, a currency sign, grouped digits, decimals, a percent, a negative in brackets. */
const FIGURE =
  /^[-+−(]?\p{Sc}?\s?(?:\d{1,3}(?:[,.'\u00A0\u202F ]\d{3})+|\d+)(?:[.,]\d+)?\s?[%‰\p{Sc}]?\)?$/u;
/** A cell a column of figures may hold besides them: none, or a dash for nil. */
const NIL = /^[-–—]?$/u;

/**
 * Each column's alignment in a table of `rows` whose first row is a header when `header`: "right" for a column whose
 * body cells hold figures, nil cells aside; null for any other.
 */
export function figureColumns(
  rows: readonly (readonly string[])[],
  header: boolean,
): ("right" | null)[] {
  const body = rows.slice(header ? 1 : 0);
  return (rows[0] ?? []).map((_, k) => {
    const cells = body.map((r) => (r[k] ?? "").trim());
    const figures = cells.filter((t) => FIGURE.test(t)).length;
    return figures > 0 && cells.every((t) => NIL.test(t) || FIGURE.test(t)) ? "right" : null;
  });
}

/** Word's "White, Background 1, Darker 15%": the header shade of a document with no colour of its own. */
const NEUTRAL = "D9D9D9";

/** The first colour other than black that the body's headings, or its title, are set in; null for none. */
function headingColour(wdoc: WDoc): string | null {
  const blocks = (bs: readonly WBlock[]): WBlock[] =>
    bs.flatMap((b) => (b.k === "sdt" ? blocks(b.blocks) : [b]));
  for (const b of blocks(wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [])) {
    if (b.k !== "p") continue;
    const head =
      headingLevel(wdoc.sheet, b.styleId, b.outlineLvl) !== null || b.styleId === "Title";
    const text = b.pieces.find((p): p is TextPiece => p.k === "text" && p.text.trim() !== "");
    const colour = text?.props.color;
    if (head && colour !== undefined && /^[0-9A-F]{6}$/iu.test(colour) && colour !== "000000")
      return colour.toUpperCase();
  }
  return null;
}

/** `hex` as Word's "Lighter 80%" draws it: a fifth of the colour over white. */
const lighter = (hex: string): string =>
  [0, 2, 4]
    .map((k) => Math.round(Number.parseInt(hex.slice(k, k + 2), 16) * 0.2 + 255 * 0.8))
    .map((v) => v.toString(16).toUpperCase().padStart(2, "0"))
    .join("");

/** The fill of a new table's header row where it has nothing of the document's to follow. */
export function headerShade(wdoc: WDoc): string {
  const colour = headingColour(wdoc);
  return colour === null ? NEUTRAL : lighter(colour);
}

/** A header cell's fill, as tcPr markup. */
export const shadeMarkup = (w: W, fill: string): string =>
  `<${w.el("shd")} ${w.el("val")}="clear" ${w.el("color")}="auto" ${w.el("fill")}="${fill}"/>`;

/** Room around a cell's text: 0.05 in above and below, Word's 0.075 in at the sides. */
export function cellRoom(w: W): string {
  const side = (name: string, twips: number): string =>
    `<${w.el(name)} ${w.el("w")}="${twips}" ${w.el("type")}="dxa"/>`;
  const sides = [side("top", 72), side("left", 108), side("bottom", 72), side("right", 108)];
  return `<${w.el("tblCellMar")}>${sides.join("")}</${w.el("tblCellMar")}>`;
}
