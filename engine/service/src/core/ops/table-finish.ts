// What a table ao writes is finished with, as a reader of tables expects. Its columns of figures (quantities, not codes)
// are right-aligned, the header cell too, so the digits line up, where the table it follows gives figures no alignment
// (table-follow.ts). Where it has no table and no table style of the document's to follow, its header row is shaded
// light in the document's own colour, a neutral grey without one, and its cells have room above and below their text,
// where Word's default table has none.
import { headingLevel } from "../styles/index.ts";
import type { Piece, WBlock, WDoc } from "../wml/index.ts";
import type { wAt } from "../revisions/write/xml.ts";

type W = ReturnType<typeof wAt>;
type TextPiece = Extract<Piece, { readonly k: "text" }>;

/**
 * A number or an amount: a sign, a currency sign (1), grouped digits (2), decimals (3), a percent or a currency sign
 * after (4), a negative in brackets.
 */
const FIGURE =
  /^[-+−(]?(\p{Sc}?)\s?(\d{1,3}(?:[,.'\u00A0\u202F ]\d{3})+|\d+)(?:[.,](\d+))?\s?([%‰\p{Sc}]?)\)?$/u;
/** A cell a column of figures may hold besides them: none, or a dash for nil. */
const NIL = /^[-–—]?$/u;
/** A header that names a code, whose column holds identifiers however its values read ("No. of" counts). */
const CODE_HEADER =
  /(?:^|[^\p{L}])(?:no\.(?!\s*of\b)|ref(?:erence)?|id|code|year|postcode|clause)(?!\p{L})/iu;
/** A year as a column of years holds it: four digits and nothing else. */
const YEAR = /^(?:1[89]|2[01])\d\d$/u;

/**
 * Whether a column's values are quantities a reader adds or compares, not codes: each a figure, none with a leading
 * zero, not all years, and its plain decimals all to one number of places (2.10 after 2.9 numbers a section).
 */
function quantities(values: readonly string[]): boolean {
  const parts = values.map((t) => FIGURE.exec(t));
  const found = parts.flatMap((m) => (m === null ? [] : [m]));
  if (found.length < values.length || found.some((m) => /^0\d/u.test(m[2] ?? ""))) return false;
  if (found.every((m) => YEAR.test(m[0]))) return false;
  const places = found.flatMap((m) =>
    m[3] === undefined || m[1] !== "" || m[4] !== "" ? [] : [m[3].length],
  );
  return places.every((p) => p === places[0]);
}

/** An amount: a figure that shows a currency sign, a percent, a decimal part or grouped digits. */
const isAmount = (t: string): boolean => {
  const m = FIGURE.exec(t);
  return m !== null && (`${m[1] ?? ""}${m[3] ?? ""}${m[4] ?? ""}` !== "" || !/^\d+$/u.test(m[2] ?? ""));
};
/** Words in an amount's place, with no digit: "Covered by grant", "n/a". */
const isWords = (t: string): boolean => /\p{L}/u.test(t) && !/\p{N}/u.test(t);

/**
 * A column's values without the words that stand in an amount's place: where every other is an amount, two for each of
 * the words at least. Whole numbers among words may number things, so such a column keeps its words.
 */
function besideWords(values: readonly string[]): readonly string[] {
  const rest = values.filter((t) => !isWords(t));
  const words = values.length - rest.length;
  return words > 0 && rest.length >= 2 * words && rest.every(isAmount) ? rest : values;
}

/**
 * Each column's alignment in a table of `rows` whose first row is a header when `header`: "right" for a column whose
 * body cells hold quantities, nil cells and words in an amount's place aside, under a header that names no code; null for
 * any other.
 */
export function figureColumns(
  rows: readonly (readonly string[])[],
  header: boolean,
): ("right" | null)[] {
  const body = rows.slice(header ? 1 : 0);
  return (rows[0] ?? []).map((head, k) => {
    const values = besideWords(body.map((r) => (r[k] ?? "").trim()).filter((t) => !NIL.test(t)));
    const coded = header && CODE_HEADER.test(head);
    return values.length > 0 && !coded && quantities(values) ? "right" : null;
  });
}

/** Word's "White, Background 1, Darker 15%": the header shade of a document with no colour of its own. */
const NEUTRAL = "D9D9D9";

/** WCAG's relative luminance of a colour of six hex digits. */
function luminance(hex: string): number {
  const [r = 0, g = 0, b = 0] = [0, 2, 4].map((k) => {
    const c = Number.parseInt(hex.slice(k, k + 2), 16) / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** A colour that shows on white paper: 3:1 against white, the contrast WCAG asks of large text. */
const showsOnWhite = (hex: string): boolean => 1.05 / (luminance(hex) + 0.05) >= 3;

/** The first colour the body's headings, or its title, are set in that shows on white; null for none. */
function headingColour(wdoc: WDoc): string | null {
  const blocks = (bs: readonly WBlock[]): WBlock[] =>
    bs.flatMap((b) => (b.k === "sdt" ? blocks(b.blocks) : [b]));
  for (const b of blocks(wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [])) {
    if (b.k !== "p") continue;
    const head =
      headingLevel(wdoc.sheet, b.styleId, b.outlineLvl) !== null || b.styleId === "Title";
    const text = b.pieces.find((p): p is TextPiece => p.k === "text" && p.text.trim() !== "");
    const colour = text?.props.color;
    if (head && colour !== undefined && /^[0-9A-F]{6}$/iu.test(colour) && showsOnWhite(colour))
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

/** Room around a cell's text, in twips: 0.05 in above and below, Word's 0.075 in at the sides. */
export const CELL_ROOM = { top: 72, left: 108, bottom: 72, right: 108 } as const;

export function cellRoom(w: W): string {
  const sides = Object.entries(CELL_ROOM).map(
    ([name, twips]) => `<${w.el(name)} ${w.el("w")}="${twips}" ${w.el("type")}="dxa"/>`,
  );
  return `<${w.el("tblCellMar")}>${sides.join("")}</${w.el("tblCellMar")}>`;
}
