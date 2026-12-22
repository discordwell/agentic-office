// The fact a size, typeface, widths or link change sets on a piece's line, as the line read back after the save must show it: one size,
// a smallest and a largest, or, of words of several sizes kept together, a range one of whose sizes is the one set.
import { isLines, widthsFact } from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";
import { CROP, cropSet } from "./diff-crop.ts";
import { linesSet } from "./diff-table-lines.ts";
import { PARA_LOOKS, type ParaLook } from "./para-looks.ts";
import { draws, fontOf, isFont, showsFont } from "./piece-font.ts";
import { linkSet } from "./piece-link.ts";
import { sizesIn, sizeText } from "./text-size.ts";

export interface FactSet {
  /** What it is, in the words of a line that shows none. */
  readonly key: string;
  /** Whether a fact of the line is of its kind. */
  readonly is: (fact: string) => boolean;
  readonly shows: (fact: string) => boolean;
}

/** A size set on words of several, one of which has it while the others keep their proportion to it. */
const among = (pt: number): FactSet => ({
  key: "text",
  is: (fact) => fact.startsWith("text "),
  shows: (fact) => {
    const now = sizesIn(fact);
    return now !== null && now.from <= pt && pt <= now.to;
  },
});
const exactly = (fact: string): FactSet => {
  const key = fact.split(" ")[0] ?? "";
  return { key, is: (now) => now.startsWith(`${key} `), shows: (now) => now === fact };
};

/** An alignment or spacing set on a piece's paragraphs; undefined where the op sets none. */
function paraSet(set: object): FactSet | undefined {
  const [k, v] = Object.entries(set).find(([key]) => key in PARA_LOOKS) ?? [];
  if (k === undefined || v === null) return undefined;
  const look = PARA_LOOKS[k as ParaLook];
  return { key: look.name, is: (fact) => look.is.test(fact), shows: (fact) => look.value(fact) === v };
}

const sizeSet = (pt: number, upTo: unknown): FactSet =>
  upTo === "in proportion" ? among(pt) : exactly(sizeText(pt, Number(upTo ?? pt)));

/** The fact a size, a typeface, an alignment, a spacing, a table's widths or a link sets, as the piece's line shows it. */
export function factSet(c: Change): FactSet | undefined {
  const link = linkSet(c);
  const font = fontOf(c);
  if (font !== null) return { key: "font", is: (fact) => draws(fact, font.whose), shows: (fact) => isFont(fact) && showsFont(fact, font) };
  const crop = cropSet(c);
  if (crop !== null) return { key: "crop", is: (fact) => CROP.test(fact), shows: (fact) => fact === crop };
  if (link !== null) return link === "" ? undefined : exactly(`link ${link}`);
  const { set, widths, size, upTo } = c.op;
  if (c.tool === "deck.style" && typeof set === "object" && set !== null && "size" in set && set.size !== null) {
    return sizeSet(Number(set.size), upTo);
  }
  if (c.tool === "deck.style" && typeof set === "object" && set !== null) return paraSet(set);
  if (c.tool === "deck.table" && typeof size === "number") return sizeSet(size, upTo);
  const lines = c.tool === "deck.table" ? linesSet(c.op) : null;
  if (lines !== null) return { key: "lines", is: isLines, shows: (fact) => fact === lines };
  if (c.tool === "deck.table" && Array.isArray(widths)) return exactly(widthsFact(widths.map(Number)));
  return undefined;
}
