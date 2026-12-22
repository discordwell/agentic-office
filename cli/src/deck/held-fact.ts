// The fact a size, widths or link change sets on a piece's line, as the line read back after the save must show it: one size,
// a smallest and a largest, or, of words of several sizes kept together, a range one of whose sizes is the one set.
import { widthsFact } from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";
import { linkSet } from "./piece-link.ts";
import { sizesIn, sizeText } from "./text-size.ts";

export interface FactSet {
  /** The fact's first word. */
  readonly key: string;
  readonly shows: (fact: string) => boolean;
}

/** A size set on words of several, one of which has it while the others keep their proportion to it. */
const among = (pt: number): FactSet => ({
  key: "text",
  shows: (fact) => {
    const now = sizesIn(fact);
    return now !== null && now.from <= pt && pt <= now.to;
  },
});
const exactly = (fact: string): FactSet => ({ key: fact.split(" ")[0] ?? "", shows: (now) => now === fact });

const sizeSet = (pt: number, upTo: unknown): FactSet =>
  upTo === "in proportion" ? among(pt) : exactly(sizeText(pt, Number(upTo ?? pt)));

/** The fact a size, a table's widths or a link sets, as the piece's line shows it. */
export function factSet(c: Change): FactSet | undefined {
  const link = linkSet(c);
  if (link !== null) return link === "" ? undefined : exactly(`link ${link}`);
  const { set, widths, size, upTo } = c.op;
  if (c.tool === "deck.style" && typeof set === "object" && set !== null && "size" in set && set.size !== null) {
    return sizeSet(Number(set.size), upTo);
  }
  if (c.tool === "deck.table" && typeof size === "number") return sizeSet(size, upTo);
  if (c.tool === "deck.table" && Array.isArray(widths)) return exactly(widthsFact(widths.map(Number)));
  return undefined;
}
