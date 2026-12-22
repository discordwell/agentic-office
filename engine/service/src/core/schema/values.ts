// Values that the schemas do not take and scripts write: a whole number with a fraction, x="457200.0", as division leaves
// it, for a place, a size, an inset or an id of a slide or a drawing and a row, a column or a style's number of a sheet;
// a colour of a drawing with a #; and a drawing's letters in points, sz="18", where hundredths of one are counted and 100
// is the least (ECMA-376 Part 1, 20.1.10.72). A row's height and a column's width may have a fraction.
import { isElement, localName, tagName, tokenAt } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { rootOf, spaceOf } from "./children.ts";

export type Unfit = "fraction" | "hash" | "points";
interface Written {
  readonly is: Unfit;
  /** The element with the value, `<a:off x="457200.5">`. */
  readonly written: string;
  /** The element's token. */
  readonly at: number;
}

const DRAWN: Readonly<Record<Unfit, RegExp>> = {
  fraction: /\s(?:x|y|cx|cy|w|h|sz|spc|rot|marL|marR|indent|[ltrb]Ins|id|idx)="-?\d*\.\d+"/gu,
  hash: /(?<=:srgbClr)\s+val="#[^"]*"/gu,
  points: /(?<=<a:(?:r|endParaR|defR)Pr\b[^<>]*)\ssz="\d{1,2}"/gu,
};
const BOOK: Partial<typeof DRAWN> = { fraction: /\s(?:r|s|min|max|style|sheetId|xfId|numFmtId|fontId|fillId|borderId)="\d*\.\d+"/gu };

export function unfitIn(t: XmlTokens): Written[] {
  const root = rootOf(t);
  // Charts are read more loosely: children.ts.
  if (root === null || root.startsWith("c:")) return [];
  return (["fraction", "hash", "points"] as const).flatMap((is) =>
    [...t.source.matchAll((root.startsWith("s:") ? BOOK : DRAWN)[is] ?? /(?!)/gu)].flatMap((m) => {
      const at = tokenAt(t, m.index);
      const space = isElement(t, at) ? spaceOf(t, at) : null;
      return space === null ? [] : [{ is, written: `<${space === "s" ? "" : `${space}:`}${localName(tagName(t, at))}${m[0]}>`, at }];
    }),
  );
}
