// The paragraphs a SEQ field numbers, as captions are: a series is the fields of one name, "Figure" or "Table". A list
// of figures collects the paragraphs of one, and a save counts each on (ops/captions.ts).
import { removes } from "../revisions/read/shape.ts";
import { allPieces, attr, fieldName, type Named, type Piece, type WPara } from "../wml/index.ts";
import { textContent, TOKEN } from "../xml/index.ts";
import { deleted } from "./struck.ts";

/** The series a field's code counts, as it names it; "" for a code of another field. */
export const seriesNamed = (code: string): string => /^\s*SEQ\s+"?([^\s"\\]+)/iu.exec(code)?.[1] ?? "";
/** The same in small letters: Word tells two apart by more than their case. */
export const seriesOf = (code: string): string => seriesNamed(code).toLowerCase();

type Field = Extract<Piece, { k: "field" }>;

/** Whether a piece is a SEQ field that no pending change takes away, of this series where one is named. */
export const isCaption = (p: Piece, series?: string): p is Field =>
  p.k === "field" &&
  fieldName(p.instr) === "SEQ" &&
  !removes(p.revs) &&
  (series === undefined || seriesOf(p.instr) === series);

/** The SEQ fields of a paragraph that no pending change takes away. */
export const countsIn = (p: WPara): Field[] => [...allPieces([p])].filter((x) => isCaption(x));

/** The STYLEREF fields of a paragraph that no pending change takes away: one shows the chapter of "Figure 2-1". */
export const chaptersIn = (p: WPara): Field[] =>
  [...allPieces([p])].filter((x): x is Field => x.k === "field" && fieldName(x.instr) === "STYLEREF" && !removes(x.revs));

/** How many SEQ fields a part holds of each series, wherever they stand: in a text box too, which no paragraph shows. */
export function seriesIn(n: Named): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  const add = (code: string): void => {
    const of = seriesOf(code);
    if (of !== "") out.set(of, (out.get(of) ?? 0) + 1);
  };
  let code = "";
  for (let i = 0; i < n.t.count; i++) {
    if (n.t.kind[i] === TOKEN.end) continue;
    const name = n.name[i];
    if (name !== "w:fldSimple" && name !== "w:instrText" && name !== "w:fldChar") continue;
    if (deleted(n, i)) continue;
    if (name === "w:fldSimple") add(attr(n, i, "w", "instr") ?? "");
    else if (name === "w:instrText") code += textContent(n.t, i);
    else {
      add(code);
      code = "";
    }
  }
  return out;
}
