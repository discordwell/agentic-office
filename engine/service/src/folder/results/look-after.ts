// The look a save's notes give a style or a new table's cells, as the save left it: a note is written as its operation
// is, and a style's change in the same save comes after it. styles.md as laid out again says what is in effect.
import type { ReceiptNote } from "@agentic-office/contracts";
import { faceWords } from "@agentic-office/contracts/marks";
import { rowsOf, type Row } from "../docx/diff/styles.ts";

/** Each style's line of a styles.md, by the style's name; the first where it has one under several markers. */
const rowsIn = (text: string): ReadonlyMap<string, Row> =>
  new Map(
    rowsOf(text)
      .toReversed()
      .map((r) => [r.style, r]),
  );

/** The fonts a style's line names, in words; null for none. */
const fontsIn = (r: Row): string | null => {
  const words = r.face?.font ?? faceWords(r.fonts).join(", ");
  return words === "" ? null : words;
};

/** A style's look as its first use says it: "SimSun 16 pt bold black". */
const drawn = (r: Row): string =>
  [
    fontsIn(r),
    `${r.face?.size ?? ""} pt`,
    ...(["bold", "italic"] as const).filter((m) => r.face?.marks.includes(m)),
    r.ink === null || r.ink === "000000" ? "black" : `colour ${r.ink}`,
  ]
    .filter((x) => x !== null)
    .join(" ");

/** A note's reader: what it says of a look, from styles.md before the save, `was`, and after it, `now`. */
export function lookAfter(was: string, now: string): (n: ReceiptNote) => ReceiptNote {
  const [before, after] = [rowsIn(was), rowsIn(now)];
  return (n) => {
    const a = n.note === "style_first_use" ? after.get(n.style) : n.note === "table_look" ? after.get(n.cells) : undefined;
    if (a === undefined || (a.face?.size ?? null) === null) return n;
    if (n.note === "style_first_use") {
      const draws = drawn(a);
      return { ...n, draws, ...(n.defined === n.draws ? { defined: draws } : {}) };
    }
    if (n.note !== "table_look") return n;
    // Cells with a look of their own, as those of the table it follows, keep it.
    const b = before.get(n.cells);
    const own = b === undefined || n.face !== fontsIn(b) || n.points !== b.face?.size;
    return own ? n : { ...n, face: fontsIn(a), points: a.face?.size ?? n.points };
  };
}
