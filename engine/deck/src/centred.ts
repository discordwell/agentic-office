// A piece's line that centres it on the slide, `x center` and `y middle` (either word, or `centre`, on either axis): the
// parser figures the place from the slide's size, and a new piece's receipt line says the figures it was put at.
import type { InchBox } from "@agentic-office/service/ao/deck";

/** `, centred across the slide at x 5.17`, after a new piece's own words; "" for a box given in figures. */
export function centredSaid(b: InchBox | null): string {
  const c = b?.centred;
  if (b == null || c === undefined) return "";
  const at = [...(c.x ? [`x ${b.x.toFixed(2)}`] : []), ...(c.y ? [`y ${b.y.toFixed(2)}`] : [])];
  return `, centred ${c.x && c.y ? "on" : c.x ? "across" : "down"} the slide at ${at.join(" ")}`;
}

/** The same for a piece whose height its add decides: across alone, since it goes to the middle down once it is made. */
export const acrossSaid = (b: InchBox | null): string =>
  centredSaid(b?.centred?.x === true ? { ...b, centred: { x: true, y: false } } : null);
