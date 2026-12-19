// A new table's height as its add made it, where that is not the height its line asked: its rows take the height
// their text needs, so the receipt's line of the add says the height the table took and why.
import type { Change } from "./change.ts";
import type { Layout } from "./folder.ts";
import type { Sent } from "./send.ts";

/** The h a piece line gives its anchor's piece, by its anchor; null when no line of the layout heads it. */
function heightOf(layout: Layout, anchor: string): number | null {
  const head = new RegExp(`^\\{${anchor}\\} .*? · x [\\d.-]+ y [\\d.-]+ w [\\d.]+ h ([\\d.]+)\\b`, "mu");
  for (const f of layout.files.values()) {
    const m = head.exec(f.text);
    if (m !== null) return Number(m[1]);
  }
  return null;
}

/** The written changes, each new table's add saying the height it was made at where its line asked another. */
export function withMadeHeights(sent: Sent, layout: Layout): Sent {
  const said = (c: Change): Change => {
    const asked: unknown = (c.op as { at?: { h?: unknown } }).at?.h;
    const made = c.makes === undefined ? undefined : sent.pieces.get(c.makes);
    if (c.tool !== "deck.table" || typeof asked !== "number" || made === undefined) return c;
    const h = heightOf(layout, made.anchor);
    if (h === null || Math.abs(h - asked) < 0.005) return c;
    const why = h > asked ? "its rows need that for their text" : "its rows take their text's height";
    return { ...c, what: `${c.what}, h ${h.toFixed(2)}, not the h ${asked.toFixed(2)} asked: ${why}` };
  };
  return { ...sent, written: sent.written.map(said) };
}
