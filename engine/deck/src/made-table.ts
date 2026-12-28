// A new table as its add made it, where its line did not ask it so: the height it took, where its rows' text needs more
// than the line gave, and the smaller size its text took for its longest words to fit their columns. The receipt's line
// of the add says each and why.
import { WHOLE_WORDS } from "@agentic-office/service/core/deck-write";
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

const SMALLER = new RegExp(` · text (\\d+) pt, ${WHOLE_WORDS} · `, "u");

/** The size the engine set the new table's text at for its words to fit, by its own line of the table; null if none. */
function smallerOf(sent: Sent, anchor: string): string | null {
  const own = sent.applied.flatMap((a) => a.said).find((s) => s.startsWith(`table {${anchor}} `));
  return SMALLER.exec(own ?? "")?.[1] ?? null;
}

/** The written changes, each new table's add saying the height and the text size it was made at and its line did not ask. */
export function withMadeTables(sent: Sent, layout: Layout): Sent {
  const said = (c: Change): Change => {
    const made = c.makes === undefined ? undefined : sent.pieces.get(c.makes);
    if (c.tool !== "deck.table" || made === undefined) return c;
    const asked: unknown = (c.op as { at?: { h?: unknown } }).at?.h;
    const pt = smallerOf(sent, made.anchor);
    const size = pt === null ? "" : `, its text at ${pt} pt, ${WHOLE_WORDS}`;
    const h = typeof asked === "number" ? heightOf(layout, made.anchor) : null;
    const tall =
      h === null || typeof asked !== "number" || h - asked < 0.005
        ? ""
        : `, h ${h.toFixed(2)}, not the h ${asked.toFixed(2)} asked: its rows need that for their text`;
    return size + tall === "" ? c : { ...c, what: `${c.what}${size}${tall}` };
  };
  return { ...sent, written: sent.written.map(said) };
}
