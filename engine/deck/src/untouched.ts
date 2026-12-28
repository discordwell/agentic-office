// What the file holds of each piece, of each of its paragraphs and of each cell, as a short sign by its anchor: one
// that is the same as at ao open is one no save, nor any other program, has changed since. A sign takes in the piece's
// own XML, its members' with it, a chart's parts and an image's, and what its look comes from that is not in it: its
// slide's layout and the slide size.
import { createHash } from "node:crypto";
import type { PieceView } from "@agentic-office/contracts";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";

export type Signs = ReadonlyMap<string, string>;

/** What is the deck's own from ao open on: its signs, and the looks many of its pieces have, by their keys (uneven.ts). */
export interface OwnAtOpen {
  readonly signs: Signs;
  readonly habits: ReadonlySet<string>;
  /** The colours its words were hard to read in, by their keys (faint.ts); null where no open kept them. */
  readonly faint: ReadonlySet<string> | null;
}

interface Src {
  readonly part: string;
  readonly from: number;
  readonly to: number;
}

/** `xml`: a part's text, by its name; empty for one that is no XML. */
export function signsOf(
  deck: DeckModel,
  bySlide: readonly (readonly (readonly [PieceView, PieceModel])[])[],
  xml: (part: string) => string,
): Signs {
  const out = new Map<string, string>();
  bySlide.forEach((pairs, i) => {
    const from = `${deck.size.cx} ${deck.size.cy} ${deck.slides[i]?.layout ?? ""}`;
    const sign = (...held: string[]): string =>
      createHash("sha256").update([from, ...held].join("\n")).digest("base64url").slice(0, 12);
    const at = (s: Src): string => xml(s.part).slice(s.from, s.to);
    for (const [v, m] of pairs) {
      const parts = m.kept?.parts ?? [];
      out.set(v.anchor, sign(at(m.src), ...parts.map((p) => `${p} ${xml(p)}`), m.picture?.media ?? ""));
      const paras = m.text?.paragraphs ?? [];
      const shown = v.units.flatMap((u) => u.paragraphs);
      if (shown.length === paras.length)
        shown.forEach((x, k) => {
          const p = paras[k];
          if (x.anchor !== null && p !== undefined) out.set(x.anchor, sign(at(p.src)));
        });
      v.table?.forEach((row, r) =>
        row.forEach((cell, c) => {
          const text = m.table?.rows[r]?.cells[c]?.text;
          if (text !== undefined) out.set(cell.anchor, sign(at(text.src)));
        }),
      );
    }
  });
  return out;
}
