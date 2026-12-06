// A panel's own type: a part's lone card beside a list, a timeline, a table or a chart fills its row's height
// (rows.ts), so once the rows are sized its words grow, up to the op's top scale, while its card still fits the row.
// An ask beside a list keeps its larger type, so it reads above the items.
import type { LineKit } from "../line-up.ts";
import { isFrame, isSteps, type ComposeCtx, type RowSized, type Trial } from "./model.ts";
import { cardNeeds, type Sized } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import { isPanel, rowHeights } from "./rows.ts";
import { BASE, GAP, pt, SCALES } from "./looks.ts";
import { bodyFace } from "./widths.ts";

/** The size a timeline of the op sets its steps' words at (steps.ts); null for an op with none. */
function stepsPt(rows: readonly RowSized[]): number | null {
  const sizes = rows.flatMap((r) =>
    r.parts.flatMap((s) => (isSteps(s) ? [Math.min(pt(BASE.text - 1, s.k), s.datePt)] : [])),
  );
  return sizes.length === 0 ? null : Math.max(...sizes);
}

export function panelsUp(c: ComposeCtx, t: Trial, pieces: readonly Piece[], top: number): Trial {
  const { hs } = rowHeights(t.rows, Math.max(0, c.at.box.h - t.total), c.op.gap);
  const kit: LineKit = { w: c.w, slide: c.at.slide.slide, x: c.x };
  const face = bodyFace(c.w, c.at.slide.slide);
  const main = stepsPt(t.rows);
  const fits = main === null ? [] : SCALES.filter((k) => pt(BASE.text, k) <= main);
  const cap = main === null ? top : Math.min(top, fits[0] ?? SCALES.at(-1) ?? 1);
  const at = (s: Sized, k: number): Sized | undefined => {
    const m = cardNeeds(
      kit,
      [{ part: s.part, x: s.x, w: s.w }],
      pieces,
      k,
      face,
      c.at.box.h,
      c.op.gap,
    );
    return typeof m === "string" ? undefined : m[0];
  };
  const rows = t.rows.map((row, r) => {
    const parts = row.parts.map((s) => {
      if (isFrame(s) || isSteps(s) || s.part.pieces.length !== 1) return s;
      if (t.k > cap) return at(s, cap) ?? s;
      if (!isPanel(s, row)) return s;
      const room = (hs[r] ?? row.natural) - row.titleH;
      let best = s;
      for (const k of SCALES.filter((x) => x > t.k && x <= cap).reverse()) {
        const one = at(s, k);
        if (one === undefined || one.natural > room) break;
        best = one;
      }
      return best;
    });
    // A card made smaller needs less of the row; a panel fills whatever its row has.
    const natural = row.titleH + Math.max(0, ...parts.map((s) => s.natural));
    return { ...row, parts, natural: Math.min(row.natural, natural) };
  });
  const gaps = (c.op.gap ?? GAP) * (rows.length - 1);
  return { ...t, rows, total: rows.reduce((a, r) => a + r.natural, 0) + gaps };
}
