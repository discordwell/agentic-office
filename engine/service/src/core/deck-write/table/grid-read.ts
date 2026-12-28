// A table's grid as its slide's XML holds it, for one batch to edit: each row's start tag, height and children after
// its cells, and each cell's XML, text, anchor, look and spans.
import { A, descendants, kid, kids } from "../../pml/xml.ts";
import { plainText } from "../../pieces/text.ts";
import { childElements, elementRange, localName, tagName } from "../../xml/access.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import type { Unit } from "../units.ts";
import type { DeckWork } from "../work.ts";
import type * as G from "./grid.ts";
import { cellLookAt } from "./look.ts";

/** A table piece, or a cell of one: its slide, the table and the table's path. */
export type Holder = Pick<Extract<Unit, { kind: "cell" }>, "slide" | "path" | "piece">;

/** What each a:gridCol of the table holds, as written. */
function colsIn(t: XmlTokens, tbl: number): string[] {
  const grid = tbl < 0 ? undefined : kid(t, tbl, "tblGrid", A);
  return (grid === undefined ? [] : kids(t, grid, "gridCol", A)).map((c) =>
    childElements(t, c)
      .map((x) => elementRange(t, x))
      .map((g) => t.source.slice(g.from, g.to))
      .join(""),
  );
}

/** The grid of the table `u` names, from the slide's tokens `t`, `a` the DrawingML prefix with its colon. */
export function gridOf(w: DeckWork, u: Holder, t: XmlTokens, a: string): G.Grid {
  const table = u.piece.table;
  const tbl = descendants(t, u.piece.src.token, "tbl", A)[0] ?? -1;
  const rows = tbl < 0 ? [] : kids(t, tbl, "tr", A);
  return {
    widths: [...(table?.cols ?? [])],
    cols: colsIn(t, tbl),
    rows: rows.map((tr, r) => {
      const model = table?.rows[r];
      const tcs = kids(t, tr, "tc", A);
      const tail = childElements(t, tr)
        .filter((c) => localName(tagName(t, c)) !== "tc")
        .map((c) => {
          const g = elementRange(t, c);
          return t.source.slice(g.from, g.to);
        })
        .join("");
      return {
        open: `<${a}tr`,
        h: model?.h ?? 0,
        tail,
        origin: r,
        cells: tcs.map((tc, c): G.GridCell => {
          const m = model?.cells[c];
          const g = elementRange(t, tc);
          return {
            xml: t.source.slice(g.from, g.to),
            text: m === undefined ? "" : m.text.paragraphs.map(plainText).join(" "),
            origin: [r, c],
            anchor: w.bound.anchorOf(u.slide.key, "cell", [...u.path, r, c]),
            look: m === undefined ? null : cellLookAt(t, m),
            gridSpan: m?.gridSpan ?? 1,
            rowSpan: m?.rowSpan ?? 1,
            hMerge: m?.hMerge ?? false,
            vMerge: m?.vMerge ?? false,
          };
        }),
      };
    }),
  };
}
