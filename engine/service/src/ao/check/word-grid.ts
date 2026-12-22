// The tables of a Word file whose columns are all equally wide while their cells ask for other widths (widthsAsked).
import type { OpenDocument } from "@agentic-office/contracts";
import { viewOf } from "../../core/index.ts";
import { widthsAsked } from "../../core/wml/index.ts";

export interface EvenGrid {
  /** Its place among the text's tables, from 0. */
  readonly at: number;
  /** What the cells of a row ask for, in points. */
  readonly cells: readonly number[];
}

export function evenGrids(doc: OpenDocument): EvenGrid[] {
  const body = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  return body.blocks
    .filter((b) => b.k === "tbl")
    .flatMap((t, at) => {
      const cells = widthsAsked(body.named, t.at);
      return cells === null ? [] : [{ at, cells: cells.map((w) => w / 20) }];
    });
}
