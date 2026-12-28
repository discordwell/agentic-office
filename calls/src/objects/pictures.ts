// The pictures of a file's lines: each by the block that shows it and its place among that block's, as the engine's
// operations count them.
import { frameOf, keptByRun, picturesOf, viewOf, type ViewBlock } from "@agentic-office/service/core";
import type { AnchorId } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import type { Picture } from "./types.ts";

/** Where a picture's id leads: a block, and which of its pictures, from 1. */
export interface PictureAt {
  readonly line: Laid;
  readonly anchor: AnchorId;
  readonly nth: number;
  /** Its element, by its place in its part's tokens. */
  readonly el: number;
  readonly picture: Picture;
}

const FOUND = new WeakMap<Layout, ReadonlyMap<Laid, readonly PictureAt[]>>();

/** Points to a tenth. */
export const rounded = (points: number): number => Math.round(points * 10) / 10;

const pictured = keptByRun<readonly ViewBlock[]>();
/** The blocks that show a picture. */
const picturedIn = (blocks: readonly ViewBlock[]): ViewBlock[] =>
  pictured(blocks, [], [], (from, to) => blocks.slice(from, to).filter((b) => picturesOf(b.source).length > 0)).flat();

/** The pictures of each line that shows one. */
export function picturesOn(layout: Layout): ReadonlyMap<Laid, readonly PictureAt[]> {
  const had = FOUND.get(layout);
  if (had !== undefined) return had;
  const view = viewOf(layout.doc);
  const parts = new Map(view.wdoc.stories.map((s) => [s.scope, s.named] as const));
  const out = view.stories.flatMap((s) =>
    picturedIn(s.blocks).flatMap((b): PictureAt[] => {
      const shown = picturesOf(b.source);
      const [n, line, anchor] = [parts.get(b.scope), layout.lineOn(b), layout.anchorAt(b.scope, b.path)];
      if (shown.length === 0 || n === undefined || line === undefined || anchor === undefined) return [];
      return shown.flatMap((p, k): PictureAt[] => {
        const f = frameOf(n, p.el);
        if (f === null) return [];
        const picture = {
          id: `${anchor}.${k + 1}`,
          kind: f.kind,
          alt: p.alt,
          width: rounded(f.width),
          height: rounded(f.height),
          floating: p.construct !== "drawing.inline",
        };
        return [{ line, anchor, nth: k + 1, el: p.el, picture }];
      });
    }),
  );
  const on = Map.groupBy(out, (p) => p.line);
  FOUND.set(layout, on);
  return on;
}
