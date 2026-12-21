// What two items of one batch may not share: one paragraph written twice, a move and a delete of one paragraph, a
// paragraph written or moved into a piece the batch deletes, two moves to one place. A body claims its piece path; a
// piece delete claims the piece, and either refuses when the other's path lies under it. New pieces whose boxes cover
// one empty placeholder share its delete.
import type { AnchorId } from "@agentic-office/types";
import type { SlideModel } from "../pml/index.ts";
import type { BodyLoc } from "./units.ts";
import type { DeckWork } from "./work.ts";

type Overlap = { code: "batch_overlap"; first: number; second: number; anchor: AnchorId };

const under = (path: readonly number[], prefix: readonly number[]): boolean =>
  prefix.length <= path.length && prefix.every((x, k) => path[k] === x);

/** A body an op writes into: refused when another op deletes a piece that holds it. */
export function claimBody(
  w: DeckWork,
  loc: BodyLoc,
  index: number,
  anchor: AnchorId,
): Overlap | null {
  for (const [key, c] of w.claims) {
    if (c.op === index || !key.startsWith(`del:${loc.slide.key}:`)) continue;
    const path = key.slice(`del:${loc.slide.key}:`.length).split(".").map(Number);
    if (loc.path[0] !== -1 && under(loc.path, path))
      return { code: "batch_overlap", first: c.op, second: index, anchor };
  }
  w.claims.set(`body:${loc.slide.key}:${loc.path.join(".")}:${index}`, { op: index, anchor });
  return null;
}

/**
 * A piece an op deletes: refused when another op writes into a body under it, or deletes it too, but for an empty
 * placeholder several new pieces' boxes cover (`covered`), which goes once.
 */
export function claimDelete(
  w: DeckWork,
  slide: SlideModel,
  path: readonly number[],
  index: number,
  anchor: AnchorId,
  covered = false,
): Overlap | null {
  const own = `del:${slide.key}:${path.join(".")}`;
  for (const [key, c] of w.claims) {
    if (c.op === index) continue;
    if (key === own && !(covered && c.covered === true))
      return { code: "batch_overlap", first: c.op, second: index, anchor };
    if (!key.startsWith(`body:${slide.key}:`)) continue;
    const body = key.slice(`body:${slide.key}:`.length).split(":")[0]?.split(".").map(Number) ?? [];
    if (body[0] !== -1 && under(body, path))
      return { code: "batch_overlap", first: c.op, second: index, anchor };
  }
  w.claims.set(own, { op: index, anchor, covered });
  return null;
}
