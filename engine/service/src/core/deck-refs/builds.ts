// The builds holder: a p:bldP or p:bldGraphic names a shape the main sequence builds. It goes with the shape's last
// effect, whether the piece was deleted or every bullet it built left the box; otherwise it is kept, since a build
// names the shape and not its paragraphs.
import { attr, descendants, int, kid, P } from "../pml/xml.ts";
import { childElements } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import {
  inSlide,
  NOTHING,
  type DeckReferenceHolder,
  type HolderContext,
  type HolderResult,
  type SlideChange,
} from "./holders.ts";

function inside(t: XmlTokens, el: number, removed: ReadonlySet<number>): boolean {
  for (let p: number = el; p !== -1; p = t.parent[p] ?? -1) if (removed.has(p)) return true;
  return false;
}

/** The spids the timing's time nodes still animate, the build list left out. */
function animated(t: XmlTokens, timing: number, removed: ReadonlySet<number>): Set<number> {
  const list = kid(t, timing, "tnLst", P);
  if (list === undefined) return new Set();
  return new Set(
    descendants(t, list, "spTgt", P)
      .filter((s) => !inside(t, s, removed))
      .flatMap((s) => int(attr(t, s, "spid")) ?? []),
  );
}

function rewrite(ctx: HolderContext, change: SlideChange): HolderResult {
  const tm = change.slide.timing;
  if (tm === null) return NOTHING;
  const t = change.t;
  const list = kid(t, tm.src.token, "bldLst", P);
  if (list === undefined) return NOTHING;
  const deleted = new Set(change.deleted.flatMap((d) => d.ids));
  const touched = new Set([...deleted, ...change.bodies.map((b) => b.spid)]);
  const still = animated(t, tm.src.token, ctx.removed);
  const removed: string[] = [];
  for (const b of childElements(t, list)) {
    const spid = int(attr(t, b, "spid"));
    if (spid === null || !touched.has(spid) || still.has(spid) || inside(t, b, ctx.removed))
      continue;
    ctx.removed.add(b);
    const of =
      change.deleted.find((d) => d.ids.includes(spid))?.anchor ??
      change.bodies.find((x) => x.spid === spid)?.anchor;
    removed.push(`the build of {${of ?? spid}}`);
  }
  return { ok: true, edits: [], removed, said: [] };
}

export const BUILDS: DeckReferenceHolder = inSlide(
  "builds",
  ["piece_deleted", "paragraphs"],
  rewrite,
);
