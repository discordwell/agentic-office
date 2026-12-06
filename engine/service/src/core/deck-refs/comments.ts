// The comments holder: a modern comment (PowerPoint 2021's threaded comments) anchors to a slide's creation id and to
// a shape by its id, in an ac:spMk of the comment part the slide relates to. Deleting a piece a comment is anchored to
// refuses with would_break_links, kind comment. Legacy comments anchor to a point on the slide, not to a shape, and a
// piece delete leaves them true.
import { partXml, relationshipsOf } from "../opc/index.ts";
import { attr } from "../pml/xml.ts";
import { isElement, localName, tagName } from "../xml/access.ts";
import {
  inSlide,
  NOTHING,
  type DeckReferenceHolder,
  type HolderContext,
  type HolderResult,
  type SlideChange,
} from "./holders.ts";

const MODERN = "http://schemas.microsoft.com/office/2018/10/relationships/comments";

/** The shape ids the slide's modern comments anchor to. */
export function commentedIds(
  ctx: Pick<HolderContext, "doc">,
  change: Pick<SlideChange, "slide">,
): Set<number> {
  const out = new Set<number>();
  for (const r of relationshipsOf(ctx.doc, change.slide.part)) {
    if (r.type !== MODERN || r.part === null) continue;
    const read = partXml(ctx.doc, r.part);
    if (read === undefined || !read.ok) continue;
    const t = read.xml.tokens;
    for (let i = 0; i < t.count; i++) {
      if (!isElement(t, i) || localName(tagName(t, i)) !== "spMk") continue;
      const id = Number(attr(t, i, "id"));
      if (Number.isInteger(id)) out.add(id);
    }
  }
  return out;
}

function rewrite(ctx: HolderContext, change: SlideChange): HolderResult {
  if (change.deleted.length === 0) return NOTHING;
  const commented = commentedIds(ctx, change);
  const hit = change.deleted.filter((d) => d.ids.some((id) => commented.has(id)));
  if (hit.length === 0) return NOTHING;
  const slide = ctx.bound.anchorOf(change.slide.key, "slide", []);
  const number = ctx.bound.deck.slides.findIndex((s) => s.key === change.slide.key) + 1;
  if (slide === null) return NOTHING;
  return {
    ok: false,
    reason: {
      code: "would_break_links",
      slide,
      links: hit.map((d) => ({ from: d.anchor, slide: number, kind: "comment" as const })),
    },
  };
}

export const COMMENTS: DeckReferenceHolder = inSlide("comments", ["piece_deleted"], rewrite);
