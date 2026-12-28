// The comments holder: a modern comment (PowerPoint 2021's threaded comments) anchors to a slide's creation id and to
// a shape by its id, in a list of monikers in the comment part the slide relates to. A comment whose shape is deleted
// stays with its answers: it now stands at the slide, in the place it had, as a comment on no shape does. Legacy
// comments anchor to a point on the slide, not to a shape, and a piece delete leaves them true.
import { partXml, relationshipsOf } from "../opc/index.ts";
import type { PartName } from "@agentic-office/types";
import { attr, int } from "../pml/xml.ts";
import { childElements, elementRange, isElement, localName, namespaceOf, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import {
  inSlide,
  NOTHING,
  type DeckReferenceHolder,
  type HolderContext,
  type HolderResult,
  type PartSplice,
  type SlideChange,
} from "./holders.ts";

const MODERN = "http://schemas.microsoft.com/office/2018/10/relationships/comments";
/** The namespaces of the monikers that name a deck and a slide, and a drawing's shapes. */
const PC = "http://schemas.microsoft.com/office/powerpoint/2013/main/command";
const AC = "http://schemas.microsoft.com/office/drawing/2013/main/command";

const partsOf = (ctx: Pick<HolderContext, "doc">, slide: PartName): { part: PartName; t: XmlTokens }[] =>
  relationshipsOf(ctx.doc, slide).flatMap((r) => {
    if (r.type !== MODERN || r.part === null) return [];
    const read = partXml(ctx.doc, r.part);
    return read === undefined || !read.ok ? [] : [{ part: r.part, t: read.xml.tokens }];
  });

/** The splices that stand a comment at its slide: `list`, the monikers that led to a shape at `box`, becomes the slide's. */
function atSlide(t: XmlTokens, list: number, box: { readonly x: number; readonly y: number }): PartSplice["splice"][] {
  const kids = childElements(t, list);
  const slide = kids.find((k) => localName(tagName(t, k)) === "sldMk" && namespaceOf(t, k) === PC);
  if (slide === undefined) return [];
  const names = ["cId", "sldId"].flatMap((n) => (attr(t, slide, n) === undefined ? [] : [` ${n}="${attr(t, slide, n)}"`])).join("");
  const comment = t.parent[list] ?? list;
  const pos = childElements(t, comment).find((k) => localName(tagName(t, k)) === "pos");
  const from = { x: pos === undefined ? 0 : (int(attr(t, pos, "x")) ?? 0), y: pos === undefined ? 0 : (int(attr(t, pos, "y")) ?? 0) };
  const pfx = tagName(t, comment).slice(0, -localName(tagName(t, comment)).length);
  const place = `<${pfx}pos x="${Math.round(from.x + box.x)}" y="${Math.round(from.y + box.y)}"/>`;
  return [
    { ...elementRange(t, list), text: `<pc:sldMkLst xmlns:pc="${PC}"><pc:docMk/><pc:sldMk${names}/></pc:sldMkLst>${pos === undefined ? place : ""}` },
    ...(pos === undefined ? [] : [{ ...elementRange(t, pos), text: place }]),
  ];
}

function rewrite(ctx: HolderContext, change: SlideChange): HolderResult {
  if (change.deleted.length === 0) return NOTHING;
  const beside: PartSplice[] = [];
  let kept = 0;
  for (const { part, t } of partsOf(ctx, change.slide.part)) {
    const seen = new Set<number>();
    for (let i = 0; i < t.count; i++) {
      const list = t.parent[i] ?? -1;
      if (!isElement(t, i) || namespaceOf(t, i) !== AC || seen.has(list)) continue;
      const id = int(attr(t, i, "id"));
      const gone = id === null ? undefined : change.deleted.find((d) => d.ids.includes(id));
      if (gone === undefined) continue;
      seen.add(list);
      const splices = atSlide(t, list, gone.piece.box);
      if (splices.length > 0) kept++;
      beside.push(...splices.map((splice) => ({ part, splice })));
    }
  }
  if (kept === 0) return NOTHING;
  return { ...NOTHING, beside, said: [kept === 1 ? "its comment stays, now at the slide" : `its ${kept} comments stay, now at the slide`] };
}

export const COMMENTS: DeckReferenceHolder = inSlide("comments", ["piece_deleted"], rewrite);
