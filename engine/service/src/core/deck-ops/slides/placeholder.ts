// add_placeholder: a placeholder of the slide's own layout that the slide does not hold, made as a new slide's is
// (new-slide.ts: no box, size or font of its own, so it takes the layout's place and look) in front of the piece
// `before` names, or of every piece, then its paragraphs written through core/deck-write's insert_paragraphs, which
// gives them its class's look. `replaces` names a text box of the slide that goes first: a title a deck keeps in a
// text box, where the layout's title was deleted, becomes the layout's title, read where the box was read. A layout
// with no placeholder of the name, or a slide that holds it already, refuses. A slide's date, footer or number goes
// through slide-foot.ts.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, SlideKey, SlideOp } from "@agentic-office/types";
import { issuedBy, mintForOp } from "../../anchors/mint.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { topShapeId } from "../../deck-write/ids.ts";
import {
  layoutOf,
  placeholderName,
  type LayoutModel,
  type PlaceholderModel,
  type SlideModel,
} from "../../pml/index.ts";
import { A, P } from "../../pml/xml.ts";
import { fault, type SlideChain } from "./chain.ts";
import { frontOf } from "./layout-write.ts";
import { FOOTERS, placeholderXml } from "./new-slide.ts";
import { invalid, slideAt } from "./resolve.ts";
import { addFoot, footTypeOf } from "./slide-foot.ts";

type AddPlaceholder = Extract<SlideOp, { op: "add_placeholder" }>;

const fold = (s: string): string => s.trim().toLowerCase();

/** The layout's placeholder the op names, which the slide must not hold. */
function wanted(
  chain: SlideChain,
  slide: SlideModel,
  layout: LayoutModel,
  name: string,
): PlaceholderModel | RefusalReason {
  const deck = chain.state.deck;
  const own = layout.placeholders.filter((p) => !FOOTERS.has(p.type));
  const ph = own.find((p) => fold(p.name) === fold(name));
  if (ph === undefined)
    return {
      code: "placeholder_not_found",
      layout: layout.name,
      name,
      placeholders: own.map((p) => p.name),
    };
  const i = slide.pieces.findIndex(
    (p) => p.placeholder !== null && fold(placeholderName(deck, slide, p) ?? "") === fold(ph.name),
  );
  const held = i < 0 ? null : chain.bound().anchorOf(slide.key, "piece", [i]);
  return held === null
    ? ph
    : invalid(
        "fill",
        `the slide holds its ${ph.name} already, {${held}}`,
        `its words written into {${held}}`,
      );
}

/** The piece `anchor` names, at the slide's top level; `box`: a text box, no placeholder. */
function pieceOf(
  chain: SlideChain,
  slide: SlideModel,
  anchor: AnchorId,
  box: boolean,
): { readonly i: number; readonly name: string } | RefusalReason {
  const n = chain.bound().nodeOf(anchor);
  const i = n?.slide === slide.key && n.kind === "piece" && n.path.length === 1 ? n.path[0] : -1;
  const p = i === undefined ? undefined : slide.pieces[i];
  if (i !== undefined && p !== undefined && (!box || (p.kind === "text" && p.placeholder === null)))
    return { i, name: p.name };
  return {
    code: "wrong_unit",
    anchor,
    is: n?.kind ?? "piece",
    wants: box ? "a text box of the slide" : "a piece of the slide",
    tool: null,
    suggestion: null,
  };
}

export function addPlaceholder(
  chain: SlideChain,
  op: AddPlaceholder,
  index: number,
  id: OpId,
): RefusalReason | null {
  const at = slideAt(chain.bound(), op.slide, null);
  if (!at.ok) return at.reason;
  const slide = at.value.slide;
  const foot = footTypeOf(op.name);
  if (foot !== null) return addFoot(chain, op, { type: foot, slide, index }, id);
  const layout = layoutOf(chain.state.deck, slide);
  if (layout === null) return fault(`slide ${slide.key} has no layout`);
  const ph = wanted(chain, slide, layout, op.name);
  if ("code" in ph) return ph;
  if (op.paragraphs.length === 0)
    return invalid("fill", `no words for the slide's ${ph.name}`, "its words, a paragraph or more");
  const before = op.before === undefined ? null : pieceOf(chain, slide, op.before, false);
  if (before !== null && "code" in before) return before;
  if (op.replaces !== undefined) {
    const box = pieceOf(chain, slide, op.replaces, true);
    if ("code" in box) return box;
    const r = chain.write(
      [{ op: "delete_units", targets: [{ anchor: op.replaces, expect: box.name }] }],
      id,
    );
    if (r !== null) return r;
  }
  return made(chain, op, id, { key: slide.key, layout, ph });
}

/** The placeholder spliced in, its anchor minted, and its paragraphs written. */
function made(
  chain: SlideChain,
  op: AddPlaceholder,
  id: OpId,
  x: { readonly key: SlideKey; readonly layout: LayoutModel; readonly ph: PlaceholderModel },
): RefusalReason | null {
  const index = chain.state.deck.slides.findIndex((s) => s.key === x.key);
  const slide = chain.state.deck.slides[index];
  if (slide === undefined) return fault(`slide ${x.key} is gone`);
  const plan = chain.plan();
  const t = plan.tokens(slide.part);
  if (prefixFor(t, P) !== "p" || prefixFor(t, A) !== "a")
    return { code: "unsupported_in_v1", capability: "add_piece", anchor: op.slide };
  // The piece it goes before, found again in the slide the box's delete left.
  const before = op.before === undefined ? null : pieceOf(chain, slide, op.before, false);
  if (before !== null && "code" in before) return before;
  const lang = /\slang="([^"]+)"/u.exec(t.source)?.[1] ?? "en-US";
  const xml = placeholderXml(
    { layoutTokens: plan.tokens(x.layout.part), lang, habit: () => null },
    x.ph,
    topShapeId(t) + 1,
  );
  const from = before === null ? frontOf(t) : (slide.pieces[before.i]?.src.from ?? frontOf(t));
  plan.splice(slide.part, { from, to: from, text: xml });
  const anchor = mintForOp(chain.ctx.proposal, id, 0x8000, issuedBy(chain.state.anchors));
  const to = op.before === undefined ? { lastIn: op.slide } : { before: op.before };
  const s = chain.step(plan, () => ({
    moved: [],
    made: [{ op: id, anchor, kind: "piece", to }],
    slides: [],
    removed: [],
  }));
  if (!s.ok) return s.reason;
  chain.made.push({ op: id, anchor, kind: "piece", slide: index + 1, label: "", from: null });
  const r = chain.write(
    [{ op: "insert_paragraphs", anchor, where: "end", paragraphs: op.paragraphs }],
    id,
  );
  if (r !== null) return r;
  chain.fitAll(slide.key);
  return null;
}
