// add_placeholder of a slide's own date, footer or slide number: the place its layout has, or gains from its master
// (footer-places.ts), made on the slide as a new slide's is, the number a field that counts itself. A title slide takes
// one as any other, since the op names it. Refused where the slide shows one of other words already, where words are
// given for a number or none for a date, or where neither its layout nor its master holds the place.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, SlideOp } from "@agentic-office/types";
import { issuedBy, mintForOp } from "../../anchors/mint.ts";
import { topShapeId } from "../../deck-write/ids.ts";
import { footerWords } from "../../pieces/footers-on.ts";
import { plainText } from "../../pieces/text.ts";
import { layoutOf, masterOf, type LayoutModel, type SlideModel } from "../../pml/index.ts";
import { fault, type SlideChain } from "./chain.ts";
import { gainedPlaces, placeOf, type FootType } from "./footer-places.ts";
import { placed, slidePlace, titlesShown } from "./footers.ts";
import { frontOf } from "./layout-write.ts";
import { invalid } from "./resolve.ts";

type AddPlaceholder = Extract<SlideOp, { op: "add_placeholder" }>;

const TYPES: Readonly<Record<string, FootType>> = { date: "dt", footer: "ftr", "slide number": "sldNum" };

/** The date's or deck-wide place an add_placeholder names, or null for one of the layout's own. */
export const footTypeOf = (name: string): FootType | null => TYPES[name.trim().toLowerCase()] ?? null;

/** The layout with the place, gained from its master where it lacks it; or why it has none. */
function layoutWith(
  chain: SlideChain,
  slide: SlideModel,
  layout: LayoutModel,
  type: FootType,
  name: string,
): RefusalReason | null {
  const master = masterOf(chain.state.deck, slide);
  const plan = chain.plan();
  const tokens = {
    master: plan.tokens(slide.master),
    layout: plan.tokens(layout.part),
  };
  const s =
    placeOf(layout, type) !== undefined || master === null
      ? null
      : gainedPlaces(master, layout, tokens, [type], "");
  if (s === null && placeOf(layout, type) === undefined)
    return invalid(
      "fill",
      `neither the slide's layout "${layout.name}" nor its master holds a ${name} place, and a save makes none on a master`,
      `a layout with a ${name} place, or one on the slide master, which PowerPoint adds under View > Slide Master > Master Layout`,
    );
  const shown = titlesShown(chain.state.deck, plan, layout);
  if (s !== null) plan.splice(layout.part, s);
  if (shown !== null) plan.splice(chain.state.deck.part, shown);
  if (s === null && shown === null) return null;
  const step = chain.step(plan);
  return step.ok ? null : step.reason;
}

export function addFoot(
  chain: SlideChain,
  op: AddPlaceholder,
  at: { readonly type: FootType; readonly slide: SlideModel; readonly index: number },
  id: OpId,
): RefusalReason | null {
  const { type, slide } = at;
  const name = op.name.trim().toLowerCase();
  const said = op.paragraphs.map((p) => p.text).join(" ");
  if (type === "sldNum" && said !== "")
    return invalid("fill", "a slide number is a field that counts itself", "no words for it");
  if (type === "dt" && said === "")
    return invalid("fill", "a date's line needs the day it shows", "the date's words");
  const held = slide.pieces.findIndex((p) => p.placeholder?.type === type);
  const has = (slide.pieces[held]?.text?.paragraphs ?? []).map(plainText).join(" ");
  if (held >= 0 && (said === "" || said === has))
    return { code: "no_change", index: at.index, why: "already_formatted" };
  if (held >= 0)
    return invalid(
      "fill",
      `the slide holds its ${name} already, {${chain.bound().anchorOf(slide.key, "piece", [held]) ?? ""}}`,
      "its words written on its own line",
    );
  const layout = layoutOf(chain.state.deck, slide);
  if (layout === null) return fault(`slide ${slide.key} has no layout`);
  const no = layoutWith(chain, slide, layout, type, name);
  if (no !== null) return no;
  const now = chain.state.deck.slides.find((s) => s.key === slide.key);
  if (now === undefined) return fault(`slide ${slide.key} is gone`);
  const words = said === "" ? footerWords(chain.state.deck.slides) : said;
  const plan = chain.plan();
  const t = plan.tokens(now.part);
  const xml = slidePlace(chain, plan, now, type, topShapeId(t) + 1, words);
  if (xml === null)
    return type === "ftr" && words === null
      ? invalid("fill", "no footer of the deck holds words to show", "the footer's words")
      : { code: "unsupported_in_v1", capability: "add_piece", anchor: op.slide };
  const front = frontOf(t);
  plan.splice(now.part, { from: front, to: front, text: xml });
  const anchor = mintForOp(chain.ctx.proposal, id, 0x8000, issuedBy(chain.state.anchors));
  return placed(chain, plan, [{ anchor, slide: op.slide, key: slide.key }], id);
}
