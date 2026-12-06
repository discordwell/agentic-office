// move_slide: the slide's p:sldId entry moves after the slide `after` names, or first, and the slide leaves its section
// for the one it lands in. Slide-number fields keep their cached text, which PowerPoint and LibreOffice draw again from
// the position (inferred). A slide already where it would land is no change.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, SlideKey, SlideOp } from "@agentic-office/types";
import { landingSection, sectionIndexOf, sectionSplices } from "../../deck-refs/sections.ts";
import { fault, type SlideChain } from "./chain.ts";
import { landedAt, landingAfter } from "./place.ts";
import { moveSlideEntry } from "./pres.ts";
import { slideAt } from "./resolve.ts";
import { editSection } from "./sections.ts";

type Move = Extract<SlideOp, { op: "move_slide" }>;
type Spot = ReturnType<typeof landingAfter>;
type Landing = Extract<ReturnType<typeof landingSection>, { ok: true }>;

/** The slide's p:sldId entry and the section lists written, then the section it landed in checked. */
function written(
  chain: SlideChain,
  key: SlideKey,
  l: Spot,
  section: Landing,
  stays: boolean,
): RefusalReason | null {
  const deck = chain.state.deck;
  const plan = chain.plan();
  const t = plan.tokens(deck.part);
  if (!stays) for (const s of moveSlideEntry(t, key, l.prev)) plan.splice(deck.part, s);
  if (deck.sections.length > 0 && !(stays && section.make !== undefined))
    for (const s of sectionSplices(t, key, section.section, l.prev)) plan.splice(deck.part, s);
  const s = chain.step(plan);
  if (!s.ok) return s.reason;
  const want = section.section === null ? null : (deck.sections[section.section]?.name ?? null);
  const got = chain.state.deck.sections.find((x) => x.slides.includes(key))?.name ?? null;
  return want === got
    ? null
    : fault(`slide ${key} landed in section "${got ?? ""}", not "${want ?? ""}"`);
}

export function moveSlide(
  chain: SlideChain,
  op: Move,
  index: number,
  id: OpId,
): RefusalReason | null {
  const at = slideAt(chain.bound(), op.slide, null);
  if (!at.ok) return at.reason;
  const after = op.after === "start" ? null : op.after;
  if (after === op.slide) return { code: "no_change", index, why: "already_formatted" };
  const l = landingAfter(chain, after, op.slide);
  const deck = chain.state.deck;
  const section = landingSection(deck, l.prev, l.next, op.section);
  if (!section.ok) return section.reason;
  const key = at.value.slide.key;
  const stays = chain.order.indexOf(op.slide) === l.at;
  if (stays && section.section === sectionIndexOf(deck, key) && section.make === undefined)
    return { code: "no_change", index, why: "already_formatted" };
  const w = written(chain, key, l, section, stays);
  if (w !== null) return w;
  landedAt(chain, op.slide, l, false);
  chain.name({ op: id, anchor: op.slide, kind: "slide", box: null });
  chain.row(id, op.slide, "moved");
  return section.make === undefined
    ? null
    : editSection(
        chain,
        { op: "section_start", name: section.make, slide: op.slide, expect: op.expect },
        index,
        id,
      );
}
