// duplicate_slide: a copy of the slide and the parts it owns (copy.ts) lands right after its source, or after `after`,
// with a new p:sldId, a new p14:creationId when the source has one, so two slides never share one (inferred to matter
// to PowerPoint, whose modern comments anchor to it), and the section of the slide before it, which is its source's
// when it lands right after it. Every unit of the copy gets a new anchor, mapped in the receipt from its source's;
// then the op's `replace` items run on the copy. The copy joins no custom show (inferred: PowerPoint lists a slide
// in a custom show only when a person adds it).
import type { RefusalReason } from "@agentic-office/contracts";
import {
  ANCHOR_ALPHABET,
  type AnchorId,
  type OpId,
  type PartName,
  type SlideOp,
} from "@agentic-office/types";
import { mintSlideForOp } from "../../anchors/deck-mint.ts";
import { issuedBy, mintForOp } from "../../anchors/mint.ts";
import { landingSection, sectionSplices } from "../../deck-refs/sections.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import { relType } from "../../deck-write/parts.ts";
import { partKey } from "../../opc/index.ts";
import type { DeckModel, SlideModel } from "../../pml/index.ts";
import { descendants, P14, P188 } from "../../pml/xml.ts";
import { spliceXml } from "../../xml/patch.ts";
import { elementRange } from "../../xml/access.ts";
import { fault, type SlideChain } from "./chain.ts";
import { copier, copyName, copyPart, type Copier } from "./copy.ts";
import { replaceOps } from "./dup-replace.ts";
import { ownIds } from "./own-ids.ts";
import { landedAt, landingAfter } from "./place.ts";
import { idSplices, insertSlideEntry, newSlideId } from "./pres.ts";
import { slideAt } from "./resolve.ts";

type Duplicate = Extract<SlideOp, { op: "duplicate_slide" }>;

/** A creation id from the proposal and the op that no slide of the deck uses: an anchor's bits, as anchors mint. */
export function creationIdFor(chain: SlideChain, op: OpId, deck: DeckModel): number {
  const used = new Set(deck.slides.flatMap((s) => s.creationId ?? []));
  for (let k = 0; ; k++) {
    const a = mintForOp(chain.ctx.proposal, op, 0x10000 + k, new Set());
    const n =
      a.split("").reduce((x, ch) => x * 32 + Math.max(0, ANCHOR_ALPHABET.indexOf(ch)), 0) >>> 0;
    if (n > 0 && !used.has(n)) return n;
  }
}

/** The slide part's text with its p14:creationId set, no shape id twice and no name for the comments left behind, or undefined to copy its bytes. */
function slideText(c: Copier, slide: SlideModel, id: number | null): string | undefined {
  const t = c.plan.tokens(slide.part);
  const el = id === null ? undefined : descendants(t, t.root, "creationId", P14)[0];
  const edits = [
    ...(el === undefined ? [] : [setAttribute(t, el, "val", String(id))]),
    ...ownIds(t, slide),
    ...descendants(t, t.root, "commentRel", P188).map((r) => ({ ...elementRange(t, t.parent[r] ?? r), text: "" })),
  ];
  return edits.length === 0 ? undefined : spliceXml(t.source, edits);
}

/** The copy's parts in the plan, its notes' relationship back pointing at the copy; its slide part's name. */
function copySlide(c: Copier, slide: SlideModel, creationId: number | null): PartName {
  const name = copyName(c, slide.part);
  if (slide.notes !== null)
    copyPart(c, slide.notes.part, { retarget: new Map([[partKey(slide.part), name]]) });
  const text = slideText(c, slide, creationId);
  return copyPart(c, slide.part, { name, ...(text === undefined ? {} : { text }) });
}

export function duplicateSlide(chain: SlideChain, op: Duplicate, id: OpId): RefusalReason | null {
  const at = slideAt(chain.bound(), op.slide, null);
  if (!at.ok) return at.reason;
  const src = at.value.slide;
  const deck = chain.state.deck;
  const l = landingAfter(chain, op.after === "start" ? null : (op.after ?? op.slide), null);
  const section = landingSection(deck, l.prev, l.next, undefined);
  if (!section.ok) return section.reason;
  const plan = chain.plan();
  const c = copier(chain.state.doc, plan, chain.used());
  const creation = src.creationId === null ? null : creationIdFor(chain, id, deck);
  const part = copySlide(c, src, creation);
  const key = newSlideId(deck);
  const rel = plan.relate(deck.part, relType("slide"), { part });
  const t = plan.tokens(deck.part);
  plan.splice(deck.part, insertSlideEntry(t, l.prev, key, rel));
  for (const s of [...idSplices(t), ...sectionSplices(t, key, section.section, l.prev)]) plan.splice(deck.part, s);
  const step = chain.step(plan, (next) => {
    const copy = next.slides.find((s) => s.key === key);
    if (copy === undefined) return { moved: [], made: [], slides: [], removed: [] };
    const entries = mintSlideForOp(
      next,
      copy,
      chain.ctx.proposal,
      id,
      issuedBy(chain.state.anchors),
    );
    return { moved: [], made: [], slides: [{ op: id, entries }], removed: [] };
  });
  if (!step.ok) return step.reason;
  const copy = chain.state.deck.slides.find((s) => s.key === key);
  const anchor = copy === undefined ? null : chain.slideAnchor(key);
  if (copy === undefined || anchor === null)
    return fault(`the copy of slide ${src.key} is not in the deck`);
  mapFrom(chain, id, src, copy);
  chain.fitAll(key);
  if (c.dropped > 0) chain.said.push(`the comments of slide ${at.value.index + 1} were not copied`);
  landedAt(chain, anchor, l, true);
  chain.row(id, anchor, "duplicated");
  if (op.replace.length === 0) return null;
  const index = chain.state.deck.slides.indexOf(copy);
  const ops = replaceOps(chain.bound(), copy, index, op.replace, op.slide);
  return Array.isArray(ops) ? chain.write(ops, id) : ops;
}

/** Each unit of the copy made, with the anchor of its source's unit at the same place. */
function mapFrom(chain: SlideChain, op: OpId, src: SlideModel, copy: SlideModel): void {
  const bound = chain.bound();
  const n = chain.state.deck.slides.indexOf(copy) + 1;
  for (const e of chain.state.anchors.entries) {
    if (e.slide !== copy.key) continue;
    const from: AnchorId | null = bound.anchorOf(src.key, e.kind, e.path);
    chain.made.push({ op, anchor: e.anchor, kind: e.kind, slide: n, label: "", from });
  }
}
