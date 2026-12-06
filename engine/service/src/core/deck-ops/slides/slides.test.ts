// core/deck-ops/slides on decks written by hand: a delete takes the slide's custom-show entry and its section place
// with it and leaves every other part as it was; an add takes the slide id and part name one above every one in use and
// joins the section of the slide before it; a move reorders p:sldIdLst alone; a slide delete is refused while a
// slide-level holder is missing from the registry.
import { describe, expect, it } from "vitest";
import type { DraftRev, OpId, ProposalId, SlideKey } from "@agentic-office/types";
import { bindDeckAnchors } from "../../anchors/deck-bind.ts";
import { mintInitialDeckAnchors } from "../../anchors/deck-mint.ts";
import { DECK_HOLDERS } from "../../deck-refs/holders-list.ts";
import { holdersFor } from "../../deck-refs/holders.ts";
import { verifyDeckEffect } from "../../deck-write/verify.ts";
import { packMetrics } from "../../fit/index.ts";
import { DEFAULT_LIMITS, openPackage, packagePart, partXml, savePackage } from "../../opc/index.ts";
import type { DeckState } from "../../pieces/state.ts";
import { deckBytes, textBox } from "../../pml/deck.fixture.ts";
import { readDeck, type DeckModel } from "../../pml/index.ts";
import { applySlideOps } from "./index.ts";
import { newSlideId } from "./pres.ts";

const CTX = {
  base: 0 as DraftRev,
  draft: 1 as DraftRev,
  proposal: "p" as ProposalId,
  firstOp: 1 as OpId,
  classes: true,
  usedParts: new Set<string>(),
  fonts: packMetrics(),
};

function entropy(): { bytes: (n: number) => Uint8Array } {
  let x = 11;
  return {
    bytes: (n) =>
      Uint8Array.from({ length: n }, () => {
        x = (Math.imul(x, 1_103_515_245) + 12_345) >>> 0;
        return x >>> 24;
      }),
  };
}

function open(bytes: Uint8Array): DeckState {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!r.ok) throw new Error(r.refusal.reason);
  const m = readDeck(r.doc);
  if (!m.ok) throw new Error(m.refusal.reason);
  return { doc: r.doc, deck: m.model, anchors: mintInitialDeckAnchors(m.model, entropy()) };
}

const SECTIONS =
  '<p:custShowLst><p:custShow name="Short" id="0"><p:sldLst><p:sld r:id="rIdS1"/><p:sld r:id="rIdS2"/></p:sldLst></p:custShow></p:custShowLst>' +
  '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst><p14:section name="A" id="{00000000-0000-4000-8000-000000000001}"><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/></p14:sldIdLst></p14:section>' +
  '<p14:section name="B" id="{00000000-0000-4000-8000-000000000002}"><p14:sldIdLst><p14:sldId id="258"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>';

function threeSlides(): DeckState {
  return open(
    deckBytes({
      slides: [
        { id: 256, part: 1, shapes: textBox(2, "One") },
        { id: 257, part: 2, shapes: textBox(2, "Two") },
        { id: 258, part: 3, shapes: textBox(2, "Three") },
      ],
      presentationTail: SECTIONS,
    }),
  );
}

const slideAnchor = (s: DeckState, i: number) => {
  const slide = s.deck.slides[i];
  const a =
    slide === undefined
      ? null
      : bindDeckAnchors(s.deck, s.anchors).anchorOf(slide.key, "slide", []);
  if (a === null) throw new Error(`no slide ${i}`);
  return a;
};

function saved(s: DeckState, next: DeckState): DeckState {
  const back = open(savePackage(next.doc));
  return { ...back, anchors: next.anchors };
}

const presText = (s: DeckState): string => {
  const r = partXml(s.doc, "/ppt/presentation.xml");
  return r?.ok === true ? r.xml.text : "";
};

describe("core/deck-ops/slides", () => {
  it("deletes a slide with its custom-show entry and section place, every other part as it was", () => {
    const s = threeSlides();
    const r = applySlideOps(
      s,
      [{ op: "delete_slide", slide: slideAnchor(s, 1), expect: "untitled", links: "refuse" }],
      CTX,
    );
    if (!r.ok) throw new Error(`refused ${r.reason.code}`);
    expect(r.next.deck.slides.map((x) => x.key)).toEqual([256, 258]);
    expect(r.next.deck.customShows[0]?.entries.map((e) => e.slide)).toEqual([256]);
    expect(r.next.deck.sections.map((x) => x.slides)).toEqual([[256], [258]]);
    expect(packagePart(r.next.doc, "/ppt/slides/slide2.xml")).toBeUndefined();
    expect(r.removedWith).toEqual([
      'slide 2\'s place in section "A"',
      'slide 2 from custom show "Short"',
    ]);
    expect(verifyDeckEffect(s, saved(s, r.next), r.effect, CTX.fonts)).toEqual([]);
  });

  it("adds a slide with the next id and part name, in the section of the slide before it", () => {
    const s = threeSlides();
    const r = applySlideOps(
      s,
      [{ op: "add_slide", layout: "blank", after: slideAnchor(s, 1), fill: {}, notes: null }],
      CTX,
    );
    if (!r.ok) throw new Error(`refused ${r.reason.code}`);
    const keys = r.next.deck.slides.map((x) => x.key);
    expect(keys).toEqual([256, 257, 259, 258]);
    expect(r.next.deck.slides[2]?.part).toBe("/ppt/slides/slide4.xml");
    expect(r.next.deck.sections.map((x) => x.slides)).toEqual([[256, 257, 259], [258]]);
    expect(r.slides.map((x) => [x.change, x.number.after])).toEqual([["added", 3]]);
    expect(verifyDeckEffect(s, saved(s, r.next), r.effect, CTX.fonts)).toEqual([]);
  });

  it("moves a slide by its p:sldIdLst entry, into the section it lands in", () => {
    const s = threeSlides();
    const r = applySlideOps(
      s,
      [
        {
          op: "move_slide",
          slide: slideAnchor(s, 0),
          expect: "untitled",
          after: slideAnchor(s, 2),
        },
      ],
      CTX,
    );
    if (!r.ok) throw new Error(`refused ${r.reason.code}`);
    expect(r.next.deck.slides.map((x) => x.key)).toEqual([257, 258, 256]);
    expect(r.next.deck.sections.map((x) => x.slides)).toEqual([[257], [258, 256]]);
    expect(r.effect.parts).toEqual(["/ppt/presentation.xml"]);
    expect(presText(r.next)).toContain(
      '<p:sldId id="257" r:id="rIdS2"/><p:sldId id="258" r:id="rIdS3"/><p:sldId id="256" r:id="rIdS1"/>',
    );
  });

  it("refuses a slide delete while a slide-level holder is missing from the registry", () => {
    expect(holdersFor(["slide_deleted"], DECK_HOLDERS).ok).toBe(true);
    const lacking = DECK_HOLDERS.filter((h) => h.kind !== "custom_shows");
    const found = holdersFor(["slide_deleted"], lacking);
    expect(found.ok ? [] : found.missing).toEqual(["custom_shows"]);
  });

  it("takes a new slide id one above the largest in use, else the lowest free one", () => {
    const deck = (keys: readonly number[]): DeckModel =>
      ({ slides: keys.map((key) => ({ key: key as SlideKey })) }) as unknown as DeckModel;
    expect(newSlideId(deck([256, 300]))).toBe(301);
    expect(newSlideId(deck([]))).toBe(256);
    expect(newSlideId(deck([256, 2 ** 31 - 1]))).toBe(257);
  });
});
