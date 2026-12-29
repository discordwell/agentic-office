// What once harmed somebody's deck when several new pieces were written in one call: the whole call was refused.
import type { DraftRev, Emu, OpId, ProposalId } from "@agentic-office/types";
import { expect, test } from "vitest";
import { bindDeckAnchors, mintInitialDeckAnchors } from "../anchors/index.ts";
import { packMetrics } from "../fit/index.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { deckBytes } from "../pml/deck.fixture.ts";
import { readDeck } from "../pml/index.ts";
import { applyDeckWrites, type DeckTextOp } from "./index.ts";

const inches = (n: number): Emu => Math.round(n * 914_400) as Emu;
/** An empty place for content at x 0.5 y 1.5, 9 × 5 in. */
const EMPTY = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="empty"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${inches(0.5)}" y="${inches(1.5)}"/><a:ext cx="${inches(9)}" cy="${inches(5)}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`;

function opened(bytes: Uint8Array): DeckState {
  const file = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const read = file.ok ? readDeck(file.doc) : null;
  if (!file.ok || read?.ok !== true) throw new Error("the deck was not read");
  let n = 0;
  return { doc: file.doc, deck: read.model, anchors: mintInitialDeckAnchors(read.model, { bytes: (count) => Uint8Array.from({ length: count }, () => (n = (n * 73 + 41) % 256)) }) };
}

test("three charts of one call, each in a box of its own over the slide's empty place, are all written, and the place goes once", () => {
  const deck = opened(deckBytes({ slides: [{ id: 256, part: 1, shapes: EMPTY }] }));
  const slide = bindDeckAnchors(deck.deck, deck.anchors).anchorOf(deck.deck.slides[0]?.key ?? (0 as never), "slide", []);
  if (slide === null) throw new Error("the slide has no name");
  const charts = ["Fees", "Crew", "Days"].map((title, k): DeckTextOp => ({ op: "add_chart", kind: "column", slide, into: null, box: { x: inches(0.5 + 3 * k), y: inches(2), w: inches(2.8), h: inches(3) }, title, categories: ["Gig", "Yawl"], series: [{ name: title, values: [4, 6] }], alt: null, numberFormat: null }));
  const r = applyDeckWrites(deck, charts, { base: 0 as DraftRev, draft: 1 as DraftRev, proposal: "p" as ProposalId, firstOp: 1 as OpId, classes: true, usedParts: new Set(), fonts: packMetrics() });
  expect(r.ok ? r.next.deck.slides[0]?.pieces.map((p) => p.kind) : r.reason).toEqual(["chart", "chart", "chart"]);
});
