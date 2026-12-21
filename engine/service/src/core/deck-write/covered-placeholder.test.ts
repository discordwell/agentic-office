// An empty content placeholder that new pieces' boxes cover goes once for all of them; another item of the batch
// that deletes it by its anchor, or writes words into it, still conflicts with any of them: batch_overlap.
import { describe, expect, it } from "vitest";
import type { AnchorId, DraftRev, Emu, OpId, ProposalId } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { packMetrics } from "../fit/index.ts";
import { deckBytes } from "../pml/deck.fixture.ts";
import { openDeckState } from "../pml/deck-state.fixture.ts";
import type { DeckState } from "../pieces/state.ts";
import { applyDeckWrites, type DeckTextOp } from "./index.ts";

const CTX = {
  base: 0 as DraftRev,
  draft: 1 as DraftRev,
  proposal: "p" as ProposalId,
  firstOp: 1 as OpId,
  classes: true,
  usedParts: new Set<string>(),
  fonts: packMetrics(),
};

const IN = 914_400;
const inches = (n: number): Emu => Math.round(n * IN) as Emu;

/** A slide's empty content placeholder at x 0.5 y 1.5, 9 × 5 in. */
const EMPTY_CONTENT =
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="empty slot"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${inches(0.5)}" y="${inches(1.5)}"/><a:ext cx="${inches(9)}" cy="${inches(5)}"/></a:xfrm></p:spPr>` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';

const deck = (): DeckState =>
  openDeckState(deckBytes({ slides: [{ id: 256, part: 1, shapes: EMPTY_CONTENT }] }));

function anchors(s: DeckState): { slide: AnchorId; placeholder: AnchorId } {
  const key = s.deck.slides[0]?.key;
  const b = bindDeckAnchors(s.deck, s.anchors);
  const slide = key === undefined ? null : b.anchorOf(key, "slide", []);
  const placeholder = key === undefined ? null : b.anchorOf(key, "piece", [0]);
  if (slide === null || placeholder === null) throw new Error("the fixture has no placeholder");
  return { slide, placeholder };
}

/** A column chart of `title` at x, 2 in down, 3 × 3 in: over the placeholder. */
const chartAt = (slide: AnchorId, title: string, x: number): DeckTextOp => ({
  op: "add_chart",
  kind: "column",
  slide,
  into: null,
  box: { x: inches(x), y: inches(2), w: inches(3), h: inches(3) },
  title,
  categories: ["Dovecote", "Gleaners"],
  series: [{ name: "Lupin", values: [4, 6] }],
  alt: null,
  numberFormat: null,
});

const outcome = (s: DeckState, ops: readonly DeckTextOp[]): string => {
  const r = applyDeckWrites(s, ops, CTX);
  return r.ok ? "applied" : r.reason.code;
};

describe("an empty placeholder new pieces' boxes cover", () => {
  it("goes once when two charts cover it", () => {
    const s = deck();
    const { slide } = anchors(s);
    const r = applyDeckWrites(s, [chartAt(slide, "Saffron", 0.5), chartAt(slide, "Chicory", 4)], CTX);
    const left = r.ok ? r.next.deck.slides[0]?.pieces.map((p) => p.kind) : r.reason.code;
    expect(left).toEqual(["chart", "chart"]);
  });

  it("still conflicts with an item that deletes it by its anchor, in either order", () => {
    const s = deck();
    const { slide, placeholder } = anchors(s);
    const del: DeckTextOp = {
      op: "delete_units",
      targets: [{ anchor: placeholder, expect: "empty slot" }],
    };
    expect([
      outcome(s, [del, chartAt(slide, "Saffron", 0.5)]),
      outcome(s, [chartAt(slide, "Saffron", 0.5), del]),
      outcome(s, [chartAt(slide, "Saffron", 0.5), chartAt(slide, "Chicory", 4), del]),
    ]).toEqual(["batch_overlap", "batch_overlap", "batch_overlap"]);
  });

  it("still conflicts with an item that writes words into it, in either order", () => {
    const s = deck();
    const { slide, placeholder } = anchors(s);
    const words: DeckTextOp = {
      op: "insert_paragraphs",
      anchor: placeholder,
      where: "end",
      paragraphs: [{ text: "Lupin rows" }],
    };
    expect([
      outcome(s, [words, chartAt(slide, "Saffron", 0.5)]),
      outcome(s, [chartAt(slide, "Saffron", 0.5), words]),
    ]).toEqual(["batch_overlap", "batch_overlap"]);
  });
});
