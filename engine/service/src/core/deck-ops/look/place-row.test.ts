// place `row` on a deck written by hand: a row of pieces of one size at equal steps gains a copy of its last piece per
// text, a row of lines at the same step gains as many, and the row keeps its span. Inside the span a point p goes to L
// + (p - L) * s and a length l to l * s, with s = span / (span + k * step); outside it nothing moves.
import { describe, expect, it } from "vitest";
import type { AnchorId, DraftRev, OpId, PlaceOp, ProposalId } from "@agentic-office/types";
import { bindDeckAnchors } from "../../anchors/deck-bind.ts";
import { mintInitialDeckAnchors } from "../../anchors/deck-mint.ts";
import { verifyDeckEffect } from "../../deck-write/verify.ts";
import { packMetrics } from "../../fit/index.ts";
import { DEFAULT_LIMITS, openPackage, partXml, savePackage } from "../../opc/index.ts";
import type { DeckState } from "../../pieces/state.ts";
import { deckBytes } from "../../pml/deck.fixture.ts";
import { readDeck } from "../../pml/index.ts";
import { applyDeckLook } from "./index.ts";

const IN = 914_400;
const CTX = {
  base: 0 as DraftRev,
  draft: 1 as DraftRev,
  proposal: "p" as ProposalId,
  firstOp: 1 as OpId,
  classes: true,
  usedParts: new Set<string>(),
  fonts: packMetrics(),
  images: new Map(),
};

function entropy(): { bytes: (n: number) => Uint8Array } {
  let x = 13;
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

/** A box in inches, in EMU. */
const box = (x: number, y: number, w: number, h: number) => ({
  x: Math.round(x * IN),
  y: Math.round(y * IN),
  w: Math.round(w * IN),
  h: Math.round(h * IN),
});

// The group sits at (1 in) with its child space at (0, 0): a member's own offset is its slide box less that.
function sp(id: number, at: ReturnType<typeof box>, text: string | null, textBox = false): string {
  const xfrm = `<a:xfrm><a:off x="${at.x - IN / 2}" y="${at.y - IN}"/><a:ext cx="${at.w}" cy="${at.h}"/></a:xfrm>`;
  const body =
    text === null
      ? ""
      : `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200" b="1"/><a:t>${text}</a:t></a:r></a:p></p:txBody>`;
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr${textBox ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>${body}</p:sp>`;
}

/**
 * Members in order: a label left of the row, boxes A, B and C (1 in wide, 1 in apart from x 2 in), four lines 0.01 in
 * wide at x 1.99 to 4.99 in, and a bar across two columns.
 */
function planDeck(): DeckState {
  const shapes = [
    sp(3, box(0.5, 2.5, 1.4, 0.4), "Phase", true),
    sp(4, box(2, 1, 1, 0.4), "A"),
    sp(5, box(3, 1, 1, 0.4), "B"),
    sp(6, box(4, 1, 1, 0.4), "C"),
    ...[0, 1, 2, 3].map((k) => sp(7 + k, box(1.99 + k, 1.5, 0.01, 3), null)),
    sp(11, box(2.05, 2.5, 1.9, 0.4), "Build"),
  ].join("");
  const group =
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Plan"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    `<p:grpSpPr><a:xfrm><a:off x="${IN / 2}" y="${IN}"/><a:ext cx="${12 * IN}" cy="${5 * IN}"/><a:chOff x="0" y="0"/><a:chExt cx="${12 * IN}" cy="${5 * IN}"/></a:xfrm></p:grpSpPr>` +
    `${shapes}</p:grpSp>`;
  return open(deckBytes({ slides: [{ id: 256, part: 1, shapes: group }] }));
}

function member(s: DeckState, k: number): AnchorId {
  const slide = s.deck.slides[0];
  if (slide === undefined) throw new Error("no slide");
  const a = bindDeckAnchors(s.deck, s.anchors).anchorOf(slide.key, "member", [0, k]);
  if (a === null) throw new Error(`no member ${k}`);
  return a;
}

const ABC: readonly [number, string][] = [
  [1, "A"],
  [2, "B"],
  [3, "C"],
];

function rowOp(s: DeckState, at: readonly [number, string][], add: readonly string[]): PlaceOp {
  return {
    op: "place",
    targets: at.map(([k, expect]) => ({ anchor: member(s, k), expect })),
    member: true,
    row: { add },
  };
}

/** The group's members as read back: each one's text and box. */
function members(s: DeckState): { text: string; box: unknown }[] {
  return (s.deck.slides[0]?.pieces[0]?.children ?? []).map((c) => ({
    text: (c.text?.paragraphs ?? [])
      .flatMap((p) => p.runs.map((r) => (r.kind === "text" ? r.text : "")))
      .join(""),
    box: c.box,
  }));
}

describe("place row", () => {
  it("adds a copy of the row's last piece per text and scales what lies in its span to keep it", () => {
    const s = planDeck();
    const r = applyDeckLook(s, [rowOp(s, ABC, ["D"])], CTX);
    if (!r.ok) throw new Error(`refused ${JSON.stringify(r.reason)}`);
    const back = { ...open(savePackage(r.next.doc)), anchors: r.next.anchors };
    expect(verifyDeckEffect(s, back, r.effect, CTX.fonts)).toEqual([]);
    const kids = members(back);
    const at = (text: string): unknown => kids.find((k) => k.text === text)?.box;
    // L = 2 in, span = 3 in, step = 1 in, one copy: s = 3 / (3 + 1) = 0.75.
    expect(at("A")).toEqual(box(2, 1, 0.75, 0.4));
    expect(at("B")).toEqual(box(2.75, 1, 0.75, 0.4));
    expect(at("C")).toEqual(box(3.5, 1, 0.75, 0.4));
    // The copy goes a step past C, to x 5 in, which maps to 2 + 3 * 0.75 = 4.25 in.
    expect(at("D")).toEqual(box(4.25, 1, 0.75, 0.4));
    // The bar from 2.05 in, 1.9 in wide: 2 + 0.05 * 0.75 = 2.0375 in, 1.9 * 0.75 = 1.425 in wide.
    expect(at("Build")).toEqual(box(2.0375, 2.5, 1.425, 0.4));
    expect(at("Phase")).toEqual(box(0.5, 2.5, 1.4, 0.4));
    // Lines at 1.99 + k in, a fifth after them at 5.99 in: 2 + (x - 2) * 0.75, each 0.0075 in wide.
    expect(kids.filter((k) => k.text === "").map((k) => k.box)).toEqual(
      [1.9925, 2.7425, 3.4925, 4.2425, 4.9925].map((x) => box(x, 1.5, 0.0075, 3)),
    );
    expect(r.pieces.filter((p) => p.before === null).map((p) => p.after)).toEqual([
      box(4.25, 1, 0.75, 0.4),
      box(4.9925, 1.5, 0.0075, 3),
    ]);
    const xml = partXml(back.doc, "/ppt/slides/slide1.xml");
    expect(xml?.ok === true ? xml.xml.text : "").toContain(
      '<a:r><a:rPr lang="en-US" sz="1200" b="1"/><a:t>D</a:t></a:r>',
    );
  });

  it("refuses targets that are not of one size at equal steps along one line", () => {
    const s = planDeck();
    const r = applyDeckLook(s, [rowOp(s, [...ABC.slice(0, 2), [8, "Build"]], ["D"])], CTX);
    expect(r.ok ? null : r.reason).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].targets" }],
    });
  });
});
