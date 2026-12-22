// core/deck-write's own rules on decks written by hand: a word replaced keeps every other run byte for byte; a
// deleted text box leaves its slide and every other part as they were; part names count up from every number in use;
// a change no holder answers is refused, never half applied.
import { describe, expect, it } from "vitest";
import { mintInitialDeckAnchors } from "../anchors/deck-mint.ts";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { DECK_HOLDERS } from "../deck-refs/holders-list.ts";
import { combineEdits, holdersFor } from "../deck-refs/holders.ts";
import { packMetrics } from "../fit/index.ts";
import { DEFAULT_LIMITS, openPackage, partXml, savePackage } from "../opc/index.ts";
import { nextPartName } from "../opc/edits.ts";
import { deckBytes, textBox } from "../pml/deck.fixture.ts";
import { readDeck } from "../pml/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { tokenizeXml } from "../xml/tokenize.ts";
import type { AnchorId, DraftRev, OpId, ProposalId } from "@agentic-office/types";
import { applyDeckWrites, verifyDeckEffect, type DeckTextOp } from "./index.ts";

/** A fixed linear congruential stream, so every run draws the same anchors. */
function entropy(): { bytes: (n: number) => Uint8Array } {
  let x = 7;
  return {
    bytes: (n) =>
      Uint8Array.from({ length: n }, () => {
        x = (Math.imul(x, 1_103_515_245) + 12_345) >>> 0;
        return x >>> 24;
      }),
  };
}
const CTX = {
  base: 0 as DraftRev,
  draft: 1 as DraftRev,
  proposal: "p" as ProposalId,
  firstOp: 1 as OpId,
  classes: true,
  usedParts: new Set<string>(),
  fonts: packMetrics(),
};

function open(bytes: Uint8Array): DeckState {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!r.ok) throw new Error(r.refusal.reason);
  const m = readDeck(r.doc);
  if (!m.ok) throw new Error(m.refusal.reason);
  return { doc: r.doc, deck: m.model, anchors: mintInitialDeckAnchors(m.model, entropy()) };
}

const TWO_RUNS =
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="457200"/></a:xfrm></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" b="1" dirty="0"/><a:t>Fee rises </a:t></a:r><a:r><a:rPr lang="en-US" sz="2000"/><a:t>to $7.25 in April</a:t></a:r></a:p></p:txBody></p:sp>';

function anchorOf(s: DeckState, path: readonly number[], n = 0): AnchorId {
  const slide = s.deck.slides[n];
  const a =
    slide === undefined
      ? null
      : bindDeckAnchors(s.deck, s.anchors).anchorOf(slide.key, "piece", path);
  if (a === null) throw new Error("no anchor");
  return a;
}

function applied(s: DeckState, ops: readonly DeckTextOp[]) {
  const r = applyDeckWrites(s, ops, CTX);
  if (!r.ok) throw new Error(`refused ${r.reason.code}`);
  return r;
}

describe("core/deck-write", () => {
  it("keeps every run a replace does not reach byte for byte, and the run it reaches keeps its look", () => {
    const s = open(deckBytes({ slides: [{ id: 256, part: 1, shapes: TWO_RUNS }] }));
    const r = applied(s, [
      { op: "replace_words", anchor: anchorOf(s, [0]), expect: "April", replace: "May" },
    ]);
    const text = partXml(r.next.doc, "/ppt/slides/slide1.xml");
    if (text === undefined || !text.ok) throw new Error("no slide");
    expect(text.xml.text).toContain(
      '<a:r><a:rPr lang="en-US" b="1" dirty="0"/><a:t>Fee rises </a:t></a:r>',
    );
    expect(text.xml.text).toContain(
      '<a:r><a:rPr lang="en-US" sz="2000"/><a:t>to $7.25 in May</a:t></a:r>',
    );
  });

  it("deletes a text box and leaves every other part byte-identical, which the guard proves on the saved bytes", () => {
    const s = open(
      deckBytes({
        slides: [
          { id: 256, part: 1, shapes: textBox(2, "Keep me") + textBox(3, "Delete me") },
          { id: 257, part: 2, shapes: textBox(2, "Other") },
        ],
      }),
    );
    const r = applied(s, [
      { op: "delete_units", targets: [{ anchor: anchorOf(s, [1]), expect: "Delete me" }] },
    ]);
    expect(r.effect.parts).toEqual(["/ppt/slides/slide1.xml"]);
    const back = open(savePackage(r.next.doc));
    expect(verifyDeckEffect(s, { ...back, anchors: r.next.anchors }, r.effect, CTX.fonts)).toEqual(
      [],
    );
    expect(back.deck.slides[0]?.pieces.map((p) => p.name)).toEqual(["TextBox 2"]);
  });

  it("refuses a link on a line that takes the look of another slide's, and writes it beside one of its own", () => {
    const s = open(
      deckBytes({
        slides: [
          { id: 256, part: 1, shapes: textBox(2, "Pebble Wharf") },
          { id: 257, part: 2, shapes: textBox(2, "Other") },
        ],
      }),
    );
    const line = (like: AnchorId): DeckTextOp => ({
      op: "insert_paragraphs",
      anchor: anchorOf(s, [0]),
      where: "end",
      paragraphs: [{ text: "See [the map](https://pebblewharf.example/map)", like }],
    });
    const far = applyDeckWrites(s, [line(anchorOf(s, [0], 1))], CTX);
    expect(far.ok ? null : far.reason).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].paragraphs[0].like" }],
    });
    const back = open(savePackage(applied(s, [line(anchorOf(s, [0]))]).next.doc));
    const runs = back.deck.slides[0]?.pieces[0]?.text?.paragraphs[1]?.runs ?? [];
    expect(runs.map((r) => ("props" in r ? (r.props.link?.rel ?? null) : null))).toEqual([
      null,
      expect.stringMatching(/^rId/u),
    ]);
  });

  it("names a new part one above every number the package and the proposal used", () => {
    const s = open(
      deckBytes({
        slides: [
          { id: 256, part: 1, shapes: "" },
          { id: 257, part: 7, shapes: "" },
        ],
      }),
    );
    expect(nextPartName(s.doc, "/ppt/slides/", "slide", "xml")).toBe("/ppt/slides/slide8.xml");
    expect(nextPartName(s.doc, "/ppt/slides/", "slide", "xml", ["/ppt/slides/slide12.xml"])).toBe(
      "/ppt/slides/slide13.xml",
    );
  });

  it("refuses a change no registered holder answers", () => {
    const lacking = DECK_HOLDERS.filter((h) => h.kind !== "connectors");
    const found = holdersFor(["piece_deleted"], lacking);
    expect(found.ok ? [] : found.missing).toEqual(["connectors"]);
    expect(holdersFor(["paragraphs"], lacking).ok).toBe(true);
    expect(holdersFor(["piece_deleted", "paragraphs"], DECK_HOLDERS).ok).toBe(true);
  });

  it("drops a holder's edit inside an element another holder removes", () => {
    const t = tokenizeXml('<r><a x="1"><b y="2"/></a><c y="3"/></r>');
    if (!t.ok) throw new Error("not well formed");
    // Tokens: 0 <r>, 1 <a>, 2 <b/>, 3 </a>, 4 <c/>, 5 </r>.
    const splices = combineEdits(t.tokens, [
      { remove: 1 },
      { token: 2, attr: "y", value: "9" },
      { token: 4, attr: "y", value: "8" },
    ]);
    expect(splices.map((s) => s.text)).toEqual(["", "8"]);
  });
});
