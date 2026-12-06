// The deck goldens of fixtures/deck/: the fixed projection is a DeckProjection, and each text carries the facts of the
// value it renders, so code that reproduces the texts agrees with the value.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import {
  goldenCard,
  goldenPA,
  goldenPlain,
  goldenReceipt,
  GOLDEN_DECK_PROJECTION,
} from "../../fixtures/deck/golden-deck.ts";
import type { PieceView } from "./projection.ts";
import { DeckProjectionSchema } from "./projection.ts";

const P = GOLDEN_DECK_PROJECTION;
const all = (pieces: readonly PieceView[]): PieceView[] =>
  pieces.flatMap((p) => [p, ...all(p.children)]);
const pieces = P.slides.flatMap((s) => all(s.pieces));
const paragraphs = pieces.flatMap((p) => p.units.flatMap((u) => u.paragraphs));
const cells = pieces.flatMap((p) => p.table?.flat() ?? []);

describe("the deck goldens", () => {
  it("the fixed projection parses as a DeckProjection", () => {
    expect(z.safeParse(DeckProjectionSchema, P).success).toBe(true);
  });

  it("P-A prints every piece, paragraph, cell and notes anchor with its words, and every class once", () => {
    const pa = goldenPA();
    for (const p of pieces) expect(pa).toContain(`{${p.anchor}} `);
    for (const p of paragraphs) expect(pa).toContain(p.anchor === null ? p.text : `{${p.anchor}} `);
    for (const c of cells) expect(pa).toContain(`{${c.anchor}} ${c.text} |`);
    for (const s of P.slides) expect(pa).toContain(`notes {${s.notes.anchor}}: `);
    for (const c of P.header.classes) expect(pa.split(`${c.id}: ${c.label}`)).toHaveLength(2);
  });

  it("the plain view carries the same paragraph and cell anchors, and no class, departure or bullet group", () => {
    const plain = goldenPlain();
    for (const p of paragraphs.filter((x) => x.anchor !== null))
      expect(plain).toContain(`{${p.anchor}} `);
    for (const c of cells) expect(plain).toContain(`{${c.anchor}} ${c.text} |`);
    expect(plain).not.toMatch(/^classes: /mu);
    expect(plain).not.toContain("class title is");
    expect(plain).not.toContain("below its place");
    expect(plain).not.toMatch(/\d bullets/u);
  });

  it("both texts end with the value's footer", () => {
    for (const text of [goldenPA(), goldenPlain()])
      expect(text.split("\n").at(-1)).toBe("END read · complete · 5 of 5 slides · draft 0");
  });

  it.each([1, 3, 7, 9, 18] as const)(
    "the receipt of ask %i starts APPLIED and ends with its draft",
    (ask) => {
      const lines = goldenReceipt(ask).split("\n");
      expect(lines[0]).toMatch(/^APPLIED (doc\.edit|deck\.bullets|deck\.slides|deck\.style) · /u);
      expect(lines.at(-1)).toMatch(/^END applied · draft \d · use base \d for your next write$/u);
    },
  );

  it("the card puts the slides first and lists what is not checked", () => {
    const card = goldenCard().split("\n");
    expect(card[0]).toBe(
      "FY27 stormwater rate briefing.pptx · 2 slides changed · no slide added, moved or deleted",
    );
    expect(card.slice(1, 3).every((l) => l.startsWith("Slide "))).toBe(true);
    expect(card.at(-1)).toMatch(
      /^Not checked: whether PowerPoint opens the file without repair; /u,
    );
  });
});
