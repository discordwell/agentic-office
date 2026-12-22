// A badge or a tone on one of a new slide's cards, in a deck made in the look of one whose cards are drawn by hand: the
// cards stay the other deck's own, the badge on its card's top edge and a frame round the card the tone sets apart. Read
// from the saved file.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, test } from "vitest";
import { drawColor, type PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { BRASS, drawnDeck, LINEN, ROW } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";

afterAll(removeCopies);

const EMU = 914_400;
const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);
const said = (p: PieceModel): string => (p.text?.paragraphs ?? []).flatMap((q) => q.runs.map((r) => ("text" in r ? r.text : ""))).join("");
const card = (head: string, more = ""): string => `  - heading: ${head}\n    text: Sugar water in the first cold week.\n${more}`;
const row = (title: string, cards: string): string => `# slide · layout "Title and cards"\ntitle: ${title}\ncontent: pieces\n${cards}`;

describe("a badge or a tone on one of the deck's own cards", () => {
  let deck: ReturnType<typeof savedDeck>;
  beforeAll(async () => {
    const file = freeFile("Hives.pptx");
    expect(await ao("new", file, "--like", written("Loom.pptx", drawnDeck()))).toMatchObject({ exit: 0 });
    const slide = (name: string, text: string): void => writeFileSync(join(`${file}.ao`, "slides", name), text);
    slide("01.md", row("A badge", card("Feed") + card("Watch", "    badge: By 1 May\n    tone: accent\n") + card("Split")));
    slide("02.md", row("A tone alone", card("Feed", "    tone: dark\n") + card("Watch")));
    slide("03.md", row("One tone on all", card("Feed", "    tone: accent\n") + card("Watch", "    tone: accent\n")));
    slide("04.md", row("A long badge", card("Feed", "    badge: Only where the first cold week comes before the end of October\n") + card("Watch")));
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    deck = savedDeck(file);
  }, 60_000);

  const colour = (p: PieceModel): string | null => {
    const [m] = deck.deck.masters;
    return typeof p.fill !== "object" || m === undefined || m.clrMap === null ? null : drawColor(p.fill, { theme: m.theme.colors, map: m.clrMap }).rgb;
  };
  /** The boxes of the slide's cards in the other deck's colour, from the left. */
  const boxes = (i: number): PieceModel[] => every(deck.deck.slides[i]?.pieces ?? []).filter((p) => colour(p) === LINEN && p.box.h > EMU);
  /** The brass edges the other deck's cards have and no composed card does. */
  const strips = (i: number): number => every(deck.deck.slides[i]?.pieces ?? []).filter((p) => colour(p) === BRASS && p.box.h < 0.1 * EMU).length;

  test("the cards are the deck's own, and the badge stands on the middle of its card's top edge", () => {
    const own = boxes(0);
    expect(own.map((p) => [Math.round((p.box.w / EMU) * 10) / 10, Math.round((p.box.h / EMU) * 10) / 10])).toEqual([[3.8, 3], [3.8, 3], [3.8, 3]]);
    const badge = every(deck.deck.slides[0]?.pieces ?? []).find((p) => said(p) === "By 1 May");
    const second = own[1]?.box;
    expect(badge).toBeDefined();
    if (badge === undefined || second === undefined) return;
    expect(Math.abs(badge.box.x + badge.box.w / 2 - (second.x + second.w / 2))).toBeLessThan(0.01 * EMU);
    expect(Math.abs(badge.box.y + badge.box.h / 2 - ROW.y * EMU)).toBeLessThan(0.02 * EMU);
    const pill = every(deck.deck.slides[0]?.pieces ?? []).find((p) => p !== badge && p.geometry === "roundRect" && p.box.x === badge.box.x);
    expect(pill === undefined ? null : colour(pill)).not.toBeNull();
    expect(pill === undefined ? null : colour(pill)).not.toBe(LINEN);
  });

  test("the card a tone sets apart has a frame, and no other has", () => {
    expect(boxes(0).map((p) => p.outline)).toEqual([false, true, false]);
    expect(boxes(1).map((p) => p.outline)).toEqual([true, false]);
  });

  test("a tone every card takes sets none apart, and a badge wider than its card is left to cards that hold it", () => {
    expect(boxes(2).map((p) => p.outline)).toEqual([false, false]);
    expect([strips(0), strips(2), strips(3)]).toEqual([3, 2, 0]);
  });
});
