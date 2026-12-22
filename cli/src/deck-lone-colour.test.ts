// A colour that one slide alone draws and nothing else in the deck goes with: theme.md says where it stands, and a deck
// made in the look has a colour of the deck's own there. Three on one slide, as red, amber and green, are a code: they
// come over and nothing is said.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { BRASS, drawnDeck, LINEN, WINE } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";

afterEach(removeCopies);

const LIME = "8BE04E";
const CODE = ["C0392B", "E3A008", "2E8B57"] as const;

/** The loom deck, its cover on lime where the last slide and every band are wine. */
const limeCover = (): Uint8Array =>
  partsRewritten(drawnDeck(), (d) => d.slides.slice(0, 1).map((s) => s.part), (xml) => xml.replace(WINE, LIME));

/** The loom deck, its three cards in red, amber and green. */
const coded = (): Uint8Array =>
  partsRewritten(drawnDeck(), (d) => d.slides.slice(2, 3).map((s) => s.part), (xml) => {
    let k = 0;
    return xml.replaceAll(LINEN, () => CODE[k++] ?? LINEN);
  });

async function themeOf(bytes: Uint8Array): Promise<string> {
  const file = written("Loom.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
}

async function like(bytes: Uint8Array): Promise<{ readonly text: string; readonly parts: string; readonly file: string }> {
  const file = freeFile("Hives.pptx");
  const r = await ao("new", file, "--like", written("Loom.pptx", bytes));
  expect(r.exit).toBe(0);
  return { text: r.text, parts: [...partTexts(file).values()].join("\n"), file };
}

describe("a colour that stands alone in a deck", () => {
  it("is told where it stands, and a deck with none says nothing", async () => {
    expect(await themeOf(limeCover())).toContain(`\nused once: ${LIME}, on slide 1; no other colour of the deck is near it\n`);
    expect(await themeOf(drawnDeck())).not.toContain("used once");
  });

  it("is not taken into a new deck in the look, whose cover has the deck's own there", async () => {
    const { text, parts, file } = await like(limeCover());
    expect(text).toContain(`Not taken: ${LIME}, which slide 1 alone shows and no other colour of Loom.pptx is near; layout "Title slide" has ${BRASS} there.`);
    expect(parts).not.toContain(LIME);
    const { deck } = savedDeck(file);
    expect(Object.values(deck.masters[0]?.theme.colors ?? {})).toEqual(expect.arrayContaining([WINE, BRASS]));
  });

  it("is a code where one slide has several, which stay as they are", async () => {
    expect(await themeOf(coded())).not.toContain("used once");
    expect((await like(coded())).text).not.toContain("Not taken: ");
  });
});
