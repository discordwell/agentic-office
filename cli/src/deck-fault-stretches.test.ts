// A piece whose words run over two drawings of the master, each named on its line with the move that clears it: one
// fault, whatever the stretch, so a save that leaves the piece as it was names neither as new or worse, and one that
// moves the piece further over names the stretch it made worse.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914_400;
const tile = (id: number, x: number, y: number, w: number, h: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Tile ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(x * EMU)}" y="${Math.round(y * EMU)}"/><a:ext cx="${Math.round(w * EMU)}" cy="${Math.round(h * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E75B6"/></a:solidFill></p:spPr></p:sp>`;

/**
 * The master drawing two tiles, the first reaching higher; slide 2 with a text box at y 6.20 whose words run over
 * both, the first named first on its line.
 */
function deck(): Uint8Array {
  const tiled = partsRewritten(
    generatedDeck("briefing.6"),
    (d) => [d.masters[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(
        "</p:spTree>",
        `${tile(981, 2, 6.2, 1, 1)}${tile(982, 3.6, 6.45, 1, 0.55)}</p:spTree>`,
      ),
  );
  return wordsBoxOn(tiled, 2, { x: 1, y: 6.2 }, 0, "Plum carts over both tiles of the yard");
}

const BOX = /^\{[a-z0-9]+\} text box · /u;
/** The moves that clear the box's stretches, as its line in a slide's file names them. */
const movesOf = (text: string): number[] =>
  [...(text.split("\n").find((l) => BOX.test(l)) ?? "").matchAll(/up (\d+\.\d\d) in clears/gu)].map(
    (m) => Number(m[1]),
  );

/** The lines of a save's answer after it starts on the faults new since open, of slide 2. */
const sinceOpen = (text: string): string[] => {
  const lines = text.split("\n");
  const at = lines.findIndex((l) => /new since ao open/iu.test(l));
  return at < 0 ? [] : lines.slice(at).filter((l) => l.startsWith("- slides/02-"));
};
const OVER = /^- slides\/02-[a-z0-9]+\.md \{[a-z0-9]+\} text box: words over the master's shape, /u;
/** The marks a save's overlap lines for the box give, "unmarked" for none. */
const marks = (text: string): string[] =>
  text.split("\n").flatMap((l) => {
    if (!OVER.test(l)) return [];
    return [/ \((this save [^()]*|new with this save)\)$/u.exec(l)?.[1] ?? "unmarked"];
  });

describe("a piece over two drawings", () => {
  it("is named on its line with each stretch, the larger first", async () => {
    const file = written("Plum yard.pptx", deck());
    await ao("open", file);
    const moves = movesOf(readFileSync(slidePath(file, 2), "utf8"));
    expect({ stretches: moves.length, larger: (moves[0] ?? 0) > (moves[1] ?? 0) }).toEqual({
      stretches: 2,
      larger: true,
    });
  });

  it("is no fault new since open after a save of another slide", async () => {
    const file = written("Plum yard.pptx", deck());
    await ao("open", file);
    edit(file, 3, /^\{[a-z0-9]+\} title · /u, (l) => l.replace(/: .*$/u, ": Pear carts"));
    const save = await ao("save", file);
    const saved = /^Saved .*: 1 change written\.$/mu.test(save.text);
    expect({ saved, open: sinceOpen(save.text) }).toEqual({ saved: true, open: [] });
  });

  it("is made worse by no save of its slide that leaves it where it was", async () => {
    const file = written("Plum yard.pptx", deck());
    await ao("open", file);
    edit(file, 2, /^\{[a-z0-9]+\} title · /u, (l) => l.replace(/: .*$/u, ": Pear carts"));
    const save = await ao("save", file);
    expect({ marks: marks(save.text), open: sinceOpen(save.text) }).toEqual({
      marks: ["unmarked", "unmarked"],
      open: [],
    });
  });

  it("is named worse than at open by the stretch a move made worse", async () => {
    const file = written("Plum yard.pptx", deck());
    await ao("open", file);
    edit(file, 2, BOX, (l) => l.replace(" y 6.20 ", " y 6.30 "));
    const save = await ao("save", file);
    expect(sinceOpen(save.text).map((l) => / \(([^()]*)\)$/u.exec(l)?.[1] ?? "")).toEqual([
      "0.10 in worse than at ao open",
    ]);
  });
});
