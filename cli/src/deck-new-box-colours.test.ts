// A new text box's line names its colours as a piece's line does, `words FFFFFF on accent1`: the save writes its words'
// colour and a fill of its own and its receipt says so. A fact a new text box cannot take refuses the line and names
// the fact; none is left out unsaid.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { drawColor, effectiveRun, masterOf, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 is a Title Only slide holding `line`, saved: the deck's path and the save's receipt. */
async function withBox(name: string, line: string): Promise<{ file: string; receipt: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title Only"',
      "title: Ferry roster",
      line,
      "  Wynn Hallowmere",
      "  Tide Warden",
      "",
    ].join("\n"),
  );
  return { file, receipt: (await ao("save", file)).text };
}

/** Slide 2's piece that holds `words`: its fill and its first words' colour as drawn, and the theme's accent1. */
function drawn(file: string, words: string): { fill: string | null; ink: string; accent1: string } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const d = deck.model;
  const s = d.slides[1];
  const master = s === undefined ? null : masterOf(d, s);
  if (s === undefined || master === null) throw new Error("no slide 2");
  const i = s.pieces.findIndex((p) =>
    p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text === words)),
  );
  const p = s.pieces[i];
  if (p === undefined) throw new Error(`no piece holds ${words}`);
  const colors = { theme: master.theme.colors, map: master.clrMap };
  return {
    fill: typeof p.fill === "object" ? drawColor(p.fill, colors).rgb : null,
    ink: effectiveRun(d, s, { piece: [i] }, 0, 0).color.rgb.toUpperCase(),
    accent1: drawColor({ slot: "accent1", mods: [] }, colors).rgb,
  };
}

it("writes the words' colour and the fill a new text box's line names, and says so", async () => {
  const line = "text box · x 2.10 y 3.20 w 3.70 h 0.85 · text 14 pt · words FFFFFF on accent1";
  const { file, receipt } = await withBox("Ferry roster.pptx", line);
  const box = drawn(file, "Wynn Hallowmere");
  expect({ fill: box.fill, ink: box.ink }).toEqual({ fill: box.accent1, ink: "FFFFFF" });
  expect(receipt).toMatch(/line 3: its words set to FFFFFF, filled with accent1$/mu);
});

it("refuses a new text box whose line holds a fact it cannot take, naming the fact", async () => {
  const line = "text box · x 2.10 y 3.20 w 3.70 h 0.85 · text 14 pt · autofit off";
  const { file, receipt } = await withBox("Ferry roster two.pptx", line);
  expect(receipt).toMatch(/"autofit off" is no fact a new text box takes/u);
  expect(() => drawn(file, "Wynn Hallowmere")).toThrow(/no piece holds/u);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(line);
});
