// A text size on a chart's `text size:` line that no chart holds, its one line of text taller than the chart and half the
// slide, as where a zero too many was typed, is not written, on a standing chart and a new one; and what no longer fits
// at its new size is said once.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** briefing.12's chart is on slide 6. */
const CHART = 6;

/** The deck opened, its chart's text sizes set to `sizes`, or on slide 2 a new chart with them, and saved. */
async function saved(sizes: string, fresh: boolean): Promise<{ exit: number; text: string; file: string }> {
  const file = written("Deck.pptx", generatedDeck("briefing.12"));
  await ao("open", file);
  if (fresh)
    pieceAdded(
      file,
      2,
      `chart column · x 0.50 y 2.00 w 6.00 h 3.50\n  title: Eel traps\n  categories: Weir · Sluice · Fen\n  series "Set": 41 · 44 · 47\n  legend: bottom\n  data labels\n  text size: ${sizes}\n`,
    );
  else {
    const path = slidePath(file, CHART);
    const has = /^ {2}text size: /mu.test(readFileSync(path, "utf8"));
    if (has) edit(file, CHART, /^ {2}text size: /u, () => `  text size: ${sizes}`);
    else writeFileSync(path, readFileSync(path, "utf8").replace(/^ {2}legend: .*$/mu, (l) => `${l}\n  text size: ${sizes}`));
  }
  return { ...(await ao("save", file)), file };
}

/** Every chart part of the deck, as text. */
function chartsOf(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  return deck.model.kept
    .filter((k) => k.kind === "chart")
    .map((k) => partXml(opened.doc, k.part))
    .map((x) => (x?.ok === true ? x.xml.text : ""))
    .join("\n");
}

describe("a text size no chart holds", () => {
  it.each([
    [false, "4.8"],
    [true, "3.5"],
  ])("is not written, and the receipt says how tall its line is (a new chart: %s)", async (fresh, tall) => {
    const { exit, text, file } = await saved("title 900 pt", fresh);
    expect({ exit, text, size: /sz="90000"/u.test(chartsOf(file)) }).toEqual({
      exit: 1,
      text: expect.stringContaining(
        `text size set: title 900 pt. Not written: at 900 pt one line of text is 15 in tall, and the chart ${tall} in; expected a size the chart holds`,
      ),
      size: false,
    });
  });

  it("is not held against a size that only does not fit: that is written, and said once", async () => {
    const { exit, text } = await saved("value axis 60 pt · category axis 60 pt", true);
    const said = text.split("\n").filter((l) => l.includes("category axis: at 60 pt"));
    expect({ exit, said: said.length }).toEqual({ exit: 0, said: 1 });
  });
});
