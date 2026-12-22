// A title often stands on a band that is the fill of its layout's or master's placeholder: that fill is what is behind
// its words, on every slide that sets none of its own.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { writePptx, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FILL = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>';

/** The first shape of a part's drawing that is a title placeholder, with a fill in accent1. */
const banded = (xml: string): string =>
  xml.replace(/(<p:ph type="title"[^>]*>[\s\S]*?<p:spPr>[\s\S]*?)(<\/p:spPr>)/u, `$1${FILL}$2`);

const slides: readonly GSlide[] = ["Slipway one", "Slipway two"].map((text) => ({
  layout: "Title Only",
  pieces: [
    {
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text, color: { rgb: "FFFFFF" } }] }] },
    },
  ],
}));

it.each(["layout", "master"] as const)("reads white titles on the band their %s's placeholder fills", async (whose) => {
  const plain = writePptx({
    title: "Slipway",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "14304A",
        accent2: "C55A11",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides,
    charts: [],
    media: [],
  });
  const part = partsRewritten(plain, (d) => d.slides.slice(0, 1).map((s) => s[whose]), banded);
  const file = written("Slipway.pptx", part);
  await ao("open", file);
  const text = readFileSync(slidePath(file, 1), "utf8");
  expect(text).not.toContain("⚑ a viewer can hardly read these words");
  // A deck whose pieces are all in one pair of colours names it in deck.md, not on each line.
  expect(text + readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toMatch(/words (?:are )?FFFFFF on 14304A/u);
});
