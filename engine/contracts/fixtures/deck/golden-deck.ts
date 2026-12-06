// The golden deck projection: one fixed DeckProjection of the FY27 briefing fixture at draft 0, with its minted
// anchors, and its P-A and plain texts, pa.txt and plain.txt, written by hand. renderDeckProjection, with the MCP
// CallRenderer over the deck tools, must reproduce both byte for byte. README.md gives the rules.
import { readFileSync } from "node:fs";
import type { ClassId, DraftRev, FileId } from "@agentic-office/types";
import type { PlaceholderName } from "../../src/deck/model-values.ts";
import type { DeckProjection } from "../../src/deck/projection.ts";
import { a, CALIBRI, GEORGIA } from "./golden-deck-parts.ts";
import { SLIDE_1, SLIDE_2, SLIDE_3, SLIDE_4, SLIDE_5 } from "./golden-deck-slides.ts";

const ph = (...names: readonly string[]): PlaceholderName[] =>
  names.map((n) => n as PlaceholderName);
const cls = (id: string, label: string, source: string, reach: string) => ({
  id: id as ClassId,
  label,
  source,
  reach,
});
export const GOLDEN_DECK_PROJECTION: DeckProjection = {
  header: {
    doc: "FY27 stormwater rate briefing.pptx",
    file: "file-fy27-briefing" as FileId,
    draft: 0 as DraftRev,
    size: "13.33 × 7.50 in (16:9)",
    themes: [
      {
        master: "Marlow 2024",
        name: "Marlow 2024",
        heading: GEORGIA,
        body: CALIBRI,
        colors: (
          [
            ["dk1", "000000"],
            ["lt1", "FFFFFF"],
            ["dk2", "22304A"],
            ["lt2", "E7E6E6"],
            ["accent1", "1F4E79"],
            ["accent2", "C55A11"],
            ["accent3", "70AD47"],
            ["accent4", "FFC000"],
            ["accent5", "5B9BD5"],
            ["accent6", "A5A5A5"],
          ] as const
        ).map(([slot, rgb]) => ({ slot, rgb })),
        slides: 5,
      },
    ],
    layouts: [
      { name: "Title Slide", placeholders: ph("title", "subtitle"), slides: 1 },
      { name: "Title and Content", placeholders: ph("title", "content"), slides: 2 },
      { name: "Two Content", placeholders: ph("title", "left", "right"), slides: 2 },
    ],
    otherLayouts: 8,
    sections: [
      { name: "Why", from: 1, to: 3 },
      { name: "Costs and next steps", from: 4, to: 5 },
    ],
    classes: [
      cls("title", "heading font, 36 pt, dk2, left", "declared by the master", "4 slides"),
      cls("cover.title", "heading font, 44 pt, dk2, centred", 'declared by "Title Slide"', ""),
      cls("subtitle", "body font, 20 pt, accent1", 'declared by "Title Slide"', ""),
      cls("body.1", 'body font, 24 pt, dk1, "•"', "declared by the master", "on 3 slides"),
      cls("body.2", 'body font, 20 pt, dk1, "◦"', "declared by the master", "on 1"),
      cls(
        "callout",
        "rounded rectangle, fill accent2, body font 16 pt bold lt1",
        "a shape on slides 3 and 5",
        "",
      ),
    ],
    places: [],
    flagged: { count: 5, slides: [4, 5] },
    kept: ["a build on slide 5 that shows bullets one at a time", "a fade transition on slide 5"],
    hidden: [{ kind: "off_slide_text", slide: 4, anchor: a("8vnxnc"), detail: null }],
    notes: 2,
    changedSinceBase: [],
    attachments: [],
    properties: null,
  },
  lines: [
    {
      anchor: a("gc19bv"),
      number: 1,
      layout: "Title Slide",
      title: "FY27 stormwater rate briefing",
      flags: 0,
    },
    { anchor: a("nkeq2y"), number: 2, layout: "Two Content", title: "Why rates change", flags: 0 },
    {
      anchor: a("6a9hez"),
      number: 3,
      layout: "Title and Content",
      title: "What the fee pays for",
      flags: 0,
    },
    {
      anchor: a("8t0cqf"),
      number: 4,
      layout: "Title and Content",
      title: "Costs by fund",
      flags: 3,
    },
    { anchor: a("a8k3z8"), number: 5, layout: "Two Content", title: "Next steps", flags: 2 },
  ],
  slides: [SLIDE_1, SLIDE_2, SLIDE_3, SLIDE_4, SLIDE_5],
  footer: { complete: true, shown: 5, of: 5, next: null },
};

const text = (name: string): string =>
  readFileSync(new URL(`./${name}`, import.meta.url), "utf8").replace(/\n$/u, "");
export const goldenPA = (): string => text("pa.txt");
export const goldenPlain = (): string => text("plain.txt");
/** The receipts: asks 1 then 3 in one turn; 7, 9 and 18 each from draft 0 of a fresh session. */
export const goldenReceipt = (ask: 1 | 3 | 7 | 9 | 18): string => text(`ask-${ask}.txt`);
/** The card under the reply after asks 1 and 3. */
export const goldenCard = (): string => text("card.txt");
