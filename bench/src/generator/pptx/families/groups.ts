// Groups and connectors: three steps joined by connectors that name their ends, a callout
// group, a row of three icons set unevenly for align and distribute, and a slide of group transforms: a nested
// group, a group flipped left to right, a group turned 90 degrees and a group whose child space is twice its box, so
// its members draw at half their written size.
import { draw } from "../../xlsx/random.ts";
import { box, type GDeck, type GPiece, type GSlide } from "../model.ts";
import { briefing, title } from "./briefing.ts";
import { para } from "./words.ts";

const step = (name: string, text: string, x: number): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  fill: { slot: "accent1" },
  box: box(x, 2.4, 3.0, 1.2),
  body: { paras: [para(text, 1, { color: { slot: "lt1" } })], anchor: "ctr" },
});

const label = (name: string, text: string, x: number, y: number, w: number): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, w, 0.5),
  body: { paras: [para(text, 1, { size: 14 })] },
});

const tile = (name: string, x: number, y: number, w: number, h: number, slot: string): GPiece => ({
  kind: "shape",
  name,
  geom: "rect",
  fill: { slot },
  box: box(x, y, w, h),
});

function flowSlide(media: number, jitter: readonly number[]): GSlide {
  return {
    layout: "Title Only",
    pieces: [
      title("How a request moves"),
      step("Step A", "Request logged", 0.9),
      step("Step B", "Crew assigned", 5.2),
      step("Step C", "Work closed", 9.5),
      {
        kind: "connector",
        name: "Connector 5",
        box: box(3.9, 3.0, 1.3, 0),
        from: "Step A",
        to: "Step B",
      },
      {
        kind: "connector",
        name: "Connector 6",
        box: box(8.2, 3.0, 1.3, 0),
        from: "Step B",
        to: "Step C",
      },
      {
        kind: "group",
        name: "Callout",
        box: box(9.2, 5.6, 3.4, 1.1),
        children: [
          {
            kind: "shape",
            name: "Callout Shape",
            geom: "roundRect",
            fill: { slot: "accent2" },
            box: box(9.2, 5.6, 3.4, 1.1),
          },
          { ...label("Callout Text", "Median: 6 days", 9.35, 5.8, 3.1) },
        ],
      },
      ...[0, 1, 2].map((i): GPiece => ({
        kind: "picture",
        name: `Icon ${i + 1}`,
        box: box(0.9 + i * 1.1 + (jitter[i] ?? 0), 5.9 + (jitter[i] ?? 0) / 2, 0.7, 0.7),
        media,
        alt: ["Pipes", "Basins", "Staff"][i] ?? "",
      })),
    ],
  };
}

function transformSlide(): GSlide {
  return {
    layout: "Title Only",
    pieces: [
      title("Who does what"),
      {
        kind: "group",
        name: "Badge",
        box: box(0.9, 2.2, 3.0, 2.0),
        children: [
          {
            kind: "group",
            name: "Badge Inner",
            box: box(0.9, 2.2, 3.0, 1.2),
            children: [
              tile("Badge Left", 0.9, 2.2, 1.4, 1.2, "accent1"),
              tile("Badge Right", 2.5, 2.2, 1.4, 1.2, "accent5"),
            ],
          },
          label("Badge Text", "Field crews", 0.9, 3.6, 3.0),
        ],
      },
      {
        kind: "group",
        name: "Mirror",
        box: box(4.6, 2.2, 3.0, 1.2),
        flipH: true,
        children: [
          tile("Mirror Bar", 4.6, 2.2, 1.0, 1.2, "accent3"),
          label("Mirror Text", "Engineering", 5.7, 2.5, 1.9),
        ],
      },
      {
        kind: "group",
        name: "Turned",
        box: box(8.6, 2.0, 3.0, 1.2),
        rot: 90,
        children: [
          tile("Turned Bar", 8.6, 2.0, 3.0, 0.4, "accent4"),
          label("Turned Text", "Billing", 8.6, 2.5, 3.0),
        ],
      },
      {
        kind: "group",
        name: "Scaled",
        box: box(0.9, 5.0, 2.0, 1.0),
        child: box(0.9, 5.0, 4.0, 2.0),
        children: [
          tile("Scaled Left", 0.9, 5.0, 1.8, 2.0, "accent6"),
          tile("Scaled Right", 3.1, 5.0, 1.8, 2.0, "accent2"),
        ],
      },
    ],
  };
}

export function groups(o: { readonly seed: number }): { readonly deck: GDeck } {
  const d = draw(o.seed ^ 0x6e0);
  const base = briefing({ seed: o.seed, slides: 5, sectionHeaders: false });
  const media = base.media.length;
  const jitter = [0, d.int(1, 3) / 20, -d.int(1, 3) / 20];
  const slides = [...base.slides];
  slides.splice(2, 0, flowSlide(media, jitter), transformSlide());
  return {
    deck: {
      ...base,
      slides,
      media: [...base.media, { w: 16, h: 16, bands: ["1F4E79", "FFFFFF"] }],
    },
  };
}
