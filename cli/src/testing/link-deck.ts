// A deck with links for ao's tests, on words, a picture and a shape, to addresses and to a slide; and what a saved
// deck's links lead to, read from its markup.
import { readFileSync } from "node:fs";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  relationshipsOf,
  relationshipsPartOf,
} from "@agentic-office/service/core";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { box, writePptx, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { partsRewritten } from "./decks.ts";
import { written } from "./files.ts";

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

const placeholder = (
  name: string,
  type: "title" | "obj",
  idx: number,
  paras: readonly (readonly GRun[])[],
): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  body: { paras: paras.map((runs) => ({ runs })) },
});

const shape = (name: string, x: number, words: string): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(x, 6, 2.5, 0.8),
  fill: { slot: "accent1" },
  body: { paras: [{ runs: [{ text: words }] }] },
});

/** Slide 1's words, a line of the content a paragraph. */
const LINES: readonly (readonly GRun[])[] = [
  [
    { text: "Read " },
    { text: "the tide table", link: { url: "https://pebblewharf.example/tides" } },
    { text: " before you sail" },
  ],
  [
    { text: "The harbour map", link: { url: "https://pebblewharf.example/map" } },
    { text: " and " },
    { text: "the same map", link: { url: "https://pebblewharf.example/map" } },
  ],
  [{ text: "See " }, { text: "the plan", link: { slide: 1 } }, { text: " for the day" }],
  [{ text: "Plain words with no link" }],
];

/**
 * Two slides: words that lead to addresses and to slide 2, a picture and a shape that lead nowhere, a shape and a
 * picture that lead to an address, a table, and notes with a link.
 */
export function linkDeck(name: string): string {
  const plain = writePptx({
    title: "Open days",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "22304A",
        lt2: "E7E6E6",
        accent1: "1F4E79",
        accent2: "C55A11",
        accent3: "70AD47",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "A5A5A5",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          placeholder("Title 1", "title", 0, [[{ text: "Open days at Pebble Wharf" }]]),
          placeholder("Content Placeholder 2", "obj", 1, LINES),
          shape("Rounded Rectangle 3", 0.7, "Book a boat"),
          shape("Rounded Rectangle 4", 3.7, "Ask the crew"),
          { kind: "picture", name: "Picture 5", alt: "A quay", box: box(7, 6, 1, 0.8), media: 0 },
          { kind: "picture", name: "Picture 6", alt: "A crane", box: box(9, 6, 1, 0.8), media: 0 },
        ],
        notes: ["Say where the table is"],
      },
      {
        layout: "Title Only",
        pieces: [
          placeholder("Title 1", "title", 0, [[{ text: "The plan" }]]),
          {
            kind: "table",
            name: "Table 2",
            box: box(1, 2, 8, 1.5),
            rows: [
              ["When", "What"],
              ["May", "The first open day"],
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [{ w: 16, h: 16, bands: ["1F4E79", "FFFFFF"] }],
  });
  const slide = (d: DeckModel): PartName => d.slides[0]?.part as PartName;
  const pieces = partsRewritten(
    plain,
    (d) => [slide(d)],
    (xml) =>
      ["Rounded Rectangle 4", "Picture 6"].reduce(
        (t, n) =>
          t.replace(
            new RegExp(`<p:cNvPr ([^>]*name="${n}"[^>]*?)/>`, "u"),
            '<p:cNvPr $1><a:hlinkClick r:id="rId90"/></p:cNvPr>',
          ),
        xml,
      ),
  );
  const target = `<Relationship Id="rId90" Type="${REL}" Target="https://pebblewharf.example/crew" TargetMode="External"/>`;
  return written(
    name,
    partsRewritten(
      pieces,
      (d) => [relationshipsPartOf(slide(d))],
      (xml) => xml.replace("</Relationships>", `${target}</Relationships>`),
    ),
  );
}

/** What the links of slide n lead to, or its notes', words' first and then pieces' by name, as [words or name, target]. */
export function slideLinks(
  file: string,
  n: number,
  of: "slide" | "notes" = "slide",
): [string, string][] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const deck = readDeck(opened.doc);
  const slide = deck.ok ? deck.model.slides[n - 1] : undefined;
  const part = of === "slide" ? slide?.part : slide?.notes?.part;
  if (part === undefined) throw new Error(`no ${of} ${n}`);
  const read = partXml(opened.doc, part);
  const xml = read?.ok === true ? read.xml.text : "";
  const rels = relationshipsOf(opened.doc, part);
  const to = (link: string): string => {
    const id = /r:id="([^"]*)"/u.exec(link)?.[1];
    return rels.find((r) => r.id === id)?.target ?? "no relationship";
  };
  const linked = (inner: string): string | undefined => /<a:hlinkClick [^>]*>/u.exec(inner)?.[0];
  const words = [...xml.matchAll(/<a:r>([\s\S]*?)<a:t>([^<]*)<\/a:t><\/a:r>/gu)].flatMap((m) => {
    const l = linked(m[1] ?? "");
    return l === undefined ? [] : [[m[2] ?? "", to(l)] as [string, string]];
  });
  const pieces = [
    ...xml.matchAll(/<p:cNvPr [^>]*name="([^"]*)"[^>]*(?<!\/)>([\s\S]*?)<\/p:cNvPr>/gu),
  ];
  return [
    ...words,
    ...pieces.flatMap((m) => {
      const l = linked(m[2] ?? "");
      return l === undefined ? [] : [[m[1] ?? "", to(l)] as [string, string]];
    }),
  ];
}
