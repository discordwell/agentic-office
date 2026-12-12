// A new chart in a deck that holds a chart takes that chart's look: its title's size, weight, colour and face, its
// gridlines, tick marks and data labels. A deck with no chart keeps the new chart's own look: a grey title that is not
// bold and no tick marks.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { footerDeck, generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SHOW =
  '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

/**
 * The deck's chart in a look of its own, as PowerPoint writes one: its title's look on the title's paragraph (20 pt,
 * bold, a near-black, Georgia), tick marks outside both axes, no gridlines, and each series' values labelled.
 */
const lookPlanted = (bytes: Uint8Array): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => d.kept.flatMap((k) => (k.kind === "chart" ? [k.part] : [])).slice(0, 1),
    (xml) =>
      xml
        .replace(
          '<a:p><a:r><a:rPr lang="en-US"/>',
          '<a:p><a:pPr><a:defRPr sz="2000" b="1"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill><a:latin typeface="Georgia"/></a:defRPr></a:pPr><a:r><a:rPr lang="en-US"/>',
        )
        .replaceAll(
          "<c:crossAx ",
          '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx ',
        )
        .replaceAll(
          '<c:invertIfNegative val="0"/>',
          `<c:invertIfNegative val="0"/><c:dLbls>${SHOW}</c:dLbls>`,
        ),
  );

/** The new chart, "Pallets moved", added to slide n at `y` inches and saved; its part's XML. */
async function newChart(file: string, n: number, y: string): Promise<string> {
  await ao("open", file);
  pieceAdded(
    file,
    n,
    `chart column · x 1.00 y ${y} w 5.00 h 2.40\n  title: Pallets moved\n  categories: East · West\n  series "Pallets": 140 · 95`,
  );
  const save = await ao("save", file);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
  const texts = deck.model.kept.flatMap((k) => {
    const x = k.kind === "chart" ? partXml(opened.doc, k.part) : undefined;
    return x?.ok === true ? [x.xml.text] : [];
  });
  const made = texts.find((t) => t.includes("Pallets moved"));
  if (made === undefined) throw new Error(`no new chart: ${save.text}`);
  return made;
}

/** The look of a chart part's title, gridlines, tick marks and data labels. */
function lookOf(xml: string): Record<string, unknown> {
  const title = /<c:title>[\s\S]*?<\/c:title>/u.exec(xml.split("<c:plotArea>")[0] ?? "")?.[0] ?? "";
  return {
    size: /\bsz="(\d+)"/u.exec(title)?.[1],
    bold: /\bb="(\d)"/u.exec(title)?.[1],
    colour: /<a:solidFill>(<a:[^]*?)<\/a:solidFill>/u.exec(title)?.[1],
    face: /<a:latin typeface="([^"]*)"/u.exec(title)?.[1],
    gridlines: xml.includes("<c:majorGridlines"),
    ticks: [...xml.matchAll(/<c:majorTickMark val="(\w+)"\/>/gu)].map((m) => m[1]),
    labels: /<c:ser>[\s\S]*<c:dLbls>[\s\S]*<c:showVal val="1"\/>/u.test(xml),
  };
}

describe("a new chart in a deck that holds a chart", () => {
  it("takes that chart's title look, gridlines, tick marks and data labels", async () => {
    const file = written("Deck.pptx", lookPlanted(generatedDeck("briefing.12")));
    expect(lookOf(await newChart(file, 5, "4.60"))).toEqual({
      size: "2000",
      bold: "1",
      colour: '<a:srgbClr val="1A1A1A"/>',
      face: "Georgia",
      gridlines: false,
      ticks: ["out", "out"],
      labels: true,
    });
  });
});

describe("a new chart in a deck that holds none", () => {
  it("keeps its own look: a grey title that is not bold, no tick marks, its two bars labelled", async () => {
    const file = written("Deck.pptx", footerDeck());
    const look = lookOf(await newChart(file, 1, "2.00"));
    expect({
      bold: look["bold"],
      grey: /lumMod val="65000"/u.test(String(look["colour"])),
      ticks: look["ticks"],
      labels: look["labels"],
    }).toEqual({ bold: "0", grey: true, ticks: ["none", "none"], labels: true });
  });
});
