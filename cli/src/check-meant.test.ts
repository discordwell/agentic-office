// What ao check leaves unsaid of a deck, as a viewer of its slides would: words on a card or a panel of their own,
// pieces that take one another's place by clicks, a line whose letters stay clear of a bar; and the same pieces where
// they do run over one another. A part of customXml holds whatever XML its program wrote.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GAnim, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import type { DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { withItem } from "./testing/own-xml.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function findings(now: Uint8Array, old: Uint8Array | null = null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Ferry, as it was.pptx", old)];
  const { text } = await runAo(["check", written("Ferry.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const FILL = { rgb: "14304A" };
const LIGHT = { rgb: "FFFFFF" };
/** Words with no fill, 0.4 in high. */
const words = (name: string, at: readonly [number, number, number], text: string, color = LIGHT): GPiece => ({
  ...{ kind: "shape", name, textBox: true, box: box(at[0], at[1], at[2], 0.4) },
  body: { paras: [{ runs: [{ text, size: 14, color }] }], anchor: "t" },
});
/** A filled card, 4 in wide, with a heading of its own at its top. */
const card = (name: string, y: number, h: number, heading: string): GPiece => ({
  ...{ kind: "shape", name, geom: "rect", fill: FILL, box: box(1, y, 4, h) },
  body: { paras: [{ runs: [{ text: heading, size: 14, color: LIGHT }] }], anchor: "t" },
});
const deck = (pieces: readonly GPiece[], animate: readonly GAnim[] = []): Uint8Array =>
  smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Crossings"), ...pieces], animate }]);

/** The pieces on a slide whose layout draws a grey shape of this geometry at x 1, y 3, 4 in wide and 1.5 in high. */
const onPanel = (geom: string, pieces: readonly GPiece[], fill = '<a:solidFill><a:srgbClr val="E7E6E6"/></a:solidFill>'): Uint8Array => {
  const panel = `<p:sp><p:nvSpPr><p:cNvPr id="880" name="Panel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="2743200"/><a:ext cx="3657600" cy="1371600"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill}</p:spPr></p:sp>`;
  const own = (d: DeckModel): PartName[] => d.masters.flatMap((m) => m.layouts.filter((l) => l.name === "Title Only").map((l) => l.part));
  return partsRewritten(deck(pieces), own, (xml) => xml.replace("</p:spTree>", `${panel}</p:spTree>`));
};

describe("ao check on pieces that stand on one another", () => {
  it("leaves words on a card with a heading of its own, and names them where they run over the heading or off the card", async () => {
    const on = (y: number): Promise<string[]> => findings(deck([card("Morning", 2, 1.5, "Morning"), words("Times", [1.2, y, 3], "Six, eight and ten")]));
    expect(await on(2.6)).toEqual([]);
    expect(await on(2.1)).toEqual([expect.stringMatching(/^- slide 1, text box "Six, eight and ten": it runs over the rectangle "Morning"/u)]);
    expect(await on(3.3)).toEqual([expect.stringMatching(/^- slide 1, text box "Six, eight and ten": it runs over the rectangle "Morning"/u)]);
  });

  it("leaves a mark set into the blanks before a line's first word, and names it where it hides the word", async () => {
    const mark: GPiece = { kind: "shape", name: "Mark", geom: "rect", fill: { rgb: "C8102E" }, box: box(1.12, 3.08, 0.2, 0.2) };
    const line = (text: string): Promise<string[]> => findings(deck([words("Times", [1, 3, 5], text, FILL), mark]));
    expect(await line("        Six, eight and ten")).toEqual([]);
    expect(await line("Six, eight and ten")).toEqual([expect.stringMatching(/^- slide 1, rectangle.*: it hides words of the text box "Six, eight and ten"/u)]);
  });

  it("leaves a box that a line more of the face's stand-in alone runs into, and names it in a face at hand and where the words need the line", async () => {
    const box2 = (text: string, font: string): Promise<string[]> => {
      const upper: GPiece = {
        ...{ kind: "shape", name: "Early", textBox: true, box: box(1, 3, 3.2, 0.6) },
        body: { paras: [{ runs: [{ text, size: 14, font, color: FILL }] }], anchor: "t" },
      };
      return findings(deck([upper, words("Late", [1, 3.27, 3.2], "Six from the south quay", FILL)]));
    };
    const [close, long] = ["Eight boats from the north quay today", "Eight boats from the north quay today and ten boats tomorrow"];
    const over = expect.stringMatching(/^- slide 1, text box "Six from the south quay": it runs over the text box "Eight boats/u);
    expect(await box2(close, "Roboto")).toEqual([]);
    expect(await box2(close, "Arial")).toEqual([over]);
    expect(await box2(long, "Roboto")).toEqual([over]);
    // Its letters are wider than the stand-in's.
    expect(await box2(close, "Verdana")).toEqual([over]);
  });

  it("leaves three discs alike, each at one corner of its own card, and names two, and three that hide the cards' words", async () => {
    const discs = (n: number, x: number, y: number): Promise<string[]> =>
      findings(deck([1, 5, 9].flatMap((left, k): GPiece[] => [
        { ...card(`Card ${k + 1}`, 3, 2, "Six, eight and ten in the morning"), box: box(left, 3, 3, 2) },
        ...(k < n ? [{ ...{ kind: "shape" as const, name: `Disc ${k + 1}`, geom: "ellipse" as const, fill: { rgb: "C55A11" }, box: box(left + x, 3 + y, 0.5, 0.5) }, body: { paras: [{ runs: [{ text: String(k + 1), size: 14, color: LIGHT }], align: "ctr" as const }], anchor: "ctr" as const } }] : []),
      ])));
    expect(await discs(3, 2.75, 1.75)).toEqual([]);
    expect(await discs(2, 2.75, 1.75)).toEqual([expect.stringMatching(/^- slide 1, .*"1": it runs over the rectangle "Six, eight and ten in the morning"/u)]);
    expect(await discs(3, 0.5, 0)).toEqual([expect.stringMatching(/^- slide 1, .*"1": it hides words of the rectangle "Six, eight and ten in the morning"/u)]);
  });

  it("leaves a small disc with a number on the edge of a box, and names one that hides the box's words", async () => {
    const disc = (x: number, y: number, side = 0.28): Promise<string[]> =>
      findings(deck([
        { ...card("Loft", 3, 1, "Six, eight and ten"), box: box(1, 3, 3, 1) },
        { ...{ kind: "shape", name: "Step", geom: "ellipse", fill: { rgb: "C55A11" }, box: box(x, y, side, side) }, body: { paras: [{ runs: [{ text: "1", size: 9, color: LIGHT }], align: "ctr" }], anchor: "ctr" } },
      ]));
    expect(await disc(2.4, 3.86)).toEqual([]);
    expect(await disc(1.3, 2.95)).toEqual([expect.stringMatching(/^- slide 1, oval "1": it hides words of the rectangle "Six, eight and ten"/u)]);
    expect(await disc(2.4, 3.7, 0.6)).toEqual([expect.stringMatching(/^- slide 1, oval "1": it runs over the rectangle "Six, eight and ten"/u)]);
  });

  it("leaves cards that take one another's place by clicks, and names them where they are all seen at once", async () => {
    const cards = [card("First", 2, 1.5, "Before the bridge opened"), card("Then", 2, 1.5, "While it was mended")];
    expect(await findings(deck(cards, [{ piece: "First", by: "piece" }, { piece: "Then", by: "piece" }]))).toEqual([]);
    expect(await findings(deck(cards))).toEqual([expect.stringMatching(/^- slide 1, rectangle "While it was mended": it hides words of the rectangle "Before the bridge opened"/u)]);
    const later = boxOf("Later", 5, "And since then", { color: { rgb: "14304A" } });
    expect(await findings(deck([...cards, later], [{ piece: "Later", by: "piece" }]))).toEqual([]);
  });

  it("leaves words on a panel of the layout, and names a line that runs off it", async () => {
    const on = (at: readonly [number, number, number], text: string): Promise<string[]> => findings(onPanel("rect", [words("Times", at, text, FILL)]));
    expect(await on([1.2, 3.4, 3], "Six, eight and ten")).toEqual([]);
    expect(await on([3.4, 3.4, 6], "Six, eight and ten from the north quay")).toEqual([
      expect.stringMatching(/^- slide 1, text box "Six, eight and ten from the north quay": its words run over the layout's shape/u),
    ]);
  });

  it("leaves words beside the slant of a layout's corner, and names them where they run over it", async () => {
    const on = (x: number, y: number): Promise<string[]> => findings(onPanel("rtTriangle", [words("Times", [x, y, 3], "Six, eight and ten", FILL)]));
    expect(await on(3.4, 3)).toEqual([]);
    expect(await on(3, 4)).toEqual([expect.stringMatching(/^- slide 1, text box "Six, eight and ten": its words run over the layout's shape/u)]);
  });

  it("leaves words that run over a layout's shape where a filled piece of the slide covers it", async () => {
    const long = words("Times", [3.4, 3.4, 6], "Six, eight and ten from the north quay");
    expect(await findings(onPanel("rect", [{ ...card("Band", 2.9, 1.8, ""), box: box(0.8, 2.9, 9, 1.8) }, long]))).toEqual([]);
  });

  it("leaves words over a layout's shape that has no edge to run over: one that fades out, or that lets the ground through", async () => {
    const long = words("Times", [3.4, 3.4, 6], "Six, eight and ten from the north quay", FILL);
    const fades = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="E7E6E6"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
    const sheer = '<a:solidFill><a:srgbClr val="E7E6E6"><a:alpha val="40000"/></a:srgbClr></a:solidFill>';
    expect(await Promise.all([fades, sheer].map((fill) => findings(onPanel("rect", [long], fill))))).toEqual([[], []]);
  });

  it("leaves words set in the room of a chart or of SmartArt", async () => {
    const chart: GPiece = { kind: "chart", name: "Trips", box: box(1, 2, 7, 4), chart: 0, alt: "Trips by quay" };
    const slides = (x: number): GSlide[] => [{ layout: "Title Only" as const, pieces: [titleOf("Crossings"), chart, words("Note", [x, 2.6, 3], "The bridge opened", FILL)] }];
    const on = (x: number): Promise<string[]> => findings(smallDeck("Ferry", slides(x), [], [{ title: "", categories: ["North", "South"], series: [{ name: "Trips", values: [96, 60] }] }]));
    expect([await on(2), await on(0.2)]).toEqual([[], []]);
    const smart = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Steps" descr="Three steps"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="1828800"/><a:ext cx="6400800" cy="3657600"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:dm="" r:lo="" r:qs="" r:cs=""/></a:graphicData></a:graphic></p:graphicFrame>`;
    const under = partsRewritten(deck([words("Note", [2, 1.9, 3], "The bridge opened", FILL)]), (d) => d.slides.map((x) => x.part), (xml) => xml.replace(/<p:sp>(?=<p:nvSpPr><p:cNvPr [^>]*name="Note")/u, (sp) => `${smart}${sp}`));
    expect(await findings(under)).toEqual([]);
  });

  it("names once a piece whose words run into many others", async () => {
    const quays = ["North", "South", "East", "West"].map((name, k) => words(name, [1 + 2 * k, 2.7, 1.6], `${name} quay`, FILL));
    const long = {
      ...words("Note", [1, 2.4, 8], "The first crossing leaves at six from every quay, the second at eight, and the last at ten, when the lamps are lit; a crossing with fewer than four on board waits for the next, unless the doctor is one of them, and nobody pays twice for a crossing that turned back.", FILL),
      box: box(1, 2.4, 8, 1.2),
    };
    expect(await findings(deck([...quays, long]))).toEqual([
      expect.stringMatching(
        /^- slide 1, the text box "The first crossing leaves at six[^"]*": it runs into 4 other pieces: the text box "North quay", the text box "South quay" and 2 more\. Move it where nothing stands, or set its text smaller\.$/u,
      ),
    ]);
  });

  it("leaves a line whose room reaches the row of pictures under it and whose letters do not, and names it once where they do", async () => {
    const crew = [0, 1, 2, 3, 4, 5].map((k): GPiece => ({ kind: "picture", name: `Mate ${k + 1}`, alt: "A mate", box: box(1 + 1.2 * k, 3.05, 1, 1), media: 0 }));
    const line = (y: number): GPiece => ({ ...boxOf("Crew", y, "The crew at weekends", { size: 54, color: FILL }), box: box(1, y, 9, 1) });
    const on = (y: number): Promise<string[]> =>
      findings(smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Crossings"), line(y), ...crew] }], [{ w: 40, h: 40, bands: ["7FA3B5"] }]));
    expect(await on(2.29)).toEqual([]);
    expect(await on(2.6)).toEqual([
      expect.stringMatching(/^- slide 1, the text box "The crew [^"]*": it runs into 6 other pieces: .* and 4 more\. Move it where nothing stands, or set its text smaller\.$/u),
    ]);
  });

  it("leaves a card that hid the words under it before, whatever language they are in now", async () => {
    const under = (heading: string): Uint8Array => deck([card("Times", 2, 1.5, heading), card("Flag", 1.9, 1, "")]);
    expect(await findings(under("Before the bridge opened"))).toEqual([expect.stringMatching(/it hides words of the rectangle "Before the bridge opened"/u)]);
    expect(await findings(under("Avant l'ouverture du pont"), under("Before the bridge opened"))).toEqual([]);
  });

  it("offers no move that sets a piece on another", async () => {
    const cards = [card("Sign", 1.6, 1.5, "All crossings"), card("Times", 1.7, 1.5, "Six and ten"), card("Fares", 3.4, 1.5, "Fares")];
    expect(await findings(deck(cards))).toEqual([expect.stringMatching(/it hides words of the rectangle "All crossings".* Move one of the two clear of the other, or make it smaller\.$/u)]);
  });

  it("leaves a line whose letters stay clear of the bar under them", async () => {
    const bar: GPiece = { kind: "shape", name: "Bar", geom: "rect", fill: FILL, box: box(1, 3, 6, 0.3) };
    const line = (y: number): Promise<string[]> => findings(deck([{ ...boxOf("Total", y, "Nine hundred", { size: 44 }), box: box(1, y, 6, 0.8) }, bar]));
    expect(await line(2.3)).toEqual([]);
    expect(await line(2.65)).toEqual([expect.stringMatching(/Nine hundred/u)]);
  });
});

it("ao check says nothing of XML in no namespace that no slide shows: a customXml part, and the program's own facts of the file", async () => {
  const plain = deck([boxOf("Quay", 3, "North quay")]);
  expect(await findings(withItem(plain, '<ferry><quay n="1">North</quay></ferry>'))).toEqual([]);
  const bare = partsRewritten(plain, () => ["/docProps/app.xml" as PartName], (xml) => xml.replace(/ xmlns="[^"]*"/u, ""));
  expect(await findings(bare)).toEqual([]);
});
