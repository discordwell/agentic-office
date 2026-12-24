// ao check names, once a slide, the arrows that a slide drawn anew leads from shape to shape and joins to neither,
// where the deck joins its arrows: they look right until somebody moves a shape. Nothing of a deck whose arrows were
// never joined, nor of a line that ends beside the shapes. A slide's joined lines that gave way to lines drawn point by
// point are named too, but not where icons stand in their place.
import { afterEach, expect, it } from "vitest";
import { type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { joined, step } from "./testing/flow-chart.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** What ao check says of arrows in `now`, against `old` where there is one. */
async function findings(now: readonly GSlide[], old?: readonly GSlide[]): Promise<string[]> {
  const deck = (name: string, slides: readonly GSlide[]): string => written(name, smallDeck("Dye works", slides));
  const against = old === undefined ? [] : ["--against", deck("Dye works, as it was.pptx", old)];
  const { text } = await runAo(["check", deck("Dye works.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("joined to"));
}

const STEPS = [step("Steep", 1, 3), step("Rinse", 4, 3), step("Wring", 7, 3), step("Hang", 10, 3)];
/** The steps with an arrow between each two: joined to them, or drawn from side to side alone, `off` in below them. */
const chart = (glued: boolean, { count = 4, off = 0 } = {}): GSlide => ({
  layout: "Title Only",
  pieces: [
    titleOf("From vat to line"),
    ...STEPS.slice(0, count),
    ...["Steep", "Rinse", "Wring"].slice(0, count - 1).map((from, k): GPiece => joined(glued ? from : undefined, glued ? ["Rinse", "Wring", "Hang"][k] : undefined, [2.6 + 3 * k, 3.4 + off, 1.4, 0])),
  ],
});
const plain: GSlide = { layout: "Title Only", pieces: [titleOf("What the vats hold")] };

it("names the arrows of a slide drawn anew that are joined to no shape, where the old ones were", async () => {
  const [said, ...rest] = await findings([chart(false)], [chart(true, { count: 3 })]);
  expect(rest).toEqual([]);
  expect(said).toMatch(/^- slide 1 "From vat to line": 3 (?:arrows|lines) from one shape to another are joined to neither, where those of the deck as it was were joined to theirs: once somebody moves a shape, they stay behind\. Join each to the two shapes it stands at \(python-pptx: begin_connect\(shape, side\)/u);
  expect(await findings([chart(true)], [chart(true, { count: 3 })])).toEqual([]);
});

it("names them on one slide where the deck's other slides join theirs, with no old deck known", async () => {
  expect(await findings([chart(true), plain, chart(false, { count: 2 })])).toEqual([expect.stringMatching(/^- slide 3 .*: (?:an arrow|a line) from one shape to another is joined to neither, where the deck's other /u)]);
});

it("says nothing where the old deck's arrows were not joined either, or where a line ends beside the shapes", async () => {
  expect(await findings([chart(false)], [chart(false, { count: 3 })])).toEqual([]);
  expect(await findings([chart(false, { off: 0.2 })], [chart(true, { count: 3 })])).toEqual([]);
});

/** The chart with its arrows joined, each written as a shape of an open path instead, `up` in above where it stood. */
const drawnByPoint = (up = 0): Uint8Array =>
  editedPart(smallDeck("Dye works", [chart(true)]), "ppt/slides/slide1.xml", (xml) =>
    xml.replace(/<p:cxnSp>[^]*?<\/p:cxnSp>/gu, (arrow) => {
      const [, id = "", name = ""] = /<p:cNvPr id="(\d+)" name="([^"]*)"/u.exec(arrow) ?? [];
      const [, x = "", y = "", w = ""] = /<a:off x="(\d+)" y="(\d+)"\/>\s*<a:ext cx="(\d+)"/u.exec(arrow) ?? [];
      const path = `<a:path w="${w}" h="0" fill="none"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="${w}" y="0"/></a:lnTo></a:path>`;
      return (
        `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${Number(y) - up * 914_400}"/><a:ext cx="${w}" cy="0"/></a:xfrm>` +
        `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>${path}</a:pathLst></a:custGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln></p:spPr></p:sp>`
      );
    }),
  );
const saidOf = async (now: Uint8Array): Promise<string[]> => {
  const { text } = await runAo(["check", written("Dye works.pptx", now), "--against", written("Dye works, as it was.pptx", smallDeck("Dye works", [chart(true)]))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("joined to"));
};

it("names lines drawn point by point where a slide's lines were joined to its shapes, and not what stands apart from them", async () => {
  expect(await saidOf(drawnByPoint())).toEqual([
    expect.stringMatching(/^- slide 1 "From vat to line": 3 lines from one shape to another are shapes of their own, drawn point by point, where 3 lines were joined to the shapes before: once somebody moves a shape, they stay behind\. Draw each as a connector and join it to the two shapes it stands at \(python-pptx: shapes\.add_connector/u),
  ]);
  expect(await saidOf(drawnByPoint(1))).toEqual([]);
});
