// A new deck in the look of another whose slides or layouts give a place its shape by its style, a fill, a colour map of
// their own or words that run left to right: the kind of slide made of it has each of those itself.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, test } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import type { LayoutModel, PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterAll(removeCopies);

const page = (title: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(["Post the form", "Wait a week"]), ...more] });
const head = (title: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...more] });
const label = (name: string, x: number, y: number, w: number, text: string, geom = "rect"): GPiece => ({ kind: "shape", name, geom, box: box(x, y, w, 0.7), fill: { rgb: "DCE6EE" }, body: { paras: [{ runs: [{ text, size: 14 }] }] } });
/** A strip along the foot of the slide, drawn on it by hand. */
const BAND: GPiece = { kind: "shape", name: "Band", geom: "rect", box: box(0, 7.1, 13.333, 0.4), fill: { rgb: "C55A11" } };

interface Kind {
  readonly layout: LayoutModel;
  /** Its places as theme.md lists them. */
  readonly places: string;
}
/** The kinds of slide a new deck like this one has, by name. */
async function kindsOf(name: string, from: Uint8Array): Promise<Map<string, Kind>> {
  const file = freeFile(`${name}.pptx`);
  expect(await ao("new", file, "--like", written(`${name} old.pptx`, from))).toMatchObject({ exit: 0 });
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const places = new Map([...theme.matchAll(/^- "([^"]*)": ([^·\n]*)/gmu)].map((m) => [m[1] ?? "", (m[2] ?? "").trim()] as const));
  return new Map(savedDeck(file).deck.masters.flatMap((m) => m.layouts.map((layout) => [layout.name, { layout, places: places.get(layout.name) ?? "" }] as const)));
}
const drawn = (k: Kind | undefined): (string | null)[] => (k?.layout.shapes ?? []).map((p: PieceModel) => (p.kind === "picture" ? "picture" : p.geometry));

describe("a kind of slide of the other deck", () => {
  test("draws the shape its words lay in, filled by its style, with a plain place on it", async () => {
    const said = label("Said", 3, 2.6, 6, "We answer in a week", "wedgeRoundRectCallout");
    const styled = partsRewritten(
      smallDeck("Answers", [page("What we said"), head("In a word", said), page("What we did")]),
      (d) => d.slides.slice(1, 2).map((s) => s.part),
      (xml) =>
        xml.replace(/(prst="wedgeRoundRectCallout">[\s\S]*?<\/a:prstGeom>)<a:solidFill>[\s\S]*?<\/a:solidFill>([\s\S]*?<\/p:spPr>)/u, (_, geometry: string, rest: string) =>
          `${geometry}${rest}<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>`),
    );
    const kinds = await kindsOf("Answers", styled);
    const kind = [...kinds.values()].find((k) => drawn(k).includes("wedgeRoundRectCallout"));
    expect(kind?.places).toBe("title, content");
    const shape = kind?.layout.shapes.find((p) => p.geometry === "wedgeRoundRectCallout");
    expect(shape?.fill).toMatchObject({ slot: "accent1" });
    expect(shape?.text?.paragraphs.flatMap((p) => p.runs)).toEqual([]);
  });

  test("whose layout turns its colours round, dark for light, does so too", async () => {
    const turned = partsRewritten(
      smallDeck("Night shift", [head("Night shift", BAND), page("Who is on"), head("Who is off", BAND), page("Who wakes whom")]),
      (d) => d.masters.flatMap((m) => m.layouts.filter((l) => l.name === "Title Only").map((l) => l.part)),
      (xml) =>
        xml.replace(/<p:clrMapOvr>[\s\S]*?<\/p:clrMapOvr>/u, '<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'),
    );
    const kinds = await kindsOf("Night shift", turned);
    const made = [...kinds.values()].filter((k) => drawn(k).includes("rect"));
    expect(made.length).toBeGreaterThan(0);
    for (const k of made) expect(k.layout.clrMapOvr).toMatchObject({ bg1: "dk1", tx1: "lt1" });
  });

  test("whose title's box has a fill its layout gives has that fill", async () => {
    const filled = partsRewritten(
      smallDeck("Tide tables", [head("Spring tides", BAND), page("Neap tides"), head("Storm tides", BAND), page("Next year")]),
      (d) => d.masters.flatMap((m) => m.layouts.filter((l) => l.name === "Title Only").map((l) => l.part)),
      (xml) => xml.replace(/(<p:ph type="title"[^>]*\/>[\s\S]*?)<p:spPr(?:\/>|>([\s\S]*?)<\/p:spPr>)/u, (_, before: string, own = "") => `${before}<p:spPr>${own}<a:solidFill><a:schemeClr val="accent3"/></a:solidFill></p:spPr>`),
    );
    const made = [...(await kindsOf("Tide tables", filled)).values()].filter((k) => drawn(k).includes("rect"));
    expect(made.length).toBeGreaterThan(0);
    for (const k of made) expect(k.layout.placeholders.find((p) => p.type === "title" || p.type === "ctrTitle")?.fill).toMatchObject({ slot: "accent3" });
  });

  test("whose words run left to right on a master whose lists run the other way does too", async () => {
    const other = partsRewritten(
      smallDeck("Two scripts", [page("What is new", BAND), page("What stays", BAND), page("Who to ask", BAND)]),
      (d) => d.masters.map((m) => m.part),
      (xml) => xml.replace(/<a:lvl1pPr /gu, '<a:lvl1pPr rtl="1" '),
    );
    const turned = partsRewritten(other, (d) => d.slides.map((s) => s.part), (xml) => xml.replace(/<a:p>(?!<a:pPr)/gu, '<a:p><a:pPr rtl="0"/>'));
    const file = freeFile("Two scripts.pptx");
    expect(await ao("new", file, "--like", written("Two scripts old.pptx", turned))).toMatchObject({ exit: 0 });
    const made = savedDeck(file).deck.masters.flatMap((m) => m.layouts).filter((l) => l.shapes.some((p) => p.name === "Band"));
    expect(made.length).toBeGreaterThan(0);
    for (const l of made) expect(deckPart(file, l.part).match(/<a:lvl1pPr [^>]*>/gu)?.slice(0, 2)).toEqual([expect.stringContaining('rtl="0"'), expect.stringContaining('rtl="0"')]);
  });
});
