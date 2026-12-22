// A new deck in the look of another whose slides draw things of their subject, a diagram, arrows, a photo shown on two
// slides that follow each other: its kinds of slide have places a new slide's words go to, and draw none of that.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, test } from "vitest";
import { box, type GDeck, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import type { LayoutModel, PieceModel, PlaceholderModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterAll(removeCopies);

const EMU = 914_400;
const PHOTO: GDeck["media"] = [{ w: 400, h: 300, bands: ["7A8B99", "C9D3DA"] }];
const page = (title: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(["Post the form", "Wait a week"]), ...more] });
const head = (title: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...more] });
const label = (name: string, x: number, y: number, w: number, text: string, geom = "rect"): GPiece => ({ kind: "shape", name, geom, box: box(x, y, w, 0.7), fill: { rgb: "DCE6EE" }, body: { paras: [{ runs: [{ text, size: 14 }] }] } });
const arrow = (name: string, x: number, y: number, w: number): GPiece => ({ kind: "shape", name, geom: "rightArrow", box: box(x, y, w, 0.4), fill: { rgb: "C55A11" } });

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
const at = (k: Kind | undefined, type: PlaceholderModel["type"]): PlaceholderModel | undefined => k?.layout.placeholders.find((p) => p.type === type);
const inch = (v: number | undefined): number => Math.round(((v ?? 0) / EMU) * 100) / 100;

describe("a kind of slide of the other deck", () => {
  test("that draws a diagram has the room it stood in as one place, and none of its shapes", async () => {
    const claim = head(
      "How a claim is settled",
      label("Post", 1, 2.4, 1.6, "Post room"),
      arrow("To desk", 2.8, 2.5, 0.8),
      label("Desk", 3.9, 2.2, 1.9, "Claims desk"),
      label("Adviser", 3.4, 4.6, 2.4, "Medical adviser"),
      arrow("To till", 6.1, 3.4, 1.1),
      label("Till", 8.2, 3.1, 1.3, "Paid"),
      label("Appeal", 7.4, 5.2, 2, "Appeal"),
    );
    const kinds = await kindsOf("Claims", smallDeck("Claims", [page("What we pay"), page("Who asks"), claim, page("What it costs")]));
    const kind = kinds.get("Title and diagram");
    expect([...kinds].map(([name, k]) => [name, k.places])).toContainEqual(["Title and diagram", "title, content"]);
    expect(drawn(kind)).toEqual([]);
    const room = kind?.layout.placeholders.find((p) => p.idx >= 13)?.box;
    expect(inch(room?.y)).toBeLessThanOrEqual(2.2);
    expect(inch(room?.w)).toBeGreaterThan(8);
  });

  test("has that room too where some boxes of the diagram are of one size, in a row", async () => {
    const row = ["Counted", "Weighed", "Packed"].map((w, i) => label(w, 1 + i * 2.6, 3, 2, w));
    const kinds = await kindsOf("Parcels", smallDeck("Parcels", [page("What we send"), head("Where a parcel goes", ...row, arrow("Off", 8.6, 3.2, 0.9), label("Van", 9.8, 2.4, 2.2, "Van"), label("Train", 9.8, 4.4, 2.4, "Night train")), page("What it costs")]));
    expect([...kinds].map(([name, k]) => [name, k.places])).toContainEqual(["Title and diagram", "title, content"]);
  });

  test("keeps no arrow that pointed at something on its slide, drawn as a shape or as a line with a head", async () => {
    const band: GPiece = { kind: "shape", name: "Band", geom: "rect", box: box(0, 7.1, 13.333, 0.4), fill: { rgb: "14304A" } };
    const line: GPiece = { kind: "shape", name: "Look", geom: "line", box: box(9, 5, 1.5, 0.5), line: { rgb: "C55A11" } };
    const queues = partsRewritten(
      smallDeck("Queues", [page("Monday", band, arrow("Here", 6, 4, 1), line), page("Tuesday"), page("Friday")]),
      (d) => d.slides.slice(0, 1).map((s) => s.part),
      (xml) => xml.replace("</a:ln>", '<a:tailEnd type="triangle"/></a:ln>'),
    );
    const shapes = [...(await kindsOf("Queues", queues)).values()].flatMap(drawn);
    expect(shapes).toContain("rect");
    expect(shapes).not.toContain("rightArrow");
    expect(shapes).not.toContain("line");
  });

  test.each([
    ["two slides in a row show", 1],
    ["a slide shows again later", 3],
  ])("has a place for the photo %s, not the photo", async (_, apart) => {
    const shown = (title: string): GSlide => head(title, { kind: "picture", name: "Counter", media: 0, box: box(1, 2, 5, 3.75) }, label("Under", 7, 2.4, 4, "The counter at noon"));
    const kinds = await kindsOf("Counter", smallDeck("Counter", [page("Why we moved"), shown("Before"), ...["What it cost", "Who came"].slice(0, apart - 1).map((t) => page(t)), shown("After"), page("Next"), page("Dates")], PHOTO));
    const withPhoto = [...kinds.values()].filter((k) => k.places.includes("picture") && k.places.includes("title"));
    expect(withPhoto.map((k) => inch(at(k, "pic")?.box?.w))).toContain(5);
    expect([...kinds.values()].flatMap(drawn)).not.toContain("picture");
  });

  test("whose title's box ran down over its panels has one that ends where they start", async () => {
    const title: GPiece = { ...titleOf("What each side wants"), box: box(0.5, 0.3, 12, 1.6) } as GPiece;
    const panel = (name: string, x: number): GPiece => ({ kind: "shape", name, geom: "rect", box: box(x, 1.1, 5.6, 4.8), fill: { rgb: "DCE6EE" }, body: { anchor: "t", paras: [{ runs: [{ text: `${name} asks for a later start and a longer lease`, size: 18 }] }] } });
    const kinds = await kindsOf("Sides", smallDeck("Sides", [page("Where we are"), { layout: "Title Only", pieces: [title, panel("Landlord", 0.6), panel("Tenant", 7)] }, page("What next")]));
    const kind = [...kinds.values()].find((k) => inch(at(k, "title")?.box?.y) === 0.3);
    expect(kind).toBeDefined();
    expect(inch((at(kind, "title")?.box?.y ?? 0) + (at(kind, "title")?.box?.h ?? 0))).toBeLessThanOrEqual(1.1);
  });
});
