// The layouts of a new deck draw what the other deck's slides had by hand, in its colours, and nothing that was about
// its subject.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, type GDeck, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import type { LayoutModel, PieceModel, PlaceholderModel } from "@agentic-office/service/core/pml";
import { afterAll, afterEach, describe, expect, it, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { BRASS, drawnDeck, LINEN, WINE } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile, partTexts } from "./testing/like-deck.ts";
import { contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

const page = (title: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(["Post the form", "Wait a week"]), ...more] });

const head = (title: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...more] });

const label = (name: string, x: number, y: number, w: number, text: string, geom = "rect"): GPiece => ({ kind: "shape", name, geom, box: box(x, y, w, 0.7), fill: { rgb: "DCE6EE" }, body: { paras: [{ runs: [{ text, size: 14 }] }] } });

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

describe("a place's shape and colours", () => {
  afterAll(removeCopies);

  /** A strip along the foot of the slide, drawn on it by hand. */
  const BAND: GPiece = { kind: "shape", name: "Band", geom: "rect", box: box(0, 7.1, 13.333, 0.4), fill: { rgb: "C55A11" } };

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
});

describe("a diagram and a photo", () => {
  afterAll(removeCopies);

  const EMU = 914_400;

  const PHOTO: GDeck["media"] = [{ w: 400, h: 300, bands: ["7A8B99", "C9D3DA"] }];

  const arrow = (name: string, x: number, y: number, w: number): GPiece => ({ kind: "shape", name, geom: "rightArrow", box: box(x, y, w, 0.4), fill: { rgb: "C55A11" } });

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
});

describe("a colour of one slide", () => {
  afterEach(removeCopies);

  const LIME = "8BE04E";

  const CODE = ["C0392B", "E3A008", "2E8B57"] as const;

  /** The loom deck, its cover on lime where the last slide and every band are wine. */
  const limeCover = (): Uint8Array =>
    partsRewritten(drawnDeck(), (d) => d.slides.slice(0, 1).map((s) => s.part), (xml) => xml.replace(WINE, LIME));

  /** The loom deck, its three cards in red, amber and green. */
  const coded = (): Uint8Array =>
    partsRewritten(drawnDeck(), (d) => d.slides.slice(2, 3).map((s) => s.part), (xml) => {
      let k = 0;
      return xml.replaceAll(LINEN, () => CODE[k++] ?? LINEN);
    });

  async function themeOf(bytes: Uint8Array): Promise<string> {
    const file = written("Loom.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    return readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  }

  async function like(bytes: Uint8Array): Promise<{ readonly text: string; readonly parts: string; readonly file: string }> {
    const file = freeFile("Hives.pptx");
    const r = await ao("new", file, "--like", written("Loom.pptx", bytes));
    expect(r.exit).toBe(0);
    return { text: r.text, parts: [...partTexts(file).values()].join("\n"), file };
  }

  describe("a colour that stands alone in a deck", () => {
    it("is not taken into a new deck in the look, whose cover has the deck's own there", async () => {
      const { text, parts, file } = await like(limeCover());
      expect(text).toContain(`Not taken: ${LIME}, which slide 1 alone shows and no other colour of Loom.pptx is near; layout "Title slide" has ${BRASS} there.`);
      expect(parts).not.toContain(LIME);
      const { deck } = savedDeck(file);
      expect(Object.values(deck.masters[0]?.theme.colors ?? {})).toEqual(expect.arrayContaining([WINE, BRASS]));
    });

    it("is a code where one slide has several, which stay as they are", async () => {
      expect(await themeOf(coded())).not.toContain("used once");
      expect((await like(coded())).text).not.toContain("Not taken: ");
    });
  });
});

describe("a picture in print colours", () => {
  afterAll(removeCopies);

  /** 80% cyan, 20% magenta, 50% yellow and 10% black under a made press's profile, which draws it 89BAA6. */
  const PRESS = readFileSync(join(import.meta.dirname, "testing/profiled/cmyk-v4.jpg"));

  /** The deck's pictures by the name of their part. */
  function mediaIn(file: string): Map<string, Uint8Array> {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error(opened.refusal.detail);
    const { doc } = opened;
    return new Map(
      packageParts(doc)
        .filter((p) => p.name.includes("/media/"))
        .map((p) => {
          const b = partBytes(doc, p.name);
          if (b?.ok !== true) throw new Error(p.name);
          return [p.name, b.bytes];
        }),
    );
  }

  const drawn = (file: string): string[] =>
    savedDeck(file).deck.masters.flatMap((m) => m.layouts.flatMap((l) => l.shapes.filter((p) => p.kind === "picture").map((p) => p.picture?.media ?? "none")));

  test("a layout's picture in print colours is in screen colours in the new deck", async () => {
    const hives = freeFile("Hives.pptx");
    await ao("new", hives, "--like", written("Loom.pptx", drawnDeck()));
    writeFileSync(join(`${hives}.ao`, "slides", "01.md"), '# slide · layout "Title and table"\ntitle: Honey by hive\n');
    expect(await ao("save", hives)).toMatchObject({ exit: 0 });
    writeFileSync(join(dirname(hives), "press.jpg"), PRESS);
    const md = join(`${hives}.ao`, "master.md");
    writeFileSync(md, readFileSync(md, "utf8").replace(/^(\{\w+\} picture "Mark" on the layouts .*)\n {2}alt: .*$/mu, "$1: press.jpg\n  alt: Swatch"));
    expect(await ao("save", hives)).toMatchObject({ exit: 0 });
    const before = readFileSync(hives);
    expect([...mediaIn(hives).values()].some((b) => Buffer.from(b).equals(PRESS))).toBe(true);

    const wax = freeFile("Wax.pptx");
    const made = await ao("new", wax, "--like", hives);
    expect(made.exit).toBe(0);
    expect(made.text).toContain("One of those pictures was in print colours (CMYK), which programs show differently: here it is in the screen colours of its own profile.");
    const media = mediaIn(wax);
    expect([...media.keys()].filter((n) => !n.endsWith(".png"))).toEqual([]);
    const own = new Set(drawn(wax));
    expect(own.size).toBe(1);
    expect(drawn(wax)).toHaveLength(drawn(hives).length);
    const { width, height, rgb } = decodePng(media.get([...own][0] ?? "") ?? new Uint8Array());
    const at = 3 * ((height >> 1) * width + (width >> 1));
    [0x89, 0xba, 0xa6].forEach((v, k) => expect(Math.abs((rgb[at + k] ?? 0) - v)).toBeLessThanOrEqual(3));
    expect(readFileSync(hives).equals(before)).toBe(true);
  });
});
