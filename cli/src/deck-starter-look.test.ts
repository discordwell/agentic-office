// A deck made from nothing takes its colours, picture and fonts from one line of deck.md, and its words read on all
// of them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { contrast } from "@agentic-office/service/core/checks";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { layoutNamed, newDeck, partOf, slideOf } from "./testing/new-deck.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = '# slide · layout "Title and Content"\ntitle: Seed list\ncontent:\n  • Beans under the south wall\n';

describe("the look line", () => {
  const deckMd = (file: string): string => readFileSync(join(`${file}.ao`, "deck.md"), "utf8");

  const lookOf = (file: string): string | undefined => /^look: (.*)$/mu.exec(deckMd(file))?.[1];

  /** The look line written so and saved. */
  async function looked(file: string, value: string): Promise<{ readonly exit: number; readonly text: string }> {
    const path = join(`${file}.ao`, "deck.md");
    writeFileSync(path, deckMd(file).replace(/^look: .*$/mu, `look: ${value}`));
    return ao("save", file);
  }

  const slot = (file: string, name: string): string | undefined =>
    new RegExp(`<a:${name}><a:srgbClr val="(\\w+)"`, "u").exec(partOf(file, "/ppt/theme/theme1.xml"))?.[1];

  const pictures = (file: string, layout: string): Set<string> =>
    new Set([...layoutNamed(file, layout).matchAll(/ name="Cover (\w+) \d+"/gu)].map((m) => m[1] ?? ""));

  describe("the look of a new deck", () => {
    it("is drawn as its line says: colours, picture and fonts", async () => {
      const { file } = await newDeck(SLIDE);
      const { exit } = await looked(file, "green and gold · leaves · Arial and Calibri");
      const theme = partOf(file, "/ppt/theme/theme1.xml");
      expect({
        exit,
        line: lookOf(file),
        main: slot(file, "accent1"),
        second: slot(file, "accent2"),
        fonts: [...theme.matchAll(/<a:m\w+Font><a:latin typeface="([^"]*)"/gu)].map((m) => m[1]),
        title: pictures(file, "Title Slide"),
        section: pictures(file, "Section Header"),
      }).toEqual({
        exit: 0,
        line: "green and gold · leaves · Arial and Calibri",
        main: "2F6B45",
        second: "E9B13B",
        fonts: ["Arial", "Calibri"],
        title: new Set(["leaves"]),
        section: new Set(["leaves"]),
      });
    });

    it.each([
      ["dark green, cream", "green and sand · tiles · Cambria and Calibri"],
      ["Hills; Arial", "navy and orange · hills · Arial"],
      ["gold and burgundy", "red and gold · tiles · Cambria and Calibri"],
      ["turquoise", "teal and coral · tiles · Cambria and Calibri"],
      ["#7A3B10 & #F2C14E, dots", "7A3B10 and F2C14E · dots · Cambria and Calibri"],
    ])("takes %s as it is meant", async (typed, line) => {
      const { file } = await newDeck(SLIDE);
      const { exit } = await looked(file, typed);
      expect([exit, lookOf(file)]).toEqual([0, line]);
    });

    it("takes theme.md's colours changed in the same save over its own", async () => {
      const { file } = await newDeck(SLIDE);
      const theme = join(`${file}.ao`, "theme.md");
      const typed = readFileSync(theme, "utf8").replace(/accent1 \w+/u, "accent1 3A6A4B").replace(/accent4 \w+/u, "accent4 A33B20");
      writeFileSync(theme, typed);
      const { exit } = await looked(file, "green and gold · leaves");
      expect([exit, lookOf(file)]).toEqual([0, "3A6A4B and gold · leaves · Cambria and Calibri"]);
      expect(["accent1", "accent2", "accent4"].map((s) => slot(file, s))).toEqual(["3A6A4B", "E9B13B", "A33B20"]);
    });

    it("names a second colour the title slide's small words cannot be read in, with one that can", async () => {
      const { file } = await newDeck(SLIDE);
      const { text } = await looked(file, "navy and 8A1538");
      const better = /write `look: ([^`]*)`/u.exec(text)?.[1] ?? "";
      expect(better).toMatch(/^navy and [0-9A-F]{6} · tiles/u);
      const again = await looked(file, better);
      expect([again.exit, again.text.includes("hard to see"), lookOf(file)]).toEqual([0, false, better]);
    });
  });

  it.each(["6B8E23"])("in %s leaves no words on white hard to read", async (main) => {
    const { file } = await newDeck(SLIDE);
    const { exit, text } = await looked(file, main);
    expect([exit, /hard to read|hardly read/u.test(text)]).toEqual([0, false]);
  });

  it("no look line stands in a deck that did not start so, and one typed there is refused", async () => {
    const file = written("Seed list.pptx", smallDeck("Seed list", [{ layout: "Title Only", pieces: [titleOf("Seed list")] }]));
    await ao("open", file);
    expect(lookOf(file)).toBeUndefined();
    const path = join(`${file}.ao`, "deck.md");
    writeFileSync(path, deckMd(file).replace(/^language: .*$/mu, (l) => `${l}\nlook: teal and coral`));
    const { exit, text } = await ao("save", file);
    expect([exit, text.includes("theme.md")]).toEqual([1, true]);
  });
});

describe("one colour for its dark slides and its cards", () => {
  const CARDS = '# slide · layout "Closing"\ntitle: What you can do\ncontent: pieces · column\n  - heading: Lend a hand\n    text: On the first Saturday\n  - heading: Lend a barrow\n    text: Any size will do\n';

  const LIST = '# slide · layout "Title and Content"\ntitle: The orchard wall\ncontent:\n  • Forty yards of it lean\n';

  /** The theme's colours with these slots changed. */
  function colours(file: string, to: Readonly<Record<string, string>>): void {
    const path = join(`${file}.ao`, "theme.md");
    const set = (line: string): string =>
      Object.entries(to).reduce((l, [slot, hex]) => l.replace(new RegExp(`(?<= ${slot} )[0-9A-F]{6}`, "u"), hex), line);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^colours: .*$/mu, set));
  }

  /** A new deck of a list and a closing slide with cards, its theme's colours changed before the save that makes them. */
  async function made(to: Readonly<Record<string, string>>): Promise<{ readonly file: string; readonly text: string }> {
    const { file } = await newDeck();
    colours(file, to);
    writeFileSync(join(`${file}.ao`, "deck.md"), readFileSync(join(`${file}.ao`, "deck.md"), "utf8").replace(/^footer:.*$/mu, "footer: Orchard wall"));
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), LIST);
    writeFileSync(join(`${file}.ao`, "slides/01b.md"), CARDS);
    return { file, text: (await ao("save", file)).text };
  }

  const PLUM = "4A1F3D";

  it("draws the cards of a dark slide in a light colour where accent1 is the slide's own", async () => {
    const { file } = await made({ dk2: PLUM, accent1: PLUM });
    const cards = slideOf(file, 3).slide.pieces.flatMap((p) => p.children).filter((p) => p.geometry === "roundRect");
    expect(cards.map((c) => /bg2|lt2/u.test(JSON.stringify(c.fill)))).toEqual([true, true]);
  });

  it("names the pair with the colour to write, and says nothing once it is written", async () => {
    const { file, text } = await made({ dk2: PLUM, accent1: PLUM });
    const said = /^- theme\.md line \d+: ⚑ dk2 and accent1 are nearly one colour, .*: write `accent1 ([0-9A-F]{6})` on this line, a lighter one of its hue$/mu.exec(text);
    expect(said?.[1]).toBeDefined();
    colours(file, { accent1: said?.[1] ?? "" });
    expect((await ao("save", file)).text).not.toContain("nearly one colour");
  });

  it("has no ⚑ on the footer and the slide number of a cream slide", async () => {
    const { text } = await made({ lt1: "F7F1E1", dk1: "1F2A22" });
    expect(text).toContain("The footer is on slide");
    expect(text).not.toContain("hard to read");
  });
});

describe("the marks of a list on a dark layout", () => {
  /** A theme slot's colour, by the master's colour map: tx2 is dk2, bg1 is lt1. */
  function colourOf(theme: string, slot: string): string {
    const named: Readonly<Record<string, string>> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };
    const el = named[slot] ?? slot;
    return new RegExp(`<a:${el}><a:srgbClr val="([0-9A-F]{6})"`, "u").exec(theme)?.[1] ?? "";
  }

  /** The mark's theme slot at each level the content placeholder of `layout` sets, the master's where it sets none. */
  function marksOf(file: string, layout: string): (string | undefined)[] {
    const place = /<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph [^>]*idx="1"\/>[\s\S]*?<\/p:sp>/u;
    const slot = /<a:buClr><a:schemeClr val="(\w+)"/u;
    const levels = (xml: string): Map<string, string> =>
      new Map([...xml.matchAll(/<a:(lvl\d)pPr[\s\S]*?<\/a:\1pPr>/gu)].map((m) => [m[1] ?? "", m[0]]));
    const own = levels(place.exec(layoutNamed(file, layout))?.[0] ?? "");
    const master = partOf(file, "/ppt/slideMasters/slideMaster1.xml");
    const body = levels(/<p:bodyStyle>[\s\S]*<\/p:bodyStyle>/u.exec(master)?.[0] ?? "");
    return [...own.keys()].map((l) => slot.exec(own.get(l) ?? "")?.[1] ?? slot.exec(body.get(l) ?? "")?.[1]);
  }

  const LIST = "content:\n  1. Dig the second pond\n  2. Move the bays\n  • Ask the neighbours";

  describe("a list on a new deck's dark layouts", () => {
    it.each([
      ["Section Header", 1],
    ])("has marks that show on the ground of %s", async (layout, levels) => {
      const { file } = await newDeck(`# slide · layout "${layout}"\ntitle: Two votes by May\n${LIST}`);
      const theme = partOf(file, "/ppt/theme/theme1.xml");
      const ground = /<p:bg><p:bgPr><a:solidFill><a:schemeClr val="(\w+)"/u.exec(layoutNamed(file, layout));
      const marks = marksOf(file, layout);
      expect({
        levels: marks.length,
        dim: marks.filter((m) => contrast(colourOf(theme, m ?? ""), colourOf(theme, ground?.[1] ?? "")) < 3),
      }).toEqual({ levels, dim: [] });
    });
  });
});

describe("the cover's picture", () => {
  type Point = readonly [number, number];

  interface Box {
    readonly name: string;
    readonly x: number;
    readonly y: number;
    readonly w: number;
    readonly h: number;
    readonly xml: string;
  }

  /** The shapes of a layout with their boxes, in inches. */
  const boxes = (xml: string): Box[] =>
    [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].flatMap(([sp]) => {
      const at = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/u.exec(sp);
      const [x = 0, y = 0, w = 0, h = 0] = (at ?? []).slice(1).map((v) => Number(v) / 914_400);
      return at === null ? [] : [{ name: / name="([^"]*)"/u.exec(sp)?.[1] ?? "", x, y, w, h, xml: sp }];
    });

  /** Points along a shape's outline: its own path where it has one, else its box, which holds it. */
  function outline(s: Box): Point[] {
    const size = /<a:path w="(\d+)" h="(\d+)"/u.exec(s.xml);
    const [pw, ph] = size === null ? [1, 1] : [Number(size[1]), Number(size[2])];
    const drawn: Point[][] = [...s.xml.matchAll(/<a:(?:moveTo|lnTo|cubicBezTo)>(.*?)<\/a:/gsu)].map(([, inner = ""]) =>
      [...inner.matchAll(/<a:pt x="(\d+)" y="(\d+)"/gu)].map((m): Point => [Number(m[1]) / pw, Number(m[2]) / ph]),
    );
    const steps: Point[][] = size === null ? [[[0, 0]], [[1, 0]], [[1, 1]], [[0, 1]], [[0, 0]]] : drawn;
    const out: Point[] = [];
    let from: Point = steps[0]?.[0] ?? [0, 0];
    for (const step of steps) {
      const to = step.at(-1) ?? from;
      const [a, b] = step.length === 3 ? [step[0] ?? from, step[1] ?? to] : [from, to];
      for (let i = 0; i <= 200; i++) {
        const t = i / 200;
        const on = (k: 0 | 1): number =>
          step.length === 3
            ? (1 - t) ** 3 * from[k] + 3 * (1 - t) ** 2 * t * a[k] + 3 * (1 - t) * t ** 2 * b[k] + t ** 3 * to[k]
            : from[k] + (to[k] - from[k]) * t;
        out.push([s.x + on(0) * s.w, s.y + on(1) * s.h]);
      }
      from = to;
    }
    return out;
  }

  it.each(["rings", "columns", "panel"])("draws %s clear of the words", async (picture) => {
    const { file } = await newDeck(SLIDE);
    const path = join(`${file}.ao`, "deck.md");
    writeFileSync(path, readFileSync(path, "utf8").replace(/^look: .*$/mu, `look: teal and coral · ${picture}`));
    const { exit } = await ao("save", file);
    expect(exit).toBe(0);
    for (const layout of ["Title Slide", "Section Header"]) {
      const all = boxes(layoutNamed(file, layout));
      const art = all.filter((s) => s.name.startsWith(`Cover ${picture}`));
      const words = all.filter((s) => /<p:ph type="(?:ctrTitle|title|subTitle|body)"/u.test(s.xml));
      expect([art.length > 0, words.length > 1]).toEqual([true, true]);
      const over = art.filter((s) =>
        outline(s).some(([x, y]) => words.some((b) => x > b.x && x < b.x + b.w && y > b.y && y < b.y + b.h)),
      );
      expect({ layout, over: over.map((s) => s.name) }).toEqual({ layout, over: [] });
    }
  });
});
