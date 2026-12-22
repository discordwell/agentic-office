// A colour changed in theme.md or on a line is the colour of all that draws it, and words a save colours read on what
// is behind them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { pathsOf, readHost } from "@agentic-office/host/state";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import {
  type DeckModel,
  effectiveRun,
  type PieceModel,
  readDeck,
} from "@agentic-office/service/core/pml";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { openDeckTurn } from "./deck/engine.ts";
import { aoPorts } from "./ports.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import {
  generatedDeck,
  masterPictureOn,
  partsRewritten,
  withoutTableStyles,
} from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("in the theme and on a piece", () => {
  function model(file: string): DeckModel {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    return deck.model;
  }

  /** The colour each slide's first piece draws its first words in, where it has words. */
  const titleInks = (d: DeckModel): string[] =>
    d.slides.flatMap((s) => {
      try {
        return [effectiveRun(d, s, { piece: [0] }, 0, 0).color.rgb.toUpperCase()];
      } catch {
        return [];
      }
    });

  /** A file of the folder rewritten as an agent's editor would; false where the folder does not let it be written. */
  function rewrite(path: string, to: (text: string) => string): boolean {
    try {
      writeFileSync(path, to(readFileSync(path, "utf8")));
      return true;
    } catch {
      return false;
    }
  }

  /** A piece line with `fact` among its facts: its fact of the same kind replaced, else the fact put before its words. */
  function withFact(line: string, kind: RegExp, fact: string): string {
    if (kind.test(line)) return line.replace(kind, fact);
    const colon = line.indexOf(": ");
    return colon < 0 ? `${line} · ${fact}` : `${line.slice(0, colon)} · ${fact}${line.slice(colon)}`;
  }

  const fillOf = (p: PieceModel | undefined): string | null =>
    p !== undefined && typeof p.fill === "object" && "rgb" in p.fill
      ? p.fill.rgb.toUpperCase()
      : null;

  describe("a theme colour changed on theme.md's colours line", () => {
    it("changes on every slide that draws it", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      const before = model(file);
      const inks = titleInks(before);
      const ink = inks[1] ?? "";
      await ao("open", file);
      const path = join(`${file}.ao`, "theme.md");
      const line = readFileSync(path, "utf8")
        .split("\n")
        .find((l) => l.startsWith("colours:"));
      // The theme slot that holds the colour slide 2's title is drawn in.
      const slot = / (\w+) ([0-9A-F]{6})/gu;
      const held = [...(line ?? "").matchAll(slot)].find((m) => m[2] === ink)?.[1] ?? "";
      const wrote = rewrite(path, (t) => t.replace(`${held} ${ink}`, `${held} 7B2D8E`));
      const save = await ao("save", file);
      const after = model(file);
      const was = inks.filter((x) => x === ink).length;
      expect({
        slot: held !== "",
        wrote,
        exit: save.exit,
        theme: after.masters[0]?.theme.colors[held as "dk1"]?.toUpperCase(),
        titles: titleInks(after).filter((x) => x === "7B2D8E").length,
        many: was > 1,
      }).toEqual({ slot: true, wrote: true, exit: 0, theme: "7B2D8E", titles: was, many: true });
    });
  });

  describe("a piece's own colours on its line", () => {
    it("set a text piece's words and the fill behind them", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      edit(file, 2, /^\{[a-z0-9]+\} title\b/u, (l) =>
        withFact(l, /words [^·:]+ on [^·:]+/u, "words 7B2D8E on F4E1C1"),
      );
      const save = await ao("save", file);
      const d = model(file);
      const slide = d.slides[1];
      const title = slide?.pieces[0];
      expect({
        exit: save.exit,
        ink: slide === undefined ? null : effectiveRun(d, slide, { piece: [0] }, 0, 0).color.rgb,
        fill: fillOf(title),
      }).toEqual({ exit: 0, ink: "7B2D8E", fill: "F4E1C1" });
    });
  });
});

describe("in a deck of several masters", () => {
  const DECK = join(import.meta.dirname, "testing/libreoffice-masters.pptx");

  /** Each master's accent1, by the master's label. */
  const accents = (file: string): Record<string, string> =>
    Object.fromEntries(savedDeck(file).deck.masters.map((m) => [m.label, m.theme.colors.accent1] as const));

  it("changes the colour of the master the theme line names alone", async () => {
    const file = copied(DECK, "Slipway.pptx");
    await ao("open", file);
    const before = accents(file);
    const path = join(`${file}.ao`, "theme.md");
    const lines = readFileSync(path, "utf8").split("\n");
    const named = [...lines.entries()].filter(([, l]) => /^theme /u.test(l))[1];
    const master = /\(master "([^"]+)"/u.exec(named?.[1] ?? "")?.[1] ?? "";
    const colours = lines.findIndex((l, i) => i > (named?.[0] ?? 0) && l.startsWith("colours: "));
    lines[colours] = (lines[colours] ?? "").replace(/accent1 [0-9A-F]{6}/u, "accent1 7A1F5C");
    writeFileSync(path, lines.join("\n"));
    const saved = await ao("save", file);
    expect({ several: Object.keys(before).length > 1, exit: saved.exit, after: accents(file) }).toEqual({
      several: true,
      exit: 0,
      after: { ...before, [master]: "7A1F5C" },
    });
  });
});

describe("words on a fill", () => {
  /**
   * A new deck, its theme's colours in `colours` changed on theme.md and saved, then `slides` added and saved; `made`
   * changes the new file before its folder is read.
   */
  async function deckWith(
    colours: Readonly<Record<string, string>>,
    slides: readonly string[],
    made: (bytes: Uint8Array) => Uint8Array = (b) => b,
  ): Promise<string> {
    const file = written("Kites.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    await ao("close", file);
    writeFileSync(file, made(new Uint8Array(readFileSync(file))));
    await ao("open", file);
    const theme = join(`${file}.ao`, "theme.md");
    let text = readFileSync(theme, "utf8");
    for (const [slot, rgb] of Object.entries(colours))
      text = text.replace(new RegExp(`\\b${slot} [0-9A-F]{6}\\b`, "u"), `${slot} ${rgb}`);
    writeFileSync(theme, text);
    const first = Object.keys(colours).length === 0 ? null : await ao("save", file);
    if (first !== null && first.exit !== 0) throw new Error(first.text);
    slides.forEach((s, i) => writeFileSync(join(`${file}.ao`, `slides/01${"abc"[i] ?? "z"}.md`), s));
    const second = await ao("save", file);
    if (second.exit !== 0) throw new Error(second.text);
    return file;
  }

  /** The saved deck's parts whose names `name` matches, as text. */
  function partsText(file: string, name: RegExp): string {
    const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!o.ok) throw new Error(o.refusal.reason);
    return packageParts(o.doc)
      .filter((p) => name.test(p.name))
      .map((p) => partXml(o.doc, p.name))
      .map((x) => (x?.ok === true ? x.xml.text : ""))
      .join("");
  }

  /** The theme colour each run of `words` on the saved deck's slides is set in; "none" for a run that sets none. */
  function inksOf(file: string, words: string): string[] {
    const xml = partsText(file, /^\/ppt\/slides\/slide\d+\.xml$/u);
    return [...xml.matchAll(/<a:rPr\b[^>/]*>(.*?)<\/a:rPr><a:t>([^<]*)<\/a:t>/gu)]
      .filter((m) => m[2] === words)
      .map((m) => /<a:schemeClr val="(\w+)"/u.exec(m[1] ?? "")?.[1] ?? "none");
  }

  const ORANGE = { accent2: "ED7D31" };

  describe("words a save draws on a fill", () => {
    it("on a badge's pill in the deck's second colour take the text colour, which reads on a mid orange", async () => {
      const file = await deckWith(ORANGE, [
        [
          '# slide · layout "Title Only"',
          "title: The kite season",
          "pieces · timeline",
          "  - heading: 2 May\n    text: Sleds out",
          "  - heading: 9 May\n    text: Darts out\n    tone: accent\n    badge: Launch day",
          "  - heading: 16 May\n    text: Gliders out",
          "",
        ].join("\n"),
      ]);
      expect(inksOf(file, "Launch day")).toEqual(["tx1"]);
    });

    it("in a new table's header, in a table style the save writes, take dk1 on a pale first colour", async () => {
      const file = await deckWith({ accent1: "F2C14E" }, [
        [
          '# slide · layout "Title Only"',
          "title: Kite costs",
          "table · x 1.00 y 2.00 w 6.00 h 1.50",
          "  | Kite | Cost |",
          "  | Sled | 18 |",
          "",
        ].join("\n"),
      ], withoutTableStyles);
      const styles = partsText(file, /^\/ppt\/tableStyles\d*\.xml$/u);
      const head = /<a:firstRow><a:tcTxStyle\b[^>]*>(.*?)<\/a:tcTxStyle>/u.exec(styles)?.[1] ?? "";
      expect(/<a:schemeClr val="(\w+)"\/>$/u.exec(head)?.[1]).toBe("dk1");
    });
  });

  /** Office's theme's colours, and a theme of warm browns whose second colour is a dark teal. */
  const OFFICE = {
    dk1: "000000",
    lt1: "FFFFFF",
    dk2: "44546A",
    lt2: "E7E6E6",
    accent1: "4472C4",
    accent2: "ED7D31",
  };

  // An accent card is filled accent1 and sets its label in a muted text colour, 1.9 to 1 on this teal; its chip and its
  // circle were accent1 too, so neither was seen on it.
  describe("an accent card on a light first colour", () => {
    it("draws its label in the ink that reads on it and its chip and circle in a colour that shows", async () => {
      const file = await deckWith({ accent1: "22AC9F" }, [
        [
          '# slide · layout "Title Only"',
          "title: Which kite to buy",
          "pieces · row",
          "- label: Sled\n  number: 1\n  heading: sold most\n  text: flown in any wind\n  chip: from 18\n  tone: accent",
          "- label: Dart\n  heading: sold least\n  text: flown in a strong wind",
          "",
        ].join("\n"),
      ]);
      expect({ accent: inksOf(file, "Sled"), plain: inksOf(file, "Dart") }).toEqual({ accent: ["tx1"], plain: ["tx1"] });
      const muted = partsText(file, /^\/ppt\/slides\/slide\d+\.xml$/u).split("<a:t>Sled</a:t>")[0]?.split("<a:rPr").at(-1) ?? "";
      expect(muted).not.toContain("<a:lum");
      const text = readFileSync(slidePath(file, 2), "utf8").split("\n");
      // Each stands right behind its words: the filled shape's line is the one before.
      const behind = (words: string): string => text[text.findIndex((l) => l.endsWith(words)) - 1] ?? "";
      expect([behind("**from 18**"), behind("**1**")].map((l) => / · fill (\w+)/u.exec(l)?.[1])).toEqual(["bg1", "bg1"]);
    });
  });

  /** The deck's last slide given a part of one table, `emphasis` its column marked with `badge`, by deck.shapes. */
  async function tablePart(file: string, emphasis: string, badge: string): Promise<void> {
    const p = pathsOf(file);
    const host = readHost(p);
    if (host === null) throw new Error("the deck is not open");
    const ports = aoPorts({ PATH: "" });
    const t = openDeckTurn(p, host, ports);
    try {
      const read = await t.s.read({ slides: "1" }, t.call(), t.render);
      if ("outcome" in read || !("projection" in read)) throw new Error("the deck was not read");
      const { header, lines } = read.projection;
      const table = [
        ["Kite", "Sled", "Dart"],
        ["Price", "18", "26"],
      ];
      const out = await t.write("deck.shapes", {
        base: header.draft,
        ops: [{ add: lines.at(-1)?.anchor, parts: [{ table, emphasis, badge }] }],
      });
      if (out.outcome !== "applied") throw new Error(JSON.stringify(out.reason));
    } finally {
      await t.close();
      await ports.close();
    }
  }

  /** The theme colour a composed table cell's list style sets its badge's words in. */
  function badgeInk(file: string): string | undefined {
    const xml = partsText(file, /^\/ppt\/slides\/slide\d+\.xml$/u);
    const level = /<a:lvl2pPr\b[^>]*><a:defRPr\b[^>]*cap="all"[^>]*>(.*?)<\/a:defRPr>/u.exec(xml);
    return /<a:schemeClr val="(\w+)"/u.exec(level?.[1] ?? "")?.[1];
  }

  // A composed table's emphasised column heads with a cell filled tx2, its badge above in accent2 where that reads on
  // tx2 at the badge's size (WCAG 2), else in the ink textOn picks on tx2, bg1 in Office's theme (lt1 on dk2 7.7).
  describe("an accent the composer gives a composed table's head badge", () => {
    it.each([
      ["Office's theme, accent2 on dk2 2.8 to 1", OFFICE, "bg1"],
    ])("keeps its colour only where it reads on the head: %s", async (_name, colours, ink) => {
      const file = await deckWith(colours, [
        ['# slide · layout "Title Only"', "title: Kite prices", ""].join("\n"),
      ]);
      await tablePart(file, "Dart", "Best buy");
      expect(badgeInk(file)).toBe(ink);
    });
  });
});

describe("what stands behind a piece", () => {
  const DUSK = "14304A";

  const words = { color: { rgb: "F4C95D" } } as const;

  /** Four slides, the titles of the first two in a colour of their own, the second's layout on a dusk background. */
  function kilnDeck(): Uint8Array {
    const slides: GSlide[] = [
      { layout: "Title and Content", pieces: [titleOf("Kiln log", words), contentOf(["Fired twice a week"])] },
      { layout: "Section Header", pieces: [titleOf("The first firing", words)] },
      { layout: "Title and Content", pieces: [titleOf("What cracked"), contentOf(["Two bowls and a lid"])] },
      { layout: "Title and Content", pieces: [titleOf("What held"), contentOf(["Every tile"])] },
    ];
    return partsRewritten(
      smallDeck("Kiln log", slides, [{ w: 60, h: 40, bands: ["7FA3B5"], disc: "2E5266" }]),
      (d) => d.masters.flatMap((m) => m.layouts).filter((l) => l.name === "Section Header").map((l) => l.part),
      (xml) => xml.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1><p:bg><p:bgPr><a:solidFill><a:srgbClr val="${DUSK}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`),
    );
  }

  const titleLine = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8").split("\n").find((l) => / title\b/u.test(l)) ?? "";

  /** The facts of slide n's title without its anchor and words. */
  const factsOf = (file: string, n: number): string => titleLine(file, n).replace(/^\{\w+\} /u, "").replace(/: [^:]*$/u, "");

  function added(file: string, layout: string, title: string): void {
    writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `# slide · layout "${layout}"\n${title}: The second firing\n`);
  }

  const titleFill = (file: string, n: number): unknown => savedDeck(file).deck.slides[n - 1]?.pieces.find((p) => /^(?:title|ctrTitle)$/u.test(p.placeholder?.type ?? ""))?.fill;

  describe("what is behind a title", () => {
    let file = "";
    beforeEach(async () => {
      file = written("Kiln.pptx", kilnDeck());
      expect((await ao("open", file)).exit).toBe(0);
    });

    it("is none in a new deck of that look, whose lines are typed from the old one's", async () => {
      const like = freeFile("Glaze.pptx");
      expect((await ao("new", like, "--like", file)).exit).toBe(0);
      writeFileSync(join(`${like}.ao`, "slides", "01.md"), `# slide · layout "Divider"\n${factsOf(file, 2)}: Glazes\n`);
      const saved = await ao("save", like);
      expect(saved).toMatchObject({ exit: 0 });
      expect(titleFill(like, 1)).toBe("inherited");
    });
  });

  describe("a picture behind a title", () => {
    let file = "";
    beforeEach(async () => {
      file = written("Kiln.pptx", underPicture(kilnDeck()));
      expect((await ao("open", file)).exit).toBe(0);
    });

    it("is no fill of a new slide's title typed as shown, nor with its colour alone", async () => {
      const shown = factsOf(file, 1);
      const there = /\(([0-9A-F]{6}) there\)/u.exec(shown)?.[1] ?? "";
      added(file, "Title and Content", shown.replace(/on a picture .*? there\)/u, `on ${there}`));
      edit(file, 1, / title\b/u, (l) => l.replace(/words (\S+) on a picture .*? there\)/u, `words 7A2E3A on ${there}`));
      const saved = await ao("save", file);
      expect(saved).toMatchObject({ exit: 0 });
      expect(saved.text).not.toContain("filled with");
      expect([titleFill(file, 1), titleFill(file, 3)]).toEqual(["inherited", "inherited"]);
      expect(titleLine(file, 1)).toContain("words 7A2E3A on a picture the master draws");
    });
  });

  /** The deck with a picture its master draws under every slide's whole width, at the top. */
  function underPicture(bytes: Uint8Array): Uint8Array {
    return partsRewritten(masterPictureOn(bytes), (d) => d.masters.map((m) => m.part), (xml) =>
      xml.replace(/(<p:pic>.*?<a:xfrm>).*?(<\/a:xfrm>)/su, '$1<a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/>$2'),
    );
  }
});
