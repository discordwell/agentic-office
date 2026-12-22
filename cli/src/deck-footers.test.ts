// The footer, the date and the slide numbers of a deck are changed in deck.md or on a slide's own line, once, and
// stay where the layout has them.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import type { DeckModel } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import {
  blankSlide,
  deckLine,
  deckLineSet,
  deckOf,
  footOf,
  layoutsWith,
  pointSlide,
} from "./testing/foot.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a slide's own line", () => {
  const deck = (): Promise<string> => deckOf("Brannoch.pptx", [pointSlide("Brannoch at dusk")]);

  const notWritten = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

  it("a footer line with no words shows the deck's footer", async () => {
    const file = await deck();
    deckLineSet(file, "footer", "Brannoch, spring");
    await ao("save", file);
    pieceAdded(file, 1, "footer");
    const saved = await ao("save", file);
    expect({ exit: saved.exit, feet: footOf(file).map((s) => s.footer) }).toEqual({
      exit: 0,
      feet: ["Brannoch, spring", "Brannoch, spring"],
    });
  });

  it("a slide number line beside deck.md's line that numbers the slide too is written once", async () => {
    const file = await deck();
    pieceAdded(file, 1, "slide number");
    deckLineSet(file, "slide numbers", "on, title slides too");
    const saved = await ao("save", file);
    expect({ exit: saved.exit, said: notWritten(saved.text), numbers: footOf(file).map((s) => s.number) }).toEqual({
      exit: 0,
      said: [],
      numbers: ["field", "field"],
    });
  });

  it("a slide number line with a figure typed on it is the slide's number, and says so", async () => {
    const file = await deck();
    pieceAdded(file, 1, "slide number: 1");
    const saved = await ao("save", file);
    expect({ exit: saved.exit, said: notWritten(saved.text), number: footOf(file)[0]?.number }).toEqual({
      exit: 0,
      said: [],
      number: "field",
    });
    expect(saved.text).toMatch(/line \d+: `slide number: 1` is read as `slide number`, a field that counts itself$/mu);
  });
});

describe("deck.md's line for the numbers", () => {
  const KEY = "slide numbers";

  const numbers = (file: string): (string | null)[] => footOf(file).map((s) => s.number);

  /** A cover, a content slide, and a slide of the layout with no place of its own. */
  const crossing = (): Promise<string> =>
    deckOf("Skelder.pptx", [pointSlide("Skelder at dusk"), blankSlide("Orvane from the bank")]);

  describe("deck.md's slide numbers line", () => {
    it("on numbers every slide but the title slide with a field in the deck's own place, and says which", async () => {
      const file = await crossing();
      deckLineSet(file, KEY, "on");
      const saved = await ao("save", file);
      const again = await ao("save", file);
      expect({
        exit: saved.exit,
        numbers: numbers(file),
        gained: layoutsWith(file, "sldNum").includes("Blank"),
        line: deckLine(file, KEY),
        again: again.text.split("\n")[0],
      }).toEqual({
        exit: 0,
        numbers: [null, "field", "field"],
        gained: true,
        line: "on (slides 2-3; slide 1 is a title slide)",
        again: expect.stringMatching(/^Nothing to save: /u),
      });
    });

    it("off takes every slide's number away, and a slide added later gets none", async () => {
      const file = await crossing();
      deckLineSet(file, KEY, "off");
      const saved = await ao("save", file);
      writeFileSync(join(`${file}.ao`, "slides/04.md"), pointSlide("Zorbel", "Two Content").replace("content:", "left:"));
      const later = await ao("save", file);
      expect({ exits: [saved.exit, later.exit], numbers: numbers(file), line: deckLine(file, KEY) }).toEqual({
        exits: [0, 0],
        numbers: [null, null, null, null],
        line: "off",
      });
    });

    it("says which slides show one where some do not, and refuses a changed bracket, naming what to write", async () => {
      const file = await deckOf("Orvane.pptx", ["Dusk", "Dawn", "Noon"].map((t) => pointSlide(`Orvane at ${t}`)));
      edit(file, 3, /^\{[a-z0-9]+\} slide number · /u, () => "");
      await ao("save", file);
      const mixed = deckLine(file, KEY);
      deckLineSet(file, KEY, "on slides 2, 4 (slide 1 is a title slide)");
      const refused = await ao("save", file);
      const kept = numbers(file);
      deckLineSet(file, KEY, "on");
      const saved = await ao("save", file);
      expect({ mixed, exit: refused.exit, said: refused.text, kept, after: numbers(file), last: saved.exit }).toEqual({
        mixed: "on slides 2, 4 (off on 3; slide 1 is a title slide)",
        exit: 1,
        said: expect.stringMatching(
          /^- deck\.md line \d+: not written: .*write `slide numbers: on`, `slide numbers: off` or `slide numbers: on, title slides too`.*`slide number` line in its own file$/mu,
        ),
        kept: [null, "field", null, "field"],
        after: [null, "field", "field", "field"],
        last: 0,
      });
    });
  });
});

describe("deck.md's line for the footer", () => {
  const FIXTURE = readFileSync(join(import.meta.dirname, "testing/python-pptx-notes.pptx"));

  const WORDS = "Board pack, 11 March";

  /** Each `<p:sp>` of a part that is a footer placeholder. */
  const footers = (xml: string): string[] =>
    [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/gu)]
      .map((m) => m[0])
      .filter((sp) => /<p:ph [^>]*type="ftr"/u.test(sp));

  const layout = (d: DeckModel, name: string) =>
    d.masters.flatMap((m) => m.layouts).find((l) => l.name === name);

  /** No footer placeholder on the master or any layout. */
  const noPlace = (): Uint8Array =>
    partsRewritten(
      FIXTURE,
      (d) =>
        d.masters
          .flatMap((m) => [m, ...m.layouts])
          .filter((x) => x.placeholders.some((p) => p.type === "ftr"))
          .map((x) => x.part),
      (xml) => footers(xml).reduce((x, sp) => x.replace(sp, ""), xml),
    );

  /**
   * "Title Only" with no footer placeholder; each "Title and Content" slide showing "Kitchen ops, March" in its layout's
   * footer placeholder (idx 11), as python-pptx writes a placeholder; the title slide showing none, though its layout
   * has one.
   */
  const someShown = (): Uint8Array =>
    partsRewritten(
      FIXTURE,
      (d) => {
        const content = layout(d, "Title and Content");
        const idx = content?.placeholders.find((p) => p.type === "ftr")?.idx;
        if (idx !== 11) throw new Error(`the layout's footer placeholder is idx ${String(idx)}`);
        const only = layout(d, "Title Only");
        return [
          ...(only === undefined ? [] : [only.part]),
          ...d.slides.filter((s) => s.layout === content?.part).map((s) => s.part),
        ];
      },
      (xml) => {
        const own = footers(xml)[0];
        if (own !== undefined) return xml.replace(own, "");
        const sp =
          '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Footer Placeholder 89"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>Kitchen ops, March</a:t></a:r></a:p></p:txBody></p:sp>';
        return xml.replace("</p:spTree>", `${sp}</p:spTree>`);
      },
    );

  /** The deck opened, its footer line written and saved: the receipt, each slide's footers, deck.md's line. */
  async function footerWritten(bytes: Uint8Array) {
    const file = written("Theirs.pptx", bytes);
    await ao("open", file);
    const at = join(`${file}.ao`, "deck.md");
    writeFileSync(at, readFileSync(at, "utf8").replace(/^footer:.*$/mu, `footer: ${WORDS}`));
    const saved = await ao("save", file);
    return { file, saved, shown: shownOn(file, 4), line: footerLine(file) };
  }

  const shownOn = (file: string, n: number): string[][] =>
    Array.from({ length: n }, (_, i) =>
      readFileSync(slidePath(file, i + 1), "utf8")
        .split("\n")
        .filter((l) => /^\{[a-z0-9]+\} footer · /u.test(l))
        .map((l) => l.replace(/^.*: /u, "")),
    );

  const footerLine = (file: string): string =>
    /^footer:.*$/mu.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[0] ?? "";

  describe("deck.md's footer line on a deck ao did not make", () => {
    it("is a line not written where no master and no layout has a footer place, saying where one is added", async () => {
      const bytes = noPlace();
      const { file, saved, line } = await footerWritten(bytes);
      expect({
        exit: saved.exit,
        named: new RegExp(
          `^- deck\\.md line \\d+: footer set to "${WORDS}"\\. Not written: the deck has no footer place: no master and no layout holds one, and a save makes none on a master.*View > Slide Master > Master Layout$`,
          "mu",
        ).test(saved.text),
        unchanged: Buffer.compare(readFileSync(file), Buffer.from(bytes)) === 0,
        line,
      }).toEqual({ exit: 1, named: true, unchanged: true, line: `footer: ${WORDS}` });
    });

    it("changes the footers the slides show, and puts one on a slide whose layout had no place for it", async () => {
      const { saved, shown, line } = await footerWritten(someShown());
      expect({ exit: saved.exit, shown, line }).toEqual({
        exit: 0,
        shown: [[], [WORDS], [WORDS], [WORDS]],
        line: `footer: ${WORDS}`,
      });
    });
  });
});

describe("both lines changed to the same words", () => {
  const SLIDE = (title: string, point: string): string =>
    `# slide · layout "Title and Content"\ntitle: ${title}\ncontent:\n  ${point}\n`;

  /** A new deck with two slides of its own and a footer, saved. */
  async function newDeck(): Promise<string> {
    const file = written("Gannet tally.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE("Wk7 spindle tally", "Bobbins up in Wk7"));
    writeFileSync(join(`${file}.ao`, "slides/01b.md"), SLIDE("Wk7 at a glance", "Looms idle twice"));
    const at = join(`${file}.ao`, "deck.md");
    writeFileSync(
      at,
      readFileSync(at, "utf8").replace(/^footer: .*$/mu, "footer: Gannet Mills · Wk7 tally"),
    );
    await ao("save", file);
    return file;
  }

  /** `from` changed to `to` on deck.md's footer line and on every line of every slide file. */
  function changedEverywhere(file: string, from: string, to: string): void {
    const dir = `${file}.ao`;
    const deck = join(dir, "deck.md");
    writeFileSync(
      deck,
      readFileSync(deck, "utf8").replace(/^footer: .*$/mu, (l) => l.replaceAll(from, to)),
    );
    for (const f of readdirSync(join(dir, "slides"))) {
      const text = readFileSync(join(dir, "slides", f), "utf8");
      writeFileSync(join(dir, "slides", f), text.replaceAll(from, to));
    }
  }

  /** The lines of every slide file that hold `words`. */
  const holding = (file: string, words: string): string[] =>
    readdirSync(join(`${file}.ao`, "slides")).flatMap((f) =>
      readFileSync(join(`${file}.ao`, "slides", f), "utf8")
        .split("\n")
        .filter((l) => l.includes(words)),
    );

  /** The saved deck's words: each slide's footer, and every text of its slides, layouts and masters. */
  function wordsOf(file: string): { footers: string[]; texts: string[] } {
    const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!o.ok) throw new Error(o.refusal.reason);
    const shapes = packageParts(o.doc)
      .filter((p) => /^\/ppt\/(slides|slideLayouts|slideMasters)\/\w+\.xml$/u.test(p.name))
      .flatMap((p) => {
        const x = partXml(o.doc, p.name);
        return (x?.ok === true ? x.xml.text : "").split("</p:sp>").map((s) => ({ part: p.name, s }));
      });
    const text = (s: string): string => [...s.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join("");
    const footer = (x: { part: string; s: string }): boolean =>
      x.part.startsWith("/ppt/slides/") && /<p:ph type="ftr"/u.test(x.s);
    return {
      footers: shapes.filter(footer).map((x) => text(x.s)),
      texts: shapes.map((x) => text(x.s)).filter((w) => w !== ""),
    };
  }

  describe("the deck's footer and a slide's footer line set to the same words", () => {
    it("are written in one save with the other lines that change", async () => {
      const file = await newDeck();
      const footers = holding(file, "Gannet Mills · Wk7 tally").length;
      changedEverywhere(file, "Wk7", "Wk8");
      const save = await ao("save", file);
      const again = await ao("save", file);
      const words = wordsOf(file);
      expect({
        footers: footers > 1,
        exit: save.exit,
        notWritten: save.text.split("\n").filter((l) => /not written/iu.test(l)),
        again: again.text.split("\n")[0] ?? "",
        inFile: words.footers,
        changed: ["Wk8 spindle tally", "Bobbins up in Wk8", "Wk8 at a glance"].map((w) => words.texts.includes(w)),
        old: words.texts.filter((w) => w.includes("Wk7")),
      }).toEqual({
        footers: true,
        exit: 0,
        notWritten: [],
        again: expect.stringMatching(/^Nothing to save: /u),
        inFile: Array.from({ length: footers }, () => "Gannet Mills · Wk8 tally"),
        changed: [true, true, true],
        old: [],
      });
    });
  });
});

describe("under a new layout", () => {
  const HARD = /hard to read|hardly read/u;

  const slide = (layout: string, title: string): string =>
    `# slide · layout "${layout}"\ntitle: ${title}\ncontent:\n  • Glaze the last two shelves\n`;

  /** The colour of slide `n`'s number, by its slot. */
  const number = (file: string, n: number): string | undefined =>
    /type="slidenum"><a:rPr[^>]*><a:solidFill><a:schemeClr val="(\w+)"/u.exec(slideXml(file, n))?.[1];

  describe("a slide's number on a dark layout and on a white one", () => {
    it("is in the colour of the layout the slide changes to", async () => {
      const { file } = await newDeck(slide("Title and Content", "What we ask"));
      edit(file, 2, /^# /u, (l) => l.replace('"Title and Content"', '"Closing"'));
      const dark = await ao("save", file);
      const [ink, hard] = [number(file, 2), HARD.test(dark.text)];
      edit(file, 2, /^# /u, (l) => l.replace('"Closing"', '"Title and Content"'));
      const white = await ao("save", file);
      expect([ink, hard, number(file, 2), HARD.test(white.text)]).toEqual(["bg2", false, "tx1", false]);
    });
  });
});
