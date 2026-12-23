// What a save's receipt says was written is what the file then holds, and what it did not write is named once a
// cause.
import { copyFileSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, type GPiece, type GSlide, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { type PieceModel, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { cellParasOn, chartLabelOn, generatedDeck, langOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { anchorAt, chartOpened, joined, step } from "./testing/flow-chart.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("written as said", () => {
  /** Every piece of slide n of the file on disk, members included, as the deck's own model reads it. */
  function piecesOf(file: string, n: number): PieceModel[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    const all = (ps: readonly PieceModel[]): PieceModel[] =>
      ps.flatMap((p) => [p, ...all(p.children)]);
    return all(deck.model.slides[n - 1]?.pieces ?? []);
  }

  const head = (text: string): string => text.split("\n")[0] ?? "";

  describe("a no-break space in a deck's lines", () => {
    it("is a no-break space in the file when an alt: line writes ⍽, not the sign", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      edit(file, 3, /^ {2}alt: \S/u, () => "  alt: Photo⍽for the riders");
      await ao("save", file);
      const alts = piecesOf(file, 3).map((p) => p.alt);
      expect({
        nbsp: alts.includes("Photo for the riders"),
        sign: alts.some((a) => a?.includes("⍽")),
      }).toEqual({
        nbsp: true,
        sign: false,
      });
    });
  });

  describe("a frame the save refits", () => {
    it("is named with its box before and after when no line moved or sized it", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      const table =
        /^\{([a-z0-9]+)\} content · table [^\n]*? · x [\d.]+ y [\d.]+ w [\d.]+ h ([\d.]+)/mu.exec(
          readFileSync(slidePath(file, 4), "utf8"),
        );
      edit(
        file,
        4,
        /^ {2}\| \{[a-z0-9]+\} General /u,
        (l) => `${l}\n  | Water | $1.00M | $1.10M | 10.0% |`,
      );
      const save = await ao("save", file);
      const lines = save.text.split("\n");
      const at = lines.indexOf("Refit by the save, though no line moved or sized them:");
      expect({
        section: at >= 0,
        named: lines
          .slice(at + 1)
          .some((l) => l.includes(`{${table?.[1] ?? ""}}`) && l.includes(`h ${table?.[2] ?? ""} → `)),
      }).toEqual({ section: true, named: true });
    });
  });

  describe("a chart's data label under a series renamed in the same save", () => {
    it("is written in that save", async () => {
      const file = written("Deck.pptx", chartLabelOn(generatedDeck("briefing.12"), 2, "FY25"));
      await ao("open", file);
      edit(file, 6, /^ {2}series "Revenue": /u, (l) => l.replace('"Revenue"', '"Income"'));
      edit(file, 6, /^ {2}label "Revenue" 2: /u, () => '  label "Income" 2: FY 2025');
      const save = await ao("save", file);
      expect({
        head: head(save.text),
        label: (await reread(file, 6)).includes('  label "Income" 2: FY 2025'),
      }).toEqual({ head: "Saved Deck.pptx: 2 changes written.", label: true });
    });
  });

  describe("sections in a save's receipt", () => {
    it("moves a slide into the section its head line names when that section is beside where it lands", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      const moved = slidePath(file, 6);
      renameSync(moved, join(`${file}.ao`, "slides", "03a.md"));
      const save = await ao("save", file);
      const deckMd = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
      const costs = deckMd.slice(deckMd.indexOf('## section "Costs and next steps"'));
      expect({
        exit: save.exit,
        inCosts: costs.includes("· Next steps"),
        setAgain: save.text.includes("set again"),
      }).toEqual({
        exit: 0,
        inCosts: true,
        setAgain: false,
      });
    });
  });

  /** Each slide's XML in the file on disk, by its part. */
  function slideXml(file: string): Map<string, string> {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    return new Map(
      deck.model.slides.map((s) => {
        const x = partXml(opened.doc, s.part);
        return [s.part, x?.ok === true ? x.xml.text : ""] as const;
      }),
    );
  }

  describe("a change to the whole deck", () => {
    it("claims as proven unchanged only the slides whose parts it left as they were", async () => {
      const file = written("Deck.pptx", langOn(generatedDeck("briefing.6"), 2, "fr-FR"));
      await ao("open", file);
      const before = slideXml(file);
      const deckMd = join(`${file}.ao`, "deck.md");
      writeFileSync(
        deckMd,
        readFileSync(deckMd, "utf8").replace(/^language:.*$/mu, "language: en-GB"),
      );
      const save = await ao("save", file);
      const after = slideXml(file);
      const same = [...before].filter(([part, xml]) => after.get(part) === xml).length;
      const claimed = Number(/Proven unchanged: the other (\d+) slides?/u.exec(save.text)?.[1] ?? 0);
      expect({ exit: save.exit, changed: before.size - same > 0, claimed }).toEqual({
        exit: 0,
        changed: true,
        claimed: same,
      });
    });

    it("counts a slide the save added once, not again under the name of its new file", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      const before = slideXml(file);
      for (const name of ["03a.md", "03b.md"]) writeFileSync(join(`${file}.ao`, "slides", name), readFileSync(slidePath(file, 3), "utf8"));
      const save = await ao("save", file);
      const after = slideXml(file);
      expect({ exit: save.exit, added: after.size - before.size, same: [...before].every(([part, xml]) => after.get(part) === xml), claimed: /Proven unchanged: the other (\d+) slides?/u.exec(save.text)?.[1] }).toEqual({ exit: 0, added: 2, same: true, claimed: String(before.size) });
    });
  });
});

describe("where the file and the folder could part", () => {
  const notWritten = (text: string): string[] =>
    text.split("\n").filter((l) => /[Nn]ot written:/u.test(l));

  describe("a deck save's receipt agrees with the file", () => {
    it("says written a copy whose head line hides it, which the save's second pass hides", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      const copy = join(`${file}.ao`, "slides", "03a.md");
      copyFileSync(slidePath(file, 3), copy);
      const text = readFileSync(copy, "utf8").replace(/^(# [^\n]*)$/mu, "$1 · hidden");
      writeFileSync(copy, text.replace("What residents see", "What riders see"));
      const save = await ao("save", file);
      const deckMd = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
      expect({
        notWritten: notWritten(save.text),
        hidden: /· hidden · What riders see/u.test(deckMd),
      }).toEqual({
        notWritten: [],
        hidden: true,
      });
    });

    it("says written a cell's words when a cell beside it in the row is not written", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      edit(file, 4, /^ {2}\| \{[a-z0-9]+\} Transit /u, (l) =>
        l.replace(" Transit |", " Transit fund |").replace(/(\$[\d.]+M) \|/u, "$1<x> |"),
      );
      const save = await ao("save", file);
      const lines = notWritten(save.text);
      expect({
        fund: lines.some((l) => l.includes("Transit fund")),
        tag: lines.some((l) => l.includes("<x>")),
        held: (await reread(file, 4)).includes(" Transit fund |"),
      }).toEqual({ fund: false, tag: true, held: true });
    });

    it("writes a cell's words that make its paragraphs fewer", async () => {
      const file = written("Deck.pptx", cellParasOn(generatedDeck("briefing.6"), 4));
      await ao("open", file);
      edit(file, 4, /^ {2}\| \{[a-z0-9]+\} Transit ¶ Transit /u, (l) =>
        l.replace("Transit ¶ Transit", "Transit only"),
      );
      const save = await ao("save", file);
      expect(notWritten(save.text)).toEqual([]);
      expect(await reread(file, 4)).toMatch(/^ {2}\| \{[a-z0-9]+\} Transit only \|/mu);
    });
  });
});

describe("refused for one reason", () => {
  it("names lines refused for one reason in one entry, and one refused for another in its own", async () => {
    const file = await chartOpened([step("card the wool", 1, 2), step("lay the batt", 4, 2)]);
    pieceAdded(
      file,
      1,
      ["rounded rectangle: wet the felt", "rounded rectangle: roll the mat", "rounded rectangle: full the mat", "hexagon · x 7.00 y 2.00 w 1.60 h 0.80 · glows: dry it"].join("\n"),
    );
    edit(file, 1, /: lay the batt$/u, (l) => l.replace("y 2.00", "y 2.50"));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain("1 change written, 4 not.");
    expect(text).toMatch(/^- slides\/01-\w+\.md lines \d+, \d+ and \d+: not written: .*give its line a box/mu);
    expect(text.match(/give its line a box/gu)).toHaveLength(1);
    expect(text).toMatch(/^- slides\/01-\w+\.md line \d+: not written: "glows" is no fact a new hexagon takes/mu);
  });

  it("names the arrow another layout would leave behind, and the line that makes it again", async () => {
    const file = await chartOpened([step("card the wool", 1, 3), joined("Title 1", "card the wool", [1.8, 1.8, 0, 1.2], { sites: [2, 0] })]);
    const arrow = anchorAt(file, / arrow from /u);
    edit(file, 1, /^# /u, (l) => l.replace('layout "Title Only"', 'layout "Title Slide"'));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain(`is joined by ${arrow}, which this would leave behind: delete its line, save, and write it again after it, \`arrow from {…} to {…}\``);
  });
});

describe("lines of no form", () => {
  const LIST = "A new line of a slide starts at the left edge as one of these";

  async function opened(): Promise<string> {
    const file = written(
      "Sluice.pptx",
      smallDeck("Sluice", [{ layout: "Title Only", pieces: [titleOf("How the sluice works"), boxOf("Gate", 2, "The gate"), boxOf("Weir", 3, "The weir")] }]),
    );
    await ao("open", file);
    return file;
  }

  const at = (y: number): string => `x 9.00 y ${y}.00 w 2.00 h 0.50`;

  const WRONG = [
    `widget · ${at(1)}: Gate`,
    `gizmo · ${at(2)}: Weir`,
    `widget · ${at(3)}: Leat`,
    `text box · ${at(4)} · glow · shadow: Race`,
    `text box · ${at(5)} · neon: Pond`,
  ].join("\n");

  it.each(["a new slide"])("names the lines %s does not take once a cause, and once what a new line may be", async (where) => {
    const file = await opened();
    if (where === "a new slide") writeFileSync(join(dirname(slidePath(file, 1)), "02.md"), `# slide · layout "Title Only"\ntitle: The race\n${WRONG}\n`);
    else pieceAdded(file, 1, WRONG);
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    const entries = text.split("\n").filter((l) => l.includes("not written: "));
    expect(entries).toEqual([
      expect.stringMatching(/ lines \d+, \d+ and \d+: not written: "widget" and "gizmo" are no forms a slide takes here$/u),
      expect.stringMatching(/ lines \d+ and \d+: not written: "glow", "shadow" and "neon" are no facts a new text box takes$/u),
    ]);
    expect(text.split(LIST)).toHaveLength(2);
  });
});

describe("words that still stand elsewhere", () => {
  const words = (name: string, y: number, text: string): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(0.8, y, 10, 0.8),
    body: { paras: [{ runs: [{ text, size: 20 }] }] },
  });

  const titled = (title: string, pieces: readonly GPiece[]): GSlide => ({
    layout: "Title Only",
    pieces: [
      {
        kind: "shape",
        name: "Title 1",
        ph: { type: "title", idx: 0 },
        body: { paras: [{ runs: [{ text: title }] }] },
      },
      ...pieces,
    ],
  });

  /**
   * Three slides, the second to delete. Its lines "Quarry Bank" and "Alder Quay" are also in the first slide's title
   * and in a series name of the first slide's chart; its own title is `second`.
   */
  const lettings = (title: string, second: string): Uint8Array =>
    writePptx({
      title,
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        titled("Quarry Bank site survey", [
          { kind: "chart", name: "Chart 2", box: box(0.9, 1.8, 11, 4.8), chart: 0 },
        ]),
        titled(second, [
          words("Line 2", 2, "Quarry Bank"),
          words("Line 3", 3, "Alder Quay"),
          words("Line 4", 4, "The corner unit holds the lease"),
        ]),
        titled("Next steps", [words("Line 2", 2, "Write to the tenants in May")]),
      ],
      charts: [
        {
          title: "Lettings",
          categories: ["Spring", "Summer"],
          series: [
            { name: "Alder Quay", values: [12, 15] },
            { name: "Cinder Fold", values: [9, 11] },
          ],
        },
      ],
      media: [],
    });

  /** The receipt's line on the deleted second slide. */
  async function goneLine(bytes: Uint8Array): Promise<string | undefined> {
    const file = written("Lettings.pptx", bytes);
    await ao("open", file);
    rmSync(slidePath(file, 2));
    const save = await ao("save", file);
    return save.text.split("\n").find((l) => l.startsWith("Text of the deleted slide 2"));
  }

  it("names no word of a deleted slide that a kept slide's title or chart shows", async () => {
    expect(await goneLine(lettings("Lettings", "Private valuation"))).toBe(
      "Text of the deleted slide 2 still in the saved file: none, in any part.",
    );
  });

  it("still names a deleted slide's title that the document's title holds", async () => {
    expect(await goneLine(lettings("Private valuation", "Private valuation"))).toBe(
      'Text of the deleted slide 2 still in the saved file, to remove: "Private valuation" in /docProps/core.xml.',
    );
  });
});
