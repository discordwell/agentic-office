// A bullet or a number typed before a line's words is the line's bullet or number and drawn once.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPara, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("lines typed with numbers", () => {
  /** A new deck whose slide 2 holds these lines in its content, saved, and what the save said. */
  async function listOf(...lines: string[]): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
    const file = written("Skep hives.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const slide = [`# slide · layout "${layout}"`, "title: Skep hives", "content:", ...lines, ""];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
    return { file, ...(await ao("save", file)) };
  }

  /** Each paragraph of slide 2's content in the saved file: what draws its bullet, `auto type start`, and its words. */
  function paragraphs(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:p>.*?<\/a:p>/gsu)].flatMap(([p]) => {
      const words = [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
      if (words === "Skep hives" || /^\d*$/u.test(words)) return [];
      const auto = /<a:buAutoNum type="(\w+)"(?: startAt="(\d+)")?\/>/u.exec(p);
      const mark = auto !== null ? `${auto[1] ?? ""} ${auto[2] ?? "1"}` : p.includes("<a:buNone/>") ? "none" : "bullet";
      return [`${mark}: ${words}`];
    });
  }

  /** The content's lines as slide 2's file shows them, without their anchors; its ⚑ lines among them. */
  function shown(file: string): string[] {
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = lines.findIndex((l) => /^\{[a-z0-9]+\} content\b/u.test(l));
    const end = lines.findIndex((l, k) => k > at && !l.startsWith("  "));
    return lines
      .slice(at + 1, end)
      .filter((l) => !l.includes("of the slide is empty"))
      .map((l) => l.replace(/\{[a-z0-9]+\} /u, ""));
  }

  /** Slide 2's file with each line of its content put through `to`, by its place among them. */
  function relined(file: string, to: (line: string, k: number) => string): void {
    const path = slidePath(file, 2);
    let k = 0;
    const text = readFileSync(path, "utf8").replace(/^ +\{[a-z0-9]+\} (?:•|\d+\.|[a-z]\)) .*$/gmu, (l) => to(l, k++));
    writeFileSync(path, text);
  }

  it("counts from the number a list is typed to start with, sub-points by letters", async () => {
    const { file } = await listOf(
      "  Still to do:",
      "  4. Plait the straw",
      "    a) in the round",
      "    b) with bramble",
      "  5. Bind the rim",
    );
    expect({ saved: paragraphs(file), folder: shown(file) }).toEqual({
      saved: [
        "none: Still to do:",
        "arabicPeriod 4: Plait the straw",
        "alphaLcParenR 1: in the round",
        "alphaLcParenR 1: with bramble",
        "arabicPeriod 4: Bind the rim",
      ],
      folder: ["  Still to do:", "  4. Plait the straw", "    a) in the round", "    b) with bramble", "  5. Bind the rim"],
    });
  });

  it("counts a list on as lines are added to it and taken from it, whatever numbers its other lines still show", async () => {
    const { file } = await listOf("  1. Plait the straw", "  2. Bind the rim");
    relined(file, (l, k) => (k === 1 ? `${l}\n  3. Smoke the skep\n  Hang it high` : l));
    await ao("save", file);
    expect(shown(file)).toEqual(["  1. Plait the straw", "  2. Bind the rim", "  3. Smoke the skep", "  4. Hang it high"]);
    relined(file, (l, k) => (k === 0 ? "" : l));
    const saved = await ao("save", file);
    expect({ exit: saved.exit, folder: shown(file) }).toEqual({
      exit: 0,
      folder: ["  1. Bind the rim", "  2. Smoke the skep", "  3. Hang it high"],
    });
  });
});

describe("a number in a box the deck numbers", () => {
  function slideTwo(file: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    return read?.ok === true ? read.xml.text : "";
  }

  /** Slide 2's runs' words, in order. */
  const wordsOn = (file: string): string[] => [...slideTwo(file).matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");

  const BOX = "text box · x 0.90 y 2.00 w 11.50 h 3.00 · text 16 pt";

  async function deckWith(name: string, lines: readonly string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layout}"`, "title: Field reading", BOX, ...lines.map((l) => `  ${l}`), ""].join("\n"),
    );
    return file;
  }

  it("draws a new line's typed number once in a box the deck numbers", async () => {
    const made = await deckWith("Field reading first.pptx", ["notes on ferns", "mosses of the north"]);
    expect((await ao("save", made, "--close")).exit).toBe(0);
    const auto = '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>';
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) => xml.replace(/<a:p>(?=<a:r>(?:(?!<\/a:p>).)*(?:ferns|mosses))/gu, `<a:p>${auto}`),
    );
    const file = written("Field reading again.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const before = readFileSync(path, "utf8");
    expect(before).toMatch(/^ {2}\{[a-z0-9]+\} 2\. mosses of the north$/mu);
    writeFileSync(path, before.replace(/^( {2}\{[a-z0-9]+\} 2\. mosses of the north)$/mu, "$1\n  3. lichens on the gate"));
    const saved = await ao("save", file);
    expect({
      refused: /not written/iu.test(saved.text),
      drawn: wordsOn(file).filter((w) => /lichens/u.test(w)),
      folder: /^ {2}\{[a-z0-9]+\} 3\. lichens on the gate$/mu.test(readFileSync(path, "utf8")),
    }).toEqual({ refused: false, drawn: ["lichens on the gate"], folder: true });
  });
});

describe("a bullet and a number", () => {
  const drawn = (file: string): { readonly numbers: number; readonly words: string[] } => {
    const xml = slideXml(file, 2);
    return {
      numbers: [...xml.matchAll(/<a:buAutoNum type="arabicPeriod"/gu)].length,
      words: [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "").filter((w) => /clay|kiln|sale/u.test(w)),
    };
  };

  it.each(["Agenda"])("a list so typed on the %s layout is numbered once", async (layout) => {
    const { file } = await newDeck(`# slide · layout "${layout}"\ntitle: Today\ncontent:\n  • 1. The clay\n  • 2. The kiln\n  • 3. The sale`);
    expect(drawn(file)).toEqual({ numbers: 3, words: ["The clay", "The kiln", "The sale"] });
  });
});

describe("a bullet where the deck numbers", () => {
  const slide = (title: string, lines: readonly string[], layout = "Title and Content"): string =>
    [`# slide · layout "${layout}"`, `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");

  const COUNTED = [
    slide("The order of loading", ["1. Load the shelves", "2. Close the door", "3. Light the burner"]),
    slide("The order of cooling", ["1. Wait a day", "2. Open the door", "3. Take out the pots"]),
    slide("The order of sale", ["1. Price the pots", "2. Lay the table"]),
  ];

  const numbers = (file: string, n: number): number => [...slideXml(file, n).matchAll(/<a:buAutoNum/gu)].length;

  describe("a new slide's bullets in a deck of numbered lists", () => {
    it.each([
      ["•", "Title and Content"],
    ])("typed with %s on the %s layout are bullets, with no ⚑", async (mark, layout) => {
      const { file } = await newDeck(...COUNTED, slide("What to bring", [`${mark} Gloves`, `${mark} An apron`], layout));
      expect(numbers(file, 2)).toBe(3);
      expect(numbers(file, 5)).toBe(0);
      const text = readFileSync(slidePath(file, 5), "utf8");
      expect(text.match(/^ {2}\{\w+\} • (?:Gloves|An apron)$/gmu)).toHaveLength(2);
      expect(text).not.toContain("bullet where");
      expect(readFileSync(slidePath(file, 2), "utf8")).not.toContain("where the deck");
    });
  });
});

describe("a bullet on a line that stands", () => {
  const THEME = {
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
  } as const;

  /** A deck whose one slide's content holds these paragraphs. */
  async function opened(paras: readonly GPara[]): Promise<string> {
    const bytes = writePptx({
      title: "Beanpoles",
      theme: THEME,
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title and Content",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Bed jobs this week" }] }] },
            },
            {
              kind: "shape",
              name: "Content 2",
              ph: { type: "obj", idx: 1 },
              box: box(0.92, 2.0, 11.5, 4.5),
              body: { paras },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });
    const file = written("Beanpoles.pptx", bytes);
    rmSync(`${file}.ao`, { recursive: true, force: true });
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** Each paragraph of the slide's content in the saved file: its words, and whether it draws its bullet off. */
  function paragraphs(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const body = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes('idx="1"')) ?? "";
    return [...body.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => {
      const words = [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
      return `${words}${m[0].includes("<a:buNone/>") ? " (no bullet)" : ""}`;
    });
  }

  const typed = (text: string): GPara => ({ runs: [{ text }], bullet: "none" });

  it("reads `• ` typed on a line that draws another bullet as that bullet, so nothing changes", async () => {
    const file = await opened([
      { runs: [{ text: "Lime the far bed" }] },
      { runs: [{ text: "Two sacks from the shed" }], level: 2 },
    ]);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^ {4}\{[a-z0-9]+\} ◦ Two sacks from the shed$/mu);
    writeFileSync(path, text.replace(" ◦ Two sacks", " • Two sacks"));
    expect((await ao("save", file)).text).toMatch(/^Nothing to write: .* already holds what each changed line asks/u);
    expect(paragraphs(file)).toEqual(["Lime the far bed", "Two sacks from the shed"]);
  });

  it("keeps `• ` as words on a line whose words started with it", async () => {
    const file = await opened([typed("• Stake the peas"), { runs: [{ text: "Lime the far bed" }] }]);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^ {2}\{[a-z0-9]+\} • Stake the peas$/mu);
    writeFileSync(path, text.replace("• Stake the peas", "• Stake the early peas"));
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(paragraphs(file)).toEqual(["• Stake the early peas (no bullet)", "Lime the far bed"]);
  });

  describe("a dash typed before a line's words", () => {
    it("in place of the number it draws is a bullet", async () => {
      const file = await opened([{ runs: [{ text: "Lime the far bed" }] }, { runs: [{ text: "Stake the peas" }] }]);
      const path = slidePath(file, 1);
      writeFileSync(path, readFileSync(path, "utf8").replace(" • Lime", " 1. Lime").replace(" • Stake", " 2. Stake"));
      expect((await ao("save", file)).exit).toBe(0);
      const numbered = readFileSync(path, "utf8");
      expect(numbered).toMatch(/ 1\. Lime the far bed\n.* 2\. Stake the peas\n/u);
      writeFileSync(path, numbered.replace(" 1. Lime", " - Lime").replace(" 2. Stake", " - Stake"));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(paragraphs(file)).toEqual(["Lime the far bed", "Stake the peas"]);
      expect(readFileSync(path, "utf8")).toMatch(/ • Lime the far bed\n.* • Stake the peas\n/u);
    });

    it("before a line of the notes goes, as on a new line of them", async () => {
      const file = await opened([typed("Stake the peas")]);
      const path = slidePath(file, 1);
      const text = readFileSync(path, "utf8").trimEnd();
      writeFileSync(path, `${text}\n  Ask for canes\n`);
      expect((await ao("save", file)).exit).toBe(0);
      writeFileSync(path, readFileSync(path, "utf8").replace("} Ask for canes", "} - Ask for canes\n  - Ask for twine"));
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(readFileSync(path, "utf8")).toMatch(/\} Ask for canes\n.*\} Ask for twine\n/u);
    });
  });
});

describe("items at the left edge under a list", () => {
  async function rows(layout: string, ...lines: readonly string[]): Promise<string> {
    const file = written("Rows.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[`# slide · layout "${layout}"`, "title: Leek rows", ...lines].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const paras = (file: string): string[] =>
    deckPart(file, "/ppt/slides/slide2.xml").split("<a:p>").slice(1).map((p) => [...p.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join("")).filter((p) => p !== "2");

  /** `lines` put after the line of slide 2 that holds `words`, and a save. */
  async function after(file: string, words: string, ...lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
    const text = readFileSync(slidePath(file, 2), "utf8").split("\n");
    writeFileSync(slidePath(file, 2), text.flatMap((l) => (l.includes(words) ? [l, ...lines] : [l])).join("\n"));
    return ao("save", file);
  }

  it("adds them to a content's list and to a text box's, and says how it read them", async () => {
    const file = await rows("Title and Content", "content:", "  • By the hedge", "  • Lift", "text box · x 7.00 y 5.00 w 5.00 h 1.80:", "  • Six poles");
    const s = await after(file, "Lift", "• Store in sand", "- Eat by March");
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("the bullets typed at the left edge under this line are read as its lines");
    const box = await after(file, "Six poles", "* Two ties");
    expect(box.exit, box.text).toBe(0);
    expect(paras(file)).toEqual(["Leek rows", "By the hedge", "Lift", "Store in sand", "Eat by March", "Six poles", "Two ties"]);
  });

  it("takes none for words of a title", async () => {
    const file = await rows("Title Only");
    const s = await after(file, "Leek rows", "• By the hedge");
    expect(s.exit).toBe(1);
    expect(s.text).toContain("• By the hedge");
    expect(paras(file)).toEqual(["Leek rows"]);
  });
});
