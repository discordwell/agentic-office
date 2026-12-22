// Bold, italic and the other marks typed on a slide's words are set, kept and taken off as the line shows them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { effectiveRun, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("on words that stand", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: The ferry this summer",
    "content:",
    "  **Boats leave every hour**",
    "  A new slip opens in May",
    "  Fares rise on *Sundays* only",
    "text box · x 1.00 y 6.40 w 4.00 h 0.50: **Quay office**",
    "",
  ].join("\n");

  async function deckWith(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  /** The run of slide 2's XML that draws `words`, from its start to its text; null when no run draws them alone. */
  function runOf(file: string, words: string): string | null {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    const xml = read?.ok === true ? read.xml.text : "";
    const at = xml.indexOf(`<a:t>${words}</a:t>`);
    return at < 0 ? null : xml.slice(xml.lastIndexOf("<a:r>", at), at);
  }

  it("sets and takes off bold and italic on words that stay, as the line's marks say", async () => {
    const file = await deckWith("Ferry summer.pptx");
    edit(file, 2, /\*\*Boats leave every hour\*\*$/u, (l) => l.replace(/\*\*/gu, ""));
    edit(file, 2, /A new slip opens in May$/u, (l) => l.replace("new", "*new*"));
    edit(file, 2, /Fares rise on \*Sundays\* only$/u, (l) =>
      l.replace("*Sundays* only", "Sundays and holidays"),
    );
    edit(file, 2, /: \*\*Quay office\*\*$/u, (l) => l.replace(/\*\*/gu, ""));
    const saved = await ao("save", file);
    const lines = (await reread(file, 2)).split("\n").map((l) => l.trim());
    expect({
      exit: saved.exit,
      said: [
        /bold taken off "Boats leave every hour"/u,
        /italic set on "new"/u,
        /italic taken off "Sundays"/u,
        /bold taken off "Quay office"/u,
      ].map((re) => re.test(saved.text)),
      lines: [
        lines.some((l) => l.endsWith("• Boats leave every hour")),
        lines.some((l) => l.endsWith("• A *new* slip opens in May")),
        lines.some((l) => l.endsWith("• Fares rise on Sundays and holidays")),
        lines.some((l) => l.endsWith(": Quay office")),
      ],
      runs: [
        runOf(file, "Boats leave every hour")?.includes(' b="1"'),
        runOf(file, "new")?.includes(' i="1"'),
        runOf(file, "Quay office")?.includes(' b="1"'),
      ],
      again: (await ao("save", file)).text,
    }).toEqual({
      exit: 0,
      said: [true, true, true, true],
      lines: [true, true, true, true],
      runs: [false, true, false],
      again: expect.stringMatching(/Nothing to save/u),
    });
  });

  it.each([
    ["A new slip ~~opens~~ in May", "opens", ' strike="sngStrike"'],
    ["A new slip<sup>2</sup> opens in May", "2", " baseline="],
    ["**<u>A</u>** new slip opens in May", "A", ' u="sng"'],
  ])("sets on words that stand, and takes off, the marks of %s", async (typed, words, drawn) => {
    const file = await deckWith("Ferry marks.pptx");
    const plain = typed.replace(/<[^>]+>|\*\*|~~/gu, "");
    edit(file, 2, /A new slip opens in May$/u, (l) => l.replace("A new slip opens in May", plain));
    await ao("save", file);
    edit(file, 2, /A new slip/u, (l) => l.replace(plain, typed));
    const set = await ao("save", file);
    expect(set.exit, set.text).toBe(0);
    expect(await reread(file, 2)).toContain(`• ${typed}\n`);
    expect(runOf(file, words)).toContain(drawn);
    edit(file, 2, /opens/u, (l) => l.replace(typed, plain));
    const off = await ao("save", file);
    expect(off.exit, off.text).toBe(0);
    expect(await reread(file, 2)).toContain(`• ${plain}\n`);
  });
});

describe("with the words changed too", () => {
  const SLIDE = [
    '# slide · layout "Title and Content"',
    "title: Tides at the old quay",
    "content:",
    "  **Low water falls at noon**",
    "  Two *slow* barges wait",
    "  The harbour opens at nine",
    "",
  ].join("\n");

  const TABLE = [
    '# slide · layout "Title and Content"',
    "title: Berths by month",
    "content:",
    "  | Month | Berths |",
    "  | May | 12 |",
    "",
  ].join("\n");

  async function quay(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    writeFileSync(join(`${file}.ao`, "slides/01b.md"), TABLE);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slides were not added");
    return file;
  }

  /** Slide n's words in the file, run by run, each with the bold and italic the run states. */
  function runs(file: string, n: number): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:r>(.*?)<a:t>(.*?)<\/a:t><\/a:r>/gsu)].map(([, props = "", words = ""]) => {
      const of = (name: string): string => new RegExp(` ${name}="(\\d)"`, "u").exec(props)?.[1] ?? "";
      return `${words}|${of("b") === "1" ? "b" : ""}${of("i") === "1" ? "i" : ""}`;
    });
  }

  /** A save of slide n's line `from` rewritten as `to`: its answer, and the line's runs in the file after it. */
  async function reworded(file: string, from: string, to: string, n = 2) {
    edit(file, n, new RegExp(from.replace(/[*|]/gu, String.raw`\$&`), "u"), (l) => l.replace(from, to));
    const saved = await ao("save", file);
    return { ...saved, runs: runs(file, n) };
  }

  it("keeps words reworded inside a bold or italic mark in one run", async () => {
    const file = await quay("Quay one run.pptx");
    const over = await reworded(file, "Low water falls at noon", "Low water comes at three");
    expect(over.runs).toContain("Low water comes at three|b");
    const more = await reworded(file, "Low water comes at three", "Low water comes at three today");
    expect(more.runs).toContain("Low water comes at three today|b");
    const plain = await reworded(file, "The harbour opens at nine", "The harbour opens at nine sharp");
    expect(plain.runs).toContain("The harbour opens at nine sharp|");
    const beside = await reworded(file, "Two *slow* barges wait", "Two *slower* barges leave");
    expect(beside.runs.filter((r) => /Two|slow|barges/u.test(r))).toEqual(["Two |", "slower|i", " barges leave|"]);
  });

  it("writes a line reworded and marked in one save, a kept word among the changed ones too", async () => {
    const file = await quay("Quay both.pptx");
    const on = await reworded(file, "The harbour opens at nine", "**Our harbour opens by nine**");
    expect([on.exit, on.runs.includes("Our harbour opens by nine|b")]).toEqual([0, true]);
    const off = await reworded(file, "**Low water falls at noon**", "High water falls by noon");
    expect([off.exit, off.runs.includes("High water falls by noon|")]).toEqual([0, true]);
    const now = await reread(file, 2);
    expect(now).toMatch(/• \*\*Our harbour opens by nine\*\*$/mu);
    expect(now).toMatch(/• High water falls by noon$/mu);
  });
});

describe("typed beside the words", () => {
  /** A deck whose second slide holds a list and a table, open, and what its save says. */
  async function allotment(): Promise<string> {
    const file = written("Allotment.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = ["# slide · layout \"Title and Content\"", "title: Jobs for May", "content:", "- Net the beds", "- Stake the peas", "table · x 1 y 5 w 6 h 1", "  | Bed | Crop |", "  | North | Peas |"];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    return file;
  }

  it.each([
    ["after them in a [ ]", /Net the beds/u, "Net the beds", "Net the beds [italic]", "• *Net the beds*"],
    ["with an underline", /Net the beds/u, "Net the beds", "[underlined] Net the beds", "<u>Net the beds</u>"],
    ["in a cell", /Peas/u, "Peas", "Peas · bold", "**Peas**"],
  ])("a look %s is its marks", async (_, line, words, typed, shows) => {
    const file = await allotment();
    edit(file, 2, line, (l) => l.replace(words, typed));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toMatch(/is read as the marks of its words/u);
    const now = await reread(file, 2);
    expect(now).toContain(shows);
    expect(now).not.toMatch(/\[(?:bold|italic|underlined)\]|· bold/u);
  });

  it("a size typed after them in a [ ] is refused with where it goes", async () => {
    const file = await allotment();
    edit(file, 2, /Net the beds/u, (l) => `${l} [text 24 pt]`);
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(1);
    expect(text).toContain("write `text 24 pt` on the line of its piece");
  });

  it.each(["Net the beds [red]", "Net the beds · north"])("%s is words", async (typed) => {
    const file = await allotment();
    edit(file, 2, /Net the beds/u, (l) => l.replace("Net the beds", typed));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).not.toMatch(/marks of its words|stands there as words/u);
    expect(await reread(file, 2)).toContain(`• ${typed}`);
  });

  it("a size after words that stand is words, and said", async () => {
    const file = await allotment();
    edit(file, 2, /Net the beds/u, (l) => `${l} · 24 pt`);
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toContain("`· 24 pt` stands there as words. For a look, take it out and write `text 24 pt` on the line of its piece");
    expect(await reread(file, 2)).toContain("Net the beds · 24 pt");
  });
});

describe("on a new line beside lines that start so", () => {
  /** A new deck whose slide 2, on the layout `of` (theme.md's line), holds `lines` under its title, saved. */
  async function deck(of: RegExp, lines: readonly string[]): Promise<string> {
    const file = written("Jetty rota.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const layout = of.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      [`# slide · layout "${layout}"`, "title: Jetty rota", ...lines, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file with `more` written after its last line that `after` matches. */
  function added(file: string, after: RegExp, more: readonly string[]): void {
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findLastIndex((l) => after.test(l));
    writeFileSync(path, [...lines.slice(0, at + 1), ...more, ...lines.slice(at + 1)].join("\n"));
  }

  it("writes new lines beside bold- and italic-led lines of a text box with the marks they give", async () => {
    const file = await deck(/^- "([^"]+)": title · /mu, [
      "text box · x 1.00 y 2.00 w 6.00 h 2.00: **Warden:** Ysolt Thane",
      "  *Slack:* dusk",
    ]);
    added(file, /^ {2}\{[a-z0-9]+\} \*Slack:\* dusk$/u, ["  **Jetty:** west", "  Spare cleats"]);
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written/u);
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect(text).toMatch(/^ {2}\{[a-z0-9]+\} \*\*Jetty:\*\* west$/mu);
    expect(text).toMatch(/^ {2}\{[a-z0-9]+\} Spare cleats$/mu);
    expect(s.exit).toBe(0);
  });

  it("writes a new line beside one underlined or raised with the marks it gives", async () => {
    const file = await deck(/^- "([^"]+)": title · /mu, [
      "text box · x 1.00 y 2.00 w 5.00 h 2.00: Weir",
      "  <u>Lower weir</u>",
      "text box · x 1.00 y 4.60 w 5.00 h 1.60: Quay",
      "  <sup>see the map</sup>",
    ]);
    added(file, /<u>Lower weir<\/u>$/u, ["  Spare cleats", "  two <u>old</u> ropes"]);
    added(file, /<sup>see the map<\/sup>$/u, ["  Spare fenders"]);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n").map((l) => l.replace(/^ *\{\w+\} /u, ""));
    expect(lines).toEqual(expect.arrayContaining(["Spare cleats", "two <u>old</u> ropes", "Spare fenders"]));
  });
});

describe("where a look is put back", () => {
  const BACK = "(delete this line to put it back)";

  const backs = (t: string): string[] =>
    t.split("\n").filter((l) => l.trim().startsWith("⚑") && l.endsWith(BACK));

  /** A new deck whose second slide is `slide`, saved. */
  async function deckWith(name: string, slide: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    return file;
  }

  /** Slide n's file with every put-back ⚑ line deleted, then saved: the save's exit. */
  async function putBack(file: string, n: number): Promise<number> {
    const path = slidePath(file, n);
    const lines = readFileSync(path, "utf8").split("\n");
    writeFileSync(path, lines.filter((l) => backs(l).length === 0).join("\n"));
    return (await ao("save", file)).exit;
  }

  /** Whether every run of the paragraph of slide n whose words are `words` is drawn so, by the saved deck's model. */
  function drawn(file: string, n: number, words: string, look: "bold" | "italic"): boolean {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    const slide = deck.model.slides[n - 1];
    if (slide === undefined) throw new Error(`no slide ${n}`);
    for (const [k, piece] of slide.pieces.entries())
      for (const [p, para] of (piece.text?.paragraphs ?? []).entries()) {
        const text = para.runs.map((r) => (r.kind === "text" ? r.text : "")).join("");
        if (text !== words) continue;
        return para.runs.every(
          (r, i) => r.kind !== "text" || effectiveRun(deck.model, slide, { piece: [k] }, p, i)[look],
        );
      }
    throw new Error(`no paragraph reads ${words}`);
  }

  describe("a look put back", () => {
    it("names a title's emphasis set by hand and puts the title's own look back, while body text keeps its italic", async () => {
      const file = await deckWith(
        "Headings.pptx",
        [
          '# slide · layout "Title and Content"',
          "title: *A title set in italic*",
          "content:",
          "  Bookings clash on busy evenings",
          "  *An italic source line*",
          "",
        ].join("\n"),
      );
      const flagged = readFileSync(slidePath(file, 2), "utf8");
      const back = await putBack(file, 2);
      const now = await reread(file, 2);
      expect({
        named: backs(flagged).filter((l) => /\bitalic\b/u.test(l)).length,
        back,
        title: drawn(file, 2, "A title set in italic", "italic"),
        flags: backs(now),
        body: drawn(file, 2, "An italic source line", "italic"),
      }).toEqual({ named: 1, back: 0, title: false, flags: [], body: true });
    });
  });
});
