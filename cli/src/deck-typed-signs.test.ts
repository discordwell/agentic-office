// Signs typed in a slide's file, or left there by an editor, are read for what they show: a break, a paragraph, a
// space or a field, and never stand in the words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("line ends and characters no slide holds", () => {
  async function rows(): Promise<string> {
    const file = written("Rows.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const slide = [
      '# slide · layout "Title Only"',
      "title: Leek rows",
      "table · x 0.60 y 1.85 w 6.00 h 1.20",
      "  | Bed | Leeks |",
      "  | Hedge | 41 |",
      "text box · x 7.00 y 1.85 w 5.00 h 2.00:",
      "  • By the hedge",
      "    • Twice",
      "  • Hoe in May",
      "notes:",
      "  Say the leeks first.",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${slide.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const xml = (file: string): string => deckPart(file, "/ppt/slides/slide2.xml");

  /** Slide 2's paragraphs, a line break as "/". */
  const paras = (file: string): string[] =>
    xml(file).split("<a:p>").slice(1).map((p) => [...p.matchAll(/<a:br(?:\/>|>)|<a:t>([^<]*)/gu)].map((m) => m[1] ?? "/").join(""));

  async function put(file: string, to: (text: string) => string): Promise<{ readonly exit: number; readonly text: string }> {
    writeFileSync(slidePath(file, 2), to(readFileSync(slidePath(file, 2), "utf8")));
    return ao("save", file);
  }

  const JUNE = ["Leek rows", "Bed", "Leeks", "Hedge", "41", "By the hedge", "Twice", "Hoe in June"];

  const june = (t: string): string => t.replace("Hoe in May", "Hoe in June");

  describe("a slide's file saved by an editor of its own ways", () => {
    it.each([
      ["two spaces at each line's end", (t: string) => june(t).replaceAll("\n", "  \n")],
    ])("changes the one line that changed, with %s", async (_, to) => {
      const file = await rows();
      const s = await put(file, to);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toContain("1 change written");
      expect(paras(file).filter((p) => p !== "2")).toEqual(JUNE);
      expect(xml(file)).not.toMatch(/[ \t]<\/a:t>/u);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("writes a vertical tab as a line break, and leaves out a character no slide can hold", async () => {
      const file = await rows();
      const s = await put(file, (t) => t.replace("Hoe in May", "Hoe\u000bin \u0007June").replace("Leek rows", "Kale rows"));
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/line \d+: U\+0007, which no slide can hold, left out of its words/u);
      expect(paras(file)).toEqual(expect.arrayContaining(["Kale rows", "Hoe/in June"]));
    });
  });
});

describe("a break with spaces around it", () => {
  /** Each paragraph with words of slide 2, its number left out, a break as "/", its spaces as they are. */
  function shown(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error(opened.refusal.reason);
    const xml = partXml(opened.doc, "/ppt/slides/slide2.xml" as Parameters<typeof partXml>[1]);
    if (xml?.ok !== true) throw new Error("no slide 2");
    return [...xml.xml.text.matchAll(/<a:p>.*?<\/a:p>/gsu)]
      .map(([p]) =>
        [...p.matchAll(/<a:br(?:\/>|>)|<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "/").join(""),
      )
      .filter((t) => /[a-z]/u.test(t));
  }

  /** A new deck whose second slide holds a title and these lines. */
  async function deckWith(title: string, ...lines: string[]): Promise<string> {
    const file = written("Slipway.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const slide = ['# slide · layout "Title and Content"', `title: ${title}`, ...lines, ""];
    writeFileSync(join(`${file}.ao`, "slides/02.md"), slide.join("\n"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    return file;
  }

  async function put(file: string, from: string, to: string): Promise<void> {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    expect(text).toContain(from);
    writeFileSync(path, text.replace(from, to));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
  }

  describe("the spaces beside a line break typed in a deck", () => {
    it("are no part of a new slide's title and bullets", async () => {
      const file = await deckWith("The slipway ↵ opens at nine", "- **Bring a line** ↵ and a hook", "- Hours: ↵ nine to five");
      expect(shown(file)).toEqual([
        "The slipway/opens at nine",
        "Bring a line/and a hook",
        "Hours: /nine to five",
      ]);
    });
  });

  describe("a line break typed as the tag <br>", () => {
    it("stays the slide's words where the deck's own hold it", async () => {
      const file = await deckWith("The tag XX ends a line", "- One line");
      const xx = (x: string): string => x.replace("tag XX ends", "tag &lt;br&gt; ends");
      writeFileSync(file, partsRewritten(new Uint8Array(readFileSync(file)), (d) => d.slides.slice(1, 2).map((x) => x.part), xx));
      await ao("open", file, "--fresh");
      await put(file, "ends a line", "breaks a line");
      expect(shown(file)[0]).toBe("The tag &lt;br&gt; breaks a line");
    });
  });
});

describe("a ¶ between paragraphs", () => {
  async function rows(...lines: readonly string[]): Promise<string> {
    const file = written("Rows.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${['# slide · layout "Title and Content"', "title: Leek rows", ...lines].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const paras = (file: string): string[] =>
    deckPart(file, "/ppt/slides/slide2.xml").split("<a:p>").slice(1).map((p) => [...p.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join("")).filter((p) => p !== "2");

  async function put(file: string, from: string, to: string): Promise<{ readonly exit: number; readonly text: string }> {
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect(text).toContain(from);
    writeFileSync(slidePath(file, 2), text.replace(from, to));
    return ao("save", file);
  }

  const BOX = "text box · x 7.00 y 5.00 w 5.00 h 1.40";

  it("starts a new slide's next paragraph, in a content, a text box and the notes", async () => {
    const file = await rows("content:", "  • By the hedge ¶ Hoe in May", "  • Lift", `${BOX}: Six poles ¶ Two ties`, "notes: Say the leeks ¶ then the poles");
    expect(paras(file)).toEqual(["Leek rows", "By the hedge", "Hoe in May", "Lift", "Six poles", "Two ties"]);
    const shown = readFileSync(slidePath(file, 2), "utf8");
    expect(shown).toMatch(/^ {2}\{\w+\} • Hoe in May$/mu);
    expect(shown).toMatch(/^ {2}\{\w+\} Say the leeks\n {2}\{\w+\} then the poles$/mu);
    expect(shown).not.toContain("¶");
  });

  it("keeps the sign where the slide's words hold it, and a cell's paragraphs", async () => {
    const file = await rows("content:", "  • The sign \\¶ ends a line", "table · x 7.00 y 5.00 w 5.00 h 1.00", "  | Bed | Job |", "  | Hedge ¶ Wall | Hoe |");
    const s = await put(file, "ends a line", "closes a line");
    expect(s.exit, s.text).toBe(0);
    const items = await rows("pieces · row", "  - heading: Sow ¶ Rake", "  - heading: Weed", "    text: Hoe");
    expect(paras(items).slice(1)).toEqual(["Sow ¶ Rake", "Weed", "Hoe"]);
    expect(paras(file)).toEqual(["Leek rows", "The sign ¶ closes a line", "Bed", "Job", "Hedge", "Wall", "Hoe"]);
  });
});

describe("a slide number's field in a box", () => {
  const deck = (): Promise<string> => deckOf("Wexcombe.pptx", [pointSlide("Wexcombe at dusk")]);

  const whys = (text: string): string[] =>
    text.split("\n").flatMap((l) => /^- \S+ line \d+: not written: (.*)$/u.exec(l)?.[1] ?? []);

  const WHY =
    "a number is a field in the deck's number place: write `slide numbers: on` in deck.md, or a `slide number` line on this slide";

  const BOX = "text box · x 11.00 y 6.40 w 1.50 h 0.40";

  /** Whether a slide's text in the saved file holds the field's name as characters. */
  const typed = (file: string): boolean => {
    const { deck: d, xml } = savedDeck(file);
    return d.slides.some((s) => xml(s.part).includes("⟦"));
  };

  it("a new text box, and one that stands, are told the lines that number a slide", async () => {
    const file = await deck();
    pieceAdded(file, 2, `${BOX}: ⟦slide number⟧`);
    const fresh = await ao("save", file);
    edit(file, 2, /^text box · /u, () => `${BOX}: two`);
    await ao("save", file);
    edit(file, 2, /^\{[a-z0-9]+\} text box · /u, (l) => l.replace(/: two$/u, ": Page ⟦slide number⟧"));
    const standing = await ao("save", file);
    expect({ fresh: whys(fresh.text), standing: whys(standing.text), typed: typed(file) }).toEqual({
      fresh: [WHY],
      standing: [WHY],
      typed: false,
    });
  });
});

describe("words after the line's colon", () => {
  /** A deck whose slide 2 holds a title, a content of three lines and a text box with its words on its line. */
  async function plots(): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const slide = [
      '# slide · layout "Two Content"',
      "title: Leek rows",
      "left:",
      "  • By the hedge",
      "  • Hoe in May",
      "  • Lift in October",
      "right: Twelve poles",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${slide.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  /** The block of the line that `find` names, replaced by its anchor and `head` with `under` below it; then a save. */
  async function over(file: string, find: string, head: string, under: (own: readonly string[]) => readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
    const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const at = lines.findIndex((l) => l.slice(9).startsWith(find));
    const end = lines.findIndex((l, i) => i > at && !/^\s+\S/u.test(l));
    writeFileSync(
      slidePath(file, 2),
      [...lines.slice(0, at), `${(lines[at] ?? "").slice(0, 8)} ${head}`, ...under(lines.slice(at + 1, end)), ...lines.slice(end)].join("\n"),
    );
    return ao("save", file);
  }

  /** The words of slide 2's paragraphs. */
  const paras = (file: string): string[] =>
    deckPart(file, "/ppt/slides/slide2.xml")
      .split("<a:p>")
      .slice(1)
      .map((p) => [...p.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").join(""));

  describe("a content's words typed anew under its own line", () => {
    it.each([
      ["a colon and nothing after it", "left:"],
    ])("take the place of all the old ones, with %s", async (_, head) => {
      const file = await plots();
      const s = await over(file, "left", head, () => ["  • Sow in rows", "  • Water twice"]);
      expect(s.exit, s.text).toBe(0);
      expect(paras(file)).toEqual(["Leek rows", "Sow in rows", "Water twice", "Twelve poles", expect.any(String)]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("starts them after the colon, and the lines under it follow", async () => {
      const file = await plots();
      const s = await over(file, "left", "left: Sow in rows", () => ["  • Water twice", "  • Tie the tops", "  • Lift", "  • Store"]);
      expect(s.exit, s.text).toBe(0);
      expect(paras(file)).toEqual(["Leek rows", "Sow in rows", "Water twice", "Tie the tops", "Lift", "Store", "Twelve poles", expect.any(String)]);
    });
  });
});

describe("HTML's signs", () => {
  const SLIDE = [
    '# slide · layout "Title Only"',
    "title: Kelp &amp; laver",
    "table",
    "  | Weed | Use |",
    "  | Dulse<br>and laver | &lt;5&nbsp;kg a day |",
    "---",
    "notes: Say &quot;low water&quot; twice.",
  ];

  async function shore(...lines: readonly string[]) {
    const file = written("Shore talk.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
    return { file, ...(await ao("save", file)) };
  }

  it("are read as they show", async () => {
    const { file, exit, text } = await shore(...SLIDE);
    expect(exit, text).toBe(0);
    expect(text).toContain("`&amp;` is read as &");
    const xml = deckPart(file, "/ppt/slides/slide2.xml");
    const words = [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]);
    expect(words).toContain("Kelp &amp; laver");
    expect(words).toContain("&lt;5\u00A0kg a day");
    expect(xml).toMatch(/<a:t>Dulse<\/a:t><\/a:r><a:br\b.*?<a:t>and laver<\/a:t>/su);
    expect(words.join(" ")).not.toContain("---");
    expect(await reread(file, 2)).toContain('Say "low water" twice.');
  });

  it("HTML's tags for bold and italic are the marks of the words between them", async () => {
    const { file, exit, text } = await shore('# slide · layout "Title Only"', "text · x 1 y 3 w 6 h 1: Kelp is <strong>free</strong>", "notes: Say it <em>twice</em>.");
    expect(exit, text).toBe(0);
    expect(await reread(file, 2)).toMatch(/Kelp is \*\*free\*\*[^]*Say it \*twice\*\./u);
  });

  it("stay words where the deck holds them as words", async () => {
    const { file, exit, text } = await shore('# slide · layout "Title Only"', "title: Write &amp;amp; for an and");
    expect(exit, text).toBe(0);
    edit(file, 2, /for an and/u, (l) => l.replace("for an and", "or &amp; here"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain("<a:t>Write &amp;amp; or &amp;amp; here</a:t>");
  });
});

describe("a star alone", () => {
  async function newDeck(name: string, slide: readonly string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${slide.join("\n")}\n`);
    return file;
  }

  /** Slide 2's runs as the file holds them: each run's words, with a b when the run is bold. */
  function runsOf(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:r>(?:<a:rPr\b([^>]*)>)?[\s\S]*?<a:t>([^<]*)<\/a:t>/gu)].map(
      (m) => `${/\bb="1"/u.test(m[1] ?? "") ? "b " : ""}${m[2] ?? ""}`,
    );
  }

  it("saves a lone star written into a line, a cell and the notes of a slide the deck holds", async () => {
    const file = await newDeck("Weir checks.pptx", [
      '# slide · layout "Title and Content"',
      "title: Weir checks",
      "content:",
      "  Open the gates at dawn",
      "table · x 0.92 y 5.20 w 6.00 h 1.00",
      "  | Gate | Turns |",
      "  | North | 2 a day |",
      "notes:",
      "Walk the weir first.",
    ]);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    edit(file, 2, /• Open the gates at dawn$/u, (l) => l.replace("the gates", "sluice* gates"));
    edit(file, 2, /\} North \|/u, (l) => l.replace("North |", "North* |"));
    edit(file, 2, /\} Walk the weir first\.$/u, (l) => l.replace("weir first", "weir* first"));
    const saved = await ao("save", file);
    const runs = runsOf(file);
    const notes = (await reread(file, 2)).split("\n").map((l) => l.trim());
    expect({
      exit: saved.exit,
      notSaved: /Not saved|Not written/u.test(saved.text),
      line: runs.includes("Open sluice* gates at dawn"),
      cell: runs.includes("North*"),
      notes: notes.some((l) => /^\{[a-z0-9]+\} Walk the weir\\?\* first\.$/u.test(l)),
    }).toEqual({ exit: 0, notSaved: false, line: true, cell: true, notes: true });
  });
});
