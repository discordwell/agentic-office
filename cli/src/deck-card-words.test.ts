// A card's words are drawn as they were typed: their marks, bullets, breaks and figures, and no text ends on one
// short word.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPara, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import { plainText } from "@agentic-office/service/core/pieces";
import { effectivePara, type PieceModel, readDeck } from "@agentic-office/service/core/pml";
import { afterAll, afterEach, describe, expect, it, test } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { newDeck, partOf } from "./testing/new-deck.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

describe("marks", () => {
  afterEach(removeCopies);

  async function opened(name: string): Promise<string> {
    const file = written(name, smallDeck("Hop yard", [{ layout: "Title Only", pieces: [titleOf("Hop yard")] }]));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** Each run of the slide's words with b, i and u for its bold, italic and underline, a paragraph a line. */
  const runs = (file: string, n: number): string[] =>
    [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) =>
      [...p[0].matchAll(/<a:r>(.*?)<a:t>(.*?)<\/a:t><\/a:r>/gsu)]
        .map(([, look = "", words = ""]) => {
          const on = [/ b="1"/u.test(look) ? "b" : "", / i="1"/u.test(look) ? "i" : "", / u="sng"/u.test(look) ? "u" : ""];
          return `${on.join("")}(${words})`;
        })
        .join(""),
    );

  async function saved(file: string, lines: readonly string[]): Promise<void> {
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      ['# slide · layout "Title Only"', "title: Bines", ...lines, ""].join("\n"),
    );
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/not written/iu);
    expect(s.exit).toBe(0);
  }

  it("writes the marks of a card's label, heading and text as its words' look", async () => {
    const file = await opened("Hop cards.pptx");
    await saved(file, [
      "pieces · row",
      "  - label: The *first* week",
      "    heading: String **and** *train*",
      "    text: Walk **the** rows, 3 * 4",
      "  - heading: Pick",
      "    text: ***Both*** <u>yards</u> with \\*stars\\*",
    ]);
    const said = runs(file, 2);
    expect(said).toContain("b(The )bi(first)b( week)");
    expect(said).toContain("b(String )b(and)b( )bi(train)");
    expect(said).toContain("(Walk )b(the)( rows, 3 * 4)");
    expect(said).toContain("bi(Both)( )u(yards)( with *stars*)");
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} Walk \*\*the\*\* rows, 3 \* 4$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("writes them in a figure, chip, badge, bar and the title over the row", async () => {
    const file = await opened("Hop parts.pptx");
    await saved(file, [
      "pieces · row · title The *late* bines",
      "  - stat: **41**",
      "    text: Poles *in* leaf",
      "  - chip: A *dry* week",
      "    badge: **new**",
      "    text: Kiln",
      "    bar: 3 *Now* · 5 Then",
    ]);
    const said = runs(file, 2);
    for (const words of ["b(41)", "(Poles )i(in)( leaf)", "b(A )bi(dry)b( week)", "b(new)", "i(Now)", "(Then)"])
      expect(said).toContain(words);
    expect(said).toContain("b(The )bi(late)b( bines)");
  });

  it("writes a ↵ in a card's words as a line break", async () => {
    const file = await opened("Hop lines.pptx");
    await saved(file, ["pieces · row", "  - heading: Pick↵and dry", "    text: Walk **the↵rows** twice", "  - heading: Store", "    text: Two days"]);
    const xml = deckPart(file, "/ppt/slides/slide2.xml");
    expect(xml.match(/<a:br>/gu)).toHaveLength(2);
    expect(runs(file, 2)).toContain("b(Pick)b(and dry)");
    const lines = readFileSync(slidePath(file, 2), "utf8");
    expect(lines).toContain("} **Pick↵and dry**\n");
    expect(lines).toMatch(/Walk \*\*the↵rows\*\* twice$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("bullets where the card draws none", () => {
  afterEach(removeCopies);

  const plain = (text: string): GPara => ({ runs: [{ text, size: 18 }] });

  const card = (paras: readonly GPara[]): GPiece => ({
    kind: "shape",
    name: "Card 2",
    geom: "roundRect",
    fill: { slot: "lt2" },
    box: box(1, 2, 3.6, 1.8),
    body: { paras },
  });

  const SLIDE = "/ppt/slides/slide1.xml";

  /** The indent of the paragraph that holds `words`, in EMU, and whether it states a bullet; its margin is the same. */
  function hangOf(file: string, words: string): number {
    const para = deckPart(file, SLIDE).split("<a:p>").find((x) => x.includes(`>${words}<`)) ?? "";
    const [, marL = "0", indent = "0"] = /<a:pPr marL="(\d+)" indent="-(\d+)"[^>]*>.*<a:buChar char="•"\/>/u.exec(para) ?? [];
    expect(marL).toBe(indent);
    return Number(indent);
  }

  /** The hang of the deck's body list for each point of its size. */
  function listHang(file: string): number {
    const master = deckPart(file, "/ppt/slideMasters/slideMaster1.xml");
    const lvl1 = /<p:bodyStyle>.*?<\/a:lvl1pPr>/su.exec(master)?.[0] ?? "";
    return Number(/ indent="-(\d+)"/u.exec(lvl1)?.[1]) / (Number(/ sz="(\d+)"/u.exec(lvl1)?.[1]) / 100);
  }

  /** A slide with a card of two plain lines and a text box of one, changed by `change` and saved. */
  async function changed(change: (file: string) => void) {
    const pieces = [titleOf("Two dyes"), card([plain("Dyed red"), plain("Spun forty bobbins")]), boxOf("Note 3", 5, "Dry by noon", { size: 12 })];
    const file = written("dyes.pptx", smallDeck("Two dyes", [{ layout: "Title Only", pieces }]));
    expect((await ao("open", file)).exit).toBe(0);
    change(file);
    const { exit, text } = await ao("save", file);
    const slide = await reread(file, 1);
    return { file, exit, text, slide };
  }

  describe("a bullet typed where the deck draws none is drawn, its words hung off it", () => {
    it("on a new line under it", async () => {
      const { file, exit, slide } = await changed((f) => edit(f, 1, /Spun forty/u, (l) => `${l}\n  • Four dips`));
      expect(slide).toMatch(/\} • Four dips$/mu);
      expect(hangOf(file, "Four dips")).toBe(Math.round(18 * listHang(file)));
      expect(exit).toBe(0);
    });

    it("in a new text box, by line and level, and before a box's words", async () => {
      const boxes = [
        "text box · x 5.00 y 4.00 w 5.00 h 1.60 · text 14 pt",
        "  By the vat",
        "  • Four dips",
        "    • an hour each",
        "text box · x 1.00 y 6.00 w 5.00 h 0.50: • Rinse once",
      ];
      const { exit, slide, file } = await changed((f) => pieceAdded(f, 1, boxes.join("\n")));
      expect(slide).toMatch(/\} By the vat\n {2}\{\w+\} • Four dips\n {4}\{\w+\} • an hour each\n/u);
      expect(hangOf(file, "Four dips")).toBe(Math.round(14 * listHang(file)));
      expect(hangOf(file, "Rinse once")).toBeGreaterThan(0);
      expect(exit).toBe(0);
    });

    it("before a standing box's words, and on lines written in their place", async () => {
      const one = await changed((f) => edit(f, 1, /: Dry by noon/u, (l) => l.replace(": Dry", ": • Dry")));
      expect(one.text).toMatch(/given its bullet$/mu);
      expect(hangOf(one.file, "Dry by noon")).toBe(Math.round(12 * listHang(one.file)));
      expect(one.exit).toBe(0);
      const two = await changed((f) =>
        edit(f, 1, /: Dry by noon/u, (l) => l.replace(": Dry by noon", "\n  • Dry by noon\n  • Wind at dusk")),
      );
      expect(two.slide).toMatch(/\} • Dry by noon\n {2}\{\w+\} • Wind at dusk/u);
      expect(two.exit).toBe(0);
    });
  });
});

describe("points in a card", () => {
  afterAll(removeCopies);

  const words = (name: string, x: number, y: number, h: number, lines: readonly string[], size: number, bullet: boolean): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(x, y, 3.4, h),
    body: { paras: lines.map((text) => ({ runs: [{ text, size, color: { rgb: "2B2326" } }], ...(bullet ? { bullet: { char: "–" } } : {}) })) },
  });

  const card = (i: number, bullet: boolean): GPiece[] => [
    { kind: "shape", name: "Card", box: box(0.7 + 4.1 * i, 1.6, 3.8, 3.4), fill: { rgb: "F4EEE6" } },
    words("Card head", 0.9 + 4.1 * i, 1.8, 0.5, [["Salt", "Rope", "Tar"][i] ?? ""], 20, false),
    words("Card text", 0.9 + 4.1 * i, 2.5, 1.6, ["Kept dry", "Turned weekly"], 14, bullet),
  ];

  const page = (title: string, ...pieces: readonly GPiece[]): GSlide => ({
    layout: "Blank",
    pieces: [{ ...words("Head", 0.7, 0.4, 0.7, [title], 30, false), box: box(0.7, 0.4, 11, 0.7) } as GPiece, ...pieces],
  });

  /** A deck of a cover and a row of three cards, whose points it draws with a dash, or with nothing. */
  const store = (bullet: boolean): Uint8Array =>
    smallDeck("Store", [page("The net store"), page("What it holds", ...card(0, bullet), ...card(1, bullet), ...card(2, bullet))]);

  const POINTS = ["Oars dried by the stove through the winter, and oiled twice", "Sails mended", "Two new anchors"];

  const typed = (mark: string): string => `content: pieces\n${["Boats", "Shed"].map((h) => `  - heading: ${h}\n    text:\n${POINTS.map((p) => `      ${mark}${p}\n`).join("")}`).join("")}`;

  const every = (ps: readonly PieceModel[], path: readonly number[] = []): { readonly p: PieceModel; readonly path: readonly number[] }[] =>
    ps.flatMap((p, i) => [{ p, path: [...path, i] }, ...every(p.children, [...path, i])]);

  interface Point {
    readonly text: string;
    readonly bullet: string;
    /** The bullet stands left of the words, whose later lines start where the first does. */
    readonly hangs: boolean;
  }

  /** The points of the first card on the last slide of the file. */
  function points(file: string): Point[] {
    const { deck } = savedDeck(file);
    const slide = deck.slides.at(-1);
    if (slide === undefined) return [];
    const all = every(slide.pieces).flatMap(({ p, path }) =>
      (p.text?.paragraphs ?? []).map((q, i) => {
        const e = effectivePara(deck, slide, { piece: path }, i);
        return { text: q.runs.map((r) => ("text" in r ? r.text : "")).join(""), bullet: e.bullet.kind === "char" ? e.bullet.char : e.bullet.kind, hangs: e.marL > 0 && e.indent < 0 };
      }),
    );
    return all.filter((x) => POINTS.some((p) => x.text.includes(p))).slice(0, POINTS.length);
  }

  /** A new deck with the cards on one slide, like the store's where `like` is its bytes. */
  async function made(name: string, like: Uint8Array | null, mark: string): Promise<Point[]> {
    const file = freeFile(`${name}.pptx`);
    expect(await ao("new", file, ...(like === null ? [] : ["--like", written(`${name} old.pptx`, like)]))).toMatchObject({ exit: 0 });
    writeFileSync(join(`${file}.ao`, "slides", "09.md"), `# slide · layout "${like === null ? "Title and Content" : "Title and cards"}"\ntitle: Ready for spring\n${typed(mark)}`);
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    return points(file);
  }

  describe("points typed with a bullet in a card", () => {
    test("are a list in cards that draw none, and lines typed without one stay plain there", async () => {
      expect(await made("Plain", store(false), "• ")).toEqual(POINTS.map((text) => ({ text, bullet: "•", hangs: true })));
      expect((await made("Bare", store(false), "")).map((p) => [p.text, p.bullet])).toEqual(POINTS.map((text) => [text, "none"]));
    });

    test("are a list in a card of a new deck of ao's own", async () => {
      expect(await made("Fresh", null, "• ")).toEqual(POINTS.map((text) => ({ text, bullet: "•", hangs: true })));
    });
  });
});

describe("a card with no figure beside one that has", () => {
  afterEach(removeCopies);

  const slide = (title: string, content: string, layout = "Title and Content"): string =>
    `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

  it("a card's heading and text stay together beside a card with a figure", async () => {
    const cards = `content: pieces · row
  - icon: clock
    stat: 71%
    text: of pots glazed in the week they are thrown
    chip: Aim 60%
  - icon: users
    heading: Two hundred pots a week
    text: Thrown by four, glazed by two, fired on Fridays`;
    const { file } = await newDeck(slide("Most pots are glazed in a week", cards));
    const xml = partOf(file, "/ppt/slides/slide2.xml");
    const card = /<a:p>(?:(?!<\/a:p>).)*Two hundred pots a week.*?<\/a:p>/su.exec(xml)?.[0] ?? "";
    const after = Number(/<a:spcAft><a:spcPts val="(\d+)"/u.exec(card)?.[1] ?? 0);
    expect(card).not.toBe("");
    expect(after).toBeLessThanOrEqual(600);
  });
});

describe("a no-break space", () => {
  afterEach(removeCopies);

  it("saves a card's ⍽ as a no-break space", async () => {
    const file = written("Crates.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides", "02.md"),
      [
        '# slide · layout "Title and Content"',
        "title: Crate weights",
        "content: pieces · row · title Crates of 12⍽kg",
        "- stat: 12⍽kg",
        "  text: Pears in each crate, about 9⍽kg net",
        "",
      ].join("\n"),
    );
    if ((await ao("save", file)).exit !== 0) throw new Error("the card was not added");
    const now = await reread(file, 2);
    expect({
      stat: /12⍽kg/u.test(now),
      text: now.includes("about 9⍽kg net"),
      title: now.includes("Crates of 12⍽kg"),
      sign: now.includes("\\⍽"),
    }).toEqual({ stat: true, text: true, title: true, sign: false });
  });
});

describe("a last short word", () => {
  afterEach(removeCopies);

  const MONTHS = ["March", "April", "May", "June", "July", "August"];

  /** A new deck with `texts` as the pieces of a timeline or a row, each under a month; the save's text. */
  async function drawn(form: "timeline" | "row", texts: readonly string[]): Promise<{ file: string; saved: string }> {
    const file = written("Staithe.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const steps = texts.map((t, i) => `- heading: ${MONTHS[i] ?? ""}\n  text: ${t}\n`).join("");
    const text = `# slide · layout "Title Only"\ntitle: How the staithe is mended\npieces · ${form}\n${steps}`;
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), text);
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    return { file, saved: saved.text };
  }

  interface Step {
    readonly text: string;
    readonly pt: number | undefined;
    readonly lines: number;
    readonly short: string | null;
  }

  /** The words under each month on slide 2: their size, the lines they take, and the short word they end on. */
  function stepsOf(file: string): Step[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    if (deck?.ok !== true) throw new Error("the deck does not read");
    const slide = deck.model.slides[1];
    const at = slide?.pieces.findIndex((p) => p.name === "Timeline" || p.name === "Pieces") ?? -1;
    if (slide === undefined || at < 0) throw new Error("the slide has no pieces");
    return (slide.pieces[at]?.children ?? []).flatMap((p, i) => {
      const words = p.text?.paragraphs[1];
      if (p.text === null || words === undefined) return [];
      const { counts } = layoutBody(p.text, p.box, deck.model, slide, { piece: [at, i] }, packMetrics());
      const run = words.runs.find((r) => r.kind === "text");
      const size = run?.kind === "text" ? run.props.size : undefined;
      const text = plainText(words);
      return [{ text, pt: size, lines: counts[1]?.length ?? 0, short: shortWord(text, counts[1] ?? []) }];
    });
  }

  /** The one word of up to half the longest line's length that words laid on lines of `counts` characters end on. */
  function shortWord(text: string, counts: readonly number[]): string | null {
    const last = Array.from(text).slice(-(counts.at(-1) ?? 0)).join("").trim();
    return counts.length > 1 && !/\s/u.test(last) && last.length * 2 <= Math.max(...counts) ? last : null;
  }

  const flags = (file: string): string[] =>
    readFileSync(slidePath(file, 2), "utf8").split("\n").flatMap((l) => (l.trim().startsWith("⚑") ? [l.trim()] : []));

  const WORDS = [
    "Tenders for the piles sent out",
    "Basket weavers and northern crews trained",
    "Old boards lifted and burned",
    "Piles driven at low water",
    "New boards laid and tarred",
    "Wherries back at the staithe",
  ];

  it("ends no step on one short word where a little less size or a wider box avoids it, all steps at one size", async () => {
    const { file, saved } = await drawn("timeline", WORDS);
    const steps = stepsOf(file);
    expect(steps.map((s) => s.text)).toEqual(WORDS);
    expect(steps.map((s) => s.short)).toEqual(WORDS.map(() => null));
    expect(new Set(steps.map((s) => s.pt)).size).toBe(1);
    expect(flags(file)).toEqual([]);
    expect(saved).toMatch(/No fault new since ao open is left in the file\.$/u);
  });

  it("names a line break typed in a step that leaves a word alone and costs a line", async () => {
    const { file } = await drawn("timeline", WORDS);
    const lines = stepsOf(file)[1]?.lines ?? 0;
    edit(file, 2, /northern crews trained$/u, (l) => l.replace("crews trained", "crews↵trained"));
    await ao("save", file);
    expect(flags(file)).toContain(
      '⚑ "Basket weavers and northern crews↵trained" leaves "crews" alone on a line before its ↵: take the ↵ out, and the words take a line less',
    );
    expect(stepsOf(file)[1]?.lines).toBe(lines + 1);
    edit(file, 2, /northern crews↵trained$/u, (l) => l.replace("crews↵trained", "crews trained"));
    await ao("save", file);
    expect(flags(file)).toEqual([]);
    expect(stepsOf(file)[1]?.lines).toBe(lines);
  });
});
