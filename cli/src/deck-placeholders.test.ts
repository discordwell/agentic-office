// A placeholder of a slide's layout takes what is typed under its name, with the size and fill on its line, where the
// slide lost it too.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { newDeck } from "./testing/new-deck.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("a table, a chart or pieces", () => {
  const FORMS = {
    table: ["content: table", "  | Scow | Hauls |", "  | Pinnace | 41 |", "  | Coble | 30 |"],
    chart: [
      "content: chart column",
      "  title: Hauls by scow",
      "  categories: Pinnace · Coble",
      '  series "Hauls": 41 · 30',
    ],
    pieces: [
      "content: pieces · row",
      "  - heading: Pinnace",
      "    text: 41 hauls",
      "  - heading: Coble",
      "    text: 30 hauls",
    ],
  } as const;

  /** What the slide's file shows of each form once built in its content placeholder. */
  const BUILT = {
    table: /^\{[a-z0-9]+\} content · table 3 × 2 · /mu,
    chart: /^\{[a-z0-9]+\} content · chart, clustered column, "Hauls by scow", 1 series × 2 categories/mu,
    pieces: /^\{[a-z0-9]+\} group "Pieces" · [^\n]*\n(?: {2}[^\n]*\n)* {4}\{[a-z0-9]+\} \*\*Pinnace\*\*$/mu,
  } as const;

  /** A new deck whose slide 2, on the layout of a title and a content, holds its title and its empty content. */
  async function deck(): Promise<string> {
    const file = written("Scow hauls.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "${layout}"\ntitle: Scow hauls\n`);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file with `more` written before its slide number's line; `drop`: its content placeholder's lines gone. */
  function write(file: string, more: readonly string[], drop: boolean): void {
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const left = drop ? text.replace(/^\{[a-z0-9]+\} content · [^\n]*\n(?: {2}[^\n]*\n)*/mu, "") : text;
    writeFileSync(path, left.replace(/^(?=\{[a-z0-9]+\} slide number · )/mu, `${more.join("\n")}\n`));
  }

  const FORM_NAMES = ["table"] as const;

  it.each(FORM_NAMES)("builds `content: %s` in the slide's empty content placeholder and names it", async (form) => {
    const file = await deck();
    const anchor = /^\{([a-z0-9]+)\} content · /mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? "";
    write(file, FORMS[form], false);
    const saved = await ao("save", file);
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect(text).not.toMatch(/• (?:table|chart column|pieces · row)$/mu);
    expect(text).toMatch(BUILT[form]);
    expect(saved.text).toContain(`in the content placeholder {${anchor}}`);
    expect(saved.exit).toBe(0);
  });

  it("refuses a chart with no series there, keeps its lines, and writes no words of them on the next save", async () => {
    const file = await deck();
    const lines = ["content: chart column", "  title: Hauls by scow", "  categories: Pinnace · Coble"];
    write(file, lines, false);
    const saves = [await ao("save", file)];
    saves.push(await ao("save", file));
    for (const s of saves)
      expect(s.text).toContain('a new chart needs a `categories:` line and at least one `series "Name":` line');
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain(lines.join("\n"));
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/• chart column$/mu);
  });
});

describe("a size on its line", () => {
  /** A new deck, its first slide empty, and the layout of a title and content that theme.md lists. */
  async function deck(): Promise<{ readonly file: string; readonly layout: string }> {
    const file = written("Kite day.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    return { file, layout: /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "" };
  }

  function edit(file: string, slide: number, to: (text: string) => string): void {
    const path = slidePath(file, slide);
    writeFileSync(path, to(readFileSync(path, "utf8")));
  }

  /** Each run of a slide in the saved file, its size in points before its words. */
  function runs(file: string, slide: number): string[] {
    const { deck: d, xml } = savedDeck(file);
    const s = d.slides[slide - 1];
    return [...(s === undefined ? "" : xml(s.part)).matchAll(/<a:r>.*?<\/a:r>/gsu)].map(([r]) => {
      const size = /<a:rPr[^>]* sz="(\d+)"/u.exec(r)?.[1];
      return `${size === undefined ? "" : `${Number(size) / 100}: `}${/<a:t>([^<]*)/u.exec(r)?.[1] ?? ""}`;
    });
  }

  const said = (r: { readonly text: string; readonly exit: number }): { readonly exit: number; readonly refused: boolean } => ({
    exit: r.exit,
    refused: /not written/iu.test(r.text),
  });

  it("writes the size of a placeholder's line typed with no anchor, over its empty line or in its place", async () => {
    const { file } = await deck();
    edit(file, 1, (t) =>
      t
        .replace(/^\{\w+\} title · .*\n(?: +.*\n)*/mu, "title · text 30 pt: Kite day\n")
        .replace(/^(\{\w+\} subtitle · .*\n(?: +.*\n)*)/mu, "$1subtitle · text 16 pt: Bring a long tail\n"),
    );
    expect({ ...said(await ao("save", file)), runs: runs(file, 1) }).toEqual({
      exit: 0,
      refused: false,
      runs: ["30: Kite day", "16: Bring a long tail"],
    });
  });

  it("numbers a list typed under an empty content line from its first line, at the size on the line", async () => {
    const { file, layout } = await deck();
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), `# slide · layout "${layout}"\ntitle: Kite day\n`);
    await ao("save", file);
    edit(file, 2, (t) => t.replace(/^(\{\w+\} content · .* h [\d.]+): $/mu, "$1 · text 20 pt\n  1. Tie the bridle\n  2. Wind the reel"));
    expect({ ...said(await ao("save", file)), runs: runs(file, 2) }).toEqual({
      exit: 0,
      refused: false,
      runs: ["Kite day", "20: Tie the bridle", "20: Wind the reel"],
    });
    const shown = readFileSync(slidePath(file, 2), "utf8");
    expect([...shown.matchAll(/^ {2}\{\w+\} (\d\. .*)$/gmu)].map((m) => m[1])).toEqual(["1. Tie the bridle", "2. Wind the reel"]);
  });

  it("says what to write where a size stands on an empty placeholder's line with no words", async () => {
    const { file } = await deck();
    edit(file, 1, (t) => t.replace(/^(\{\w+\} subtitle · .* h [\d.]+): $/mu, "$1 · text 16 pt: "));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/\{\w+\} is empty, and "text 16 pt" has no words to size: write the words with it, as `subtitle · text 16 pt: words`$/mu);
  });
});

describe("the place the layout gives it", () => {
  const BULLETS = [
    "Pellam output rose from 310 to 344 crates over the season",
    "Corrig returns fell to 2.8% after the new sorting line",
    "Hasket deliveries reached 94% on time in the second half",
    "Tarrow yard spend was 9 over plan for the half year",
    "Selkie crews logged 1,118 shifts across both depots",
    "Ewart kilns ran 14 days longer than planned in the cold spell",
    "Moor lots cut empty runs by a fifth after the new rota",
  ];

  const bullets = (title: string, lines: readonly string[]): string =>
    [
      '# slide · layout "Title and Content"',
      `title: ${title}`,
      "content:",
      ...lines.map((l) => `  • ${l}`),
      "",
    ].join("\n");

  const table = (title: string): string =>
    [
      '# slide · layout "Title and Content"',
      `title: ${title}`,
      "content:",
      "  | Week | Crates | Returns |",
      ...[1, 2, 3, 4, 5, 6].map((n) => `  | W${n} | ${130 + n} | 3.${n}% |`),
      "",
    ].join("\n");

  /** A new deck with the slides `files` holds after its cover, saved: the deck's path. */
  async function deckOf(name: string, files: readonly string[]): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    await ao("new", file);
    files.forEach((text, i) =>
      writeFileSync(join(`${file}.ao`, "slides", `${String(i + 2).padStart(2, "0")}.md`), text),
    );
    const save = await ao("save", file);
    if (save.exit !== 0) throw new Error(save.text);
    return file;
  }

  const CONTENT = /^\{\w+\} content · x /u;

  const HABIT = "  ⚑ 0.55 in above its place (y 2.20, a habit of the deck)";

  const placeFlags = (file: string, n: number): string[] =>
    readFileSync(slidePath(file, n), "utf8")
      .split("\n")
      .filter((l) => /its place \(/u.test(l));

  describe("a slide of bullets at its layout's place, beside slides of tables on that layout", () => {
    it("is flagged against its layout's place once a save moves it down", async () => {
      const file = await deckOf("Kiln ledger two.pptx", [
        bullets("Kiln ledger", BULLETS.slice(0, 3)),
        table("Kiln figures"),
        table("Kiln figures"),
      ]);
      edit(file, 2, CONTENT, (l) => l.replace("y 1.65 w 12.13 h 4.90", "y 2.65 w 12.13 h 3.90"));
      await ao("save", file);
      expect(placeFlags(file, 2)).toEqual([
        "  ⚑ 1.00 in below its place (y 1.65, declared by the layout) (delete this line to put it back)",
      ]);
    });
  });

  it("names a place the deck's slides keep by habit as the deck's", async () => {
    const short = BULLETS.slice(0, 2);
    const file = await deckOf("Kiln ledger three.pptx", [
      bullets("Pellam", short),
      bullets("Corrig", short),
      bullets("Hasket", short),
      bullets("Tarrow", short),
    ]);
    for (const n of [2, 3, 4])
      edit(file, n, CONTENT, (l) => l.replace("y 1.65 w 12.13 h 4.90", "y 2.20 w 12.13 h 3.00"));
    await ao("save", file);
    expect(placeFlags(file, 5)).toEqual([HABIT]);
  });
});

describe("a fill on its line", () => {
  async function made(lines: string): Promise<{ readonly file: string; readonly said: string }> {
    const file = join(dirname(written("Seed.txt", new Uint8Array())), "Kiln.pptx");
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title and Content"\n${lines}\n`);
    return { file, said: (await ao("save", file)).text };
  }

  const place = (file: string, type: string): string =>
    (deckPart(file, "/ppt/slides/slide2.xml").match(/<p:sp>.*?<\/p:sp>/gsu) ?? []).find((s) => s.includes(type)) ?? "";

  it("gives a new title its fill and a new body its outline with the words", async () => {
    const { file, said } = await made(
      "title · fill 3B2A5A · words FFFFFF: Firing the kiln\ncontent · outline 2 pt 808080:\n- Stack it at noon\n- Open it on the third day",
    );
    expect(said).not.toMatch(/not written|hard to read|hardly read/iu);
    expect(place(file, 'type="title"')).toMatch(/<p:spPr>(?:(?!<\/p:spPr>).)*<a:solidFill><a:srgbClr val="3B2A5A"\/>/su);
    expect(place(file, 'type="title"')).toMatch(/<a:rPr\b[^>]*>\s*<a:solidFill><a:schemeClr val="(?:bg1|lt1)"\/>/u);
    expect(place(file, "Stack it at noon")).toMatch(/<a:ln w="25400"[^>]*><a:solidFill><a:srgbClr val="808080"\/>/u);
  });
});

describe("under a new layout", () => {
  const CARDS =
    "content: pieces · row\n  - icon: home\n    heading: Mend the shed\n    text: Two people, one Saturday\n" +
    "  - icon: users\n    heading: Dig the beds\n    text: Everybody, all of March\n";

  /** Slide 2 with the layout "Title and Content" and these lines in place of all it holds under its title; then a save. */
  async function relaid(file: string, lines: string): Promise<{ readonly exit: number; readonly text: string }> {
    const path = slidePath(file, 2);
    const typed = readFileSync(path, "utf8")
      .replace(/layout "[^"]*"/u, 'layout "Title and Content"')
      .replace(/^\{\w+\} (?:content|takeaway|subtitle|kicker) .*?(?=^\{|^notes)/gmsu, "")
      .replace(/^notes/mu, `${lines}notes`);
    writeFileSync(path, typed);
    return ao("save", file);
  }

  const FROM = {
    "Section Header": 'title: Jobs before spring\ntext: Who does what',
    "Title Only": "title: Jobs before spring",
    "Big Number": "title: Jobs before spring\ncontent:\n  71%\ntakeaway: of all beds are dug over",
  };

  describe.each(Object.entries(FROM))("on a slide of %s", (layout, words) => {
    it.each([
      ["cards", CARDS, 'group "Pieces" ·'],
    ])("builds %s in the new layout's place in one save", async (_, lines, piece) => {
      const { file } = await newDeck(`# slide · layout "${layout}"\n${words}\n`);
      const { exit, text } = await relaid(file, lines);
      const now = readFileSync(slidePath(file, 2), "utf8");
      expect({
        exit,
        refused: text.includes("ot written"),
        head: now.split("\n")[0]?.includes('layout "Title and Content"'),
        built: new RegExp(`^\\{\\w+\\} ${piece}`, "mu").test(now),
        empty: now.includes("empty placeholder"),
        old: /Who does what|71%|dug over/u.test(now),
      }).toEqual({ exit: 0, refused: false, head: true, built: true, empty: false, old: false });
    });
  });

  it("keeps what the slide held where the cards typed in its place cannot be built", async () => {
    const { file } = await newDeck(`# slide · layout "Section Header"\n${FROM["Section Header"]}\n`);
    const { exit, text } = await relaid(file, CARDS.replace("heading: Mend", "when: Mend"));
    expect(exit).toBe(1);
    expect(text).toMatch(/line \d+: not written: /u);
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain("Who does what");
  });
});

describe("a box in a deleted one's place", () => {
  /** The name of the layout whose placeholders are `places`, by theme.md. */
  function layoutWith(file: string, places: string): string {
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    return new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
  }

  /** A deck whose slide 2, on the layout whose placeholders are `places`, holds `lines` under its title. */
  async function slideOn(places: string, lines: readonly string[]): Promise<string> {
    const file = written("Quillmarsh.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layoutWith(file, places)}"`, "title: Plover watch", ...lines, ""].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Slide 2's file with each empty line of `places` deleted, its flags too, and `edit` applied to the rest. */
  function edited(file: string, places: readonly string[], edit: (l: string) => string): void {
    const path = slidePath(file, 2);
    const out: string[] = [];
    let dropping = false;
    for (const l of readFileSync(path, "utf8").split("\n")) {
      const empty = places.some((p) => new RegExp(`^\\{[a-z0-9]+\\} ${p} · [^:]*: ?$`, "u").test(l));
      dropping = empty || (dropping && /^\s+⚑/u.test(l));
      if (!dropping) out.push(edit(l));
    }
    writeFileSync(path, out.join("\n"));
  }

  it("lets two text boxes renamed left and right take the places of the empty ones the save deletes", async () => {
    const file = await slideOn("title", [
      "text box · x 0.60 y 2.00 w 5.80 h 3.00: Noddy shifts",
      "  Aurk nests early",
      "text box · x 6.90 y 2.00 w 5.80 h 3.00: Ebb shifts",
      "  Brisk nests late",
    ]);
    // The new layout adds its left and right, empty, to the slide.
    const path = slidePath(file, 2);
    const two = layoutWith(file, "title, left, right");
    writeFileSync(path, readFileSync(path, "utf8").replace(/ layout "[^"]+"/u, ` layout "${two}"`));
    expect((await ao("save", file)).text).toMatch(/^- .* left · x [^:]*: ?$/mu);
    let k = 0;
    edited(file, ["left", "right"], (l) =>
      /^\{[a-z0-9]+\} text box · /u.test(l)
        ? l.replace(" text box · ", ` ${["left", "right"][k++] ?? ""} · `)
        : l,
    );
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/not written/iu);
    const text = await reread(file, 2);
    expect(text).not.toMatch(/^\{[a-z0-9]+\} text box · /mu);
    expect(sides(text)).toEqual({
      left: ["Noddy shifts", "Aurk nests early"],
      right: ["Ebb shifts", "Brisk nests late"],
    });
  });

  /** The words of a slide file's one left and one right line, each with its paragraphs; a second of either is named. */
  function sides(text: string): Record<string, string[]> {
    const out: Record<string, string[]> = {};
    let at: string | null = null;
    for (const l of text.split("\n")) {
      const head = /^\{[a-z0-9]+\} (left|right) · [^:]*(?:: (.*))?$/u.exec(l);
      if (head !== null) {
        const name = head[1] ?? "";
        at = name in out ? `second ${name}` : name;
        out[at] = head[2] === undefined || head[2] === "" ? [] : [head[2]];
        continue;
      }
      if (/^\S/u.test(l)) at = null;
      const para = /^ {2}\{[a-z0-9]+\} (?:• )?(.+)$/u.exec(l)?.[1];
      if (at !== null && para !== undefined) out[at]?.push(para);
    }
    return out;
  }
});
