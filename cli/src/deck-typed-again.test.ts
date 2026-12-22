// A slide's lines typed again without their anchors are the pieces that stand: what did not change is left alone, and
// what did is written where it was.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { beside, chartOpened, joined, step } from "./testing/flow-chart.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";
import { bodyRows, rowsPut, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

describe("whole slides", () => {
  const RED = { rgb: "B03A2E" } as const;

  const card = (name: string, x: number, y: number, paras: readonly GRun[][], fill = "F2E6D9"): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(x, y, 2.4, 1.2),
    fill: { rgb: fill },
    body: { paras: paras.map((runs) => ({ runs })) },
  });

  const slides = [
    {
      layout: "Title Only" as const,
      pieces: [
        titleOf("Kiln rota"),
        card("Card 2", 1, 4.6, [[{ text: "Glaze ", size: 16, color: RED }, { text: "room", size: 12 }]]),
        {
          kind: "group",
          name: "Group 3",
          box: box(1, 2, 5.2, 1.2),
          children: [
            card("Card 4", 1, 2, [[{ text: "Bisque", size: 20, bold: true, color: RED }], [{ text: "Tuesday load", size: 12 }]], "D9E8F5"),
            card("Card 5", 3.8, 2, [[{ text: "Raku", size: 20 }]], "F5D9E8"),
          ],
        } as GPiece,
      ],
    },
    {
      layout: "Title and Content" as const,
      pieces: [titleOf("Loads"), contentOf(["Fire at dawn", "Cool all day", "Open at dusk"], { color: RED })],
    },
    { layout: "Title Only" as const, pieces: [titleOf("Trugs"), boxOf("TextBox 2", 3, "Stack them dry", { size: 28 })] },
    {
      layout: "Title Only" as const,
      pieces: [
        titleOf("Shelves"),
        {
          kind: "group",
          name: "Group 2",
          box: box(1, 2, 8, 2.6),
          children: [
            card("Card 3", 1, 2, [[{ text: "Upper shelf", size: 14 }]]),
            {
              kind: "group",
              name: "Group 4",
              box: box(3.8, 2, 5.2, 2.6),
              children: [
                card("Card 5", 3.8, 2, [[{ text: "Jugs", size: 20, color: RED }], [{ text: "ten of them", size: 12 }]], "D9E8F5"),
                card("Card 6", 6.6, 3.4, [[{ text: "Bowls", size: 20 }]], "F5D9E8"),
              ],
            } as GPiece,
          ],
        } as GPiece,
        // Over the card in front of it, which the folder says on a line of its own that names both by their anchors.
        card("Card 7", 1.6, 2.4, [[{ text: "Lower shelf", size: 14 }]]),
      ],
    },
  ];

  /** The deck opened, slide n's lines but its head turned by `to`, saved: the file and the receipt. */
  async function typed(n: number, to: (lines: string) => string): Promise<{ file: string; exit: number; text: string }> {
    const file = written("Kiln rota.pptx", smallDeck("Kiln rota", slides));
    await ao("open", file);
    const path = slidePath(file, n);
    const [head = "", ...rest] = readFileSync(path, "utf8").split("\n");
    const lines = rest.join("\n");
    const now = to(lines);
    expect(now).not.toBe(lines);
    writeFileSync(path, [head, now].join("\n"));
    return { file, ...(await ao("save", file)) };
  }

  /** Every anchor taken out, those a ⚑ line names too. */
  const bare = (lines: string): string => lines.replace(/^notes \{\w+\}/mu, "notes").replace(/\{\w+\} ?/gu, "");

  const slideXml = (file: string, n: number): string => deckPart(file, `ppt/slides/slide${n}.xml`);

  const wordsIn = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");

  /** The shape of slide n that holds `word`, as its XML. */
  const shapeOf = (file: string, n: number, word: string): string =>
    slideXml(file, n)
      .split("<p:sp>")
      .find((s) => wordsIn(s).join("").includes(word)) ?? "";

  it.each([1])("finds nothing to write where every line of slide %i is typed again as it was", async (n) => {
    const { file, exit, text } = await typed(n, bare);
    expect(exit, text).toBe(0);
    expect(text).toContain("Nothing to write");
    expect(text).toMatch(/typed again without their anchors, are read as the ones they stand for/u);
    expect(slideXml(file, n)).toBe(deckPart(written("As made.pptx", smallDeck("Kiln rota", slides)), `ppt/slides/slide${n}.xml`));
  });

  it("writes the changed words of a group in a group typed again, each in its own look", async () => {
    const { file, exit, text } = await typed(4, (l) => bare(l).replace("ten of them", "nine of them").replace("Bowls", "Plates"));
    expect(exit, text).toBe(0);
    expect(wordsIn(slideXml(file, 4))).toEqual(["Shelves", "Upper shelf", "Jugs", "nine of them", "Plates", "Lower shelf"]);
    expect(shapeOf(file, 4, "Jugs")).toMatch(/D9E8F5.*sz="2000".*B03A2E.*Jugs/su);
    expect(shapeOf(file, 4, "Plates")).toContain("F5D9E8");
  });

  it("keeps the look of each of a body's lines typed again, and writes the one with other words", async () => {
    const { file, exit, text } = await typed(2, (l) =>
      l.replace(/^( *)\{\w+\} (?=•)/gmu, "$1").replace("Cool all day", "Cool overnight"),
    );
    expect(exit, text).toBe(0);
    expect(wordsIn(slideXml(file, 2))).toEqual(["Loads", "Fire at dawn", "Cool overnight", "Open at dusk"]);
    const runs = slideXml(file, 2).match(/<a:r>.*?<\/a:r>/gsu) ?? [];
    expect(runs.filter((r) => r.includes("B03A2E")).map((r) => wordsIn(r)[0])).toEqual(
      expect.arrayContaining(["Fire at dawn", "Open at dusk"]),
    );
  });

  it("keeps a group's member whose place a line that is not written takes", async () => {
    const { file, exit, text } = await typed(1, (l) =>
      l.replace(/^( *)\{\w+\} rounded rectangle( · x 3\.80[^·\n]*).*$/mu, "$1hexagon$2: Saggar"),
    );
    expect(exit, text).toBe(1);
    expect(wordsIn(slideXml(file, 1))).toContain("Raku");
    expect(text).toContain("so this one stays and its line is back");
  });
});

describe("told by name or look", () => {
  const TYPED = /typed again without (?:its anchor|their anchors)/u;

  /** Slide n's lines under its first, their anchors taken out, turned by `to` and saved. */
  async function typed(file: string, n: number, to: (lines: string) => string): Promise<{ exit: number; text: string }> {
    const path = slidePath(file, n);
    const [head = "", ...rest] = readFileSync(path, "utf8").split("\n");
    const bare = rest.join("\n").replace(/^notes \{\w+\}/mu, "notes").replace(/\{\w+\} ?/gu, "");
    writeFileSync(path, [head, to(bare)].join("\n"));
    return ao("save", file);
  }

  const KILN: GPiece = { kind: "picture", name: "Kiln", alt: "The kiln at dusk", box: box(1, 2, 4, 2), media: 0 };

  async function kilns(...pieces: readonly GPiece[]): Promise<string> {
    const chart = { title: "Pots by kiln", categories: ["North", "South"], series: [{ name: "Mugs", values: [120, 95] }] };
    const slides = [{ layout: "Title Only" as const, pieces: [titleOf("What we fired"), ...pieces] }];
    const file = written("Kilns.pptx", smallDeck("Kilns", slides, [{ w: 80, h: 40, bands: ["7FA3B5"] }], [chart]));
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  const slideOf = (file: string): string => deckPart(file, "/ppt/slides/slide1.xml");

  const joinsOf = (file: string): string[] => slideOf(file).match(/<a:(?:st|end)Cxn [^>]*>/gu) ?? [];

  /** The names and numbers of the slide's pieces, which a piece made anew would change. */
  const idsOf = (file: string): string[] => slideOf(file).match(/<p:cNvPr id="\d+" name="[^"]*"/gu) ?? [];

  describe("a line typed again without its anchor", () => {
    it.each<[string, GPiece, (l: string) => string]>([
      ["a picture", KILN, (l) => l.replace("The kiln at dusk", "The kiln at dawn")],
    ])("is %s's that is the only one like it, at another box and with other words", async (_, piece, words) => {
      const file = await kilns(piece);
      const was = idsOf(file);
      const s = await typed(file, 1, (l) => words(l.replace("x 1.00 y 2.00", "x 1.50 y 2.40")));
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(TYPED);
      expect(s.text).toMatch(/moved to x 1\.50 y 2\.40/u);
      expect(s.text).not.toMatch(/deleted|ot written/u);
      expect(idsOf(file)).toEqual(was);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("is not told by its name where another piece on the slide has it", async () => {
      const file = await kilns(KILN, { ...KILN, box: box(6, 2, 4, 2) } as GPiece);
      const path = slidePath(file, 1);
      const text = readFileSync(path, "utf8");
      writeFileSync(path, text.replace(/\{\w+\} (picture "Kiln" · )x 1\.00 y 2\.00/u, "$1x 1.50 y 2.40"));
      expect((await ao("save", file)).text).not.toMatch(TYPED);
    });

    it("is that of an arrow by the sides it names, and that of the words beside it", async () => {
      const file = await chartOpened([
        step("card the wool", 0.6, 2),
        step("lay the batt", 3, 2),
        joined("card the wool", "lay the batt", [2.2, 2.4, 0.8, 0]),
        beside("damp", 2.35, 2.05),
      ]);
      expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/ · beside \{\w+\}/u);
      const was = joinsOf(file);
      expect(was).toHaveLength(2);
      const s = await typed(file, 1, (l) => l.replace(": damp", ": dry"));
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/: 1 change written\.\n- .*: "damp" → "dry"$/mu);
      expect(joinsOf(file)).toEqual(was);
    });
  });
});

describe("under another layout", () => {
  const FROM = {
    "Title Only": ["title: Leek rows", "text box · x 0.60 y 1.85 w 5.00 h 0.50: By the hedge"],
    "Title and Content": ["title: Leek rows", "content:", "  • By the hedge", "  • Hoe in May"],
  };

  const TO = {
    "Title Only": ["title: Bean poles", "text box · x 7.00 y 1.85 w 5.00 h 0.50: Six poles", "text box · x 7.00 y 3.85 w 5.00 h 0.50: Tie them twice"],
    "Title and Content": ["title: Bean poles", "content:", "  • Six poles", "  • Tie them twice"],
    Agenda: ["title: Bean poles", "content:", "  • Six poles", "  • Tie them twice"],
    "Two Content": ["title: Bean poles", "left:", "  • Six poles", "right:", "  • Tie them twice"],
    "Title Slide": ["title: Bean poles", "kicker: Six poles", "subtitle: Tie them twice"],
  };

  type From = keyof typeof FROM;

  /** A deck whose slide 2 has the layout and holds its lines. */
  async function plots(layout: From): Promise<string> {
    const file = written("Plots.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[`# slide · layout "${layout}"`, ...FROM[layout]].join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  const read = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

  /** Slide 2's file with these lines alone under its head line, which names `layout`; then a save. */
  async function anew(file: string, layout: string, lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
    const head = (read(file).split("\n")[0] ?? "").replace(/layout "[^"]*"/u, `layout "${layout}"`);
    writeFileSync(slidePath(file, 2), `${[head, ...lines].join("\n")}\n`);
    return ao("save", file);
  }

  const words = (file: string): string[] =>
    [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").filter((t) => /[a-z]/u.test(t));

  const cases = (Object.keys(FROM) as From[]).flatMap((from) =>
    Object.entries(TO).flatMap(([to, lines]) => (from === to ? [] : [[from, to, lines] as const])),
  );

  describe("a slide typed anew under another layout", () => {
    it.each(cases)("goes from %s to %s in one save", async (from, to, lines) => {
      const file = await plots(from);
      const s = await anew(file, to, lines);
      expect(s.exit, s.text).toBe(0);
      expect(read(file).split("\n")[0]).toContain(`layout "${to}"`);
      expect(words(file).sort()).toEqual(["Bean poles", "Six poles", "Tie them twice"]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("keeps a line of its content that is typed as it was", async () => {
      const file = await plots("Title and Content");
      const was = /\{(\w+)\} (?:• )?Hoe in May/u.exec(read(file))?.[1] ?? "none";
      const s = await anew(file, "Agenda", ["title: Leek rows", "content:", "  • Six poles", "  • Hoe in May"]);
      expect(s.exit, s.text).toBe(0);
      expect(read(file)).toMatch(new RegExp(`\\{${was}\\} (?:• )?Hoe in May`, "u"));
      expect(words(file).sort()).toEqual(["Hoe in May", "Leek rows", "Six poles"]);
    });

    it("writes none of it where the layout is none of the deck's, and says so once", async () => {
      const file = await plots("Title Only");
      const s = await anew(file, "Garden Plan", ["title: Bean poles", "left: Six poles"]);
      expect(s.exit, s.text).toBe(1);
      expect(s.text).toMatch(/^- slides\/\S+: not written: no layout is named "Garden Plan": .*"Two Content".* Nothing of this file is written until its first line names one of them/mu);
      expect(s.text.match(/not written:/gu)).toHaveLength(1);
      expect(words(file).sort()).toEqual(["By the hedge", "Leek rows"]);
    });
  });
});

describe("a table", () => {
  const QUAYS = ["quay | boats", "north | 11", "mill | 12", "lock | 13", "pier | 14"];

  const FILLS = { north: "1F5C99", mill: "C55A11", lock: "38761D", pier: "674EA7" };

  const ROW = /^ {2}\| /u;

  /** The table's rows typed again without an anchor, each put to `to`'s lines. */
  const typed = (file: string, to: (row: string) => readonly string[]): void =>
    rowsPut(file, 2, ROW, (l) => to(l.trim().replace(/\{[a-z0-9]+\} /gu, "")).map((r) => `  ${r}`));

  describe("a table typed again without its cells' anchors", () => {
    it("edits the cell that changed and keeps every row and its look", async () => {
      const file = await stateDeck([QUAYS], FILLS);
      typed(file, (r) => [r.replace("| lock |", "| sluice |")]);
      const s = await ao("save", file);
      expect(s.exit).toBe(0);
      expect(s.text).toMatch(/^Saved Gantry\.pptx: 1 change written\.\n- slides\/02-[a-z0-9]+\.md line \d+: \{[a-z0-9]+\}: "lock" → "sluice"$/mu);
      expect(s.text).toMatch(/typed again without their anchors, are read as the rows they stand for/u);
      expect(bodyRows(file, 2)).toEqual(["north 1F5C99 | 11", "mill C55A11 | 12", "sluice 38761D | 13", "pier 674EA7 | 14"]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("adds a new row where it stands, deletes a row left out and moves one typed elsewhere", async () => {
      const file = await stateDeck([QUAYS], FILLS);
      typed(file, (r) => {
        if (r.includes("| pier |")) return [];
        if (r.includes("| north |")) return ["| lock | 13 |", r, "| dock | 20 |"];
        return r.includes("| lock |") ? [] : [r];
      });
      expect((await ao("save", file)).exit).toBe(0);
      expect(bodyRows(file, 2)).toEqual(["lock 38761D | 13", "north 1F5C99 | 11", "dock | 20", "mill C55A11 | 12"]);
    });

    it("writes none of the rows where their columns are not the headings', and deletes none", async () => {
      const file = await stateDeck([QUAYS], FILLS);
      typed(file, (r) => [r.replace("| quay |", "| berth |").replace(/\|$/u, "| 1 | 2 |")]);
      const s = await ao("save", file);
      expect(s.text).toMatch(/not written: no row of \{[a-z0-9]+\} keeps its cells' anchors/u);
      expect(bodyRows(file, 2)).toEqual(["north 1F5C99 | 11", "mill C55A11 | 12", "lock 38761D | 13", "pier 674EA7 | 14"]);
    });
  });
});
