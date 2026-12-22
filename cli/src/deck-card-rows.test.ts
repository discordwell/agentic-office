// A card typed among the cards of a row, or a card's line put at another place, stands in the row where its line
// does, and the other cards make room.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("between two others", () => {
  const text = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

  /** A slide with three jobs in `form`, `typed` written after the piece that ends with each of its keys. */
  async function typedAfter(
    form: string,
    typed: Readonly<Record<string, readonly string[]>>,
  ): Promise<{ file: string; exit: number; text: string }> {
    const { file } = await newDeck(
      `# slide · layout "Title Only"\ntitle: Three jobs\npieces · ${form}\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled\n  - heading: Seal\n    text: Jars sealed`,
    );
    const lines = text(file).split("\n");
    for (const [end, add] of Object.entries(typed)) lines.splice(lines.findIndex((l) => l.endsWith(end)) + 1, 0, ...add);
    writeFileSync(slidePath(file, 2), lines.join("\n"));
    return { file, ...(await ao("save", file)) };
  }

  interface Piece {
    readonly kind: string;
    readonly x: number;
    readonly w: number;
    readonly h: number;
    readonly words: string;
    readonly line: string;
  }

  /** The group's members as the folder shows them, from left to right. */
  function members(file: string): Piece[] {
    const out: (Piece & { words: string })[] = [];
    for (const l of text(file).split("\n")) {
      const m = /^ {2}\{[a-z0-9]+\} ([a-z ]+?) · x ([\d.]+) y [\d.]+ w ([\d.]+) h ([\d.]+)(?:[^:]*: (.*))?/u.exec(l);
      const last = out.at(-1);
      if (m !== null)
        out.push({ kind: m[1] ?? "", x: Number(m[2]), w: Number(m[3]), h: Number(m[4]), words: m[5] ?? "", line: l });
      else if (last !== undefined && /^ {4}\{/u.test(l)) last.words += `/${l.replace(/^ *\{[a-z0-9]+\} /u, "")}`;
    }
    return out.sort((p, q) => p.x - q.x);
  }

  const of = (file: string, kind: string): Piece[] => members(file).filter((m) => m.kind === kind);

  /** What joins the members, a line or an arrow as each points. */
  const drawnLines = (file: string): Piece[] => members(file).filter((m) => m.kind === "line" || m.kind === "arrow");

  const steps = (ps: readonly Piece[]): number[] => ps.slice(1).map((p, k) => p.x - (ps[k]?.x ?? 0));

  const even = (ps: readonly Piece[]): boolean => steps(ps).every((d) => Math.abs(d - (steps(ps)[0] ?? 0)) < 0.03);

  const RINSE = ["    **Rinse**", "    Jars rinsed"];

  const WORDS = ["/**Wash**/Jars washed", "/**Rinse**/Jars rinsed", "/**Fill**/Jars filled", "/**Seal**/Jars sealed"];

  describe("a card typed between two cards of a row", () => {
    it("stands where its line does, in the row's look, and the row keeps its span", async () => {
      const s = await typedAfter("row", { "Jars washed": ["  rounded rectangle", ...RINSE] });
      expect(s.exit, s.text).toBe(0);
      const row = of(s.file, "rounded rectangle");
      expect(row.map((p) => p.words)).toEqual(WORDS);
      expect(even(row)).toBe(true);
      expect([row[0]?.x, Number(((row[3]?.x ?? 0) + (row[3]?.w ?? 0)).toFixed(1))]).toEqual([0.6, 12.7]);
      expect((await ao("save", s.file)).text).toMatch(/^Nothing to save/u);
    });

    it("goes in beside one typed after another card, by the same save", async () => {
      const s = await typedAfter("row", {
        "Jars washed": ["  rounded rectangle", ...RINSE],
        "Jars filled": ["  rounded rectangle", "    **Cool**", "    Jars cooled"],
      });
      expect(s.exit, s.text).toBe(0);
      expect(of(s.file, "rounded rectangle").map((p) => p.words.split("/")[1])).toEqual(
        ["Wash", "Rinse", "Fill", "Cool", "Seal"].map((w) => `**${w}**`),
      );
    });

    it("takes the fill its line gives", async () => {
      const s = await typedAfter("row", { "Jars washed": ["  rounded rectangle · fill 3B7A57", ...RINSE] });
      expect(s.exit, s.text).toBe(0);
      const lines = of(s.file, "rounded rectangle").map((p) => p.line.includes("3B7A57"));
      expect(lines).toEqual([false, true, false, false]);
    });
  });

  describe("a step typed between two steps of a timeline", () => {
    const sound = (file: string, words: readonly string[], numbers: readonly string[]): void => {
      const [dots, boxes] = [of(file, "oval"), of(file, "text box")];
      expect(boxes.filter((p) => p.words.startsWith("/")).map((p) => p.words)).toEqual(words);
      const counted = boxes.filter((p) => !p.words.startsWith("/"));
      expect(counted.map((p) => p.words.replaceAll("*", ""))).toEqual(numbers);
      expect(dots.map((p) => [p.x, p.w])).toEqual(counted.map((p) => [p.x, p.w]));
      // The dots stay round, and each line runs from one to the next.
      expect(dots.every((p) => p.w === p.h)).toBe(true);
      const lines = drawnLines(file);
      expect(lines).toHaveLength(dots.length - 1);
      for (const [k, l] of lines.entries()) {
        expect(l.x).toBeGreaterThanOrEqual((dots[k]?.x ?? 0) + (dots[k]?.w ?? 0));
        expect(l.x + l.w).toBeLessThanOrEqual(dots[k + 1]?.x ?? 0);
      }
    };

    it("has a round dot, the next number and a line of its own", async () => {
      const s = await typedAfter("timeline", { "Jars washed": ["  text box", ...RINSE] });
      expect(s.exit, s.text).toBe(0);
      sound(s.file, WORDS, ["1", "2", "3", "4"]);
    });
  });

  describe("a line typed inside a drawing that is no row of cards", () => {
    /** A slide with four ticks of an axis, each as wide as the next, and a column beside them, joined in one group. */
    const drawn = async (labels: readonly string[], typed: string): Promise<{ exit: number; text: string }> => {
      const { file } = await newDeck('# slide · layout "Title Only"\ntitle: Oars mended');
      const ticks = labels.map((t, k) => `    <text x="20" y="${440 - 100 * k}" font-size="20">${t}</text>`);
      const svg = [
        'drawing "Mended" · x 1.00 y 2.00 w 5.00 h 4.60',
        '  <svg viewBox="0 0 500 460">',
        '    <rect x="200" y="260" width="100" height="180" fill="accent1"/>',
        ...ticks,
        "  </svg>",
      ].join("\n");
      writeFileSync(slidePath(file, 2), text(file).replace(/^notes /mu, () => `${svg}\nnotes `));
      const made = await ao("save", file);
      expect(made.exit, made.text).toBe(0);
      const line = new RegExp(`^ +\\{[a-z0-9]+\\} .*: \\*{0,2}${labels[1] ?? ""}\\*{0,2}$`, "mu");
      expect(text(file)).toMatch(line);
      writeFileSync(slidePath(file, 2), text(file).replace(line, (l) => `${l}\n  ${typed}`));
      return ao("save", file);
    };

    it("pulls no column apart that is drawn across some of the row's steps", async () => {
      const s = await drawn(["tars", "arts", "rats", "star"], "nets");
      expect(s.exit).toBe(1);
      expect(s.text).toMatch(/is drawn across some of its steps and would be pulled apart/u);
    });
  });
});

describe("moved in the row", () => {
  /** A deck whose slide 2 holds three cards in a row with arrows between them, or cards of other headings as `how` has them. */
  async function steps(headings: readonly string[] = ["Sow", "Weed", "Lift"], how = "row · join arrow · x 0.60 y 1.85 w 12.00 h 1.80"): Promise<string> {
    const file = written("Steps.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const cards = headings.flatMap((h) => [`  - heading: ${h}`, "    text: By hand"]);
    const lines = ['# slide · layout "Title Only"', "title: Three steps", `pieces · ${how}`, ...cards];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return file;
  }

  /** The lines of each card, put back as `change` leaves them; then a save. */
  async function arranged(file: string, change: (cards: readonly string[]) => readonly string[]) {
    const path = slidePath(file, 2);
    const card = / {2}\{\w+\} rounded rectangle.*\n(?: {4}.*\n)+/gu;
    const text = readFileSync(path, "utf8");
    const now = change(text.match(card) ?? []);
    let k = 0;
    writeFileSync(path, text.replace(card, () => now[k++] ?? ""));
    return ao("save", file);
  }

  describe("a card's lines moved among its row's", () => {
    it("put the card there in a grid, each after it a place on, into the next row too", async () => {
      const file = await steps(["Ash", "Birch", "Cedar", "Elm", "Fir", "Hazel"], "grid 3 · x 0.60 y 1.85 w 12.00 h 4.40");
      const boxes = (): string[] => [...readFileSync(slidePath(file, 2), "utf8").matchAll(/^ {2}\{\w+\} rounded rectangle · (x \S+ y \S+)/gmu)].map((m) => m[1] ?? "");
      const were = boxes();
      const s = await arranged(file, ([a = "", b = "", c = "", d = "", e = "", f = ""]) => [a, e, b, c, d, f]);
      expect(s.exit, s.text).toBe(0);
      const text = readFileSync(slidePath(file, 2), "utf8");
      expect([...text.matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(["Ash", "Fir", "Birch", "Cedar", "Elm", "Hazel"]);
      expect(were).toHaveLength(6);
      expect(boxes()).toEqual(were);
    });
  });

  describe("a card copied, box and all, in the save that deletes another of its row", () => {
    it("goes in where its lines stand", async () => {
      const file = await steps();
      const s = await arranged(file, ([sow = "", , lift = ""]) => [sow, "", lift + lift.replace("**Lift**", "**Store**").replace("By hand", "In sand")]);
      expect(s.exit, s.text).toBe(0);
      expect([...readFileSync(slidePath(file, 2), "utf8").matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(["Sow", "Lift", "Store"]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });

  describe("a card typed before the first of its row", () => {
    const typed = "  - heading: Sieve\n    text: Fine mesh\n";
    /** The headings of the slide's cards in the order of their lines, each card right of the one before it; and nothing left to save. */
    async function row(file: string, n: number): Promise<(string | undefined)[]> {
      const text = readFileSync(slidePath(file, 2), "utf8");
      const lefts = [...text.matchAll(/^ {2}\{\w+\} rounded rectangle · x (\S+)/gmu)].map((m) => Number(m[1])).slice(0, n);
      expect(lefts).toEqual([...lefts].sort((a, b) => a - b));
      expect(new Set(lefts).size).toBe(n);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
      return [...text.matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1]);
    }

    it.each([
      ["before all", ([sow = "", ...rest]: readonly string[]) => [typed + sow, ...rest], ["Sieve", "Sow", "Weed", "Lift"]],
      ["two of them", ([sow = "", ...rest]: readonly string[]) => [typed + typed.replace("Sieve", "Store") + sow, ...rest], ["Sieve", "Store", "Sow", "Weed", "Lift"]],
      ["and one after it", ([sow = "", ...rest]: readonly string[]) => [typed + sow + typed.replace("Sieve", "Store"), ...rest], ["Sieve", "Sow", "Store", "Weed", "Lift"]],
      ["as a copy of the first's lines", ([sow = "", ...rest]: readonly string[]) => [sow.replace("**Sow**", "**Sieve**") + sow, ...rest], ["Sieve", "Sow", "Weed", "Lift"]],
      ["where others change places too", ([sow = "", weed = "", lift = ""]: readonly string[]) => [typed + weed, sow, lift], ["Sieve", "Weed", "Sow", "Lift"]],
    ])("goes in there and the others make room, %s", async (_, change, headings) => {
      const file = await steps();
      const s = await arranged(file, change);
      expect(s.exit, s.text).toBe(0);
      expect(await row(file, headings.length)).toEqual(headings);
    });
  });

  describe("a card typed anew in the save that moves others of its row", () => {
    it.each([
      ["after the one that stood last", (typed: string, [sow = "", weed = "", lift = ""]: readonly string[]) => [sow, lift + typed, weed], ["Sow", "Lift", "Sieve", "Weed"]],
    ])("goes in where its lines stand, %s", async (_, change, headings) => {
      const file = await steps(["Sow", "Weed", "Lift"], "row · x 0.60 y 1.85 w 12.00 h 1.80");
      const s = await arranged(file, (lines) => change("  - heading: Sieve\n    text: Mesh\n", lines));
      expect(s.exit, s.text).toBe(0);
      const text = readFileSync(slidePath(file, 2), "utf8");
      expect([...text.matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(headings);
      const lefts = [...text.matchAll(/^ {2}\{\w+\} rounded rectangle · x (\S+)/gmu)].map((m) => Number(m[1]));
      expect(lefts).toEqual([...lefts].sort((a, b) => a - b));
      expect(lefts).toHaveLength(4);
      for (const [, card = "", x = ""] of s.text.matchAll(/\{(\w+)\} moved to x (\S+)/gu)) expect(text).toContain(`{${card}} rounded rectangle · x ${x} `);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });
});

describe("with no box of its own", () => {
  const card = (name: string, x: number, text: string): GPiece => ({
    kind: "shape",
    name: `Card ${name}`,
    geom: "rect",
    box: box(x, 2, 3.6, 1.25),
    fill: { rgb: "E7E6E6" },
    body: {
      paras: [{ runs: [{ text: name, size: 24, bold: true }] }, { runs: [{ text, size: 18 }] }],
    },
  });

  /** One slide: a group of three cards in a row, each a bold heading over a line of text. */
  const cards = (): Uint8Array =>
    writePptx({
      title: "Tansy jobs",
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
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Tansy jobs" }] }] },
            },
            {
              kind: "group",
              name: "Jobs",
              box: box(1, 2, 11.2, 1.25),
              children: [
                card("Tansy", 1, "Cut the tansy at noon and tie it in small bunches"),
                card("Betony", 4.8, "Lay it to dry on the racks by the south window"),
                card("Teasel", 8.6, "Hang it head down from the beam in the long shed"),
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  const LAST = /^ {4}\{[a-z0-9]+\} Hang it/u;

  /** The deck opened, the lines of `typed` under the last card's, and saved. */
  async function typed(...lines: readonly string[]): Promise<{ file: string; exit: number; text: string }> {
    const file = written("Tansy jobs.pptx", cards());
    await ao("open", file);
    edit(file, 1, LAST, (l) => [l, ...lines].join("\n"));
    return { file, ...(await ao("save", file)) };
  }

  interface Member {
    readonly box: string;
    readonly sizes: string;
    readonly words: readonly string[];
  }

  /** The rectangles of a slide's file: each one's box, its words' sizes and its paragraphs. */
  function membersOf(text: string): Member[] {
    const out: (Member & { readonly words: string[] })[] = [];
    for (const l of text.split("\n")) {
      const m = /^ {2}\{[a-z0-9]+\} rectangle · (x \S+ y \S+ w \S+ h \S+) .*\btext (\S+ pt)/u.exec(l);
      if (m !== null) out.push({ box: m[1] ?? "", sizes: m[2] ?? "", words: [] });
      const words = /^ {4}\{[a-z0-9]+\} (.+)$/u.exec(l)?.[1];
      if (words !== undefined) out.at(-1)?.words.push(words);
    }
    return out;
  }

  it("adds a card with no box to the row, all of its words smaller together so that every card's fit", async () => {
    const s = await typed("  Orpine", "    Turn it each day so that it dries through");
    expect(s.exit).toBe(0);
    expect(s.text).toMatch(/all its words are smaller, so that they fit: 18–24 pt now \d\d–\d\d pt/u);
    expect(s.text).not.toContain("overflows");
    const all = membersOf(await reread(s.file, 1));
    expect(all).toHaveLength(4);
    expect(new Set(all.map((p) => / w \S+/u.exec(p.box)?.[0])).size).toBe(1);
    expect(new Set(all.map((p) => p.sizes)).size).toBe(1);
    const [text = 0, heading = 0] = (all[0]?.sizes ?? "").split(/[– ]/u).map(Number);
    expect(text).toBeGreaterThanOrEqual(12);
    expect(text).toBeLessThan(18);
    expect(heading).toBeGreaterThan(text);
    // Typed plain, its heading is bold as its neighbours' are.
    expect(all.at(-1)?.words).toEqual(["**Orpine**", "Turn it each day so that it dries through"]);
  });

  it("refuses a card whole where the row's words would fit at no size, and changes nothing", async () => {
    const long = "Turn it each day so that it dries through, and mark on the slate by the door which rack was turned, by whom and when, and what the wind did";
    const s = await typed("  **Orpine**", `    ${long}, with the count of the bunches that were left on each of the four racks`);
    expect(s.exit).toBe(1);
    expect(s.text).toContain("a row of 3 with 1 more is too narrow for its pieces' words, at 12 pt too");
    expect(s.text).toContain("Not saved: no line of the folder was written");
    expect(Buffer.from(readFileSync(s.file)).equals(Buffer.from(cards()))).toBe(true);
    expect(readFileSync(slidePath(s.file, 1), "utf8")).toContain(`  **Orpine**\n    ${long}`);
  });

  it("refuses a card whole with a line under it that is none of its paragraphs", async () => {
    const s = await typed("  **Orpine**", "    Turn it each day", "      By hand");
    expect(s.exit).toBe(1);
    expect(s.text).toContain("not written: a new member's paragraphs stand on the lines under its line");
    expect(Buffer.from(readFileSync(s.file)).equals(Buffer.from(cards()))).toBe(true);
  });
});
