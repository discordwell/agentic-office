// A new line among a group's cards adds a card where the line stands, between two others as after the last: the cards
// past it move on, the row keeps its span, and what belongs to each card, its dot, number and line, comes with it.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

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

  it("brings the arrow after it", async () => {
    const s = await typedAfter("row · join arrow", { "Jars washed": ["  rounded rectangle", ...RINSE] });
    expect(s.exit, s.text).toBe(0);
    const [row, arrows] = [of(s.file, "rounded rectangle"), drawnLines(s.file)];
    expect(arrows).toHaveLength(3);
    for (const [k, a] of arrows.entries()) {
      expect(a.x).toBeGreaterThan((row[k]?.x ?? 0) + (row[k]?.w ?? 0));
      expect(a.x + a.w).toBeLessThan(row[k + 1]?.x ?? 0);
    }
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

  it("holds every word of a line that names no kind of piece, those before a colon too", async () => {
    const s = await typedAfter("row", { "Jars washed": ["  Rinse: Jars rinsed"] });
    expect(s.exit, s.text).toBe(0);
    expect(of(s.file, "rounded rectangle")[1]?.words.replaceAll("*", "")).toBe("Rinse: Jars rinsed");
  });

  it("is asked for its words, or for a line of its kind, where its line gives another", async () => {
    const bare = await typedAfter("row", { "Jars washed": ["  rounded rectangle"] });
    expect(bare.exit).toBe(1);
    expect(bare.text).toContain("write them after a colon, as `rounded rectangle: words`");
    const oval = await typedAfter("row", { "Jars washed": ["  oval: Jars rinsed"] });
    expect(oval.exit).toBe(1);
    expect(oval.text).toContain("write it under a member of its kind, or give the line its box");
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

  it("is one step where its dot and its number are typed too", async () => {
    const s = await typedAfter("timeline", {
      "Jars sealed": ["  text box", "    **Shelve**", "    Jars shelved"],
      ": **3**": ["  oval", "  text box: **4**"],
    });
    expect(s.exit, s.text).toBe(0);
    sound(s.file, [...WORDS.filter((w) => !w.includes("Rinse")), "/**Shelve**/Jars shelved"], ["1", "2", "3", "4"]);
  });

  it("is asked for its words where its dot alone is typed", async () => {
    const s = await typedAfter("timeline", { ": **1**": ["  oval"] });
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/each piece of this row has a text box at its side, \{[a-z0-9]+\} to \{[a-z0-9]+\}, and the new one is given none: write that one too/u);
  });
});

describe("a card typed between two whose headings stand in boxes of their own", () => {
  it("is asked for its heading, as the copy of another's would stand there", async () => {
    const s = await typedAfter("column", { ": Jars washed": ["  rounded rectangle: Jars rinsed"] });
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/has words in a piece of its own beside it, \{[a-z0-9]+\} "Wash", .* and the new one is given none/u);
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

  it("moves nothing for a number between the numbers of a scale", async () => {
    const s = await drawn(["10", "20", "30", "40"], "25");
    expect(s.exit).toBe(1);
    expect(s.text).toContain("numbers at equal steps, a scale, which one more between them would break");
  });

  it("pulls no column apart that is drawn across some of the row's steps", async () => {
    const s = await drawn(["tars", "arts", "rats", "star"], "nets");
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/is drawn across some of its steps and would be pulled apart/u);
  });
});
