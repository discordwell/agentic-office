// A line that wraps where the ones beside it do not, or leaves a word alone, is named with the width that mends it,
// and none that stood so.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a cell or a line on two lines", () => {
  const COLUMN = "every other cell of its column takes one";

  const LONG_CELL = "on time unless the swell runs past the outer buoys";

  const LONG_LINE = "Flask of tea and a dry jumper in a sealed bag";

  /** Words that ask for words to be cut, which no such ⚑ holds. */
  const CUT = /shorten|fewer words|cut |never the deck's|match their length|in the notes/u;

  /** A quarter inch inside the right edge of the 13.33 in slide, in inches. */
  const INSIDE = 13.333 - 0.25;

  /**
   * One slide: a table at `x`, `w` in inches wide, of two even columns, each cell on one line, a box of four short lines,
   * and `more` pieces after them.
   */
  const sailings = (x: number, w: number, more: readonly GPiece[] = []): Uint8Array =>
    writePptx({
      title: "Vintrel sailings",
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
              body: { paras: [{ runs: [{ text: "Vintrel sailings" }] }] },
            },
            {
              kind: "table",
              name: "Table 2",
              box: box(x, 1.7, w, 1.2),
              rows: [
                ["Vintrel", "Fridays"],
                ["Ospery", "on time"],
                ["Wexcombe", "on time"],
              ],
            },
            kit(),
            ...more,
          ],
        },
      ],
      charts: [],
      media: [],
    });

  const kit = (): GPiece => ({
    kind: "shape",
    name: "Kit 3",
    textBox: true,
    box: box(0.9, 4.0, 4, 2),
    body: {
      paras: ["Gaiters", "Flask", "Bivvy", "Pemmican"].map((text) => ({
        runs: [{ text, size: 18 }],
      })),
    },
  });

  /** The deck opened and the first line holding `words` rewritten by `to`, saved: the receipt and the slide's file. */
  async function rewritten(
    file: string,
    words: RegExp,
    to: (line: string) => string,
  ): Promise<{ said: string; now: string }> {
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const i = lines.findIndex((l) => words.test(l));
    expect(i).toBeGreaterThan(-1);
    lines[i] = to(lines[i] ?? "");
    writeFileSync(path, lines.join("\n"));
    const said = (await ao("save", file)).text;
    return { said, now: readFileSync(path, "utf8") };
  }

  /** The receipt's ⚑ line that names `words`, or "". */
  const flagOf = (said: string, words: string): string =>
    said.split("\n").find((l) => l.includes("⚑") && l.includes(words)) ?? "";

  const lastLine = (said: string): string =>
    said.split("\n").find((l) => l.startsWith("No ") && l.includes("since ao open")) ?? "";

  it("names the table's widths that show a two-line cell on one line, and that it may stay", async () => {
    const file = written("Vintrel sailings.pptx", sailings(0.9, 9));
    await ao("open", file);
    const { said } = await rewritten(file, /\} on time \|$/u, (l) =>
      l.replace(/on time \|$/u, `${LONG_CELL} |`),
    );
    const flag = flagOf(said, LONG_CELL);
    const named = /: widths 4\.50, (\d+\.\d\d) in shows it on one line, or it may stay as it is$/u.exec(
      flag,
    );
    expect({
      head: flag.includes(`"${LONG_CELL}" takes 2 lines where ${COLUMN}`),
      width: named !== null,
      cut: CUT.test(flag),
      toAnswer: lastLine(said).includes("still to answer"),
    }).toEqual({ head: true, width: true, cut: false, toAnswer: false });
    const wider = Number(named?.[1]);
    expect(wider).toBeGreaterThan(4.5);
    expect(0.9 + 4.5 + wider).toBeLessThanOrEqual(INSIDE);
    // The width named is one the save then lays the cell on one line at.
    const after = await rewritten(file, / · widths 4\.50, 4\.50 in/u, (l) =>
      l.replace("widths 4.50, 4.50 in", `widths 4.50, ${wider.toFixed(2)} in`),
    );
    expect({
      set: after.said.includes(`columns set to 4.50, ${wider.toFixed(2)} in`),
      flagged: [after.said, after.now].map((t) => t.includes(COLUMN)),
    }).toEqual({ set: true, flagged: [false, false] });
  });

  it("names the box's w that shows a two-line line on one line, and that it may stay", async () => {
    const file = written("Vintrel kit.pptx", sailings(0.9, 9));
    await ao("open", file);
    const { said } = await rewritten(file, /\} Flask$/u, (l) => l.replace(/Flask$/u, LONG_LINE));
    const flag = flagOf(said, LONG_LINE);
    const named =
      /every other line in its box takes one: w (\d+\.\d\d) shows it on one line, or it may stay as it is$/u.exec(
        flag,
      );
    expect({
      width: named !== null,
      cut: CUT.test(flag),
      toAnswer: lastLine(said).includes("still to answer"),
    }).toEqual({ width: true, cut: false, toAnswer: false });
    const w = Number(named?.[1]);
    expect(w).toBeGreaterThan(4);
    const after = await rewritten(file, /\{[a-z0-9]+\} text box · x 0\.90 y 4\.00 w 4\.00 /u, (l) =>
      l.replace(" w 4.00 ", ` w ${w.toFixed(2)} `),
    );
    expect([after.said, after.now].map((t) => t.includes("every other line in its box"))).toEqual([
      false,
      false,
    ]);
  });

  /** A text box of one short line, `x` inches from the left, beside the kit box. */
  const locker = (x: number): GPiece => ({
    kind: "shape",
    name: "Locker 6",
    textBox: true,
    box: box(x, 4.2, 2.4, 1),
    body: { paras: [{ runs: [{ text: "Dry store", size: 18 }] }] },
  });

  it("offers no w that runs into the piece beside the box, and says it may stay as it is", async () => {
    const file = written("Vintrel locker.pptx", sailings(0.9, 9, [locker(5.1)]));
    await ao("open", file);
    const { said } = await rewritten(file, /\} Flask$/u, (l) => l.replace(/Flask$/u, LONG_LINE));
    const flag = flagOf(said, LONG_LINE);
    expect({
      beside: flag.endsWith(
        "every other line in its box takes one: a box wide enough for one line runs into the piece beside it; it may stay as it is",
      ),
      width: /\bw \d/u.test(flag),
      toAnswer: lastLine(said).includes("still to answer"),
    }).toEqual({ beside: true, width: false, toAnswer: false });
  });
});

describe("a cell that wrapped before", () => {
  const HEAD = "Average load carried per barge (furlongs)";

  /** One slide: a table of barge runs whose last header cell takes two lines in its narrow column. */
  const runs = (): Uint8Array =>
    writePptx({
      title: "Barge runs",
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
              body: { paras: [{ runs: [{ text: "The barge runs" }] }] },
            },
            {
              kind: "table",
              name: "Table 2",
              box: box(0.9, 1.7, 9.0, 2.0),
              rows: [
                ["Run", "Barges", HEAD],
                ["Run 3", "3", "193.1"],
                ["Run 7", "4", "225.3"],
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  it("names no ⚑ for a cell that took two lines before a save changed one of its words", async () => {
    const file = written("Barge runs.pptx", runs());
    await ao("open", file);
    const path = slidePath(file, 1);
    const opened = readFileSync(path, "utf8");
    expect(opened).toContain(HEAD);
    writeFileSync(path, opened.replace(HEAD, HEAD.replace("furlongs", "chains")));
    const s = await ao("save", file);
    const now = readFileSync(path, "utf8");
    expect({
      edited: now.includes("(chains)"),
      table: /\{[a-z0-9]+\} table 3 × 3 · x 0\.90 y 1\.70 w 9\.00 h \d/u.test(now),
      flags: [s.text, now].map((t) => t.includes("every other cell of its column takes one")),
    }).toEqual({ edited: true, table: true, flags: [false, false] });
  });
});

describe("a paragraph longer than the deck's others", () => {
  const lines = (name: string, y: number, paras: readonly string[]): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(0.6, y, 5, 2.4),
    body: { paras: paras.map((text) => ({ runs: [{ text, size: 18 }] })) },
  });

  /**
   * One slide: four short risks a line each, a box whose first line already wraps, and a table of three depots and their
   * vans, each cell one line.
   */
  const depots = (): Uint8Array =>
    writePptx({
      title: "Depots",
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
              body: { paras: [{ runs: [{ text: "Risks" }] }] },
            },
            lines("Risks 2", 1.8, [
              "Fuel costs rise",
              "Spare vans short",
              "Depot lease ends",
              "Shift gaps",
            ]),
            lines("Notes 3", 4.6, [
              "The north depot runs two shifts every weekday and one shift on most weekends",
              "Parking is tight",
            ]),
            {
              kind: "table",
              name: "Table 4",
              box: box(6.4, 1.8, 6, 2),
              rows: [
                ["Depot", "Vans"],
                ["North", "12"],
                ["Quay", "7"],
              ],
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The slide file with `edit` applied to its lines, saved; the slide file after and the receipt. */
  async function saved(
    edit: (lines: string[]) => string[],
  ): Promise<{ now: string; receipt: string }> {
    const file = written("Depots.pptx", depots());
    await ao("open", file);
    const path = slidePath(file, 1);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
    const receipt = (await ao("save", file)).text;
    return { now: readFileSync(path, "utf8"), receipt };
  }

  /** A line written under the line holding `words`, at its indent. */
  const after =
    (words: string, line: string) =>
    (ls: string[]): string[] =>
      ls.flatMap((l) => (l.includes(words) ? [l, `${/^ */u.exec(l)?.[0] ?? ""}${line}`] : [l]));

  const LONG = "Two drivers retire in the spring and their routes need cover before the summer peak";

  describe("a new paragraph longer than every other line of its box", () => {
    it("is named with a ⚑ under its piece and in the receipt", async () => {
      const { now, receipt } = await saved(after("Shift gaps", LONG));
      expect({
        slide:
          now.includes(`⚑ "${LONG}" takes`) && now.includes("every other line in its box takes one"),
        receipt:
          /New ⚑ on the slides this save changed:[\s\S]*every other line in its box takes one/u.test(
            receipt,
          ),
      }).toEqual({ slide: true, receipt: true });
    });
  });
});

describe("a short last line of a new slide", () => {
  const flags = (file: string, n: number): string[] =>
    readFileSync(slidePath(file, n), "utf8").split("\n").filter((l) => l.includes("⚑"));

  const words = (n: number): string => Array.from({ length: n }, (_, i) => ["kiln", "glaze", "cone", "shelf"][i % 4]).join(" ");

  describe("a new deck whose texts end on short last lines", () => {
    it("flags no bullet and no takeaway for it, whatever its length", async () => {
      // One of these lengths ends on a word alone, whichever fonts measure them.
      const lists = [0, 1, 2].map((k) =>
        [
          '# slide · layout "Content and Takeaway"',
          "title: What the kiln room needs",
          "content:",
          ...[18, 21, 24, 27].map((n) => `  • ${words(n + k)}`),
          `takeaway: ${words(20 + k)}`,
        ].join("\n"),
      );
      const { file, saved } = await newDeck(...lists);
      expect({
        flags: [2, 3, 4].flatMap((n) => flags(file, n)).filter((l) => /last line|takes \d lines/u.test(l)),
        said: /last line/u.test(saved),
      }).toEqual({ flags: [], said: false });
    });
  });
});
