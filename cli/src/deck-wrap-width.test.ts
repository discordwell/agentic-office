// A cell or line a save makes take two lines where its siblings take one is named with the width that shows it on one
// line, a table's widths or a box's w, and the ⚑ says the wrap may stay: it never asks for the words to be cut, and the
// receipt's last line does not call it still to answer. Where a table or box so wide would reach the slide's edge, the
// ⚑ says that instead of a width. A box a connector is joined to is offered one too, and its connector follows. A width
// is offered only where it clears the piece beside it; where that piece is in the way, shorter words are.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

/** A box to the right of the kit box, and a connector from the kit box to it. */
const joinedStore = (): GPiece[] => [
  {
    kind: "shape",
    name: "Store 4",
    geom: "roundRect",
    box: box(8, 4.5, 2.4, 1),
    body: { paras: [{ runs: [{ text: "Dry store", size: 18 }] }] },
  },
  { kind: "connector", name: "Link 5", box: box(4.9, 5, 3.1, 0), from: "Kit 3", to: "Store 4" },
];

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

it("says a table wide enough would reach the slide's edge, and that the cell may stay", async () => {
  const file = written("Vintrel edge.pptx", sailings(0.9, 11.5));
  await ao("open", file);
  const { said, now } = await rewritten(file, /\} on time \|$/u, (l) =>
    l.replace(/on time \|$/u, `${LONG_CELL}, and then by the later tide |`),
  );
  const flag = flagOf(said, LONG_CELL);
  expect({
    edge: flag.endsWith(
      `${COLUMN}: a table wide enough for one line reaches the slide's edge; it may stay as it is`,
    ),
    inFile: now.includes("a table wide enough for one line reaches the slide's edge"),
    cut: CUT.test(flag),
    toAnswer: lastLine(said).includes("still to answer"),
  }).toEqual({ edge: true, inFile: true, cut: false, toAnswer: false });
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

it("names the width for a box a connector is joined to, which follows it there", async () => {
  const file = written("Vintrel joined.pptx", sailings(0.9, 9, joinedStore()));
  await ao("open", file);
  const { said } = await rewritten(file, /\} Flask$/u, (l) => l.replace(/Flask$/u, LONG_LINE));
  const [, w = ""] = /: w (\d+\.\d\d) shows it on one line, or it may stay as it is$/u.exec(flagOf(said, LONG_LINE)) ?? [];
  expect(Number(w)).toBeGreaterThan(4);
  const after = await rewritten(file, /\{[a-z0-9]+\} text box · x 0\.90 y 4\.00 w 4\.00 /u, (l) =>
    l.replace(" w 4.00 ", ` w ${w} `),
  );
  expect(after.said).not.toContain("Not written");
  expect(after.said).toContain("1 arrow follows the pieces it joins");
  expect(after.now).toMatch(new RegExp(` right to \\{[a-z0-9]+\\} left · x ${(0.9 + Number(w)).toFixed(2)} `, "u"));
  expect([after.said, after.now].map((t) => t.includes("every other line in its box"))).toEqual([false, false]);
});

/** A text box of one short line, `x` inches from the left, beside the kit box. */
const locker = (x: number): GPiece => ({
  kind: "shape",
  name: "Locker 6",
  textBox: true,
  box: box(x, 4.2, 2.4, 1),
  body: { paras: [{ runs: [{ text: "Dry store", size: 18 }] }] },
});

it("offers no w that runs into the piece beside the box, and says shorter words show it on one line", async () => {
  const file = written("Vintrel locker.pptx", sailings(0.9, 9, [locker(5.1)]));
  await ao("open", file);
  const { said } = await rewritten(file, /\} Flask$/u, (l) => l.replace(/Flask$/u, LONG_LINE));
  const flag = flagOf(said, LONG_LINE);
  expect({
    beside: flag.endsWith(
      "every other line in its box takes one: a box wide enough for one line runs into the piece beside it: " +
        "shorter words show it on one line, or it may stay as it is",
    ),
    width: /\bw \d/u.test(flag),
    toAnswer: lastLine(said).includes("still to answer"),
  }).toEqual({ beside: true, width: false, toAnswer: false });
});

it("names a w that stops short of the piece beside the box, and writing it overlaps nothing", async () => {
  const file = written("Vintrel far locker.pptx", sailings(0.9, 9, [locker(10.4)]));
  await ao("open", file);
  const { said } = await rewritten(file, /\} Flask$/u, (l) => l.replace(/Flask$/u, LONG_LINE));
  const named = /takes one: w (\d+\.\d\d) shows it on one line, or it may stay as it is$/u.exec(
    flagOf(said, LONG_LINE),
  );
  const w = Number(named?.[1]);
  expect(0.9 + w).toBeLessThanOrEqual(10.4);
  const after = await rewritten(file, /\{[a-z0-9]+\} text box · x 0\.90 y 4\.00 w 4\.00 /u, (l) =>
    l.replace(" w 4.00 ", ` w ${w.toFixed(2)} `),
  );
  expect([after.said, after.now].map((t) => /overlapping|every other line in its box/u.test(t))).toEqual([
    false,
    false,
  ]);
});
