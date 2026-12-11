// New pieces on a slide that already holds words or a table in its content area: they take the part of the area that
// holds no other piece's ink, from its top, and cover nothing; where they do not fit there, the save writes none of
// them, names the line with what to write instead, and keeps the block's lines as written. Expected values are the
// boxes the folder reads back and the lines as written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const PYTHON_PPTX = join(import.meta.dirname, "testing/python-pptx-notes.pptx");
/** Slide 4 of the python-pptx deck: "Next steps", its body placeholder holding "Decide by 19 February" at its top. */
const NEXT_STEPS = 4;

const boxOf = (line: string | undefined): readonly number[] =>
  (/ · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(line ?? "")?.slice(1) ?? []).map(Number);

const lineWith = (text: string, find: RegExp): string | undefined =>
  text.split("\n").find((l) => find.test(l));

/** A fault the save names of new pieces drawn over another piece, in its receipt or under a piece's line. */
const OVER = /Words drawn over or under another piece|⚑ in front of/u;

async function pythonPptx(): Promise<string> {
  const file = written("Deck.pptx", new Uint8Array(readFileSync(PYTHON_PPTX)));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

describe("new pieces on a slide whose body holds a line at its top", () => {
  it("go under the line, inside the content area, and cover nothing", async () => {
    const file = await pythonPptx();
    pieceAdded(
      file,
      NEXT_STEPS,
      [
        "pieces · row",
        "  - stat: £1,200",
        "    label: tablets",
        "  - stat: £300",
        "    label: training",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const text = readFileSync(slidePath(file, NEXT_STEPS), "utf8");
    const [, by = 0, , bh = 0] = boxOf(lineWith(text, /Decide by 19 February/u));
    const [, gy = 0, , gh = 0] = boxOf(lineWith(text, / group "Pieces"/u));
    expect({
      written: !/Not written/u.test(saved.text) && / group "Pieces"/u.test(text),
      over: OVER.test(saved.text) || OVER.test(text),
      belowTheLine: gy > by,
      inTheArea: gy + gh <= by + bh + 0.005,
    }).toEqual({ written: true, over: false, belowTheLine: true, inTheArea: true });
  });

  it("that do not fit under it are not written: the line is named with what to write, and the block kept", async () => {
    const file = await pythonPptx();
    const block = [
      "pieces · column",
      ...Array.from({ length: 12 }, (_, i) => [
        `  - heading: Step ${i + 1}`,
        "    text: Each cook checks the fridge and the hot hold every two hours and signs the tablet",
      ]).flat(),
    ];
    pieceAdded(file, NEXT_STEPS, block.join("\n"));
    const before = readFileSync(slidePath(file, NEXT_STEPS), "utf8").split("\n");
    const head = before.indexOf("pieces · column") + 1;
    const saved = await ao("save", file);
    const text = readFileSync(slidePath(file, NEXT_STEPS), "utf8");
    const named = new RegExp(
      `^- slides/\\S+ line ${head}: .*not written: .*free.*slide of their own`,
      "imu",
    );
    const kept = text.split("\n");
    const at = kept.indexOf("pieces · column");
    expect({
      named: named.test(saved.text),
      drawn: / group "Pieces"/u.test(text),
      over: OVER.test(saved.text),
      kept: kept.slice(at, at + block.length),
    }).toEqual({ named: true, drawn: false, over: false, kept: block });
  });
});

describe("new pieces on a new slide with a table", () => {
  it("go under the table, and cover nothing", async () => {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        '# slide · layout "Title and Content"',
        "title: Cards over a table",
        "content: pieces · row",
        "- stat: $137,700",
        "  label: first-year cost",
        "- stat: $170,000",
        "  label: savings a year",
        "table",
        "| Item | Cost |",
        "| Tablets | $40,000 |",
        "| Setup | $12,000 |",
        "",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const text = readFileSync(slidePath(file, 2), "utf8");
    const [, ty = 0, , th = 0] = boxOf(lineWith(text, / table 3 × 2 /u));
    const [, gy = 0] = boxOf(lineWith(text, / group "Pieces"/u));
    expect({
      written: !/Not written/u.test(saved.text) && / group "Pieces"/u.test(text),
      over: OVER.test(saved.text) || OVER.test(text),
      underTheTable: gy >= ty + th,
    }).toEqual({ written: true, over: false, underTheTable: true });
  });
});

describe("new pieces beside a tall column of words", () => {
  it("go in the column the words leave free, and cover nothing", async () => {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = Array.from(
      { length: 8 },
      (_, i) => `  Point ${i + 1}: every check is signed on the tablet`,
    );
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        '# slide · layout "Title Only"',
        "title: Beside the notes",
        "text box · x 8.00 y 1.85 w 4.70 h 4.70: What the cooks said",
        ...lines,
        "pieces · row",
        "  - stat: 2",
        "    label: plants",
        "  - stat: 3",
        "    label: chains",
        "",
      ].join("\n"),
    );
    const saved = await ao("save", file);
    const text = readFileSync(slidePath(file, 2), "utf8");
    const [tx = 0] = boxOf(lineWith(text, / text box · /u));
    const [gx = 0, , gw = 0] = boxOf(lineWith(text, / group "Pieces"/u));
    expect({
      written: !/Not written/u.test(saved.text) && / group "Pieces"/u.test(text),
      over: OVER.test(saved.text) || OVER.test(text),
      leftOfTheWords: gx + gw <= tx,
    }).toEqual({ written: true, over: false, leftOfTheWords: true });
  });
});
