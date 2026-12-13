// New lines keep the deck's line length: a paragraph a save adds or rewrites that takes more lines than any other in
// its box, where every other takes one, gets a ⚑ under its piece, and so does a table cell that takes more lines than
// any other in its column; a short new line, or one among siblings that wrap already, gets none.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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
            "Rota gaps",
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
    const { now, receipt } = await saved(after("Rota gaps", LONG));
    expect({
      slide:
        now.includes(`⚑ "${LONG}" takes`) && now.includes("every other line in its box takes one"),
      receipt:
        /New ⚑ on the slides this save changed:[\s\S]*every other line in its box takes one/u.test(
          receipt,
        ),
    }).toEqual({ slide: true, receipt: true });
  });

  it("is not named where it takes one line too, or where a sibling wraps already", async () => {
    const short = await saved(after("Rota gaps", "Ferry fares up"));
    const among = await saved(after("Parking is tight", LONG));
    expect([short.now, among.now].map((t) => t.includes("every other line in its box"))).toEqual([
      false,
      false,
    ]);
  });
});

describe("a rewritten cell longer than every other cell of its column", () => {
  it("is named with a ⚑ under its table", async () => {
    const { now } = await saved((ls) =>
      ls.map((l) =>
        l.includes(" Quay |")
          ? l.replace(" Quay |", " Quay, shared with the ferry company until the spring |")
          : l,
      ),
    );
    expect(now).toMatch(
      /⚑ cell \{[a-z0-9]+\} "Quay, shared with the ferry company until the spring" takes \d lines where every other cell of its column takes one/u,
    );
  });
});
