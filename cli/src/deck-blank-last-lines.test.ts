// Empty lines after a box's last words draw nothing: a box whose words fit has no ⚑ for them, its line says that they
// run past its foot, and what is drawn under it is not said to be under its words. In a box that holds its text at its
// middle they push the words out: its ⚑ says to delete them, which, done, takes the ⚑ away.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const WORDS = ["Lane hours held", "Two new coaches"];
type At = { readonly x: number; readonly y: number; readonly w: number; readonly h: number };
type Body = Extract<GPiece, { kind: "shape" }>["body"];

/**
 * A text box 2 in high, 3 in down, of two lines of 20 pt, 0.7 in together, and `blank` empty ones after them; a caption
 * where the lines that run out of the box are: under it, or above it where its text is held at its middle.
 */
const deck = (blank: number, anchor: "t" | "ctr", words: readonly string[]): Uint8Array => {
  const textBox = (name: string, at: At, body: Body): GPiece => ({
    kind: "shape",
    name,
    textBox: true,
    box: box(at.x, at.y, at.w, at.h),
    ...(body === undefined ? {} : { body }),
  });
  return writePptx({
    title: "Season report",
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
      major: "Calibri",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Blank",
        pieces: [
          textBox("Notes", { x: 0.9, y: 3, w: 6, h: 2 }, {
            anchor,
            paras: [
              ...words.map((text) => ({ runs: [{ text, size: 20 }] })),
              ...Array.from({ length: blank }, () => ({ runs: [] })),
            ],
          }),
          textBox("Caption", { x: 0.9, y: anchor === "t" ? 5.2 : 2.3, w: 6, h: 0.6 }, {
            paras: [{ runs: [{ text: "Counted in spring", size: 20 }] }],
          }),
        ],
      },
    ],
    charts: [],
    media: [],
  });
};

/** The box's line and the ⚑ lines of its overflow and of what is drawn over what, as ao open lays the slide out. */
async function opened(bytes: Uint8Array): Promise<{ file: string; line: string; flags: string[] }> {
  const file = written("Season report.pptx", bytes);
  const open = await ao("open", file);
  expect(open.exit, open.text).toBe(0);
  return { file, ...shown(file) };
}

function shown(file: string): { line: string; flags: string[] } {
  const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
  return {
    line: lines.find((l) => /^\{[a-z0-9]+\} .* y 3\.00 /u.test(l)) ?? "",
    flags: lines.filter((l) => /⚑ (?:overflows|may overflow|in front of|behind)/u.test(l)),
  };
}

describe("empty lines after the last words of a box that starts its text at its top", () => {
  it("are no overflow and cover nothing; the box's line says how many and how far they run", async () => {
    const { line, flags } = await opened(deck(9, "t", WORDS));
    expect(flags).toEqual([]);
    expect(line).toMatch(/ · fits, its 9 empty last lines run \d\.\d\d in past its box/u);
  });

  it("are left unsaid where they stay inside the box, whose free room is counted from the words", async () => {
    const none = await opened(deck(0, "t", WORDS));
    const two = await opened(deck(2, "t", WORDS));
    const free = (l: string): string | undefined => / · fits, (\d\.\d\d in free)/u.exec(l)?.[1];
    expect(free(two.line)).toBeDefined();
    expect(free(two.line)).toBe(free(none.line));
  });

  it("leave the overflow of words that do not fit", async () => {
    const { flags } = await opened(deck(3, "t", [...WORDS, ...WORDS, ...WORDS, ...WORDS]));
    expect(flags.join("\n")).toMatch(/⚑ overflows by /u);
  });
});

describe("empty lines after the last words of a box that holds its text at its middle", () => {
  it("push the words out: the ⚑ says to delete them, and with them deleted it is gone", async () => {
    const { file, flags } = await opened(deck(9, "ctr", WORDS));
    expect(flags.join("\n")).toMatch(
      /⚑ overflows by .*: delete its 9 empty last lines to keep its words inside$/mu,
    );
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace(/^ {2}\{[a-z0-9]+\} *\n/gmu, ""));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file).flags).toEqual([]);
  });
});
