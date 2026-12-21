// Words that run a little past a box a viewer does not see, onto no other piece and still on the slide, are no ⚑ on a
// deck as it was opened: nothing there looks wrong. Words that run onto another piece are, and so are words a save
// made run farther past their box; a save that changes the words and leaves them running as far names none.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LINES = ["Stage three of the eastern locks", "Read by the towpath board", "Second reading"];

const words = (name: string, y: number, paras: readonly string[]): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(0.9, y, 6, 0.5),
  body: { paras: paras.map((text) => ({ runs: [{ text, size: 18 }] })), autofit: "none" },
});

/** One slide: three lines in a box one line tall, over empty slide, and the same over a caption below it. */
const towpath = (): Uint8Array =>
  writePptx({
    title: "Towpath",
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
            body: { paras: [{ runs: [{ text: "Lockside reading" }] }] },
          },
          words("Open 2", 2.0, LINES),
          words("Crowded 3", 4.2, LINES.map((l) => `${l}, again`)),
          words("Caption 4", 4.8, ["Sluicegate figures follow"]),
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** The ⚑ overflow lines of the piece whose first paragraph is `first`. */
const overflowsUnder = (text: string, first: string): string[] => {
  const blocks = text.split(/\n(?=\{)/u);
  const block = blocks.find((b) => b.split("\n").some((l) => l.endsWith(`} ${first}`))) ?? "";
  return block.split("\n").filter((l) => l.includes("⚑ overflows") || l.includes("⚑ may overflow"));
};

it("names no overflow on a deck as opened where the words run past their box onto nothing", async () => {
  const file = written("Towpath.pptx", towpath());
  await ao("open", file);
  const text = readFileSync(slidePath(file, 1), "utf8");
  expect({
    open: overflowsUnder(text, LINES[0] ?? "").length,
    crowded: overflowsUnder(text, "Stage three of the eastern locks, again").length,
  }).toEqual({ open: 0, crowded: 1 });
});

it("names the overflow a save made longer, onto nothing too", async () => {
  const file = written("Towpath.pptx", towpath());
  await ao("open", file);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  expect(text).toContain("} Second reading\n");
  const longer = "Second reading, with the harbour figures and the count of barges through each of the gates";
  writeFileSync(path, text.replace("} Second reading\n", `} ${longer}\n`));
  await ao("save", file);
  expect(overflowsUnder(readFileSync(path, "utf8"), LINES[0] ?? "").length).toBe(1);
});

it("names no overflow at a save that changes the words and leaves them running as far as at ao open", async () => {
  const file = written("Towpath.pptx", towpath());
  await ao("open", file);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  writeFileSync(path, text.replace("} Second reading\n", "} Second reading, with figures\n"));
  const s = await ao("save", file);
  expect(s.text).toContain("1 change written");
  expect(overflowsUnder(readFileSync(path, "utf8"), LINES[0] ?? "").length).toBe(0);
});
