// The line to remember on a new deck's slide stands a quarter of an inch under its cards or dates, as it does under a
// table, and goes back to its layout's place when they go.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, content: string, layout = "Title and Content"): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\n${content}`;

describe("the line to remember under cards or dates", () => {
  const under = (file: string, n: number): number => {
    const { slide: s } = slideOf(file, n);
    const block = s.pieces.find((p) => p.kind === "group")?.box;
    const line = s.pieces.find((p) => p.placeholder?.idx === 2)?.box;
    return block === undefined || line === undefined ? Number.NaN : (line.y - block.y - block.h) / 914_400;
  };
  const FIGURE = `content: pieces · row
  - stat: 12
    text: cracked pots a week`;
  const DATES = `content: pieces · timeline
  - label: March
    heading: The vote
  - label: June
    heading: First firing`;

  it.each([
    ["a figure", FIGURE],
    ["dates", DATES],
  ])("stands a quarter of an inch under %s, with no ⚑", async (_, content) => {
    const { file, saved } = await newDeck(`${slide("The new kiln", content, "Content and Takeaway")}\ntakeaway: One vote is all it needs`);
    expect(under(file, 2)).toBeCloseTo(0.25, 1);
    expect(saved).not.toContain("its place");
  });

  it("goes back to its layout's place when they are deleted", async () => {
    const { file } = await newDeck(`${slide("The new kiln", FIGURE, "Content and Takeaway")}\ntakeaway: One vote is all it needs`);
    const path = slidePath(file, 2);
    const before = readFileSync(path, "utf8");
    const lines = before.split("\n");
    const from = lines.findIndex((l) => l.includes('group "Pieces"'));
    let to = from + 1;
    while (lines[to]?.startsWith("  ") === true) to++;
    lines.splice(from, to - from);
    writeFileSync(path, lines.join("\n"));
    await ao("save", file);
    const line = slideOf(file, 2).slide.pieces.find((p) => p.placeholder?.idx === 2);
    expect({ from: line?.boxFrom, y: Math.round((line?.box.y ?? 0) / 9144) / 100 }).toEqual({ from: "layout", y: 5.65 });
  });
});
