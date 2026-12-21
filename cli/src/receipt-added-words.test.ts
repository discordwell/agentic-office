// A save's receipt line of words added to a line, at its end, its start or in its middle: the words with the nearest
// word they stand beside, never an empty quote nor the same words twice; an empty cell has no word beside them, so its
// line says added.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { aoMade, SAVES } from "./testing/lists.ts";

afterEach(removeCopies);

/** The receipt's line of the one change that makes `from` `to` in a document of one line, `from`. */
async function said(from: string, to: string, flags: readonly string[]): Promise<string> {
  const file = await aoMade("log.docx", ["# Gate log", from]);
  editBody(file, (ls) => ls.map((l) => l.replace(from, to)));
  const saved = await runAo(["save", ...flags, file], {});
  expect(saved.exit, saved.text).toBe(0);
  return /^- body\.md line \d+ under "Gate log": (.*)$/mu.exec(saved.text)?.[1] ?? saved.text;
}

describe.each(SAVES)("words added to a line, $how", ({ flags }) => {
  it.each([
    {
      where: "a sentence at its end",
      from: "The east gate was rehung in April.",
      to: "The east gate was rehung in April. It was painted in May.",
      line: '"April" → "April. It was painted in May"',
    },
    {
      where: "a sentence at its end, after a bracket",
      from: "The east gate was rehung (twice).",
      to: "The east gate was rehung (twice). It was painted in May.",
      line: '"(twice)" → "(twice). It was painted in May"',
    },
    {
      where: "a sentence at its start, before a quote",
      from: "“Mind the step” is on it.",
      to: "It was painted. “Mind the step” is on it.",
      line: '"Mind" → "It was painted. “Mind"',
    },
    {
      where: "a sentence at its start",
      from: "The east gate was rehung.",
      to: "It was painted. The east gate was rehung.",
      line: '"The" → "It was painted. The"',
    },
    {
      where: "words in its middle",
      from: "The east gate was rehung.",
      to: "The east gate and its post was rehung.",
      line: '"gate was" → "gate and its post was"',
    },
    {
      where: "words in its middle, after a comma",
      from: "Paint, brushes and tins.",
      to: "Paint, in the loft, brushes and tins.",
      line: '"Paint, brushes" → "Paint, in the loft, brushes"',
    },
  ])("names the word they stand beside: $where", async ({ from, to, line }) => {
    expect(await said(from, to, flags)).toBe(line);
  });

  it("shows a mark added or taken off at a line's end", async () => {
    expect(await said("The pump is off", "The pump is off.", flags)).toBe('"off" → "off."');
    expect(await said("The pump is off.", "The pump is off", flags)).toBe('"off." → "off"');
  });

  it("says added of a cell that was empty", async () => {
    const file = await aoMade("log.docx", ["# Gate log", "| Gate | Colour |", "| East |  |"]);
    editBody(file, (ls) => ls.map((l) => l.replace(/\| East \| *\|/u, "| East | Teal |")));
    const saved = await runAo(["save", ...flags, file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toMatch(/^- body\.md line \d+: added "Teal"$/mu);
  });
});
