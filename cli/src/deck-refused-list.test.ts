// Lines of a slide that no new line may be, many in one save: those with a form no slide takes are one entry that names
// each, those with facts their piece does not take another, and one list says what a new line may be. Every line of
// that list is one a save writes.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const LIST = "A new line of a slide starts at the left edge as one of these";

async function opened(): Promise<string> {
  const file = written(
    "Sluice.pptx",
    smallDeck("Sluice", [{ layout: "Title Only", pieces: [titleOf("How the sluice works"), boxOf("Gate", 2, "The gate"), boxOf("Weir", 3, "The weir")] }]),
  );
  await ao("open", file);
  return file;
}

const at = (y: number): string => `x 9.00 y ${y}.00 w 2.00 h 0.50`;
const WRONG = [
  `widget · ${at(1)}: Gate`,
  `gizmo · ${at(2)}: Weir`,
  `widget · ${at(3)}: Leat`,
  `text box · ${at(4)} · glow · shadow: Race`,
  `text box · ${at(5)} · neon: Pond`,
].join("\n");

it.each(["a slide that stands", "a new slide"])("names the lines %s does not take once a cause, and once what a new line may be", async (where) => {
  const file = await opened();
  if (where === "a new slide") writeFileSync(join(dirname(slidePath(file, 1)), "02.md"), `# slide · layout "Title Only"\ntitle: The race\n${WRONG}\n`);
  else pieceAdded(file, 1, WRONG);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  const entries = text.split("\n").filter((l) => l.includes("not written: "));
  expect(entries).toEqual([
    expect.stringMatching(/ lines \d+, \d+ and \d+: not written: "widget" and "gizmo" are no forms a slide takes here$/u),
    expect.stringMatching(/ lines \d+ and \d+: not written: "glow", "shadow" and "neon" are no facts a new text box takes$/u),
  ]);
  expect(text.split(LIST)).toHaveLength(2);
});

it("lists forms that a save writes as they stand", async () => {
  const file = await opened();
  writeFileSync(join(dirname(file), "photo.png"), framedSquarePng(80, 20, 60));
  pieceAdded(file, 1, `widget · ${at(1)}: Gate\ngizmo · ${at(2)}: Paddle`);
  const lines = (await ao("save", file)).text.split("\n");
  const from = lines.findIndex((l) => l.startsWith(LIST)) + 1;
  const list = lines.slice(from, lines.findIndex((l, k) => k > from && !l.startsWith("  "))).map((l) => l.slice(2));
  const ends = (readFileSync(slidePath(file, 1), "utf8").match(/^\{[a-z0-9]+\}(?= text box)/gmu) ?? []) as string[];
  expect(list.length).toBeGreaterThan(8);
  const forms = list.join("\n").replace("{a1b2c3}", ends[0] ?? "").replace("{d4e5f6}", ends[1] ?? "");
  writeFileSync(slidePath(file, 1), readFileSync(slidePath(file, 1), "utf8").replace(/^widget .*\ngizmo .*$/mu, forms));
  const said = await ao("save", file);
  expect(said.text).not.toMatch(/not written|Not written/u);
  expect(said.text).toMatch(/^Saved Sluice\.pptx: \d+ changes written\./u);
});
