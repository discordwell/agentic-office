// A new piece's own facts, a chart's series colour and a text box's size, are written in the save that makes it on a
// slide whose anchor is all digits, as about one slide in a thousand is given: such an anchor is no slide's number.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { versionAt } from "@agentic-office/host/door";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** An anchor of six digits whose last, the check character, is a digit too. */
const DIGITS = "602070";

/** A new deck whose one slide's placeholders hold words, so a text box may go beside them, opened with its slide's anchor `DIGITS`. */
async function digitSlide(): Promise<string> {
  const file = written("Stoneware.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const words = ["stoneware fair", "the kiln yard", "firings from nine"];
  for (const [i, label] of ["kicker", "title", "subtitle"].entries())
    edit(file, 1, new RegExp(`^\\{[a-z0-9]+\\} ${label} .*: $`, "u"), (l) => `${l}${words[i]}`);
  await ao("save", file);
  // The map the save kept for the file's bytes outside the folder, which an open of a copy of them lays out from.
  const kept = join(tmpdir(), "ao-anchors", `${versionAt(file)}.json`);
  const slide = /^\d+-([a-z0-9]+)\.md$/u.exec(basename(slidePath(file, 1)))?.[1] ?? "";
  writeFileSync(kept, readFileSync(kept, "utf8").replaceAll(`"${slide}"`, `"${DIGITS}"`));
  const copy = copied(file, "Stoneware.pptx");
  await ao("open", copy);
  return copy;
}

it("writes a new chart's series colour and a new text box's size on a slide whose anchor is all digits", async () => {
  const file = await digitSlide();
  pieceAdded(
    file,
    1,
    [
      "chart column · x 8.80 y 1.40 w 4.00 h 3.00",
      "  title: Firings by week",
      "  categories: first · second · third",
      '  series "Firings": 4 · 7 · 5 · colour 2E7D32',
      "text box · x 0.90 y 6.20 w 7.88 h 0.50 · text 12 pt: glaze tests at four.",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const lines = saved.text.split("\n");
  expect({
    slide: basename(slidePath(file, 1)),
    colour: lines.filter((l) => l.includes(" coloured ")),
    size: lines.filter((l) => l.includes(" set to 12 pt")),
  }).toEqual({
    slide: `01-${DIGITS}.md`,
    colour: [expect.stringMatching(/: \{[a-z0-9]+\} series "Firings" coloured 2E7D32$/u) as unknown],
    size: [expect.stringMatching(/: its text set to 12 pt$/u) as unknown],
  });
});
