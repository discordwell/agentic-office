// A wordless shape filled with a theme colour shows that colour's name on its line, `fill accent1`, and one filled
// by hand with the same colour its hex, so the line tells which follows the theme; a save of the shown line changes
// neither.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const arrow = (name: string, x: number, fill: { slot: string } | { rgb: string }): GPiece => ({
  kind: "shape",
  name,
  geom: "rightArrow",
  box: box(x, 5.0, 0.5, 0.5),
  fill,
});

const arrows = (): Uint8Array =>
  writePptx({
    title: "Toll arrows",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "1F5C8A",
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
            body: { paras: [{ runs: [{ text: "Tolls at the landing stage" }] }] },
          },
          arrow("Arrow 7", 1.0, { slot: "accent1" }),
          arrow("Arrow 8", 3.0, { rgb: "1F5C8A" }),
        ],
      },
    ],
    charts: [],
    media: [],
  });

it("names a theme fill by its theme colour and a hand-set one by its hex", async () => {
  const file = written("Toll arrows.pptx", arrows());
  expect((await ao("open", file)).exit).toBe(0);
  const lines = readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .filter((l) => / right arrow · /u.test(l))
    .map((l) => / · fill (\S+)$/u.exec(l)?.[1] ?? "");
  expect(lines).toEqual(["accent1", "1F5C8A"]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
