// A stat box narrowed by a save so that its figure's unit drops to a line of its own, "19.6" over "km", gets a ⚑
// naming the split and the width that keeps the pair on one line, among the ⚑ still to answer; at the width that
// holds them together it gets none.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("flags a figure its narrowed box breaks from its unit, with the width that joins them", async () => {
  const file = written("Brindlemere figures.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title Only"',
      "title: Brindlemere figures",
      "text box · x 0.60 y 2.20 w 2.60 h 2.40 · text 40 pt: **19.6 km**",
      "",
    ].join("\n"),
  );
  const first = (await ao("save", file)).text;
  expect(first).not.toContain("from its unit");
  edit(file, 2, /19\.6 km/u, (l) => l.replace("w 2.60", "w 1.70"));
  const second = (await ao("save", file)).text;
  const flag = second.split("\n").find((l) => l.includes("from its unit")) ?? "";
  expect(flag).toMatch(
    /⚑ "19\.6 km" breaks "19\.6" from its unit "km" onto the next line: w \d\.\d\d keeps them on one line$/u,
  );
  expect(second).toContain("each new ⚑ listed above is still to answer");
});
