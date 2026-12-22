// A slide or a layout that hides its master's pieces says so where the folder names it, once the master has some.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckOf, pointSlide } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const read = (file: string, name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");
const onMasters = (file: string, text: string): void =>
  writeFileSync(join(`${file}.ao`, "master.md"), read(file, "master.md").replace(/^## /mu, () => `${text}\n\n## `));

test("a slide and its layout say they hide the master's pieces once it has some, and a save sends nothing for it", async () => {
  const made = await deckOf("depot.pptx", [pointSlide("Van routes"), pointSlide("Depot hours")]);
  const file = written(
    "depot hidden.pptx",
    partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => d.slides.slice(0, 1).map((s) => s.layout),
      (xml) => xml.replace(/<p:sldLayout /u, '<p:sldLayout showMasterSp="0" '),
    ),
  );
  await ao("open", file);
  writeFileSync(join(dirname(file), "logo.png"), framedSquarePng(40, 4, 35));
  const head = (n: number): string => readFileSync(slidePath(file, n), "utf8").split("\n")[0] ?? "";
  expect(head(1)).not.toContain("hides");
  onMasters(file, "picture · x 10.40 y 6.80 w 0.50 h 0.50: logo.png\n  alt: Depot logo");
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  expect(head(1)).toMatch(/ · hides the master's pieces$/u);
  expect(head(2)).not.toContain("hides");
  expect(read(file, "theme.md").match(/^- .* · hides the master's pieces$/gmu)).toHaveLength(1);
  // A copy of that slide brings the words with it, which ask nothing.
  writeFileSync(join(`${file}.ao`, "slides", "03a.md"), readFileSync(slidePath(file, 1), "utf8"));
  const copied = await ao("save", file);
  expect(copied).toMatchObject({ exit: 0 });
  expect(copied.text).not.toContain("hides the master's pieces\"");
});
