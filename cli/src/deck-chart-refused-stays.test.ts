// The lines of a chart's categories and series that a save does not write stay as they were typed, so the line named is
// there to be mended, and what was typed beside it is written with it by the next save.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a column chart with these lists. */
async function oars(...lists: readonly string[]): Promise<string> {
  const file = written("Oars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = ['# slide · layout "Title and Content"', "title: Oars by month", "content: chart column", ...lists];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}
const POINTS = /^ {2}(?:categories|series "[^"]*"): .*$/gmu;
const pointsIn = (file: string): string[] => (readFileSync(slidePath(file, 2), "utf8").match(POINTS) ?? []).map((l) => l.replace(/ · colour .*/u, ""));

/** The chart's lists typed anew, whole; then a save. */
async function typed(file: string, lists: readonly string[]) {
  let k = 0;
  const text = readFileSync(slidePath(file, 2), "utf8").replace(POINTS, () => (k++ === 0 ? lists.join("\n") : "\u0000"));
  writeFileSync(slidePath(file, 2), text.replaceAll("\u0000\n", ""));
  return ao("save", file);
}

describe("a chart's lines not written", () => {
  const OARS = ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Rowlocks": 3 · 5'];
  it.each([
    [
      "a category with a value in one series alone",
      ["  categories: May · June · July", '  series "Oars": 12 · 14 · 17', '  series "Rowlocks": 3 · 5'],
      ["  categories: May · June · July", '  series "Oars": 12 · 14 · 17', '  series "Rowlocks": 3 · 5 · 6'],
    ],
    [
      "a series under another name with a value too many",
      ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Thole pins": 3 · 5 · 6'],
      ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Thole pins": 3 · 6'],
    ],
    [
      "a series more with a value too few",
      ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Rowlocks": 4 · 5', '  series "Thole pins": 3'],
      ["  categories: May · June", '  series "Oars": 12 · 14', '  series "Rowlocks": 4 · 5', '  series "Thole pins": 3 · 1'],
    ],
  ])("stay as typed, %s, and are written once mended", async (_, wrong, right) => {
    const file = await oars(...OARS);
    const s = await typed(file, wrong);
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/expected one value per category/u);
    expect(pointsIn(file)).toEqual(wrong);
    const mended = await typed(file, right);
    expect(mended.exit, mended.text).toBe(0);
    expect(pointsIn(file)).toEqual(right);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("stay as typed beside a series deleted with them, whose line is back", async () => {
    const file = await oars(...OARS);
    const s = await typed(file, ["  categories: May · June · July", '  series "Oars": 12 · 14']);
    expect(s.exit, s.text).toBe(1);
    expect(pointsIn(file)).toEqual(["  categories: May · June · July", '  series "Oars": 12 · 14', '  series "Rowlocks": 3 · 5']);
  });

  it("stay as typed in the file of a long chart's points", async () => {
    const months = Array.from({ length: 40 }, (_, i) => `W${i + 1}`);
    const file = await oars(`  categories: ${months.join(" · ")}`, `  series "Oars": ${months.map((_m, i) => i + 3).join(" · ")}`, `  series "Rowlocks": ${months.map((_m, i) => i + 1).join(" · ")}`);
    const path = join(`${file}.ao`, "charts", readdirSync(join(`${file}.ao`, "charts"))[0] ?? "");
    const text = readFileSync(path, "utf8");
    const now = text.replace(/^(\| W7 \|.*\| )\d+ \|$/mu, "$1many |").replace("| W9 | 11 |", "| W9 | 12 |");
    expect(now).toMatch(/^\| W7 \| 9 \| many \|$/mu);
    expect(now).toContain("| W9 | 12 |");
    writeFileSync(path, now);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(1);
    expect(readFileSync(path, "utf8")).toBe(now);
  });
});
