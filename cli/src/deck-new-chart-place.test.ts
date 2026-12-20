// A new slide's chart written in its content placeholder's line with a box of its own is made in that box, and the
// slide keeps no empty content placeholder beside it, as a new table so written keeps none.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("makes a boxed chart on a new slide and leaves no empty placeholder", async () => {
  const file = written("Lighter loads.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Lighter loads by landing",
      "content: chart column · x 0.92 y 2.00 w 7.00 h 4.00",
      "  title: Tonnes landed",
      "  categories: Tarn · Scree · Ghyll",
      '  series "Tonnes": 31 · 27 · 44',
      "",
    ].join("\n"),
  );
  const s = await ao("save", file);
  const now = readFileSync(slidePath(file, 2), "utf8");
  expect({
    refused: s.text.split("\n").filter((l) => /not written/iu.test(l)),
    chart: /^\{[a-z0-9]+\} chart, clustered column, "Tonnes landed", .* · x 0\.92 y 2\.00 w 7\.00 h 4\.00\b/mu.test(now),
    empty: /empty placeholder/u.test(`${s.text}\n${now}`),
  }).toEqual({ refused: [], chart: true, empty: false });
});
