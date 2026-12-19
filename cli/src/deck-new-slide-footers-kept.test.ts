// A new slide's lines of its date, footer and number, refused one after another: each comes back in the folder as
// written, at the left edge, not laid under the line above it as its words, and the next save names each.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const KEPT = [
  "date · x 0.92 y 6.95 w 3.00 h 0.40: 2032-04-09",
  "footer · x 4.42 y 6.95 w 4.50 h 0.40: Saltmoor office",
  "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧",
];

it("keeps each refused footer line of a new slide as written, and names each again", async () => {
  const file = written("Saltmoor.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Oarlocks counted", "content:", "  Nine in the shed", ...KEPT, ""].join(
      "\n",
    ),
  );
  const first = await ao("save", file);
  expect(first.text.split("\n").filter((l) => l.includes(": not written: "))).toHaveLength(3);
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  expect(KEPT.map((l) => lines.includes(l))).toEqual([true, true, true]);
  const again = await ao("save", file);
  const named = again.text.split("\n").filter((l) => l.includes(": not written: "));
  expect(named.map((l) => /line (\d+):/u.exec(l)?.[1]).sort()).toEqual(
    KEPT.map((l) => String(lines.indexOf(l) + 1)).sort(),
  );
});
