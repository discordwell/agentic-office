// A new slide's lines of its date and footer, refused one after another: each comes back in the folder as written, at
// the left edge, not laid under the line above it as its words. The next save, the slide standing by then, names the
// date again and gives the slide the footer its line asks for. Its number's line asks what the slide gets, and its own
// line takes its place.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const KEPT = [
  "date · x 0.92 y 6.95 w 3.00 h 0.40: 2032-04-09",
  "footer · x 4.42 y 6.95 w 4.50 h 0.40: Saltmoor office",
];
const NUMBER = "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧";

it("keeps each refused line of a new slide as written, and the next save names the date and adds the footer", async () => {
  const file = written("Saltmoor.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Oarlocks counted", "content:", "  Nine in the shed", ...KEPT, NUMBER, ""].join(
      "\n",
    ),
  );
  const first = await ao("save", file);
  expect(first.text.split("\n").filter((l) => l.includes(": not written: "))).toHaveLength(2);
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  expect([...KEPT, NUMBER].map((l) => lines.includes(l))).toEqual([true, true, false]);
  const again = await ao("save", file);
  const named = again.text.split("\n").filter((l) => l.includes(": not written: "));
  expect(named.map((l) => /line (\d+):/u.exec(l)?.[1])).toEqual([String(lines.indexOf(KEPT[0] ?? "") + 1)]);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{\w+\} footer · .*: Saltmoor office$/mu);
});
