// A new text box's `text N pt` is written once the box is made, on whatever slide number its slide then has: a slide
// before it that the same save deletes leaves the size written, with no refusal in the engine's words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("writes a new box's size on a slide whose number a deletion before it changes", async () => {
  const file = written("Source list.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const content = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${content}"\ntitle: Spare history\ncontent:\n  kept since the first survey\n`,
  );
  writeFileSync(
    join(`${file}.ao`, "slides/01b.md"),
    `# slide · layout "${only}"\ntitle: Kept sources\ntext box · x 0.90 y 2.00 w 11.50 h 3.00 · text 16 pt\n  notes on the north fen\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 3);
  writeFileSync(
    path,
    `${readFileSync(path, "utf8").trimEnd()}\ntext box · x 0.90 y 6.10 w 11.50 h 0.50 · text 14 pt: Funded by the moor fund\n`,
  );
  rmSync(slidePath(file, 2));
  const saved = await ao("save", file);
  const box = readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .find((l) => l.endsWith(": Funded by the moor fund"));
  expect({
    refused: saved.text.split("\n").filter((l) => /not written/iu.test(l)),
    engine: /is not in \{|block now:/u.test(saved.text),
    size: / · text 14 pt\b/u.test(box ?? ""),
  }).toEqual({ refused: [], engine: false, size: true });
});
