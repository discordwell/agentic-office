// A box deleted on one slide while its words are written on a new slide the save does not add: the box is not deleted
// either, so its words stay in the file, and the receipt names the deletion as waiting for that slide.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("keeps a box whose words are written on a new slide that is not added", async () => {
  const file = written("Fulling.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${content}"`,
      "title: fulling plan",
      "content:",
      "  soak the cloth",
      "text box · x 0.60 y 5.40 w 12.00 h 1.00: tenters up by noon",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const box = lines.findIndex((l) => / text box · /u.test(l));
  const end = lines.findIndex((l, i) => i > box && !l.startsWith("  "));
  writeFileSync(path, [...lines.slice(0, box), ...lines.slice(end)].join("\n"));
  // A new slide holding the box's words, on a layout the deck does not have: it is not added.
  writeFileSync(
    join(`${file}.ao`, "slides/02a.md"),
    ['# slide · layout "Tenter Yard"', "title: drying", "content:", "  tenters up by noon", ""].join("\n"),
  );
  const saved = await ao("save", file);
  expect({
    exit: saved.exit,
    box: /^\{[a-z0-9]+\} text box · [^\n]*tenters up by noon$/mu.test(readFileSync(path, "utf8")),
    held: /text box deleted\. Not written: the line on slides\/02a\.md( line \d+)? that holds its words is not written, so this one stays/u.test(
      saved.text,
    ),
    taken: saved.text.includes("Words and places this save took out of the file"),
  }).toEqual({ exit: 1, box: true, held: true, taken: false });
});
