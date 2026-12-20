// A character that only looks like one of the folder's marks, ⍨ for ⍽ (a no-break space), typed on a new line is
// written as typed and named in the receipt with the mark it looks like; once the deck holds it, it is its own.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("names a look-alike of ⍽ typed on a new line, and writes it as typed", async () => {
  const file = written("Coot nests.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = [
    '# slide · layout "Title and Content"',
    "title: Coot nests",
    "content:",
    "  Nests counted at 5⍨m from the bank",
    "  Shallows at 12⍽°C",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${slide.join("\n")}\n`);
  const first = await ao("save", file);
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace("12⍽°C", "13⍽°C"));
  const second = await ao("save", file);
  expect({
    named: first.text.includes(
      "- ⍨ (U+2368) in slides/02.md line 4: ao's mark for a no-break space is ⍽",
    ),
    kept: readFileSync(path, "utf8").includes("• Nests counted at 5⍨m from the bank\n"),
    again: second.text.includes("U+2368"),
  }).toEqual({ named: true, kept: true, again: false });
});
