// A folder an older ao laid out keeps a state that does not say which number, date and footer placeholders each
// layout places, nor which a new slide gets: a new slide's line of one is then not told its layout has none, which
// would be untrue of a layout that places it, but that a line adds none and the slide gets what it gets.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { unsealedText } from "@agentic-office/host/sealed";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("a new slide's number line in a folder whose state names no layout's footers is not told its layout has none", async () => {
  const file = written("Ketch.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const state = join(`${file}.ao`, ".state", "deck-base.json");
  const { footers: _f, comes: _c, ...older } = JSON.parse(unsealedText(readFileSync(state))) as Record<string, unknown>;
  writeFileSync(state, `${JSON.stringify(older)}\n`);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${content}"`,
      "title: ketch moorings",
      "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const numbers = readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .filter((l) => /^\{[a-z0-9]+\} slide number · /u.test(l));
  expect({
    said: saved.text.split("\n").filter((l) => l.includes(": not written: ")),
    numbers: numbers.length,
  }).toEqual({
    said: [
      "- slides/01a.md line 3: not written: a new slide's number, date and footer come from the nearest slide of its layout, or with none as the deck's master turns them on, never from a line: leave this line out; once the slide is saved, its file shows those it got",
    ],
    numbers: 1,
  });
});
