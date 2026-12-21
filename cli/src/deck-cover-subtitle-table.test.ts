// A new deck's cover with `subtitle: table` over a table's rows: a subtitle holds words alone, so the line is named in a
// reader's words with the form that takes the table, a content placeholder's `content: table` on a slide whose layout
// has one, in the save that deletes the subtitle's line and in the next; and a new slide written so is saved.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { pptxStarter } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ROWS = "  | Muffle | Cone |\n  | Glost | Raku |\n";

it("names a table under a cover's subtitle in a reader's words, with a form the next save takes", async () => {
  const file = written("Muffle cover.pptx", pptxStarter());
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const cover = readFileSync(path, "utf8").replace(
    /^\{[a-z0-9]+\} subtitle · .*\n(?: {2}⚑.*\n)*/mu,
    `subtitle: table\n${ROWS}`,
  );
  writeFileSync(path, cover);
  const told = "a subtitle holds words alone, not a table";
  const form = "`content: table` over the lines under it";
  for (const out of [(await ao("save", file)).text, (await ao("save", file)).text]) {
    expect(out).not.toMatch(/this call takes|is a box of text|a save with it builds the table there/u);
    expect(out).toContain(told);
    expect(out).toContain(form);
  }
  const layouts = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(layouts)?.[1] ?? "";
  writeFileSync(path, readFileSync(path, "utf8").replace(`subtitle: table\n${ROWS}`, ""));
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    `# slide · layout "${layout}"\ntitle: Cone stops\ncontent: table\n${ROWS}`,
  );
  const saved = (await ao("save", file)).text;
  expect(saved).not.toContain("Not written");
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{[a-z0-9]+\} content · table 2 × 2 · /mu);
});
