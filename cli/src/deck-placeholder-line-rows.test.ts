// Rows written under a line that names a placeholder with no anchor (`content · widths …`) are refused with what to
// write: on a slide whose content placeholder is empty, the `table` line that makes a new table there, which then
// writes it; under a table's own line whose anchor was left off, that table's anchor to write back.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ROWS = "  | Hawser | Ends |\n  | Manila | 4 |\n  | Coir | 9 |\n";

async function deck(name: string, content: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const layout =
    /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "${layout}"\ntitle: ${name.replace(".pptx", "")}\n${content}`);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

it("names the table line for rows under an anchorless content line on an empty placeholder", async () => {
  const file = await deck("Hawser ends.pptx", "");
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes /mu, `content · widths 4.00, 3.00 in\n${ROWS}notes `));
  const out = (await ao("save", file)).text;
  expect(out).not.toMatch(/no empty content placeholder to take the words/u);
  expect(out).toContain("write `table · widths 4.00, 3.00 in` in place of this line");
  writeFileSync(path, readFileSync(path, "utf8").replace("content · widths 4.00", "table · widths 4.00"));
  const made = (await ao("save", file)).text;
  expect(made).toMatch(/a table of 3 rows added/u);
  expect(readFileSync(path, "utf8")).toMatch(/^\{[a-z0-9]+\} content · table 3 × 2 · .*widths 4\.00, 3\.00 in$/mu);
});

it("names the table's anchor where its own line lost it", async () => {
  const file = await deck("Hawser stock.pptx", `content:\n${ROWS}`);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const anchor = /^\{([a-z0-9]+)\} content · table /mu.exec(text)?.[1] ?? "";
  expect(anchor).not.toBe("");
  writeFileSync(path, text.replace(/^\{[a-z0-9]+\} content · table .*$/mu, "content · widths 4.00, 3.00 in"));
  const out = (await ao("save", file)).text;
  expect(out).toContain(`the rows under this line are those of {${anchor}}: write its anchor back`);
});
