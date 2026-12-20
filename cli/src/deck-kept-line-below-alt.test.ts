// A new piece's line written after a table's `alt:` line and not written by the save is kept after the table's whole
// block, its `alt:` line included, so the next save reads the alt text under its table, as it was, and names no change
// to it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ALT = "alt: Table of tapers and wicks held at two yards";
const BOX = "text box · x 0.60 y 4.70 w 12.00 h 0.90 · text 20 pt: Upper yard holds most of the tapers.";

it("keeps a refused line written after a table's alt line below that line, and the next save keeps the alt text", async () => {
  const file = written("Wick stock.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Wick stock by yard",
      "content: table",
      "  | Yard | Tapers | Wicks |",
      "  | Upper yard | 41 | 380 |",
      "  | Lower yard | 27 | 215 |",
      `  ${ALT}`,
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const alt = lines.indexOf(`  ${ALT}`);
  expect(alt).toBeGreaterThan(0);
  // An anchor of the agent's own making: no piece of the deck, so the save refuses the line and keeps it.
  writeFileSync(path, [...lines.slice(0, alt + 1), `{qq7zz1} ${BOX}`, ...lines.slice(alt + 1)].join("\n"));
  const refused = await ao("save", file);
  expect(refused.text).toMatch(/not written: \{qq7zz1\} is not a piece of this deck/u);
  const kept = readFileSync(path, "utf8").split("\n");
  expect(kept.indexOf(`{qq7zz1} ${BOX}`)).toBeGreaterThan(kept.indexOf(`  ${ALT}`));
  writeFileSync(path, kept.join("\n").replace(`{qq7zz1} ${BOX}`, BOX));
  const s = await ao("save", file);
  expect({
    added: s.text.includes('a text box added: "Upper yard holds most of the tapers."'),
    alt: s.text.split("\n").filter((l) => l.includes("alt text")),
    kept: readFileSync(path, "utf8").includes(`  ${ALT}`),
  }).toEqual({ added: true, alt: [], kept: true });
});
