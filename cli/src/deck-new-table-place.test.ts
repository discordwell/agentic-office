// A new slide's table written as its own line with a box over the layout's content place clears the empty content
// placeholder there, as cards written the same way do, and keeps its box: the slide keeps no empty placeholder under
// it, and a text box written beside it in the same save is written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Slide 2 of the saved file: its empty content placeholders, its tables, and whether it holds `words`. */
function slideTwo(file: string, words: string): { empty: number; tables: number; holds: boolean } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const shapes = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]);
  return {
    empty: shapes.filter((s) => /<p:ph [^>]*idx="1"/u.test(s) && !/<a:t>[^<]/u.test(s)).length,
    tables: (xml.match(/<a:tbl>/gu) ?? []).length,
    holds: xml.includes(words),
  };
}

it("clears the layout's empty content placeholder under a new slide's table written with a box", async () => {
  const file = written("Hayricks.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Ricks by field",
      "table · x 0.92 y 2.00 w 11.50 h 3.00",
      "  | Field | Ricks |",
      "  | Emmer piece | 41 |",
      "  | Millet hill | 37 |",
      "text box · x 0.92 y 5.60 w 11.50 h 0.60: Emmer piece stacks the most, at 41.",
      "",
    ].join("\n"),
  );
  const s = await ao("save", file);
  const refused = s.text.split("\n").filter((l) => l.includes("not written") || l.includes("empty placeholder"));
  expect({ exit: s.exit, refused }).toEqual({ exit: 0, refused: [] });
  expect(slideTwo(file, "stacks the most")).toEqual({ empty: 0, tables: 1, holds: true });
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{[a-z0-9]+\} table 3 × 2 · x 0\.92 y 2\.00 /mu);
});
