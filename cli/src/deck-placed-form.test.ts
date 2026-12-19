// A new slide's placeholder line that names a new piece's form with a box, `content: table · x … y … w … h …`, is
// that new piece in that box, as `content: table` with no box is the placeholder's: its rows, widths and box are
// written, the empty content placeholder under it goes, and a text box beside it in the same save is written.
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

it("writes `content: table` with a box and widths as a new table in that box", async () => {
  const file = written("Kite makers.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Three makers",
      "content: table · x 0.60 y 1.85 w 12.13 h 2.50 · widths 4.00, 4.00, 4.13 in",
      "  | Maker | Price | Wait |",
      "  | Gherkin Sails | £140 | 3 weeks |",
      "  | Calabash Kites | £95 | 6 weeks |",
      "text box · x 0.60 y 5.40 w 12.13 h 0.60: Calabash Kites costs least and keeps you waiting longest.",
      "",
    ].join("\n"),
  );
  const s = await ao("save", file);
  const refused = s.text.split("\n").filter((l) => l.includes("not written") || l.includes("empty placeholder"));
  expect({ exit: s.exit, refused }).toEqual({ exit: 0, refused: [] });
  expect(slideTwo(file, "keeps you waiting")).toEqual({ empty: 0, tables: 1, holds: true });
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(
    /^\{[a-z0-9]+\} table 3 × 3 · x 0\.60 y 1\.85 w 12\.13 .* · widths 4\.00, 4\.00, 4\.13 in$/mu,
  );
});
