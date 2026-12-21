// New slides added in one save each store their own number in their slide-number field, the text a viewer shows
// until it counts again and the text a reader of the file takes, not the number of the slide whose footers they copy.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Each slide's stored slide-number text, in the deck's order; "" for a slide with no slide-number field. */
function storedNumbers(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  return deck.model.slides.map((s) => {
    const read = partXml(opened.doc, s.part);
    const xml = read?.ok === true ? read.xml.text : "";
    return /<a:fld\b[^>]*\btype="slidenum"[^>]*>[\s\S]*?<a:t>([^<]*)<\/a:t>/u.exec(xml)?.[1] ?? "";
  });
}

it("stores each new slide's own number in its slide-number field", async () => {
  const file = written("Field day.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  for (const n of [2, 3, 4])
    writeFileSync(
      join(`${file}.ao`, `slides/0${n}.md`),
      [`# slide · layout "${layout}"`, `title: Part ${n} of the day`, "content:", "  • Kites at ten", ""].join("\n"),
    );
  expect((await ao("save", file)).exit).toBe(0);
  expect(storedNumbers(file).slice(1)).toEqual(["2", "3", "4"]);
});
