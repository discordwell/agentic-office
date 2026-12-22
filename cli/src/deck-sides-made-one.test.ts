// A slide of two sides given a layout of one place, the lines of the second put under the first's with their anchors:
// one save moves them, gives the slide the layout and takes the emptied side off, and says of none of it that it was
// not written, whichever of its changes takes the side.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

it("puts the words of two sides in the one place of a new layout in one save", async () => {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = ['# slide · layout "Two Content"', "title: Side by side", "left:", "  • Leeks", "  • Kale", "right:", "  • Beans", "  • Peas"];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  writeFileSync(path, text.replace('layout "Two Content"', 'layout "Title and Content"').replace(/\} left /u, "} content ").replace(/^\{\w+\} right .*\n/mu, ""));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toMatch(/: \{\w+\} right deleted$/mu);
  const xml = deckPart(file, "/ppt/slides/slide2.xml");
  expect([...xml.matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1])).toEqual(expect.arrayContaining(["Leeks", "Kale", "Beans", "Peas"]));
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/\} right /u);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
