// An empty placeholder a save leaves on a slide is among the faults new since ao open that every later save's receipt
// ends with, as an overflow is, until it is filled or deleted; one the deck had at open is not, nor its like on a slide
// copied from that one, as a pattern's places are for others to fill.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const LIST = "Faults new since ao open that the file still has";

/** The lines of a receipt from its closing list of faults on. */
const closing = (text: string): string[] => {
  const lines = text.split("\n");
  const k = lines.findIndex((l) => l.startsWith(LIST));
  return k < 0 ? [] : lines.slice(k + 1);
};

it("lists an empty placeholder a layout change left among the faults later saves end with", async () => {
  const file = written("Net shed.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  const content = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `# slide · layout "${only}"\ntitle: Float stores\n`);
  writeFileSync(
    join(`${file}.ao`, "slides/01b.md"),
    `# slide · layout "${content}"\ntitle: Spare floats\ncontent:\n  Cork floats in the shed\n`,
  );
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 2, /^# \{[a-z0-9]+\} slide 2 · /u, (l) => l.replace(`layout "${only}"`, `layout "${content}"`));
  const relaid = await ao("save", file);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/⚑ empty placeholder/u);
  edit(file, 3, / Cork floats in the shed$/u, (l) => l.replace("Cork floats", "Cork and glass floats"));
  const later = await ao("save", file);
  expect(later.text).toContain('"Cork floats in the shed" → "Cork and glass floats in the shed"');
  const named = (text: string): boolean =>
    closing(text).some((l) => /^- slides\/02-\S+ line \d+ \{[a-z0-9]+\} content: ⚑ empty placeholder/u.test(l));
  expect({ relaid: named(relaid.text), later: named(later.text) }).toEqual({ relaid: true, later: true });
});

it("lists no empty placeholder of a slide copied from one that had it at open", async () => {
  const file = written("Hives.pptx", smallDeck("Hives", [{ layout: "Title and Content", pieces: [titleOf("Hive and year"), contentOf([""])] }]));
  await ao("open", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), readFileSync(slidePath(file, 1), "utf8").replace("Hive and year", "North hive, 2027"));
  const { text } = await ao("save", file);
  expect({ copied: /copied, with .* → "North hive, 2027"/u.test(text), listed: closing(text) }).toEqual({ copied: true, listed: [] });
});
