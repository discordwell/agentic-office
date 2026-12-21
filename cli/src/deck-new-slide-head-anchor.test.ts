// A new slide's file written in the folder's own form, its head line carrying an anchor the deck does not have, as its
// pieces' lines may: the slide is added and given an anchor of its own, which the receipt says once. Several such files
// are added in the order their names give.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const slides = (file: string): string => join(`${file}.ao`, "slides");

async function deck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(slides(file), "02a.md"), '# slide · layout "Title Only"\ntitle: Weir gates\n');
  writeFileSync(join(slides(file), "02b.md"), '# slide · layout "Title Only"\ntitle: Eel ladders\n');
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** The titles of deck.md's slide list, in the deck's order. */
const titles = (file: string): string[] =>
  [...readFileSync(join(`${file}.ao`, "deck.md"), "utf8").matchAll(/^slides\/\S+ · [^·]+ · (.+?)(?: · \d+ ⚑)?$/gmu)].map(
    (m) => m[1] ?? "",
  );

it("adds a new slide whose head line carries an anchor the deck does not have, and says its own", async () => {
  const file = await deck("Weir gates.pptx");
  writeFileSync(
    join(slides(file), "03a.md"),
    [
      '# {k2m4np} slide 4 · layout "Title Only"',
      "{t4b8cd} title: Two more gates by autumn",
      "{w3x5zz} text box · x 0.92 y 2.20 w 6.00 h 0.60: The lower gate sticks",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const said = [...saved.text.matchAll(/\{k2m4np\}[^\n]*read as a new slide, now \{([a-z0-9]+)\}/gu)];
  expect({ exit: saved.exit, said: said.length, times: saved.text.split("{k2m4np}").length - 1 }).toEqual({
    exit: 0,
    said: 1,
    times: 1,
  });
  const slide = await reread(file, 4);
  expect(slide).toContain(`# {${said[0]?.[1] ?? ""}} slide 4`);
  expect(slide).toContain("Two more gates by autumn");
  expect(slide).toContain("The lower gate sticks");
});

it("adds several such slides in the order their files' names give", async () => {
  const file = await deck("Eel ladders.pptx");
  const made = [
    ["03a-first.md", "aaaaa3", "Gate one"],
    ["03b-second.md", "aaaaa2", "Gate two"],
    ["03c-third.md", "aaaaa1", "Gate three"],
  ] as const;
  for (const [name, a, title] of made)
    writeFileSync(join(slides(file), name), `# {${a}} slide 9 · layout "Title Only"\n{b${a.slice(1)}} title: ${title}\n`);
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(titles(file).slice(-4)).toEqual(["Eel ladders", "Gate one", "Gate two", "Gate three"]);
});
