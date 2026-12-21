// A new slide's file written with a line of the slide's number, date or footer, as a saved slide's file shows them:
// those the slide gets come with it, and the add's line says so, not that the layout has no such placeholder, and
// refuses no line that asks what comes; the starter's master turns on the slide number, and the footer once deck.md's
// `footer:` is set; on a slide that stands, a slide number line adds the slide's own.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The add's line of a slide whose `name` line asked what comes with it. */
const comes = (name: string): RegExp =>
  new RegExp(
    `: slide added from layout "Title Only": "Rafts at Lowmere"; its ${name} comes with the layout, its line now the slide's own$`,
    "mu",
  );

it.each([
  ["slide number", "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧", null],
  ["footer", "footer · x 4.42 y 6.88 w 4.50 h 0.35: Kelp rafts, spring count", "Kelp rafts, spring count"],
])("a new slide's %s line is answered as one that comes with the slide", async (name, line, footer) => {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  if (footer !== null) {
    const deck = join(`${file}.ao`, "deck.md");
    writeFileSync(deck, readFileSync(deck, "utf8").replace(/^footer: .*$/mu, `footer: ${footer}`));
  }
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    ['# slide · layout "Title Only"', "title: Rafts at Lowmere", line, ""].join("\n"),
  );
  const saved = await ao("save", file);
  const numbers = readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .filter((l) => /^\{[a-z0-9]+\} slide number · /u.test(l));
  expect({
    added: comes(name).test(saved.text),
    said: saved.text.split("\n").filter((l) => l.includes(": not written: ")),
    numbers: numbers.length,
  }).toEqual({
    added: true,
    said: [],
    numbers: 1,
  });
});

it("a slide number line on a slide that stands without one adds the slide's own", async () => {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const path = slidePath(file, 1);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^notes \{/mu, "slide number: ⟦slide number⟧\nnotes {"),
  );
  const saved = await ao("save", file);
  expect({
    exit: saved.exit,
    said: saved.text.split("\n").filter((l) => l.includes(": not written: ")),
    own: /^\{[a-z0-9]+\} slide number · .*: ⟦slide number⟧$/mu.test(readFileSync(slidePath(file, 1), "utf8")),
  }).toEqual({ exit: 0, said: [], own: true });
});
