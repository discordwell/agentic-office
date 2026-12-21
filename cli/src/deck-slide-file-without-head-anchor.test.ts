// A slide's file written anew, with no anchor of the slide on its head line or on a line of its own, is a new slide's:
// the save deletes the slide and adds one from the file, and the lines it does not write go to the new slide's file.
// The folder then holds a file for each slide of the deck and no other, so a save with no edit adds no slide.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The slide's file written anew. */
const ANEW = '# slide · layout "Title Only"\ntitle: Garganey passage\n';

/** The number of slides the saved file holds. */
function slidesIn(file: string): number {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  return deck?.ok === true ? deck.model.slides.length : -1;
}

it("keeps no file of a slide it deleted, so a save with no edit adds no slide", async () => {
  const file = written("Garganey.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    ['# slide · layout "Title Only"', "title: Garganey passage", ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  writeFileSync(slidePath(file, 2), ANEW);
  const second = await ao("save", file);
  expect(second.text).toMatch(/: slide added from layout "Title Only"/u);
  expect(readdirSync(join(`${file}.ao`, "slides"))).toHaveLength(slidesIn(file));
  const third = await ao("save", file);
  expect(third.text).not.toMatch(/slide added/u);
  expect(slidesIn(file)).toBe(2);
});

it("names the deleted slide's number line, written under the slide that replaced it, as the one to delete", async () => {
  const file = written("Garganey.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    ['# slide · layout "Title Only"', "title: Garganey passage", ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const [line, old] = /^\{([a-z0-9]+)\} slide number · .*$/mu.exec(readFileSync(path, "utf8")) ?? ["", ""];
  writeFileSync(path, `${ANEW}${line}\n`);
  // The number line asks what the new slide gets: the slide's own takes its place.
  const second = await ao("save", file);
  expect(second.text).toMatch(/; its slide number comes with the layout, its line now the slide's own$/mu);
  expect(second.text).not.toMatch(/not written/u);
  pieceAdded(file, 2, line);
  const third = await ao("save", file);
  const own = "is not a piece of this deck: this slide's own slide number is \\{[a-z0-9]+\\}, on line \\d+";
  expect(third.text).toMatch(new RegExp(`\\{${old}\\} ${own}: delete this line`, "u"));
  const now = slidePath(file, 2);
  writeFileSync(now, readFileSync(now, "utf8").replace(new RegExp(`^\\{${old}\\} [^\\n]*\\n`, "mu"), ""));
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
