// A save that takes out of the file what a line of the folder still holds (a slide's new layout places no slide number,
// while the slide's slide number line stays): its receipt names each such line under what the save took out of the
// file, and does not end saying no fault is left in the file. A save that takes nothing out of the file still ends so.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const layoutWith = (file: string, places: string): string =>
  new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(
    readFileSync(join(`${file}.ao`, "theme.md"), "utf8"),
  )?.[1] ?? "";

it("names the words a save took out of the file, and does not say no fault is left", async () => {
  const file = written("Haddlesey.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layoutWith(file, "title, content")}"`, "title: Godwit count", "content:", "  Knot", ""].join(
      "\n",
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  // The divider layout places no slide number: the slide's goes with its old layout, while its line stays.
  const path = slidePath(file, 2);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const divider = /^- "([^"]+)": title, content · .* · a divider/mu.exec(theme)?.[1] ?? "";
  writeFileSync(path, readFileSync(path, "utf8").replace(/ layout "[^"]+"/u, ` layout "${divider}"`));
  const s = await ao("save", file);
  const tail = s.text.split("\n");
  const from = tail.findIndex((l) => l.startsWith("Words and places this save took out of the file"));
  expect(from).toBeGreaterThan(-1);
  expect(tail.slice(from + 1).map((l) => /: (".*")$/u.exec(l)?.[1])).toEqual(['"⟦slide number⟧"']);
  expect(s.text).not.toMatch(/No fault new since ao open is left in the file/u);
});

it("still ends saying no fault is left when a save takes nothing out of the file", async () => {
  const file = written("Haddlesey.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layoutWith(file, "title, content")}"`, "title: Godwit count", "content:", "  Knot", ""].join(
      "\n",
    ),
  );
  await ao("save", file);
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/ Knot$/mu, " Knot and scoter"));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/took out of the file/u);
  expect(s.text.trimEnd().split("\n").at(-1)).toMatch(/new since ao open is left in the file/u);
});
