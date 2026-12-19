// A save that writes a text box's deletion while the new box written to hold its words is refused leaves those words
// in no shape of the file: its receipt names each such line under what the save took out of the file, and does not
// end saying no fault is left in the file. A save that takes nothing out of the file still ends so.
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
    [
      `# slide · layout "${layoutWith(file, "title")}"`,
      "title: Godwit count",
      "text box · x 0.60 y 2.00 w 5.80 h 2.00: Godwits on the mudflat",
      "  Scoter by the knot",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  // A layout with places left and right: the slide gets them empty, where new text goes, so a new text box is refused.
  const path = slidePath(file, 2);
  const two = layoutWith(file, "title, left, right");
  writeFileSync(path, readFileSync(path, "utf8").replace(/ layout "[^"]+"/u, ` layout "${two}"`));
  await ao("save", file);
  const lines = readFileSync(path, "utf8").split("\n");
  // The box's line and every line under it deleted.
  const box = lines.findIndex((l) => / text box · /u.test(l));
  const end = lines.findIndex((l, i) => i > box && !l.startsWith("  "));
  const rest = [...lines.slice(0, box), ...lines.slice(end)];
  rest.push(
    "text box · x 6.90 y 5.00 w 5.80 h 1.40: Godwits on the mudflat",
    "  Scoter by the knot",
  );
  writeFileSync(path, rest.join("\n"));
  const s = await ao("save", file);
  expect(s.text).toMatch(/ text box deleted$/mu);
  const tail = s.text.split("\n");
  const from = tail.findIndex((l) => l.startsWith("Words and places this save took out of the file"));
  expect(from).toBeGreaterThan(-1);
  expect(tail.slice(from + 1).map((l) => /: (".*")$/u.exec(l)?.[1])).toEqual([
    '"Godwits on the mudflat"',
    '"Scoter by the knot"',
  ]);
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
