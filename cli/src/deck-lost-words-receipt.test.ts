// A save that takes out of the file what a line of the folder still holds (a slide's new layout places no slide number,
// while the slide's slide number line stays): its receipt names each such line under what the save took out of the
// file, and does not end saying no fault is left in the file. A save that takes nothing out of the file still ends so.
// A box deleted while its words, bold in the file, are typed plain in a refused line on another slide is not deleted.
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

it("keeps a bold box whose words are typed plain in a refused line on another slide, whatever its marks", async () => {
  const file = written("Haddlesey.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = (title: string, ...more: string[]): string =>
    [`# slide · layout "${layoutWith(file, "title, content")}"`, `title: ${title}`, "content:", "  Knot", ...more, ""].join(
      "\n",
    );
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    slide("Godwit count", "text box · x 0.60 y 5.40 w 12.00 h 1.00: **Godwits on the mudflat**"),
  );
  writeFileSync(join(`${file}.ao`, "slides/01b.md"), slide("Scoter count"));
  expect((await ao("save", file)).exit).toBe(0);
  // The box deleted on slide 2 and its words typed plain under slide 3's content, beside a line whose tag no slide
  // carries: the two new lines are not written, so neither is the box's deletion.
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const box = lines.findIndex((l) => / text box · /u.test(l));
  const end = lines.findIndex((l, i) => i > box && !l.startsWith("  "));
  writeFileSync(path, [...lines.slice(0, box), ...lines.slice(end)].join("\n"));
  const there = slidePath(file, 3);
  writeFileSync(
    there,
    readFileSync(there, "utf8").replace(/ Knot$/mu, " Knot\n  Godwits on the mudflat\n  Scoter on the <kbd>mud</kbd>"),
  );
  const s = await ao("save", file);
  expect({
    exit: s.exit,
    box: /^\{[a-z0-9]+\} text box · [^\n]*(?::|\n {2}\{[a-z0-9]+\}) \*\*Godwits on the mudflat\*\*$/mu.test(
      readFileSync(path, "utf8"),
    ),
    held: /^- slides\/02-[a-z0-9]+\.md line \d+: \{[a-z0-9]+\} text box deleted\. Not written: the line on slides\/03-[a-z0-9]+\.md line \d+ that holds its words is not written, so this one stays and its line is back$/mu.test(
      s.text,
    ),
    taken: s.text.includes("Words and places this save took out of the file"),
  }).toEqual({ exit: 1, box: true, held: true, taken: false });
});
