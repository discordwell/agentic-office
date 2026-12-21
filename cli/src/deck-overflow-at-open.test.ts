// A placeholder's words that run past its box onto nothing, on a deck as it was opened, carry no ⚑, as a text box's
// carry none: a viewer sees nothing wrong there, and a ⚑ sends an agent to change a slide nobody asked about. A later
// save that changes the words but not the overflow leaves it so; one that makes the words run farther names it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ITEMS = [
  "Tea at the door",
  "Knots for the lines",
  "Patching torn sails",
  "Spool sizes",
  "Tails and their weight",
  "Flying in a light wind",
  "Soup in the shed",
  "Kites with two lines",
  "Lamps for flying late",
  "Packing the kites away",
];

/** A new deck whose slide 2 lists the day's ten items, more than its body holds; the deck's path. */
async function agenda(): Promise<string> {
  const file = written("Kite day.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [`# slide · layout "${layout}"`, "title: The day", "content:", ...ITEMS.map((x) => `  • ${x}`), ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** The ⚑ overflow line under the piece whose line starts with `label`, in slide n's file. */
function overflowOf(file: string, n: number, label: string): string | null {
  const lines = readFileSync(slidePath(file, n), "utf8").split("\n");
  const k = lines.findIndex((l) => new RegExp(`^\\{[a-z0-9]+\\} ${label} · `, "u").test(l));
  const under = lines.slice(k + 1).filter((l, i, all) => all.slice(0, i + 1).every((x) => x.startsWith("  ")));
  return under.find((l) => l.trim().startsWith("⚑ overflows by")) ?? null;
}

it("gives a body's overflow onto nothing its ⚑ at the save that made it, and none at ao open", async () => {
  const file = await agenda();
  expect(overflowOf(file, 2, "content")).not.toBeNull();
  const copy = copied(file, "Opened.pptx");
  expect((await ao("open", copy)).exit).toBe(0);
  expect(overflowOf(copy, 2, "content")).toBeNull();
});

it("does not call a body's overflow new at a save that changes its words but not its overflow", async () => {
  const copy = copied(await agenda(), "Opened.pptx");
  expect((await ao("open", copy)).exit).toBe(0);
  const path = slidePath(copy, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace("} • Spool sizes", "} • Spool sizes and string"));
  const s = await ao("save", copy);
  expect(s.exit).toBe(0);
  expect(s.text).not.toMatch(/⚑ overflows/u);
  expect(s.text).toMatch(/^No fault new since ao open is left in the file\.$/mu);
});

it("names a body's overflow at a save that makes its words run farther than at ao open", async () => {
  const copy = copied(await agenda(), "Opened.pptx");
  expect((await ao("open", copy)).exit).toBe(0);
  const path = slidePath(copy, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^( *)(\{[a-z0-9]+\} • Spool sizes)$/mu, "$1$2\n$1• Mittens for cold hands"),
  );
  const s = await ao("save", copy);
  expect(s.text).toMatch(/⚑ overflows by/u);
  expect(overflowOf(copy, 2, "content")).not.toBeNull();
});

it("gives a title slide's subtitle overflow onto nothing no ⚑ at ao open", async () => {
  const file = written("Kite club.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const lines = [
    "The first meeting of the kite club this year",
    "In the old drill hall at the top of the hill",
    "Spools, string and soup for all who come",
    "Bring a kite and a pair of gloves",
  ];
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(
      /^(\{[a-z0-9]+\} subtitle · [^:]*): \n {2}⚑ empty placeholder: a viewer sees nothing here$/mu,
      `$1\n${lines.map((l) => `  ${l}`).join("\n")}`,
    ),
  );
  expect((await ao("save", file)).exit).toBe(0);
  expect(overflowOf(file, 1, "subtitle")).not.toBeNull();
  const copy = copied(file, "Opened.pptx");
  expect((await ao("open", copy)).exit).toBe(0);
  expect(overflowOf(copy, 1, "subtitle")).toBeNull();
});
