// A line of a slide's number, date or footer that a save does not write is answered with advice that works when
// followed: a new slide gets those the nearest slide of its layout shows or, with none, those its master turns on, so
// a line of one it does not get is told it does not come, with no other layout to name, since a new layout adds none
// to the slide the save adds; a slide that stands is told a save adds no date, whatever layout its head names, and that
// its own number goes with a new layout that places none, and which line adds one later. Each answer, followed by
// leaving the line out, saves.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The layout whose theme.md line reads `places`, by its placeholders and what it is for. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places}`, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout reads ${places}`);
  return name;
}

const notWritten = (text: string): string[] =>
  text.split("\n").filter((l) => l.includes(": not written: "));

/** The names of the number, date and footer lines slide `n`'s file holds. */
const shown = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .flatMap((l) => /^\{[a-z0-9]+\} (slide number|date|footer) · /u.exec(l)?.[1] ?? []);

/** Slide `n`'s file without its lines of `names` that carry no anchor. */
function leftOut(file: string, n: number, names: readonly string[]): void {
  const path = slidePath(file, n);
  const kept = readFileSync(path, "utf8")
    .split("\n")
    .filter((l) => !names.some((x) => l.startsWith(`${x} · `) || l.startsWith(`${x}: `)));
  writeFileSync(path, kept.join("\n"));
}

it("a new slide's date and footer lines, on a layout that places both but whose master turns neither on, are told neither comes", async () => {
  const file = written("Ketch.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const content = layoutWith(file, "title, content · [^·]* · one idea");
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${content}"`,
      "title: ketch moorings",
      "date · x 0.90 y 6.88 w 2.50 h 0.35: ⟦date⟧",
      "footer · x 4.42 y 6.88 w 4.50 h 0.35: ketch moorings, spring",
      "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const gets = (name: string): string =>
    `a new slide of the layout "${content}" gets no ${name} here: it takes its number, date and footer from the nearest slide of that layout, or with none as the deck's master turns them on, and neither gives a ${name}: leave this line out`;
  expect({ said: notWritten(saved.text), shown: shown(file, 2) }).toEqual({
    said: [
      `- slides/01a.md line 3: not written: ${gets("date")}`,
      `- slides/01a.md line 4: not written: ${gets("footer")}`,
    ],
    shown: ["slide number"],
  });
  leftOut(file, 2, ["date", "footer", "slide number"]);
  const again = await ao("save", file);
  expect({ said: notWritten(again.text), exit: again.exit, shown: shown(file, 2) }).toEqual({
    said: [],
    exit: 0,
    shown: ["slide number"],
  });
});

it.each([
  ["a divider, which places no date", "title, content · [^·]* · a divider"],
  ["a layout that places a date", "title, content · [^·]* · one idea"],
])("a date line on a slide that stands without one, its head naming %s, is told a save adds none", async (_, reads) => {
  const file = written("Ketch.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const layout = layoutWith(file, reads);
  const path = slidePath(file, 1);
  writeFileSync(
    path,
    readFileSync(path, "utf8")
      .replace(/ layout "[^"]+"/u, ` layout "${layout}"`)
      .replace(/^notes \{/mu, "date: ⟦date⟧\nnotes {"),
  );
  const saved = await ao("save", file);
  expect(notWritten(saved.text)).toEqual([
    expect.stringMatching(
      /: not written: a save adds no date to a slide that stands, whatever its layout: leave this line out$/u,
    ),
  ]);
  leftOut(file, 1, ["date"]);
  const again = await ao("save", file);
  expect({ said: notWritten(again.text), exit: again.exit, shown: shown(file, 1) }).toEqual({
    said: [],
    exit: 0,
    shown: [],
  });
});

it("a slide's own number line written again without its anchor, its head naming a divider, is told its own goes", async () => {
  const file = written("Ketch.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const content = layoutWith(file, "title, content · [^·]* · one idea");
  const divider = layoutWith(file, "title, content · [^·]* · a divider");
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${content}"`, "title: tarn counts", "content:", "  ketch moorings", ""].join("\n"),
  );
  await ao("save", file);
  const path = slidePath(file, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8")
      .replace(/ layout "[^"]+"/u, ` layout "${divider}"`)
      .replace(/^\{[a-z0-9]+\} (slide number · )/mu, "$1"),
  );
  const saved = await ao("save", file);
  expect(notWritten(saved.text)).toEqual([
    expect.stringMatching(
      new RegExp(
        `: not written: "slide number" is no placeholder of the layout "${divider}", whose placeholders are title, content, so the slide's own goes with the layout it leaves: leave this line out; once this is saved, a \`slide number\` line adds one, if the slide's master has a place for it$`,
        "u",
      ),
    ),
  ]);
  leftOut(file, 2, ["slide number"]);
  const again = await ao("save", file);
  expect({ said: notWritten(again.text), exit: again.exit, shown: shown(file, 2) }).toEqual({
    said: [],
    exit: 0,
    shown: [],
  });
});

it("a slide number line on a new slide whose layout has no placeholders is told the layout has none", async () => {
  const file = written("Ketch.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const blank = layoutWith(file, "no placeholders · ");
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "${blank}"\ntext box · x 1.00 y 1.00 w 8.00 h 0.60: ketch moorings\nslide number\n`,
  );
  const saved = await ao("save", file);
  expect(notWritten(saved.text)).toEqual([
    expect.stringMatching(
      new RegExp(`: not written: "slide number" is no placeholder of the layout "${blank}", which has none: leave this line out$`, "u"),
    ),
  ]);
});
