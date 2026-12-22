// A save that copies slides and adds new ones beside each other leaves the deck in the order of the folder's files,
// whichever stands above which: a new slide after a copy, copies of one slide after one another, and a copy after a
// slide the same save moves.
import { readdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TITLES = ["Twine", "Winder", "Gust", "Bridle"];

interface Folder {
  readonly add: (name: string, title: string, layout?: string) => void;
  readonly copy: (name: string, of: number, title: string) => void;
  readonly move: (n: number, name: string) => void;
}

/** The exit, receipt and titles in order, read anew, of a save after `change` on a deck of the four titles. */
async function saved(change: (folder: Folder) => void) {
  const slides = TITLES.map((t) => ({ layout: "Title Only" as const, pieces: [titleOf(t)] }));
  const file = written("kite kit.pptx", smallDeck("Kite kit", slides));
  expect((await ao("open", file)).exit).toBe(0);
  const path = (name: string): string => join(`${file}.ao`, "slides", `${name}.md`);
  change({
    add: (name, title, layout = "Title Only") =>
      writeFileSync(path(name), `# slide · layout "${layout}"\ntitle: ${title}\n`),
    copy: (name, of, title) =>
      writeFileSync(path(name), readFileSync(slidePath(file, of), "utf8").replace(TITLES[of - 1] ?? "", title)),
    move: (n, name) => renameSync(slidePath(file, n), path(name)),
  });
  const { exit, text } = await ao("save", file);
  const copy = copied(file, "Copy.pptx");
  await ao("open", copy);
  const dir = join(`${copy}.ao`, "slides");
  const order = readdirSync(dir).toSorted().map((f) => readFileSync(join(dir, f), "utf8"));
  const titles = order.map((t) => /^(?:\{\w+\} )?title\b.*(?:: |\n {2}\{\w+\} )(.+)$/mu.exec(t)?.[1]);
  return { exit, text, titles };
}

it("adds a new slide after a slide copied in the same save", async () => {
  const { exit, text, titles } = await saved(({ copy, add }) => {
    copy("02a", 2, "Winder two");
    add("02b", "Swivel");
  });
  expect(text).toMatch(/02b\.md line 1: slide added .*"Swivel", after the new slide "Winder two"/u);
  expect(titles).toEqual(["Twine", "Winder", "Winder two", "Swivel", "Gust", "Bridle"]);
  expect(exit).toBe(0);
});

it("puts copies of one slide and the new slides between them in the folder's order", async () => {
  const { exit, titles } = await saved(({ copy, add }) => {
    copy("02a", 2, "Winder two");
    copy("02b", 2, "Winder three");
    add("02c", "Swivel");
    copy("02d", 1, "Twine two");
    add("02e", "Knots");
  });
  expect(titles).toEqual(
    ["Twine", "Winder", "Winder two", "Winder three", "Swivel", "Twine two", "Knots", "Gust", "Bridle"],
  );
  expect(exit).toBe(0);
});

it("puts a copy after a slide moved in the same save, and a new slide after the copy", async () => {
  const { exit, titles } = await saved(({ copy, add, move }) => {
    move(4, "01a");
    copy("01b", 1, "Twine two");
    add("01c", "Swivel");
  });
  expect(titles).toEqual(["Twine", "Bridle", "Twine two", "Swivel", "Winder", "Gust"]);
  expect(exit).toBe(0);
});

it("adds a new slide whose neighbour above is refused after the slide above that", async () => {
  const { exit, text, titles } = await saved(({ add }) => {
    add("02a", "Ferrule", "Grommet");
    add("02b", "Swivel");
  });
  expect(text).toMatch(/02a\.md line 1: not written: no layout is named "Grommet"/u);
  expect(titles).toEqual(["Twine", "Winder", "Swivel", "Gust", "Bridle"]);
  expect(exit).toBe(1);
});
