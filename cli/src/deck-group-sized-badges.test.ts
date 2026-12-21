// A group of cards sized on its line: the cards take the new size, and each round badge and icon on them keeps its own
// shape and size where it sat on its card, so the sizing leaves no badge over a card's words to clear.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Box {
  readonly kind: string;
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

/** A new deck whose slide 2 holds three cards, each with an icon, a heading and a line; the deck's path. */
async function cards(): Promise<string> {
  const file = written("Kite club.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Three things the kite club bought",
      "content: pieces · row",
      "- icon: layers",
      "  heading: Spools",
      "  text: Twelve new spools of line",
      "- icon: warehouse",
      "  heading: A shed",
      "  text: A shed to keep the kites dry",
      "- icon: lamp",
      "  heading: Lamps",
      "  text: Lamps for flying late",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Each member line of the slide's group: its kind and its box. */
function members(file: string): Box[] {
  const re = /^ {2}\{[a-z0-9]+\} ([a-z ]+?) · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u;
  return readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .flatMap((l) => {
      const m = re.exec(l);
      if (m === null) return [];
      const [x, y, w, h] = [m[2], m[3], m[4], m[5]].map(Number);
      return [{ kind: m[1] ?? "", x: x ?? 0, y: y ?? 0, w: w ?? 0, h: h ?? 0 }];
    });
}

/** The group's line sized: `to` put for its `w` or its `h`. Returns the save's text. */
async function sized(file: string, side: "w" | "h", to: string): Promise<string> {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const re =
    side === "w"
      ? /^(\{[a-z0-9]+\} group "[^"]*" · x [\d.]+ y [\d.]+ w )[\d.]+/mu
      : /^(\{[a-z0-9]+\} group "[^"]*" · x [\d.]+ y [\d.]+ w [\d.]+ h )[\d.]+/mu;
  const edited = text.replace(re, `$1${to}`);
  expect(edited).not.toBe(text);
  writeFileSync(path, edited);
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return s.text;
}

const fixedShape = (b: Box): boolean => b.kind === "oval" || b.kind === "freeform";

it("keeps each badge and icon round and where it sat on its card when the group is made taller", async () => {
  const file = await cards();
  const before = members(file);
  expect(before.filter(fixedShape)).toHaveLength(6);
  const text = await sized(file, "h", "3.90");
  const after = members(file);
  expect(after.filter((b) => b.kind === "rounded rectangle").map((b) => b.h)).toEqual([3.9, 3.9, 3.9]);
  expect(after.filter(fixedShape)).toEqual(before.filter(fixedShape));
  expect(text).not.toMatch(/overlapping/u);
});

it("keeps each badge and icon round and at its card's corner when the group is made narrower", async () => {
  const file = await cards();
  const before = members(file);
  const text = await sized(file, "w", "9.00");
  const after = members(file);
  const card = (all: Box[], k: number): Box | undefined => all.filter((b) => b.kind === "rounded rectangle")[k];
  const badges = (all: Box[]): Box[] => all.filter((b) => b.kind === "oval");
  expect(card(after, 0)?.w).toBeLessThan(card(before, 0)?.w ?? 0);
  for (const k of [0, 1, 2]) {
    const was = badges(before)[k];
    const now = badges(after)[k];
    expect(now?.w).toBe(now?.h);
    expect(now?.w).toBe(was?.w);
    expect((now?.x ?? 0) - (card(after, k)?.x ?? 0)).toBeCloseTo((was?.x ?? 0) - (card(before, k)?.x ?? 0), 1);
  }
  expect(text).not.toMatch(/overlapping/u);
});
