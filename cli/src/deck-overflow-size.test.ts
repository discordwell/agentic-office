// A text body that overflows its box is told, as a table past its place is, the largest text size at which its words
// fit and how many of its last paragraphs another slide takes; a save that takes that size then fits, and its receipt
// names the paragraphs, not fewer words only, as what keeps the body's own size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const STALLS = [
  "Seed stall",
  "Cider press",
  "Hay bales",
  "Rope walk",
  "Lamb pens",
  "Cheese tent",
  "Bread oven",
  "Wool shed",
  "Hop kiln",
  "Fiddle stage",
  "Pie cart",
  "Ale tent",
  "Flax loom",
  "Bell tower",
];

/** A new deck with a slide whose body lists the first `n` stalls, one paragraph each; the deck's path. */
async function agenda(name: string, n: number): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const items = STALLS.slice(0, n).map((s) => `  • ${s} by the north gate of the green`);
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [`# slide · layout "${layout}"`, "title: Pellmoor fair", "content:", ...items, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const CONTENT = /^\{[a-z0-9]+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/mu;

/** The content piece's line and the ⚑ line under it. */
function body(file: string): { readonly line: string; readonly flag: string } {
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const k = lines.findIndex((l) => CONTENT.test(l));
  return { line: lines[k] ?? "", flag: lines[k + 1] ?? "" };
}

/** Writes `text N pt` on the content piece's line, in place of any size it has, and saves; the receipt. */
async function sized(file: string, pt: number): Promise<string> {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8").replace(
    new RegExp(`${CONTENT.source}.*$`, "mu"),
    (l) => `${CONTENT.exec(l)?.[0] ?? ""} · text ${pt} pt${l.replace(CONTENT, "").replace(/ · text \d+ pt(?= ·|$)/u, "")}`,
  );
  writeFileSync(path, text);
  return (await ao("save", file)).text;
}

it("names the largest size at which an overflowing body's words fit, and that size fits", async () => {
  const file = await agenda("Pellmoor fair.pptx", 10);
  const { flag } = body(file);
  expect(flag).toMatch(/^ {2}⚑ overflows by /u);
  const named =
    /add `· text (\d+) pt` to the end of the `\{[a-z0-9]+\} content ·` line, or move its last (\d+) paragraphs? to another slide, to keep its words inside$/u.exec(
      flag,
    );
  expect(named).not.toBeNull();
  const pt = Number(named?.[1]);
  const receipt = await sized(file, pt);
  expect(body(file).line).toMatch(/ · fits, /u);
  const advice = receipt.split("\n").find((l) => l.includes(`text ${pt} pt, under the `)) ?? "";
  expect(advice).toMatch(/: its last \d+ paragraphs? on another slide, or fewer words, keep that size$/u);
  await sized(file, pt + 1);
  expect(body(file).flag).toMatch(/^ {2}⚑ (?:may overflow|overflows) by /u);
});

it("says no size down to the least fits an overflowing body and names the paragraphs that do", async () => {
  const file = await agenda("Pellmoor stalls.pptx", 14);
  expect(body(file).flag).toMatch(
    /^ {2}⚑ overflows by [\d.]+ in \(needs [\d.]+ in\): no text size down to 12 pt fits; move its last \d+ paragraphs to another slide to keep its words inside$/u,
  );
});
