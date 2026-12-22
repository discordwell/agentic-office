// A receipt names a ⚑ as new when the save made it, not when its figures alone changed: a slide's empty part that grew
// with a line taken off, a size set again on a piece already off its class. One that goes farther than it did is named
// again. A line break typed in a line is no wrap: a line of two typed lines gets no ⚑ for taking two, a wrap past
// them does.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The ⚑ lines a receipt names as new, without their files, lines and anchors. */
function named(text: string): string[] {
  const lines = text.split("\n");
  const at = lines.findIndex((l) => l.startsWith("New ⚑ on the slides this save changed"));
  const rest = at < 0 ? [] : lines.slice(at + 1);
  const end = rest.findIndex((l) => !/^- .* ⚑ /u.test(l));
  return (end < 0 ? rest : rest.slice(0, end)).map((l) => l.replace(/^.*?⚑ /u, ""));
}

/** A new deck whose slide 2 holds these lines in its content, saved. */
async function deck(...lines: string[]): Promise<string> {
  const file = written("Barge log.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const slide = [`# slide · layout "${layout}"`, "title: Barge log", "content:", ...lines.map((l) => `  • ${l}`), ""];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
  await ao("save", file);
  return file;
}

/** Slide 2's file changed, and the ⚑ lines the save of it names as new. */
async function after(file: string, to: (text: string) => string): Promise<string[]> {
  const path = slidePath(file, 2);
  const was = readFileSync(path, "utf8");
  const now = to(was);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  return named(saved.text);
}

const emptyPart = (file: string): string | undefined =>
  /⚑ content ends .*$/mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[0];

it("names an empty part of a slide once, not again as a line taken off or put back changes its figures", async () => {
  const file = await deck("Locks opened", "Nine boats through");
  const before = emptyPart(file);
  expect(await after(file, (t) => t.replace(/^ .*Nine boats through\n/mu, ""))).toEqual([]);
  const less = emptyPart(file);
  expect(await after(file, (t) => t.replace(/^( .*Locks opened\n)/mu, "$1  • Nine boats through\n"))).toEqual([]);
  expect([before === undefined, less === undefined, less === before, emptyPart(file) === before]).toEqual([false, false, false, true]);
});

it("names a size off its class once, not again as another takes its place, and a second one beside it", async () => {
  const file = await deck("Locks opened", "Nine boats through");
  const first = await after(file, (t) => t.replace(/^(\{\w+\} content · [^:\n]*)$/mu, "$1 · text 18 pt"));
  expect(first).toEqual([expect.stringMatching(/^18 pt where the deck's body text is \d+ pt/u)]);
  expect(await after(file, (t) => t.replace(" · text 18 pt", " · text 16 pt"))).toEqual([]);
});

it("gives a line of two typed lines no ⚑ for taking two, and names one that wraps past them", async () => {
  const file = await deck("Locks opened", "Nine boats through", "Sluice greased");
  expect(await after(file, (t) => t.replace("Nine boats through", "Nine boats through↵Two boats turned"))).toEqual([]);
  const long = "Two boats turned back at the upper gate when the wind rose and the tow rope of the first one parted";
  const wrapped = await after(file, (t) => t.replace("Two boats turned", long));
  expect(wrapped).toEqual([expect.stringContaining("takes 3 lines where every other line in its box takes one")]);
});
