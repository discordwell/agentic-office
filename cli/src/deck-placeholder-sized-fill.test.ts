// Words and a size typed on the line of an empty placeholder are both written in one save: the size is set once the
// words are in, whether the line keeps its anchor, is written without it, or stands on a new slide's footer. A list
// typed there is numbered from its first line on. A size with no words says what to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";

afterEach(removeCopies);

/** A new deck, its first slide empty, and the layout of a title and content that theme.md lists. */
async function deck(): Promise<{ readonly file: string; readonly layout: string }> {
  const file = written("Kite day.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return { file, layout: /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "" };
}

function edit(file: string, slide: number, to: (text: string) => string): void {
  const path = slidePath(file, slide);
  writeFileSync(path, to(readFileSync(path, "utf8")));
}

/** Each run of a slide in the saved file, its size in points before its words. */
function runs(file: string, slide: number): string[] {
  const { deck: d, xml } = savedDeck(file);
  const s = d.slides[slide - 1];
  return [...(s === undefined ? "" : xml(s.part)).matchAll(/<a:r>.*?<\/a:r>/gsu)].map(([r]) => {
    const size = /<a:rPr[^>]* sz="(\d+)"/u.exec(r)?.[1];
    return `${size === undefined ? "" : `${Number(size) / 100}: `}${/<a:t>([^<]*)/u.exec(r)?.[1] ?? ""}`;
  });
}

const said = (r: { readonly text: string; readonly exit: number }): { readonly exit: number; readonly refused: boolean } => ({
  exit: r.exit,
  refused: /not written/iu.test(r.text),
});

it("writes the words and the size typed on an empty placeholder's line in one save", async () => {
  const { file } = await deck();
  edit(file, 1, (t) =>
    t
      .replace(/^(\{\w+\} title · .* h [\d.]+): $/mu, "$1 · text 30 pt: Kite day")
      .replace(/^(\{\w+\} subtitle · .* h [\d.]+): $/mu, "$1 · text 16 pt\n  Bring a long tail\n  Wind from the west"),
  );
  const saved = await ao("save", file);
  expect({ ...said(saved), runs: runs(file, 1) }).toEqual({
    exit: 0,
    refused: false,
    runs: ["30: Kite day", "16: Bring a long tail", "16: Wind from the west"],
  });
  expect(saved.text).toMatch(/\{\w+\} text set to 30 pt$/mu);
});

it("writes the size of a placeholder's line typed with no anchor, over its empty line or in its place", async () => {
  const { file } = await deck();
  edit(file, 1, (t) =>
    t
      .replace(/^\{\w+\} title · .*\n(?: +.*\n)*/mu, "title · text 30 pt: Kite day\n")
      .replace(/^(\{\w+\} subtitle · .*\n(?: +.*\n)*)/mu, "$1subtitle · text 16 pt: Bring a long tail\n"),
  );
  expect({ ...said(await ao("save", file)), runs: runs(file, 1) }).toEqual({
    exit: 0,
    refused: false,
    runs: ["30: Kite day", "16: Bring a long tail"],
  });
});

it("numbers a list typed under an empty content line from its first line, at the size on the line", async () => {
  const { file, layout } = await deck();
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `# slide · layout "${layout}"\ntitle: Kite day\n`);
  await ao("save", file);
  edit(file, 2, (t) => t.replace(/^(\{\w+\} content · .* h [\d.]+): $/mu, "$1 · text 20 pt\n  1. Tie the bridle\n  2. Wind the reel"));
  expect({ ...said(await ao("save", file)), runs: runs(file, 2) }).toEqual({
    exit: 0,
    refused: false,
    runs: ["Kite day", "20: Tie the bridle", "20: Wind the reel"],
  });
  const shown = readFileSync(slidePath(file, 2), "utf8");
  expect([...shown.matchAll(/^ {2}\{\w+\} (\d\. .*)$/gmu)].map((m) => m[1])).toEqual(["1. Tie the bridle", "2. Wind the reel"]);
});

it("writes a new slide's footer line at the size it gives, not as a line of the content above it", async () => {
  const { file, layout } = await deck();
  const lines = [`# slide · layout "${layout}"`, "title: Kite day", "content:", "  Bring a long tail", "footer · text 14 pt: Kite club"];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
  expect({ ...said(await ao("save", file)), runs: runs(file, 2) }).toEqual({
    exit: 0,
    refused: false,
    runs: ["Kite day", "Bring a long tail", "14: Kite club"],
  });
});

it("says what to write where a size stands on an empty placeholder's line with no words", async () => {
  const { file } = await deck();
  edit(file, 1, (t) => t.replace(/^(\{\w+\} subtitle · .* h [\d.]+): $/mu, "$1 · text 16 pt: "));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(1);
  expect(saved.text).toMatch(/\{\w+\} is empty, and "text 16 pt" has no words to size: write the words with it, as `subtitle · text 16 pt: words`$/mu);
});
