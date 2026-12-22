// A picture whose frame runs past the slide's edge while its ink lies inside it is no ⚑ past the edge, and its clear
// part over a piece is no overlap: its line still says where its frame is drawn. A picture whose ink is past the edge
// keeps its ⚑.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

/**
 * A deck whose slide 2 holds a 2 × 2 in picture at y `y`, ink in its lower 30% alone, in front of a text box at
 * y 0.05 to 0.35 in under its frame.
 */
async function deck(name: string, y: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "crest.png"), bandPng(300, 300, 210, 300));
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const only = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [
      `# slide · layout "${only}"`,
      "title: Backers of the spring count",
      "text box · x 1.00 y 0.05 w 2.00 h 0.30: Harl Trust",
      `picture · x 1.00 y ${y} w 2.00 h 2.00: crest.png`,
      "  alt: Harl Trust crest",
      "",
    ].join("\n"),
  );
  await ao("save", file);
  // Its picture and box are laid over other words on purpose, which a close names once in place of closing.
  expect((await ao("close", file, "--discard")).exit).toBe(0);
  expect((await ao("open", file)).exit).toBe(0);
  return readFileSync(slidePath(file, 2), "utf8");
}

/** The ⚑ lines under the picture's line of its frame past an edge or over the text box. */
const pictureFlags = (text: string): string[] => {
  const lines = text.split("\n");
  const k = lines.findIndex((l) => /^\{[a-z0-9]+\} picture /u.test(l));
  const rest = lines.slice(k + 1);
  const end = rest.findIndex((l) => !l.startsWith("  "));
  return (end < 0 ? rest : rest.slice(0, end)).filter((l) => /^ {2}⚑ (?:.* past the slide's|in front of text box)/u.test(l));
};

it("flags no edge or overlap of a picture whose frame runs past the top edge and whose ink lies inside", async () => {
  const text = await deck("Spring count.pptx", "-1.00");
  expect(text).toMatch(/^\{[a-z0-9]+\} picture .* · drawn 1\.00 in past the top edge; its ink at x 1\.00 y 0\.40 /mu);
  expect(pictureFlags(text)).toEqual([]);
});

it("keeps the ⚑ of a picture whose ink runs past the top edge and over the text box", async () => {
  const text = await deck("Spring count late.pptx", "-1.60");
  expect(pictureFlags(text)).toEqual([
    expect.stringMatching(/^ {2}⚑ in front of text box \{[a-z0-9]+\}, overlapping it by 1\.00 × 0\.30 in/u),
    "  ⚑ 1.60 in past the slide's top edge",
  ]);
});
