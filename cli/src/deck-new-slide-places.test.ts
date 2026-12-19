// A new slide's line of a placeholder its layout has not, as a content line on a slide of a layout with a title
// alone, is refused by the layout's name, with what a slide of that layout holds and what to write instead: with an
// anchor the deck does not have, and with none, which is not read as words of the title above it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function deck(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  return file;
}

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}
const titleAlone = (file: string): string => layoutWith(file, "title");

/** The receipt's line for line 3 of the new slide's file, the slide's lines after the save, and the exit. */
async function saved(
  file: string,
  lines: (layout: string) => string[],
): Promise<Record<string, unknown>> {
  const layout = titleAlone(file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), lines(layout).join("\n"));
  const s = await ao("save", file);
  return {
    exit: s.exit,
    added: s.text.includes(`slide added from layout "${layout}"`),
    refusal: s.text.split("\n").find((l) => l.startsWith("- slides/01a.md line 3: not written: ")),
    slide: readFileSync(slidePath(file, 2), "utf8"),
  };
}

/** The refusal names the layout, what a slide of it holds, what to write, and a layout that has a content. */
const REFUSED = (file: string): RegExp =>
  new RegExp(
    `the layout "${titleAlone(file)}" has no "content" placeholder: a slide of it holds its title and the new pieces you add\\. Write the words as a new \`text box\`.*"${layoutWith(file, "title, content")}"`,
    "u",
  );

it("refuses a content line with an anchor the deck has not by the layout's name", async () => {
  const file = await deck("Crates.pptx");
  const out = await saved(file, (layout) => [
    `# slide 1a · layout "${layout}"`,
    "{zz7001} title · x 0.92 y 0.40 w 11.50 h 1.45 · fits: Crate counts",
    "{zz7002} content · x 0.92 y 1.90 w 11.50 h 3.00:",
    "  {zz7003} • Counted each morning",
    "",
  ]);
  expect(out).toEqual({
    exit: 1,
    added: true,
    refusal: expect.stringMatching(REFUSED(file)),
    // The refused line stays in the folder with the line under it.
    slide: expect.stringMatching(
      /\{zz7002\} content · [^\n]*\n {2}\{zz7003\} • Counted each morning\n/u,
    ),
  });
  expect(out.refusal).toMatch(
    /^- slides\/01a\.md line 3: not written: \{zz7002\} is no anchor of this deck, and /u,
  );
});

it("refuses a content line with no anchor by the layout's name, not as words of the title", async () => {
  const file = await deck("Crates two.pptx");
  const out = await saved(file, (layout) => [
    `# slide · layout "${layout}"`,
    "title: Crate counts",
    "content:",
    "  • Counted each morning",
    "",
  ]);
  const { slide, ...rest } = out;
  // The title's lines under its piece's line: its one paragraph alone.
  const under = /\} title · [^\n]*\n((?: {2}[^\n]*\n)*)/u.exec(String(slide))?.[1] ?? "";
  expect({ ...rest, title: under.trim().replace(/^\{[a-z0-9]+\} /u, "") }).toEqual({
    exit: 1,
    added: true,
    refusal: expect.stringMatching(REFUSED(file)),
    title: "Crate counts",
  });
});
