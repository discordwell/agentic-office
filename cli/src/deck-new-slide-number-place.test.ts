// A new slide's line of its slide number, on a layout that places none: the answer is that the layout has no such
// placeholder, with the layout's own placeholders and the layouts that place one, not that a number comes with the
// slide, since none comes; the slide is added without one.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

it("a slide number line on a new slide of a layout without one is answered as no placeholder of it", async () => {
  const file = written("Barges.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const cover = layoutWith(file, "kicker, title, subtitle");
  const numbered = layoutWith(file, "title");
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${cover}"`,
      "title: Barge ledgers",
      "slide number · x 11.53 y 6.88 w 1.20 h 0.35: ⟦slide number⟧",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  const said = saved.text.split("\n").filter((l) => l.includes(": not written: "));
  expect(said).toEqual([
    expect.stringMatching(
      new RegExp(
        `^- slides/01a\\.md line 3: not written: "slide number" is no placeholder of the layout "${cover}", whose placeholders are kicker, title, subtitle: leave this line out, or give the head a layout that places one: .*"${numbered}"`,
        "u",
      ),
    ),
  ]);
  const numbers = readFileSync(slidePath(file, 2), "utf8")
    .split("\n")
    .filter((l) => /^\{[a-z0-9]+\} slide number · /u.test(l));
  expect(numbers).toEqual([]);
});
