// A paragraph's anchor written at the head of a piece's line, as a title's, with the paragraph's own line deleted: the
// line is not read, so its words stay where they were, and the refusal says the anchor is a paragraph's and gives the
// line to write, `title: words` with no anchor. The paragraph is not deleted, nor is one moved under that line, and
// the line, kept as written, does not take the content's lines below it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The first layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const name = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1];
  if (name === undefined) throw new Error(`no layout's placeholders are ${places}`);
  return name;
}

/**
 * A deck whose slide 2 holds `paras` in its content, then the first one's line taken out and written, with its anchor,
 * as a title line above the content, with the lines `under` (by their words) moved from the content to under it.
 */
async function anchorOnTitle(paras: readonly string[], under: readonly string[]): Promise<string> {
  const file = written("Heddles.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layoutWith(file, "title, content")}"`, "content:"]
      .concat(paras.map((p) => `  ${p}`), [""])
      .join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const first = lines.find((l) => l.endsWith(` ${paras[0] ?? ""}`)) ?? "";
  const moved = lines.filter((l) => under.some((w) => l.endsWith(` ${w}`)));
  const anchor = /\{([a-z0-9]+)\}/u.exec(first)?.[1] ?? "";
  const edited = lines.filter((l) => l !== first && !moved.includes(l));
  const content = edited.findIndex((l) => / content · /u.test(l));
  edited.splice(
    content,
    0,
    `{${anchor}} title · x 0.60 y 0.42 w 12.13 h 1.25 · fits: ${paras[0] ?? ""}`,
    ...moved,
  );
  writeFileSync(path, edited.join("\n"));
  return file;
}

it("keeps a paragraph whose anchor heads a title line, and names the line to write", async () => {
  const file = await anchorOnTitle(["Heddle roster", "Pirn keepers on each bench"], []);
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/deleted: "Heddle roster"/u);
  expect(s.text).toMatch(
    /: not written: \{[a-z0-9]+\} is the anchor of a paragraph, not of a piece: .*`title: Heddle roster` with no anchor/u,
  );
  expect(await reread(file, 2)).toMatch(/^ {2}\{[a-z0-9]+\} (?:• )?Heddle roster$/mu);
  // The line kept as written stands above the content's block, whose lines stay its own: a save again deletes none.
  expect((await ao("save", file)).text).not.toMatch(/^- .* deleted: /mu);
  expect(await reread(file, 2)).toMatch(/^ {2}\{[a-z0-9]+\} (?:• )?Pirn keepers on each bench$/mu);
});

it("keeps a paragraph moved under a line that is not read", async () => {
  const file = await anchorOnTitle(
    ["Heddle roster", "Pirn keepers on each bench", "Looms rest at dusk"],
    ["Looms rest at dusk"],
  );
  const s = await ao("save", file);
  expect(s.text).toMatch(/: not written: \{[a-z0-9]+\} is the anchor of a paragraph/u);
  expect(s.text).not.toMatch(/deleted: "Looms rest at dusk"/u);
  expect(await reread(file, 2)).toMatch(/^ {2}\{[a-z0-9]+\} (?:• )?Looms rest at dusk$/mu);
});
