// The words a deck's masters and layouts draw on every slide that takes them, "Season 2024" on a stamp: master.md names
// each once with the places that draw it, and a save writes a changed line's words in all of them, in their own look.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { oldDeck, partTexts } from "./testing/like-deck.ts";

afterAll(removeCopies);

const masterMd = (file: string): string => join(`${file}.ao`, "master.md");
const read = (file: string): string => readFileSync(masterMd(file), "utf8");

/** A box on a layout, two paragraphs in it, the first in two runs of their own look. */
const NOTE = `<p:sp><p:nvSpPr><p:cNvPr id="801" name="Note"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="3657600" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB" b="1"/><a:t>Internal</a:t></a:r><a:r><a:rPr lang="en-GB" i="1"/><a:t> until May</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-GB"/><a:t>Quay office</a:t></a:r></a:p></p:txBody></p:sp>`;

/** The old deck with that box on its first two layouts. */
async function opened(): Promise<string> {
  const bytes = partsRewritten(
    oldDeck(),
    (d) => (d.masters[0]?.layouts ?? []).slice(0, 2).map((l) => l.part),
    (xml) => xml.replace(/<p:sp>/u, `${NOTE}<p:sp>`),
  );
  const file = written("Ferries.pptx", bytes);
  expect(await ao("open", file)).toMatchObject({ exit: 0 });
  return file;
}

/** master.md written with `from` as `to`, and saved. */
async function saved(file: string, from: string | RegExp, to: string): Promise<string> {
  const was = read(file);
  expect(was).toMatch(from);
  writeFileSync(masterMd(file), was.replace(from, to));
  const r = await ao("save", file);
  expect(r).toMatchObject({ exit: 0 });
  return r.text;
}
const layouts = (file: string): string[] =>
  [...partTexts(file)].flatMap(([name, text]) => (/\/slideLayouts\/[^/]+$/u.test(name) ? [text] : []));

test("a text two layouts draw is one line, and new words go on both in the look of those they replace", async () => {
  const file = await opened();
  expect(read(file)).toMatch(/^\{\w+\} words on the layouts "Title Slide", "Title and Content": Internal until May$/mu);
  const text = await saved(file, "Internal until May", "Internal until June");
  expect(text).toMatch(/words: "Internal until June"/u);
  const now = layouts(file).filter((t) => t.includes("Quay office"));
  expect(now).toHaveLength(2);
  for (const t of now) expect(t).toContain('b="1"/><a:t>Internal</a:t></a:r><a:r><a:rPr lang="en-GB" i="1"/><a:t> until June</a:t>');
  expect(read(file)).toContain("Internal until June");
});

test("a line deleted takes its words off every layout and leaves the box and its other words", async () => {
  const file = await opened();
  await saved(file, /^\{\w+\} words on [^\n]*: Internal until May\n/mu, "");
  const now = layouts(file).filter((t) => t.includes("Quay office"));
  expect(now).toHaveLength(2);
  for (const t of now) {
    expect(t).not.toContain("until May");
    expect(t).toContain('name="Note"');
  }
});

test("the words on the line of a master's own piece are written", async () => {
  const file = await opened();
  await saved(file, "Season 2024", "Season 2027");
  const master = [...partTexts(file)].find(([name]) => /\/slideMasters\/[^/]+$/u.test(name))?.[1];
  expect(master).toContain('<a:rPr lang="en-GB" sz="1000"/><a:t>Season 2027</a:t>');
});

test("a new deck in another's look says which of the old words its masters and layouts draw, and where they change", async () => {
  const from = await opened();
  const file = join(from, "..", "Kelp.pptx");
  const { text } = await ao("new", file, "--like", from);
  const lines = text.split("\n").filter((l) => l.startsWith("- {"));
  expect(lines).toEqual([
    expect.stringMatching(/^- \{\w+\} on the master: "Season 2024"$/u),
    expect.stringMatching(/^- \{\w+\} on the layouts "Title Slide", "Title and Content": "Internal until May"$/u),
    expect.stringMatching(/^- \{\w+\} on the layouts "Title Slide", "Title and Content": "Quay office"$/u),
  ]);
  for (const l of lines) expect(read(file)).toContain(/\{\w+\}/u.exec(l)?.[0]);
});

test("masters a program wrote with no words of their own add no line", async () => {
  const file = copied(join(import.meta.dirname, "testing/libreoffice-masters.pptx"), "Many.pptx");
  expect(await ao("open", file)).toMatchObject({ exit: 0 });
  expect(read(file)).not.toContain("Words the layouts draw");
});
